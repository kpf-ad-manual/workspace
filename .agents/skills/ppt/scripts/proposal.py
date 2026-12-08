"""Build and render an advertiser proposal from explicitly selected quote plans."""

import argparse
from collections import defaultdict
from copy import deepcopy
from datetime import date
from decimal import Decimal
from io import BytesIO
from itertools import groupby
import json
from pathlib import Path
import re
import subprocess
from tempfile import TemporaryDirectory
import uuid
from zipfile import ZipFile, ZIP_DEFLATED

from PIL import Image, ImageOps
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

from workbook import EMAIL_ADDRESS, Contact, PUBLIC_EXCLUSIONS, read_quotes, rounded, seller_identity, text


HERE = Path(__file__).resolve().parent
MASTER = HERE.parent / "assets" / "master.pptx"
BLUE, LIGHT_BLUE, GRAY = "104573", "4F97D1", "585250"
PALE, WHITE = "EEF5FB", "FFFFFF"
FONT = "Pretendard"
PAGE_W, PAGE_H = 13.333, 7.5
LEFT, WIDTH = 0.52, 12.27


def rgb(code):
    return RGBColor.from_string(code)


def won(amount):
    return f"{rounded(amount):,}원"


def wrap(value, width, size):
    """Keep the native PPT text editable, with deterministic Korean line breaks."""
    limit = width * 72 / size
    result = []
    for paragraph in str(value).splitlines() or [""]:
        current = ""
        weight = 0
        for word in re.findall(r"\S+ *", paragraph.strip()):
            for ch in word:
                unit = 1.03 if ord(ch) >= 0x2e80 else 0.60
                if weight + unit > limit and current:
                    split = current.rfind(" ")
                    if split > 0 and weight > limit * 0.7:
                        result.append(current[:split].rstrip())
                        current = current[split + 1:]
                        weight = sum(1.03 if ord(k) >= 0x2e80 else 0.60 for k in current)
                    else:
                        result.append(current.rstrip())
                        current, weight = "", 0
                current += ch
                weight += unit
        result.append(current.rstrip())
    return result


def box(slide, value, x, y, w, h, size, color=GRAY, bold=False, right=False, fill=None):
    shape = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    if fill:
        shape.fill.solid()
        shape.fill.fore_color.rgb = rgb(fill)
    frame = shape.text_frame
    frame.clear()
    frame.auto_size = MSO_AUTO_SIZE.NONE
    frame.word_wrap = False
    frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    frame.margin_left = frame.margin_right = Inches(0.08)
    frame.margin_top = frame.margin_bottom = 0
    lines = wrap(value, w - 0.22, size)
    if len(lines) * size * 1.14 > h * 72 + 1:
        raise ValueError(f"텍스트가 장표 칸을 넘습니다. {str(value)[:32]}")
    for i, line in enumerate(lines):
        p = frame.paragraphs[0] if i == 0 else frame.add_paragraph()
        p.line_spacing = Pt(size * 1.12)
        p.space_before = p.space_after = Pt(0)
        p.alignment = PP_ALIGN.RIGHT if right else PP_ALIGN.LEFT
        run = p.add_run()
        run.text = line
        run.font.name = FONT
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.color.rgb = rgb(color)
        rpr = run._r.get_or_add_rPr()
        font = OxmlElement("a:ea")
        font.set("typeface", FONT)
        rpr.append(font)
    return shape


def image(slide, picture, x, y, w, h):
    with Image.open(BytesIO(picture.data)) as source:
        normalized = ImageOps.exif_transpose(source).convert("RGB")
        normalized.thumbnail((2400, 2400))
        iw, ih = normalized.size
        buf = BytesIO()
        normalized.save(buf, format="PNG")
    ratio = min(w / iw, h / ih)
    nw, nh = iw * ratio, ih * ratio
    slide.shapes.add_picture(buf, Inches(x + (w - nw) / 2), Inches(y + (h - nh) / 2),
                             Inches(nw), Inches(nh))


class Deck:
    def __init__(self):
        self.presentation = Presentation(MASTER)
        self.layout = next(layout for layout in self.presentation.slide_layouts if layout.name == "DEFAULT")
        self.pages = defaultdict(list)

    def slide(self, title, kind, subtitle="", supplier=""):
        slide = self.presentation.slides.add_slide(self.layout)
        index = len(self.presentation.slides)
        placeholder = next(s for s in self.layout.placeholders
                           if s.placeholder_format.type == PP_PLACEHOLDER.SLIDE_NUMBER)
        slide.shapes.clone_placeholder(placeholder)
        local = next(s for s in slide.placeholders if s.placeholder_format.idx == placeholder.placeholder_format.idx)
        body = deepcopy(placeholder._element.txBody)
        if local._element.txBody is None:
            local._element.append(body)
        else:
            local._element.replace(local._element.txBody, body)
        native_number = local._element.xpath(".//a:fld[@type='slidenum']")[0]
        native_number.set("id", "{" + str(uuid.uuid4()).upper() + "}")
        native_number.find(qn("a:t")).text = str(index)
        self.pages[kind].append(index)
        if title:
            box(slide, title, LEFT, 0.73, 11.5, 0.55, 25, BLUE, True)
        if subtitle:
            box(slide, subtitle, LEFT, 1.27, WIDTH, 0.43, 14, GRAY)
        if supplier:
            box(slide, "제안사: " + supplier, LEFT, 1.73, WIDTH, .34, 12, BLUE).name = "quote-supplier-label"
        return slide

    def table(self, title, kind, columns, rows, subtitle="", below=None, supplier=""):
        size = 14
        initial = below
        offset = below[1] if below else 2.13
        bottom = 6.87
        chunk = []
        used = 0.43
        widths = [c[1] for c in columns]
        if sum(widths) > WIDTH + 0.001:
            raise ValueError("표 너비가 재단 마스터 본문 영역을 넘습니다.")

        def font(value, width):
            if not re.fullmatch(r"(?:[A-Z]+ )?[+-]?[\d,.]+(?:원|%)?", str(value)):
                return size
            units = sum(1.03 if ord(ch) >= 0x2e80 else .60 for ch in str(value))
            fitted = min(size, int((width - .25) * 72 / units))
            return max(11, fitted)

        def paint(entries):
            nonlocal initial, offset
            slide = initial[0] if initial else self.slide(title, kind, subtitle, supplier)
            x = LEFT
            for (label, width) in columns:
                box(slide, label, x, offset, width, 0.43, 12, WHITE, True, fill=BLUE)
                x += width
            y = offset + 0.43
            for i, (cells, height, bold) in enumerate(entries):
                x = LEFT
                for ci, (value, width) in enumerate(zip(cells, widths)):
                    shape = box(slide, value, x, y, width, height, font(value, width), BLUE if bold else GRAY, bold,
                                bool(re.search(r"금액|단가|노출|클릭|수량", columns[ci][0])),
                                PALE if bold or i % 2 == 0 else WHITE)
                    if columns[ci][0] == "제안사" and value:
                        shape.name = "quote-supplier-cell"
                    if kind == "contacts" and ci and value:
                        shape.name = "quote-contact-name" if ci == 1 else "quote-contact-email"
                    x += width
                y += height
            initial, offset = None, 2.13
            return slide

        last = None
        for cells, bold in rows:
            line_height = max(
                len(wrap(value, width - 0.22, font(value, width))) * font(value, width)
                for value, width in zip(cells, widths)
            )
            height = max(0.51, line_height * 1.14 / 72 + 0.14)
            if height + 0.43 > bottom - 2.13:
                raise ValueError(f"표 한 행이 페이지를 넘습니다. {title}")
            if chunk and used + height > bottom - offset:
                last = paint(chunk)
                chunk, used = [], 0.43
            elif not chunk and initial and used + height > bottom - offset:
                initial, offset = None, 2.13
            chunk.append((cells, height, bold))
            used += height
        return paint(chunk) if chunk else last

    def pictures(self, title, label, values, kind, wide=False, supplier=""):
        per_page = 1 if wide else 2
        batches = []
        current = []
        for _, same_anchor in groupby(values, key=lambda p: (p.sheet, p.start, p.end)):
            group = list(same_anchor)
            if current and len(current) + len(group) > per_page:
                batches.append(current)
                current = []
            for picture in group:
                current.append(picture)
                if len(current) == per_page:
                    batches.append(current)
                    current = []
        if current:
            batches.append(current)
        for batch in batches:
            slide = self.slide(title, kind, label, supplier)
            if len(batch) == 1:
                image(slide, batch[0], LEFT, 1.91, WIDTH, 4.92)
            else:
                for n, picture in enumerate(batch):
                    image(slide, picture, LEFT + n * 6.23, 1.91, 6.04, 4.92)

    def save(self, path):
        raw = BytesIO()
        self.presentation.save(raw)
        protected = ("ppt/slideMasters/", "ppt/slideLayouts/", "ppt/theme/", "ppt/media/")
        with ZipFile(MASTER) as original, ZipFile(raw) as built, ZipFile(path, "w", ZIP_DEFLATED) as result:
            keep = {name for name in original.namelist() if name.startswith(protected)}
            if not keep.issubset(built.namelist()):
                raise ValueError("재단 마스터의 상속 부품이 빌드 중 누락됐습니다.")
            for name in built.namelist():
                content = built.read(name)
                if name in keep:
                    source = original.read(name)
                    if name.endswith(".rels"):
                        from xml.etree import ElementTree as ET
                        def targets(payload):
                            return sorted(tuple(sorted(item.attrib.items())) for item in ET.fromstring(payload))
                        if targets(source) != targets(content):
                            raise ValueError("재단 마스터 관계가 바뀌었습니다.")
                    elif name.startswith("ppt/media/") and source != content:
                        raise ValueError("재단 로고 자산이 바뀌었습니다.")
                    content = source
                if name == "docProps/app.xml":
                    content = original.read(name)
                result.writestr(name, content)


def cover_and_brief(deck, brief, plans):
    forbidden = PUBLIC_EXCLUSIONS
    def field(name):
        value = text(brief.get(name, ""))
        if forbidden.search(value) or any(not plan.safe(value) for plan in plans if value):
            raise ValueError("제안서 개요에 내부 문구나 렙사 이름이 있습니다.")
        return value

    campaign, client = field("campaign"), field("advertiser")
    if not campaign or not client:
        raise ValueError("표지의 광고주와 캠페인명을 입력해 주세요.")
    proposal_date = field("date") or date.today().isoformat()
    cover = deck.slide("", "cover")
    box(cover, "광고 매체 제안서", LEFT, 2.03, WIDTH, 0.42, 17, BLUE, True)
    box(cover, campaign, LEFT, 2.63, WIDTH, 1.6, 33, BLUE, True)
    box(cover, client, LEFT, 4.39, WIDTH, 0.48, 21, GRAY)
    box(cover, proposal_date, LEFT, 5.04, WIDTH, 0.36, 15, GRAY)
    items = [(label, field(k)) for k, label in
             (("goal", "목표"), ("period", "기간"), ("budget", "총예산"), ("target", "타깃"))]
    rows = [([label, value], False) for label, value in items if value]
    if rows:
        deck.table("캠페인 개요", "brief", [("항목", 2.1), ("캠페인 조건", 10.17)], rows)


def quote_sections(plans, combine):
    counts = defaultdict(int)
    for plan in plans:
        counts[plan.source] += 1
    if combine:
        if any(n > 1 for n in counts.values()):
            raise ValueError("견적안이 여러 개인 파일은 한 안씩 선택한 뒤 합쳐 주세요.")
        return [plans]
    # A single confirmed outdoor proposal accompanies each independently chosen online alternative.
    common = [p for p in plans if p.outdoor and counts[p.source] == 1]
    separate = [p for p in plans if p not in common]
    return ([[p, *common] if not p.outdoor else [p] for p in separate] if separate else [common])


def by_basis(plans):
    grouped = defaultdict(list)
    for plan in plans:
        separate = plan.id if "미표기" in plan.basis else ""
        grouped[plan.basis, separate].append(plan)
    result = {}
    for index, ((basis, separate), group) in enumerate(grouped.items(), 1):
        if separate and sum(other == basis for other, _ in grouped) > 1:
            basis += f" · 견적 {index}"
        result[basis] = group
    return result


def public_basis(basis):
    base, sep, number = basis.partition(" · 견적 ")
    disclosed = [part for part in base.split(" · ") if "미표기" not in part]
    return " · ".join(disclosed) + (f" · 견적 {number}" if sep and disclosed else f"견적 {number}" if sep else "")


def caption(label, basis):
    return " · ".join(filter(None, (label, public_basis(basis))))


def supplier_of(line):
    return line.supplier.name if line.supplier else ""


def costs(plans, with_supplier=False):
    grouped = defaultdict(lambda: Decimal(0))
    for p in plans:
        for line in p.lines:
            label = f"{line.media} · 옥외" if p.outdoor else line.media
            entry = (label, supplier_of(line)) if with_supplier else label
            grouped[entry] += line.amount
    return grouped


def populated_columns(columns, rows):
    present = [i for i in range(len(columns)) if any(row[i] for row in rows)]
    spare = sum(width for i, (_, width) in enumerate(columns) if i not in present)
    coefficients = {present[0]: .55, present[-1]: .45}
    return ([(columns[i][0], columns[i][1] + spare * coefficients.get(i, 0)) for i in present],
            [[row[i] for i in present] for row in rows])


def details(deck, plan, label):
    titles = ("옥외 매체 상세" if plan.outdoor else None)
    by_media = defaultdict(list)
    providers = defaultdict(set)
    for line in plan.lines:
        supplier = supplier_of(line)
        by_media[line.media, supplier].append(line)
        providers[line.media].add(supplier)
    for (media, supplier), lines in by_media.items():
        title = f"{titles} · {media}" if titles else f"{media} · 집행 내역"
        if plan.outdoor:
            columns = [("위치", 2.00), ("상품", 1.15), ("규격", 0.90), ("기간·노출", 3.05),
                       ("수량", .70), ("제안 단가", 1.84), ("견적 금액", 2.63)]
            rows = [[l.location, l.product, l.specification, l.period, l.quantity, l.unit_price, won(l.amount)]
                    for l in lines]
        else:
            columns = [("상품", 2.36), ("기간", 2.26), ("예상 노출", 1.45), ("예상 클릭", 1.23),
                       ("예상 조회", 1.55), ("제안 단가", 1.51), ("견적 금액", 1.91)]
            rows = [[l.product, l.period, l.impressions, l.clicks, l.views, l.unit_price, won(l.amount)] for l in lines]
        columns, rows = populated_columns(columns, rows)
        qualifier = caption(label, plan.basis)
        detail = deck.table(title, "detail", columns, [(r, False) for r in rows], qualifier, supplier=supplier)
        y = max((s.top + s.height) / Inches(1) for s in detail.shapes if not s.is_placeholder) + .12
        targeted = list(dict.fromkeys(line.target for line in lines if line.target))
        if targeted and not plan.outdoor:
            content = "타기팅  " + "\n".join(targeted)
            height = max(.36, len(wrap(content, WIDTH - .22, 12)) * 12 * 1.14 / 72 + .12)
            if y + height <= 6.87:
                box(detail, content, LEFT, y, WIDTH, height, 12)
                y += height + .12
            else:
                detail = deck.table(f"{media} · 타기팅", "detail", [("타기팅", WIDTH)],
                                    [([v], False) for v in targeted], qualifier, supplier=supplier)
                y = max((s.top + s.height) / Inches(1) for s in detail.shapes if not s.is_placeholder) + .12
        guides = plan.guides.get(media, []) if len(providers[media]) == 1 else []
        if guides:
            spec_rows = [([product if product else "공통", "\n".join(values)], False) for product, values in guides]
            deck.table(f"{media} · 소재 규격", "guide", [("상품", 2.75), ("소재 규격", 9.52)], spec_rows, label,
                       below=(detail, y), supplier=supplier)
        deck.pictures(f"{media} · 현장 사진" if plan.outdoor else f"{media} · 게재 화면",
                      label, plan.pictures.get(media, []) if len(providers[media]) == 1 else [], "placement",
                      supplier=supplier)
    deck.pictures("집행 내역 · 예상 도달", label, plan.reach, "reach", wide=True)


def section_contacts(group):
    suppliers = dict.fromkeys(supplier_of(line) for p in group for line in p.lines if line.supplier)
    for supplier in suppliers:
        contacts = [p.contacts[supplier] for p in group if supplier in p.contacts]
        ranked = [c for c in contacts if c.explicit] or [c for c in contacts if c.name] or contacts
        first = ranked[0] if ranked else Contact()
        selected = next((c for c in ranked if c.name == first.name and c.email), first)
        yield supplier, selected, any(c.name != selected.name or (c.email and c.email != selected.email)
                                      for c in ranked)


def build_deck(plans, brief, combine):
    deck = Deck()
    cover_and_brief(deck, brief, plans)
    sections = quote_sections(plans, combine)
    for index, group in enumerate(sections, 1):
        label = f"{index}안" if len(sections) > 1 else "매체 구성"
        budgets = by_basis(group)
        for basis, subset in budgets.items():
            amounts = costs(subset)
            share = (len(budgets) == 1 and len(amounts) > 1
                     and all(amt >= 0 for amt in amounts.values()) and sum(amounts.values()) > 0)
            total = sum(amounts.values())
            rows = [([media, f"{amount / total:.1%}" if share else "", won(amount)], False)
                    for media, amount in amounts.items()]
            if share and any(p.outdoor for p in subset) and any(not p.outdoor for p in subset):
                outdoor = sum((p.source_total for p in subset if p.outdoor), Decimal(0))
                rows.extend([(["온라인 비중", f"{1 - outdoor / total:.1%}", ""], True),
                             (["옥외 비중", f"{outdoor / total:.1%}", ""], True)])
            if share:
                deck.table("매체 구성 요약", "summary", [("매체", 6.5), ("예산 비중", 2.6), ("견적 금액", 3.17)],
                           rows, caption(label, basis))
            else:
                deck.table("매체 구성 요약", "summary", [("매체", 8.5), ("견적 금액", 3.77)],
                           [([row[0], row[2]], bold) for row, bold in rows], caption(label, basis))
        for plan in group:
            details(deck, plan, label)
        for basis, subset in budgets.items():
            rows = [([media, supplier, won(amount)], False)
                    for (media, supplier), amount in costs(subset, with_supplier=True).items()]
            for outdoor, name in ((False, "온라인 소계"), (True, "옥외 소계")):
                if any(p.outdoor for p in subset) and any(not p.outdoor for p in subset):
                    rows.append(([name, "", won(sum((p.source_total for p in subset if p.outdoor == outdoor), Decimal(0)))], True))
            rows.append((["합계", "", won(sum((p.source_total for p in subset), Decimal(0)))], True))
            deck.table("총괄 견적", "total", [("매체", 5.35), ("제안사", 3.15), ("견적 금액", 3.77)],
                       rows, caption(label, basis))
        notes = list(dict.fromkeys(note for p in group for note in p.notes))
        if notes:
            deck.table("유의사항", "notes", [("매체사 제공 유의사항", WIDTH)],
                       [([note], False) for note in notes], label)
        if any(p.contacts for p in group):
            rows = [([supplier, contact.name, contact.email], False)
                    for supplier, contact, _ in section_contacts(group)]
            deck.table("제안사 연락처", "contacts", [("제안사", 3.45), ("담당자", 2.6), ("이메일", 6.22)],
                       rows, label)
    return deck


def lint(path, deck, plans):
    built = Presentation(path)
    if len(built.slides) != len(deck.presentation.slides):
        raise ValueError("PowerPoint 장수가 빌드 기록과 다릅니다.")
    masters = ("ppt/slideMasters/", "ppt/slideLayouts/", "ppt/theme/", "ppt/media/")
    with ZipFile(path) as result, ZipFile(MASTER) as source:
        if any(result.read(name) != source.read(name) for name in source.namelist() if name.startswith(masters)):
            raise ValueError("재단 마스터 자산이나 레이아웃이 바뀌었습니다.")
        if any(name.startswith("ppt/notesSlides/") for name in result.namelist()):
            raise ValueError("제안서에 발표자 노트가 포함됐습니다.")
    declared = {seller_identity(supplier_of(line)) for p in plans for line in p.lines if line.supplier}
    contacts = [contact for plan in plans for contact in plan.contacts.values()]
    allowed_contact = {"quote-contact-name": {c.name for c in contacts},
                       "quote-contact-email": {c.email for c in contacts}}
    for number, slide in enumerate(built.slides, 1):
        for shape in slide.shapes:
            if shape.is_placeholder:
                continue
            if (shape.left < 0 or shape.top < 0 or shape.left + shape.width > Inches(PAGE_W + .005)
                    or shape.top + shape.height > Inches(PAGE_H)):
                raise ValueError(f"{number}쪽에 슬라이드 바깥 개체가 있습니다.")
            if not shape.has_text_frame or not shape.text:
                continue
            value = text(shape.text)
            if shape.name in allowed_contact:
                if value not in allowed_contact[shape.name]:
                    raise ValueError(f"{number}쪽에 원본에서 확인되지 않은 담당자 정보가 있습니다.")
                continue
            if EMAIL_ADDRESS.search(value):
                raise ValueError(f"{number}쪽의 연락처 표 밖에서 이메일이 검출됐습니다.")
            if shape.name == "quote-supplier-label":
                name = value.removeprefix("제안사: ").strip()
            elif shape.name == "quote-supplier-cell":
                name = value
            else:
                name = ""
            if PUBLIC_EXCLUSIONS.search(value) or (name and seller_identity(name) not in declared):
                raise ValueError(f"{number}쪽에서 내부 문구나 확인되지 않은 제안사명이 검출됐습니다.")
            if not name and any(not plan.safe(value) for plan in plans):
                raise ValueError(f"{number}쪽에서 제안사 표시 영역 밖에 렙사명이 검출됐습니다.")
    if "total" not in deck.pages or "detail" not in deck.pages:
        raise ValueError("집행 내역이나 총괄 견적 장표가 없습니다.")


def quote_json(plan):
    return {"id": plan.id, "outdoor": plan.outdoor, "basis": plan.basis,
            "source_total_cell": plan.total_cell, "source_total": str(plan.source_total),
            "calculated_total": str(plan.calculated_total), "display_total": rounded(plan.source_total),
            "lines": len(plan.lines), "placement_images": sum(map(len, plan.pictures.values())),
            "suppliers": [{"name": party.name, "source": party.source} for party in
                          dict.fromkeys(line.supplier for line in plan.lines if line.supplier)],
            "contacts": [{"supplier": name, "name_source": contact.name_source,
                          "email_source": contact.email_source} for name in
                         dict.fromkeys(supplier_of(line) for line in plan.lines if line.supplier)
                         for contact in [plan.contacts.get(name, Contact())]],
            "guide_sources": dict(plan.guide_sources),
            "image_anchors": [f"{p.sheet}!{p.start}:{p.end}#{p.member}"
                              for pictures in plan.pictures.values() for p in pictures],
            "reach_images": len(plan.reach)}


def basis_warnings(plans):
    return [f"파일 {p.source} {p.sheet}!{p.total_cell} · {p.basis}" for p in plans if "미표기" in p.basis]


def supplier_warnings(plans):
    notices = []
    for plan in plans:
        for media in dict.fromkeys(line.media for line in plan.lines):
            suppliers = {supplier_of(line) for line in plan.lines if line.media == media}
            if "" in suppliers:
                notices.append(f"{plan.id} · {media} 제안사 미확인")
            if len(suppliers) > 1 and (plan.guides.get(media) or plan.pictures.get(media)):
                notices.append(f"{plan.id} · {media}에 제안사가 여러 곳입니다. 소재 규격·게재 화면의 제안사를 확인해 주세요.")
    return notices


def contact_warnings(plans, combine=False):
    notices = [f"{plan.id} · {notice}" for plan in plans for notice in plan.contact_warnings]
    for group in quote_sections(plans, combine):
        for supplier, _, ambiguous in section_contacts(group):
            if ambiguous:
                notices.append(f"{supplier} · 여러 견적에 다른 담당자가 적혀 있어 원본 순서로 선택했습니다.")
    return notices


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("mode", choices=("inspect", "build"))
    ap.add_argument("--input", action="append", required=True, type=Path)
    ap.add_argument("--brief", type=Path)
    ap.add_argument("--output", type=Path)
    select = ap.add_mutually_exclusive_group()
    select.add_argument("--all", action="store_true")
    select.add_argument("--plan", action="append")
    ap.add_argument("--combine", action="store_true")
    args = ap.parse_args()
    if len({p.resolve() for p in args.input}) != len(args.input):
        raise ValueError("같은 견적 파일을 두 번 지정했습니다.")
    if any(p.suffix.lower() != ".xlsx" for p in args.input):
        raise ValueError("견적을 XLSX로 저장해 입력해 주세요.")
    brief = json.loads(args.brief.read_text(encoding="utf-8-sig")) if args.brief else {}
    plans, unmatched = read_quotes(args.input, brief.get("approved_notes"))
    if args.mode == "inspect":
        print(json.dumps({"plans": [quote_json(p) for p in plans], "unmatched_images": len(unmatched),
                          "basis_warnings": basis_warnings(plans), "supplier_warnings": supplier_warnings(plans),
                          "contact_warnings": contact_warnings(plans)},
                         ensure_ascii=False))
        return
    if not args.output or args.output.suffix.lower() != ".pptx" or not args.brief:
        ap.error("build에는 --brief와 PPTX --output이 필요합니다.")
    if args.plan:
        known = {p.id for p in plans}
        if not set(args.plan) <= known:
            ap.error("inspect에서 나온 견적안 ID를 입력해 주세요.")
        plans = [p for p in plans if p.id in args.plan]
    elif not args.all and any(sum(q.source == p.source for q in plans) > 1 for p in plans):
        ap.error("보이는 견적안이 여러 개입니다. 선택한 --plan 또는 --all을 지정해 주세요.")
    output = args.output.resolve()
    pdf = output.with_suffix(".pdf")
    if output.exists() or pdf.exists():
        ap.error("기존 제안서를 유지합니다. 출력 이름에 새 버전을 붙여 주세요.")
    output.parent.mkdir(parents=True, exist_ok=True)
    deck = build_deck(plans, brief, args.combine)
    with TemporaryDirectory(prefix=".ppt-", dir=output.parent) as temp:
        staged = Path(temp) / "deck.pptx"
        staged_pdf = staged.with_suffix(".pdf")
        deck.save(staged)
        lint(staged, deck, plans)
        subprocess.run(["powershell.exe", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
                        "-File", str(HERE / "export.ps1"), "-Pptx", str(staged), "-Pdf", str(staged_pdf),
                        "-ExpectedPages", str(len(deck.presentation.slides))], check=True, timeout=180)
        if not staged_pdf.is_file():
            raise ValueError("PowerPoint에서 PDF가 만들어지지 않았습니다.")
        with staged_pdf.open("rb") as stream:
            if stream.read(5) != b"%PDF-":
                raise ValueError("PowerPoint의 출력 형식이 PDF가 아닙니다.")
        files = []
        try:
            # Exclusive creation prevents replacing a file created after the check above.
            for source, dest in ((staged, output), (staged_pdf, pdf)):
                with dest.open("xb") as dst:
                    files.append(dest)
                    dst.write(source.read_bytes())
        except OSError:
            for file in files:
                file.unlink()
            raise
    print(json.dumps({"pages": deck.pages, "plans": [quote_json(p) for p in plans],
                      "unmatched_images": len(unmatched), "basis_warnings": basis_warnings(plans),
                      "supplier_warnings": supplier_warnings(plans),
                      "contact_warnings": contact_warnings(plans, args.combine),
                      "mixed_basis": any(len(by_basis(group)) > 1 for group in quote_sections(plans, args.combine))},
                     ensure_ascii=False))


if __name__ == "__main__":
    main()
