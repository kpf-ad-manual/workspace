"""Build and render an advertiser proposal from explicitly selected quote plans."""

import argparse
import os
from functools import lru_cache
from collections import defaultdict
from copy import deepcopy
from dataclasses import replace
from datetime import date
from decimal import Decimal
from io import BytesIO
from hashlib import sha256
import json
from pathlib import Path
import re
import subprocess
import sys
from tempfile import TemporaryDirectory
import uuid
from zipfile import ZipFile, ZIP_DEFLATED

from PIL import Image, ImageOps, ImageFont, ImageDraw
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

from workbook import EMAIL_ADDRESS, Contact, PUBLIC_EXCLUSIONS, read_quotes, rounded, seller_identity, text


HERE = Path(__file__).resolve().parent
MASTER = HERE.parent / "assets" / "master.pptx"
KPF_PPT = HERE.parent.parent / "kpf-ppt"
DESIGN = json.loads((KPF_PPT / "theme.json").read_text(encoding="utf-8"))
BLUE, DEEP, LIGHT_BLUE = DESIGN["brand"], DESIGN["brandDeep"], DESIGN["brandT2"]
GRAY, PALE, WHITE = DESIGN["text"], DESIGN["brandPale"], DESIGN["white"]
FONT = DESIGN["font"]
PAGE_W, PAGE_H = 13.333, 7.5
GEOMETRY = DESIGN["geometry"]
LEFT, WIDTH = GEOMETRY["left"], GEOMETRY["width"]
CONTENT_TOP, CONTENT_BOTTOM = 1.94, GEOMETRY["footerStart"] - .03


def rgb(code):
    return RGBColor.from_string(code)


def won(amount):
    return f"{rounded(amount):,}원"


@lru_cache(maxsize=1)
def regular_font():
    for base in (Path(os.environ.get("LOCALAPPDATA",".")) / "Microsoft/Windows/Fonts",
                 Path(os.environ.get("WINDIR","C:/Windows")) / "Fonts"):
        for suffix in ("ttf","otf"):
            font = base / f"Pretendard-Regular.{suffix}"
            if font.is_file():
                return ImageFont.truetype(str(font), 96)
    return None


@lru_cache(maxsize=2048)
def advance(ch):
    font = regular_font()
    return font.getlength(ch)/96 * 1.04 if font else 1.03 if ord(ch) >= 0x2e80 else .60


def wrap(value, width, size):
    """Keep the native PPT text editable, with deterministic Korean line breaks."""
    limit = width * 72 / size
    result = []
    for paragraph in str(value).splitlines() or [""]:
        current = ""
        weight = 0
        for word in re.findall(r"\S+ *", paragraph.strip()):
            for ch in word:
                unit = advance(ch)
                if weight + unit > limit and current:
                    split = current.rfind(" ")
                    if split > 0 and weight > limit * 0.7:
                        result.append(current[:split].rstrip())
                        current = current[split + 1:]
                        weight = sum(map(advance,current))
                    else:
                        result.append(current.rstrip())
                        current, weight = "", 0
                current += ch
                weight += unit
        result.append(current.rstrip())
    return result


def box(slide, value, x, y, w, h, size, color=GRAY, bold=False, right=False, fill=None, center=False, spacing=1.12):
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
    if len(lines) * size * spacing > h * 72 + 1:
        raise ValueError(f"텍스트가 장표 칸을 넘습니다. {str(value)[:32]}")
    for i, line in enumerate(lines):
        p = frame.paragraphs[0] if i == 0 else frame.add_paragraph()
        p.line_spacing = Pt(size * spacing)
        p.space_before = p.space_after = Pt(0)
        p.alignment = PP_ALIGN.CENTER if center else PP_ALIGN.RIGHT if right else PP_ALIGN.LEFT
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


def panel(slide, x, y, w, h, color=WHITE, rounded=True):
    kind = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shape = slide.shapes.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h))
    shape.name = "kpf-design-panel"
    if rounded:
        shape.adjustments[0] = min(.5, GEOMETRY["corner"] / min(w, h))
    shape.fill.solid()
    shape.fill.fore_color.rgb = rgb(color)
    shape.line.fill.background()
    return shape


def image(slide, picture, x, y, w, h):
    with Image.open(BytesIO(picture.data)) as source:
        iw,ih=source.size
    ratio=min(w/iw,h/ih)
    nw,nh=iw*ratio,ih*ratio
    slide.shapes.add_picture(BytesIO(picture.data), Inches(x+(w-nw)/2), Inches(y+(h-nh)/2), Inches(nw), Inches(nh))



class Deck:
    def __init__(self):
        self.presentation = Presentation(MASTER)
        self.layout = next(layout for layout in self.presentation.slide_layouts if layout.name == "DEFAULT")
        self.pages = defaultdict(list)

    def slide(self, title, kind, subtitle=""):
        slide = self.presentation.slides.add_slide(self.layout)
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb=rgb(WHITE)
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
        if title or kind=="cover":
            label=title or "광고 매체 견적안"
            chapter=box(slide,f"{index:02d} · {label}",.422,.306,8,.30,10,BLUE,True)
            chapter.text_frame.paragraphs[0].runs[0]._r.get_or_add_rPr().set("spc","200")
        if title:
            box(slide, title, .422, .851, 12.262, .55, 26, DESIGN["ink"], True)
        subtitle = subtitle or getattr(self,"subtitles",{}).get(kind)
        if title and subtitle:
            box(slide, subtitle, .422, 1.472, 12.262, .303, 12, DESIGN["mute"])
        return slide

    def table(self, title, kind, columns, rows, subtitle="", below=None, limit=None, fixed=False, left=LEFT, min_row=.36):
        size = GEOMETRY["bodyMin"]
        initial = below
        top = 1.81 if subtitle else CONTENT_TOP
        offset = below[1] if below else top
        chunk = []
        header_height, used = .35, .35
        pages = 0
        columns = columns if fixed else fitted_columns(columns, rows, size)
        widths = [c[1] for c in columns]
        if sum(widths) > WIDTH + 0.001:
            raise ValueError("표 너비가 재단 마스터 본문 영역을 넘습니다.")

        def paint(entries):
            nonlocal initial, offset, pages
            pages += 1
            if limit and pages > limit:
                raise ValueError(f"{title} 표가 {limit}쪽을 넘습니다. 표시할 견적안을 나누어 주세요.")
            slide = initial[0] if initial else self.slide(title, kind, subtitle)
            if initial:
                index = next(i for i, page in enumerate(self.presentation.slides, 1) if page == slide)
                if index not in self.pages[kind]:
                    self.pages[kind].append(index)
            table_height = header_height + sum(height for _, height, _ in entries)
            panel(slide, left, offset, sum(widths), table_height)
            def numeric(label):
                return bool(re.search(r"금액|단가|노출|클릭|조회|도달|수량|합계|^\d+안$", label)) and "기간" not in label
            x = left
            for label, width in columns:
                box(slide, label, x, offset, width, header_height, 12, BLUE, True, numeric(label), PALE)
                x += width
            y = offset + header_height
            for i, (cells, height, bold) in enumerate(entries):
                x = left
                for ci, (value, width) in enumerate(zip(cells, widths)):
                    if kind == "detail" and bold and columns[ci][0] == "상품":
                        continue
                    if kind == "detail" and bold and columns[ci][0] == "매체" and ci+1 < len(widths) and columns[ci+1][0] == "상품":
                        width += widths[ci+1]
                    tint = PALE if bold else WHITE if kind=="contacts" or i % 2 == 0 else DESIGN["surface3"]
                    if kind=="contacts" and not value:
                        x+=width
                        continue
                    shape = box(slide, value, x, y, width, height, size, DEEP if bold else GRAY, bold,
                                numeric(columns[ci][0]), tint, spacing=1.3 if kind == "guide" else 1.17 if kind=="detail" else 1.12)
                    if columns[ci][0] == "제안사" and value:
                        shape.name = "quote-supplier-cell"
                    if kind == "contacts" and value:
                        if columns[ci][0] == "담당자":
                            shape.name = "quote-contact-name"
                        elif columns[ci][0] == "이메일":
                            shape.name = "quote-contact-email"
                    x += width
                y += height
            initial, offset = None, top
            return slide

        last = None
        for cells, bold in rows:
            line_height = max(
                len(wrap(value, width - 0.22, size)) * size
                for value, width in zip(cells, widths)
            )
            padding = .035 if kind == "guide" else .11
            height = max(min_row, line_height * (1.3 if kind == "guide" else 1.14) / 72 + padding)
            if height + header_height > CONTENT_BOTTOM - top:
                raise ValueError(f"표 한 행이 페이지를 넘습니다. {title}")
            if chunk and used + height > CONTENT_BOTTOM - offset:
                last = paint(chunk)
                chunk, used = [], header_height
            elif not chunk and initial and used + height > CONTENT_BOTTOM - offset:
                initial, offset = None, top
            chunk.append((cells, height, bold))
            used += height
        return paint(chunk) if chunk else last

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
    cover._element.set("showMasterSp","0")
    with ZipFile(MASTER) as master:
        cover.shapes.add_picture(BytesIO(master.read("ppt/media/image1.png")), Inches((1550-117)/120), Inches(.315), width=Inches(117/120))
    cover_parts = parse_xml((MASTER.parent / "cover.xml").read_bytes())
    values = [f"[{client}] {campaign}", "광고 매체 견적안", proposal_date]
    for index, element in enumerate(cover_parts):
        element.xpath(".//p:cNvPr")[0].set("id", str(cover.shapes._next_shape_id))
        cover.shapes._spTree.insert_element_before(element, "p:extLst")
        if index:
            shape = cover.shapes[-1]
            runs = shape.text_frame.paragraphs[0].runs
            runs[0].text = values[index - 1]
            for run in runs[1:]:
                run.text = ""
            if index == 2:
                runs[0].font.size = Pt(46)
                runs[0].font.bold = True
    items = [(label, field(k)) for k, label in
             (("goal", "목표"), ("period", "기간"), ("budget", "총예산"), ("target", "타깃"))]
    return [(label, value) for label, value in items if value]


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


def costs(plans):
    grouped = defaultdict(lambda: Decimal(0))
    for p in plans:
        for line in p.lines:
            label = f"{line.media} · 옥외" if p.outdoor else line.media
            grouped[label] += line.amount
    return grouped


def populated_columns(columns, rows):
    present = [i for i in range(len(columns)) if any(row[i] for row in rows)]
    spare = sum(width for i, (_, width) in enumerate(columns) if i not in present)
    coefficients = {present[0]: .55, present[-1]: .45}
    return ([(columns[i][0], columns[i][1] + spare * coefficients.get(i, 0)) for i in present],
            [[row[i] for i in present] for row in rows])


def last_y(slide):
    return max((s.top + s.height) / Inches(1) for s in slide.shapes if not s.is_placeholder)


def text_width(value, size=12):
    return .24 + max((sum(1.03 if ord(c) >= 0x2e80 else .60 for c in line)
                      for line in str(value).splitlines()), default=0) * size / 72


def fitted_columns(columns, rows, size):
    minimum, ideal = [], []
    for index, (label, _) in enumerate(columns):
        values = [row[index] for row, _ in rows]
        floor = text_width(label)
        desired = max([floor, *(text_width(value, size) for value in values)])
        if label in {"상품", "매체·상품"}:
            lo, hi = floor, desired
            for _ in range(16):
                mid = (lo + hi) / 2
                if all(len(wrap(value, mid - .22, size)) <= 2 for value in values):
                    hi = mid
                else:
                    lo = mid
            floor = hi
        elif label in {"금액", "견적 금액", "온라인 금액", "옥외 금액", "합계", "수량", "노출", "클릭", "조회", "이메일"}:
            floor = desired
        minimum.append(floor)
        ideal.append(desired)
    spare = WIDTH - sum(minimum)
    if spare < 0:
        raise ValueError("표의 상품명과 수치를 읽을 수 있는 너비가 부족합니다.")
    weights = [max(.18, w - m) for w, m in zip(ideal, minimum)]
    return [(label, m + spare * weight / sum(weights))
            for (label, _), m, weight in zip(columns, minimum, weights)]


def compact_table(deck, title, kind, columns, rows, subtitle="", below=None, limit=None):
    columns, cells = populated_columns(columns, [row for row, _ in rows])
    return deck.table(title, kind, columns, [(row, entry[1]) for row, entry in zip(cells, rows)],
                      subtitle, below, limit)


def plan_label(index, groups):
    return f"{index}안" if len(groups) > 1 else "매체 구성"


KEEP_TOGETHER=re.compile(r"\b\d+(?:\.\d+)?\s+(?:Bytes?|[KMGT]B|px)\b|\b[A-Za-z0-9]+\([^()]+\),?",re.I)

def protect_units(value):
    return KEEP_TOGETHER.sub(lambda m:m[0].replace(" ","\u00a0"),value)


def material_cell(value):
    # Keep each phrase together and keep a slash with the following phrase.
    if isinstance(value,dict):
        label=value["label"]
        parts=value["values"]
        if not isinstance(label,str) or not isinstance(parts,list) or not parts or not all(isinstance(v,str) and v.strip() for v in parts):
            raise ValueError("항목명과 값 목록을 확인해 주세요.")
        return "\u00a0".join(label.split())+": "+"·".join("\u00a0".join(v.split()) for v in parts)
    if isinstance(value,list):
        if not value or any(not isinstance(v,str) or not v.strip() for v in value):
            raise ValueError("소재 규격 묶음마다 표시할 문구가 필요합니다.")
        return " /\u00a0".join("\u00a0".join(v.split()) for v in value)
    return protect_units(" ".join(str(value).split()))


def native_table(slide, headers, widths, rows, highlights=(), numeric=(), merges=(), top=CONTENT_TOP, compact=False, name="quote-data", measure=False, resolved_widths=None, expand=True):
    # Reserve each column's widest indivisible word before distributing spare width.
    material="소재" in headers
    if material:
        rows=[[material_cell(v) for v in row] for row in rows]
    values=[headers,*rows]
    minimum=[.17]*len(headers)
    def unit_width(word):
        return sum(advance(ch) for ch in word)*12/72
    for i,row in enumerate(values):
        for j,value in enumerate(row):
            if any(r==i and c==j and last>c for r,c,end,last in merges):continue
            allow_wrap = i>0 and headers[j] in {"비고","규격(사이즈·비율)","형식","길이·글자수","위치","규격","상품"}
            tokens=str(value).split() if allow_wrap and unit_width(str(value))>2.45 else [" ".join(str(value).split())]
            if material and allow_wrap:
                tokens=str(value).split(" ")+KEEP_TOGETHER.findall(str(value))
            if headers[j]=="담당자":tokens=str(value).splitlines()
            if headers[j]=="상품" and name=="quote-summary":tokens=str(value).split()
            minimum[j]=max(minimum[j],max((unit_width(t) for t in tokens),default=0)+.15)
    spare=WIDTH-sum(minimum)
    if spare<0:raise ValueError("원문 낱말을 수용할 열 너비가 부족합니다.")
    if material and "길이·글자수" in headers:
        j=headers.index("길이·글자수")
        extra=max(unit_width(str(row[j]))+.20 for row in rows)-minimum[j]
        allocation=min(spare,max(0,extra))
        minimum[j]+=allocation
        spare-=allocation
    weights=[max(.03,WIDTH*w/sum(widths)-m) for w,m in zip(widths,minimum)]
    widths=resolved_widths or [m+spare*w/sum(weights) for m,w in zip(minimum,weights)]
    if material and resolved_widths is None:
        spec=headers.index("규격(사이즈·비율)")
        notes=headers.index("비고")
        transfer=min(.18,max(0,widths[notes]-minimum[notes]))
        widths[spec]+=transfer
        widths[notes]-=transfer
    summary=name=="quote-summary"
    layout=[]
    heights=[]
    for i,row in enumerate(values):
        effective=widths.copy()
        for r,c,end,last in merges:
            if r==i and last>c:effective[c]=sum(widths[c:last+1])
        cells=[]
        for v,width in zip(row,effective):
            lines=[]
            for para in (str(v).splitlines() if headers[len(cells)]=="담당자" else [str(v) if material else " ".join(str(v).split())]):
                line=""
                for word in (para.split(" ") if material else para.split()):
                    trial=(line+" "+word).strip()
                    if line and unit_width(trial)>width-.16:
                        lines.append(line);line=word
                    else:line=trial
                lines.append(line)
            cells.append(lines)
        layout.append(cells)
        heights.append(max(.245 if compact else .32,max(map(len,cells))*.20+.035))
    if material:
        heights=[max(h+(8/72 if i else 0),25/72) for i,h in enumerate(heights)]
    if rows:
        heights[1:]=[max(heights[1:])]*len(rows)
    if expand and rows:
        # Use the same padded single-line body reference on all table slides.
        header=max(heights[0],1.3*.48)
        body=heights[1:]
        available=max(0,CONTENT_BOTTOM-.20-top-header-sum(body))
        scale=1+min(.15,available/sum(body))
        heights=[header,*(h*scale for h in body)]
    if measure:
        return widths, heights
    if sum(heights)>PAGE_H-top-.35:
        raise ValueError("표가 한 장을 넘습니다. 매체별로 나누어 주세요.")
    frame=slide.shapes.add_table(len(rows)+1,len(headers), Inches(LEFT), Inches(top),
                                 Inches(WIDTH), Inches(sum(heights)))
    frame.name=name
    table=frame.table
    for j,w in enumerate(widths):
        table.columns[j].width=Inches(w)
    for i,row in enumerate([headers,*rows]):
        table.rows[i].height=Inches(heights[i])
        for j,v in enumerate(row):
            cell=table.cell(i,j)
            cell.margin_left=cell.margin_right=Inches(.07)
            cell.margin_top=cell.margin_bottom=0
            if material and i:
                cell.margin_top=cell.margin_bottom=Pt(4)
            cell.vertical_anchor=MSO_ANCHOR.MIDDLE
            cell.fill.solid()
            shade=BLUE if i==0 else PALE if i-1 in highlights else WHITE if i%2 else DESIGN["surface3"]
            if i and i-1 in highlights:shade="C5D8EA"
            cell.fill.fore_color.rgb=rgb(shade)
            if summary:
                props=cell._tc.get_or_add_tcPr()
                for edge in ("lnL","lnR","lnT","lnB"):
                    line=OxmlElement("a:"+edge);line.set("w","5080")
                    if edge=="lnB":
                        fill=OxmlElement("a:solidFill");color=OxmlElement("a:srgbClr");color.set("val","CBD4DD");fill.append(color)
                    else:fill=OxmlElement("a:noFill")
                    line.append(fill);props.insert(0,line)
            para=cell.text_frame.paragraphs[0]
            para.alignment=PP_ALIGN.CENTER if i==0 or (i-1 not in highlights and (headers[j] in {"구분","매체구분","기간","타게팅"} or (headers[j]=="매체사" and (summary or "위치" in headers)) or (headers[j] in {"규격","노출"} and "위치" in headers) or (headers[j]=="매체" and "소재" in headers))) else PP_ALIGN.RIGHT if j in numeric else PP_ALIGN.LEFT
            if i-1 in highlights and j not in numeric and re.search(r"(?:^|\s)(?:소계|합계)(?:$|\s)",str(v)):
                para.alignment=PP_ALIGN.CENTER
            cell.text_frame.word_wrap=bool(i and headers[j] in {"비고","규격(사이즈·비율)","형식","길이·글자수","위치","규격","상품"})
            para._p.get_or_add_pPr().set("eaLnBrk","0")
            para.line_spacing=Pt(14)
            para.space_before=para.space_after=Pt(0)
            run=para.add_run();run.text=(" ".join(str(v).splitlines()[0].split()) if headers[j]=="담당자" and v else " ".join(str(v).split()))
            if material:run.text=str(v)
            run.font.name=FONT;run.font.size=Pt(12);run.font.bold=i==0 or i-1 in highlights
            run.font.color.rgb=rgb(WHITE if i==0 else DEEP)
            run._r.get_or_add_rPr().set("lang","ko-KR");ea=OxmlElement("a:ea");ea.set("typeface",FONT);run._r.get_or_add_rPr().append(ea)
            if headers[j]=="담당자":
                for extra in str(v).splitlines()[1:]:
                    para.add_line_break()
                    added=para.add_run();added.text=extra
                    added._r.insert(0,deepcopy(run._r.get_or_add_rPr()))
                for part in para.runs:
                    if EMAIL_ADDRESS.fullmatch(part.text):
                        part.hyperlink.address="mailto:"+part.text
                        part.font.underline=True
                        part.font.color.rgb=rgb(BLUE)
    for row1,col1,row2,col2 in merges:
        if (row1,col1)!=(row2,col2):
            # Keep formatting from the first cell of the merged range.
            table.cell(row1,col1).merge(table.cell(row2,col2))
            for para in list(table.cell(row1,col1).text_frame.paragraphs)[1:]:
                para._p.getparent().remove(para._p)
    if material:
        for i in range(2,len(values)):
            if values[i][0]!=values[i-1][0]:
                panel(slide,LEFT,top+sum(heights[:i])-.003,WIDTH,.006,"CAD2D9",rounded=False)
    return table


def summary_slide(deck, items, groups):
    raw=[l.period.split(" · ")[0] for g in groups for p in g for l in p.lines]
    def period(value):
        match=re.fullmatch(r"(\d+)/(\d+)\s*~\s*(\d+)/(\d+)",value)
        if match:
            a,b,c,d=map(int,match.groups())
            hits={r for r in raw if re.fullmatch(fr"\d{{4}}-{a:02}-{b:02} ~ \d{{4}}-{c:02}-{d:02}",r)}
            if len(hits)==1:return hits.pop()
        return value
    bases={p.basis for group in groups for p in group}
    common_basis=public_basis(next(iter(bases))) if len(bases)==1 else ""
    def new_page():
        page=deck.slide("견적 요약","summary","원 / "+common_basis if common_basis else "원")
        unit_label=page.shapes[-1]
        unit_label.left=Inches(LEFT);unit_label.width=Inches(WIDTH)
        unit_label.top=Inches(CONTENT_TOP-.32)
        unit_label.text_frame.paragraphs[0].alignment=PP_ALIGN.RIGHT
        return page
    slide=new_page()
    headers=["구분","매체구분","매체","상품","예산","기간","비고","매체사","담당자"]
    widths=[.55,.76,1.09,1.88,1.38,1.81,1.57,1.19,2.03]
    single=len(groups)==1
    money=headers.index("예산")
    company=headers.index("매체사")
    rows=[];merges=[];bold=[]
    def total(label,amount):
        row=[""]*len(headers)
        row[1]=label
        row[money]=f"{rounded(amount):,}"
        rows.append(row)
        bold.append(len(rows)-1)
        merges.append((len(rows),1,len(rows),money-1))
        merges.append((len(rows),company,len(rows),len(headers)-1))
    for n,group in enumerate(groups,1):
        option_start=len(rows)+1
        for outdoor in (False,True):
            entries=[(p,l) for p in group if p.outdoor==outdoor for l in p.lines]
            if not entries:continue
            first=len(rows)+1
            for plan,line in entries:
                supplier=supplier_of(line)
                contact=plan.contacts.get(supplier,Contact())
                row=[f"{n}안" if len(rows)+1==option_start else "","옥외" if outdoor else "온라인"]
                duration=period(line.period.split(" · ")[0])
                duration=re.sub(r"\b(?:19|20)(\d\d-\d\d-\d\d)\b",r"\1",duration).replace(" ~ ","~")
                identity=" ".join(filter(None,(contact.name,contact.phone)))
                tags=re.split(r"\s+·\s+|\s*/\s*|[;\n]",line.remark)
                remark=" ".join(filter(None,("" if common_basis else public_basis(plan.basis)," · ".join(t.strip() for t in tags if t.strip() and not re.search("보장|위약금",t)))))
                rows.append(row+[line.media,line.product,f"{rounded(line.amount):,}",duration,remark,supplier,"\n".join(filter(None,(identity,contact.email)))])
            merges.append((first,1,len(rows),1))
            start=first
            for end in range(first+1,len(rows)+2):
                if end>len(rows) or rows[end-1][company:]!=rows[start-1][company:]:
                    if rows[start-1][company]:
                        for col in range(company,len(headers)):merges.append((start,col,end-1,col))
                    start=end
            if not outdoor and (any(p.outdoor for p in group) or len(by_basis(group))>1):total("온라인 소계" if single else f"{n}안 온라인 소계",sum(l.amount for _,l in entries))
        for basis,subset in by_basis(group).items():
            label=" · ".join(filter(None,("소계" if single else f"{n}안 "+("총액" if len(subset)==len(group) else "소계"),"" if common_basis else public_basis(basis))))
            total(label,sum(p.source_total for p in subset))
        merges.append((option_start,0,len(rows),0))
    active=[i for i,title in enumerate(headers) if not (single and i==0 or title=="비고" and not any(row[i] for row in rows))]
    projected=[(r,active.index(c),end,active.index(last)) for r,c,end,last in merges if c in active and last in active]
    native_table(slide,[headers[i] for i in active],[widths[i] for i in active],[[row[i] for i in active] for row in rows],bold,[active.index(money)],projected,name="quote-summary")
    return slide


def target_label(value):
    code=value.strip().upper()
    if code=="NON":
        return "논타게팅"
    match=re.fullmatch(r"(MF|M|F)([0-9]{2})([0-9]{2})",code)
    if match and int(match[2])<=int(match[3]):
        gender={"MF":"남녀","M":"남성","F":"여성"}[match[1]]
        return f"{gender} {int(match[2])}세~{int(match[3])}세"
    return value


def online_details(deck, groups, summary):
    columns=[("구분",60),("매체사",105),("매체",125),("상품",195),("타게팅",122),("기간",202),("노출(예상)",117),("클릭(예상)",117),("조회(예상)",117),("예상 도달",110),("단가",92),("금액(원)",134)]
    ranges = set()
    for group in groups:
        for plan in group:
            for line in plan.lines:
                m = re.match(r"(\d{4})-(\d\d)-(\d\d)\s*~\s*(\d{4})-(\d\d)-(\d\d)", line.period)
                if m:
                    ranges.add(tuple(map(int, m.groups())))
    blocks = []
    for index, group in enumerate(groups, 1):
        lines = [line for plan in group if not plan.outdoor for line in plan.lines]
        if not lines:
            continue
        rows = []
        for line in lines:
            period = line.period
            m = re.fullmatch(r"(\d{1,2})/(\d{1,2})\s*~\s*(\d{1,2})/(\d{1,2})", period)
            if m:
                hits = [r for r in ranges if (r[1],r[2],r[4],r[5]) == tuple(map(int,m.groups()))]
                if len(hits) == 1:
                    a,b,c,d,e,f = hits[0]
                    period = f"{a}-{b:02}-{c:02} ~ {d}-{e:02}-{f:02}"
            rows.append(([f"{index}안",supplier_of(line),line.media,line.product,target_label(line.target),period,
                          line.impressions,line.clicks,line.views,line.reach_count,line.unit_price,f"{rounded(line.amount):,}"],False))
        subtotal=[""]*len(columns)
        subtotal[1 if len(groups)==1 else 0]="소계" if len(groups)==1 else f"{index}안 온라인 소계"
        for j in (6,7,8):
            values=[r[j].strip().replace(",","") for r,_ in rows if r[j].strip() and r[j].strip() not in ("-","—")]
            if values and all(re.fullmatch(r"[0-9]+",v) for v in values):
                subtotal[j]=f"{sum(map(int,values)):,}"
        subtotal[-1]=f"{rounded(sum(l.amount for l in lines)):,}"
        rows.append((subtotal,True))
        blocks.append(rows)
    batches = [sum(blocks, [])] if sum(map(len, blocks)) <= 10 else blocks
    for rows in batches:
        if not rows:
            continue
        active = [i for i in range(len(columns)) if (i!=0 or len(groups)>1) and i not in (5,10) and any(row[i] for row,_ in rows)]
        slide=deck.slide("온라인 매체 구성 및 예상 성과","detail")
        merges=[]
        for col in (0,1):
            if col not in active:continue
            first=0
            for i in range(1,len(rows)+1):
                if i==len(rows) or rows[i][1] or rows[first][1] or rows[i][0][col]!=rows[first][0][col]:
                    if not rows[first][1]:merges.append((first+1,active.index(col),i,active.index(col)))
                    first=i
        for i,(_,bold) in enumerate(rows,1):
            if bold:merges.append((i,0,i,next(j for j,col in enumerate(active) if col>=6)-1))
        native_table(slide,[columns[i][0] for i in active],[columns[i][1] for i in active],[[r[i] for i in active] for r,_ in rows],[i for i,(_,bold) in enumerate(rows) if bold],[j for j,i in enumerate(active) if i>=6],merges)



def unique_pictures(items):
    return list({(label, sha256(picture.data).digest()): (label, picture)
                 for label, picture in items}.values())


def reviewed_images(plan, picture, brief):
    key = f"{plan.source}:{picture.sheet}!{picture.start}:{picture.member}"
    record = brief.get("image_review", {}).get(key, {})
    crops = record.get("crops", [])
    region = record.get("highlight")
    if region:
        x,y,r,b = region
        if not (0 <= x < r <= 1 and 0 <= y < b <= 1):
            raise ValueError("게재 위치 표시 범위를 확인해 주세요.")
        with Image.open(BytesIO(picture.data)) as original:
            screen=original.convert("RGB")
            bounds=tuple(round(v*size) for v,size in zip(region,(screen.width,screen.height)*2))
            detail=screen.crop(bounds)
            ImageDraw.Draw(screen).rectangle(bounds,outline="#DE302C",width=max(3,round(screen.width/225)))
            window=record.get("overview_crop",(0,0,1,1))
            left,top,right,bottom=window
            if not (0<=left<=x<r<=right<=1 and 0<=top<=y<b<=bottom<=1):
                raise ValueError("전체 캡처 자르기 범위에 광고 영역이 들어가야 합니다.")
            screen=screen.crop(tuple(round(v*size) for v,size in zip(window,screen.size*2)))
            end_point=((r-left)/(right-left),((y+b)/2-top)/(bottom-top))
            images=[]
            for bitmap,caption in ((screen,"전체 화면"),(detail,"광고 영역 확대")):
                out=BytesIO()
                bitmap.save(out,"PNG")
                images.append(replace(picture,data=out.getvalue(),caption=caption,callout=end_point if bitmap is screen else None,native_detail=bitmap is detail,source_screen_width=max(original.width,record.get("review_width",0))))
        return images,record.get("device","")
    if not crops:
        return [picture], record.get("device", "")
    images = []
    with Image.open(BytesIO(picture.data)) as im:
        for x,y,r,b in crops:
            if not (0 <= x < r <= 1 and 0 <= y < b <= 1):
                raise ValueError("사진의 자르기 좌표를 확인해 주세요.")
            out = BytesIO()
            im.crop((round(x*im.width),round(y*im.height),round(r*im.width),round(b*im.height))).save(out, "PNG")
            images.append(replace(picture,data=out.getvalue()))
    return images, record.get("device", "")


GALLERY_REVIEW_WIDTH=1806


def gallery(deck, plans, groups, brief):
    sets = {True: [],False: []}
    seen = set()
    for plan in plans:
        if plan.outdoor:
            continue
        for media,pictures in plan.pictures.items():
            if len({supplier_of(line) for line in plan.lines if line.media==media}) != 1:
                continue
            if brief.get("example_media") is not None and media not in brief["example_media"]:
                continue
            for pic in pictures:
                key = media, sha256(pic.data).digest()
                if key in seen:
                    continue
                seen.add(key)
                options = "/".join(f"{n}안" for n,g in enumerate(groups,1)
                                   if any(any(p.data == pic.data for p in q.pictures.get(media,[])) for q in g))
                record=brief.get("image_review",{}).get(f"{plan.source}:{pic.sheet}!{pic.start}:{pic.member}",{})
                pic=replace(pic,display_order=record.get("order",0))
                images,device = reviewed_images(plan,pic,brief)
                with Image.open(BytesIO(pic.data)) as im:
                    portrait = im.height > im.width
                sets[portrait].extend((media," · ".join(filter(None,(media,options,device))),item) for item in images)
    by_media=defaultdict(list)
    for portrait,entries in sets.items():
        for media,label,pic in entries:
            titles=brief.get("placement_titles",{})
            anchor=f"{pic.sheet}!{pic.start}"
            position=pic.caption or titles.get(f"{anchor}:{pic.member}",titles.get(anchor,""))
            siblings={p.member for plan in plans for p in plan.pictures.get(media,[]) if (p.sheet,p.start)==(pic.sheet,pic.start)}
            if not position and len(siblings)>1:
                position=f"예시 {pic.member}"
            by_media[media].append((portrait,position,(label.split(" · ")[-1] if label.split(" · ")[-1] in ("모바일","PC") else ""),pic))
    media_list=list(dict.fromkeys(l.media for g in groups for p in g for l in p.lines if l.media in by_media))
    for start in range(0,len(media_list),2):
        slide=deck.slide("게재 예시","placement")
        media_on_page=media_list[start:start+2]
        gap=.15
        half_w=(WIDTH-40*PAGE_W/GALLERY_REVIEW_WIDTH)/2
        group_w=half_w if len(media_on_page)==2 else WIDTH
        layouts=[]
        height_limits=[3.65]
        for media in media_on_page:
            entries=sorted(by_media[media],key=lambda entry:entry[-1].display_order)
            items=[]
            for _,position,device,pic in entries:
                product=position or next((l.product for g in groups for p in g for l in p.lines if l.media==media),"")
                label=" · ".join(filter(None,(device,product)))
                with Image.open(BytesIO(pic.data)) as im:
                    ratio=im.width/im.height
                    native_h=im.height*PAGE_W/max(GALLERY_REVIEW_WIDTH,pic.source_screen_width)
                if not pic.native_detail:
                    height_limits.append(native_h)
                items.append((pic,label,ratio,native_h))
            gaps=sum(.45 if item[0].callout else gap for item in items[:-1])
            height_limits.append((group_w-.26-gaps)/sum(item[2] for item in items))
            layouts.append((media,items,gaps))
        h=min(height_limits)
        style=brief.get("gallery_style","B")
        pixel=PAGE_W/GALLERY_REVIEW_WIDTH
        y=1.51+.53+19*pixel if style=="B" else CONTENT_TOP+.18
        for n,(media,items,gaps) in enumerate(layouts):
            sizes=[min(h,native_h)*ratio for _,_,ratio,native_h in items]
            hidden_details=set()
            for i in range(1,len(items)):
                overview,detail=items[i-1][0],items[i][0]
                if not overview.callout or not detail.native_detail:
                    continue
                with Image.open(BytesIO(overview.data)) as screen, Image.open(BytesIO(detail.data)) as crop:
                    region_w=sizes[i-1]*crop.width/screen.width
                if sizes[i]<1.5*region_w:
                    hidden_details.add(i)
            items=[item for i,item in enumerate(items) if i not in hidden_details]
            sizes=[w for i,w in enumerate(sizes) if i not in hidden_details]
            overview_only=bool(hidden_details) and len(items)==1
            row_w=sum(sizes)+gap*(len(items)-1)
            compact=overview_only and len(layouts)==1
            card_w=row_w+.26 if compact or len(layouts)==1 else group_w
            if compact:
                marker=brief.get("callout_labels",{}).get(media,media)
                card_w=max(half_w,card_w,.26+sizes[0]*items[0][0].callout[0]+10*pixel+text_width(marker,14)+.3)
            card_h=y+h+.59-1.51
            card_top=1.51
            x=LEFT if n==0 else LEFT+WIDTH-card_w
            if style=="A":
                card=panel(slide,x,card_top,card_w,card_h)
                card.adjustments[0]=.055/min(card_w,card_h)
                card.fill.background()
                card.line.color.rgb=rgb("D4D9DD")
                card.line.width=Pt(PAGE_W*72/GALLERY_REVIEW_WIDTH)
            elif style=="B":
                card=panel(slide,x,card_top+.53,card_w,PAGE_W/GALLERY_REVIEW_WIDTH,BLUE,rounded=False)
            elif style=="C":
                card=panel(slide,x,card_top+.08,card_w,.44,"F2F3F4",rounded=False)
            else:
                raise ValueError("게재 예시 시안은 A, B, C 중에서 선택해 주세요.")
            card.name="gallery-card-compact" if compact else "gallery-card"
            heading=box(slide,media,x+.13,card_top+.16,card_w-.26,.36,18,BLUE,True)
            heading.text_frame.margin_left=0
            x+=.13
            image_gap=(card_w-.26-sum(sizes))/(len(items)-1) if len(items)>1 else 0
            callout=None
            for (pic,label,ratio,native_h),w in zip(items,sizes):
                display_h=min(h,native_h)
                top=y+card_top-1.51+(h-display_h)/2
                image(slide,pic,x,top,w,display_h)
                shot=slide.shapes[-1]
                shot.name="gallery-capture"
                shot.line.color.rgb=rgb("D4D9DD")
                shot.line.width=Pt(PAGE_W*72/GALLERY_REVIEW_WIDTH)
                if pic.callout:
                    callout=(x+w*pic.callout[0],top+display_h*pic.callout[1])
                if pic.native_detail and callout:
                    line=slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,Inches(callout[0]),Inches(callout[1]),Inches(x),Inches(top+display_h/2))
                    line.line.width=Pt(.8)
                    line.line.color.rgb=rgb("B94340")
                if overview_only:
                    marker=brief.get("callout_labels",{}).get(media,media)
                    mx,my=callout
                    marker_box=box(slide,marker,mx+10*pixel,my-.17,text_width(marker,14)+.3,.34,14,DEEP,True)
                    marker_box.text_frame.margin_left=0
                    device=items[0][1].partition(" · ")[0]
                    label=f"{device} · 메인 화면 {marker}"
                caption=box(slide,label,x,top+display_h+.04,w,.48,12,DEEP,True,center=False)
                caption.text_frame.margin_left=0
                x+=w+image_gap


def media_guides(deck, plans, brief):
    pages=brief.get("material_pages",[])
    headers=["매체","상품","소재","규격(사이즈·비율)","형식","용량","길이·글자수","비고"]
    widths=[1.05,1.14,1.2,1.55,1.48,.72,1.35,4.31]
    if not pages:
        grouped=defaultdict(list)
        for plan in plans:
            for row in plan.material_rows:
                if row not in grouped[row[0]]:
                    grouped[row[0]].append(row)
        chunk=[]
        for records in grouped.values():
            for row in records:
                trial=[*chunk,row]
                _,height=native_table(None,headers,widths,trial,compact=True,measure=True)
                if chunk and sum(height)>PAGE_H-CONTENT_TOP-.35:
                    pages.append(chunk)
                    chunk=[]
                chunk.append(row)
        if chunk:
            pages.append(chunk)
    if not pages and any(p.guides for p in plans):
        raise ValueError("원본 제작가이드를 소재별로 정리해 브리프의 material_pages에 넣어 주세요.")
    for rows in pages:
        if not rows or any(len(r)!=8 for r in rows):
            raise ValueError("소재 규격 표에는 행마다 8칸이 필요합니다.")
        merges=[]
        for col in (0,1):
            start=0
            for end in range(1,len(rows)+1):
                if end==len(rows) or rows[end][:col+1]!=rows[start][:col+1]:
                    merges.append((start+1,col,end,col));start=end
        slide=deck.slide("소재 규격","guide")
        native_table(slide,headers,widths,rows,merges=merges,compact=True)


def outdoor_details(deck, plans, groups, brief):
    outdoor = [plan for plan in plans if plan.outdoor]
    if not outdoor:
        return
    columns = [("견적안", .95), ("매체사", 1.6), ("매체·상품", 2.40), ("위치", 1.65), ("규격", 1.10),
               ("기간",1.95),("노출",1.05), ("수량", .63), ("금액(원)", 1.46)]
    rows = []
    photos = []
    for plan in outdoor:
        options = [str(i) for i, group in enumerate(groups, 1) if plan in group]
        option = "·".join(options) + "안" if len(options) < len(groups) else ""
        for line in plan.lines:
            product = " · ".join(dict.fromkeys(filter(None, (line.media, line.product))))
            rows.append(([option, supplier_of(line), product, line.location, line.specification, line.period.partition(" · ")[0],line.period.partition(" · ")[2],
                          line.quantity, f"{rounded(line.amount):,}"], False))
        for media, pictures in plan.pictures.items():
            for pic in pictures:
                crops,_ = reviewed_images(plan,pic,brief)
                photos.extend((media,crop) for crop in crops)
    ids=[i for i in range(len(columns)) if any(c[i] for c,_ in rows)]
    weights=[1,1.45,2.15,2.04,1.40,2.3,1.35,.65,1.78]
    scale=WIDTH/sum(weights[i] for i in ids)
    slide=deck.slide("옥외 매체","outdoor")
    native_table(slide,[columns[i][0] for i in ids],[weights[i] for i in ids],[[c[i] for i in ids] for c,_ in rows],numeric=[j for j,i in enumerate(ids) if i>=6],expand=not photos)
    photos = unique_pictures(photos)
    if photos:
        top = last_y(slide) + .17
        rows = (len(photos) + 2) // 3
        if (CONTENT_BOTTOM - top) / rows < 1.1:
            raise ValueError("옥외 사진을 견적 표와 한 장에 담을 수 없습니다. 포함할 사진을 골라 주세요.")
        columns = min(3, len(photos))
        gap=.23
        w = (WIDTH-gap*(columns-1))/columns
        h = (CONTENT_BOTTOM - top-.30) / rows
        for i,(_,pic) in enumerate(photos):
            with Image.open(BytesIO(pic.data)) as im:
                crop=ImageOps.fit(im.convert("RGB"),(round(w*180),round(h*180)),method=Image.Resampling.LANCZOS)
                buf=BytesIO()
                crop.save(buf,format="PNG")
            slide.shapes.add_picture(buf, Inches(LEFT+i%columns*(w+gap)), Inches(top+i//columns*h), Inches(w), Inches(h))


def section_contacts(group):
    suppliers = dict.fromkeys(supplier_of(line) for p in group for line in p.lines if line.supplier)
    for supplier in suppliers:
        contacts = [p.contacts[supplier] for p in group if supplier in p.contacts]
        ranked = [c for c in contacts if c.explicit] or [c for c in contacts if c.name] or contacts
        first = ranked[0] if ranked else Contact()
        selected = next((c for c in ranked if c.name == first.name and c.email), first)
        yield supplier, selected, any(c.name != selected.name or (c.email and c.email != selected.email)
                                      for c in ranked)


def totals_slide(deck, groups):
    slide = deck.slide("총괄 견적과 연락처", "total")
    left_width = min(WIDTH*.51,1.22+1.75*len(groups))
    right = LEFT + left_width + .25
    right_width = WIDTH - left_width - .25
    for section,x in (("안별 견적",LEFT),("제안사 연락처",right)):
        box(slide, section, x, CONTENT_TOP + .84, 4, .44, 18, BLUE, True)
    top = CONTENT_TOP + 1.35
    widths = [("항목",1.22)] + [(f"{i+1}안",(left_width-1.22)/len(groups)) for i in range(len(groups))]
    rows = []
    for name, flag in (("온라인",False),("옥외",True),("합계",None)):
        amounts = [[p.source_total for p in group if flag is None or p.outdoor == flag] for group in groups]
        if any(amounts):
            rows.append(([name,*[won(sum(v)) if v else "" for v in amounts]],name=="합계"))
    deck.table("총괄 견적","total",widths,rows,below=(slide,top),fixed=True,min_row=.43)
    estimate_height = .59*len(rows)
    foot = []
    for i,group in enumerate(groups,1):
        for basis,subset in by_basis(group).items():
            desc = public_basis(basis)
            if desc:
                prefix = (f"{i}안 " + ("옥외 " if all(p.outdoor for p in subset) else "온라인 ")) if len(subset)<len(group) else ""
                foot.append(prefix + desc)
    if foot:
        box(slide," · ".join(dict.fromkeys(foot)),LEFT,last_y(slide)+.03,left_width,.32,12)
    rows = []
    seen = set()
    for group in groups:
        for supplier,contact,_ in section_contacts(group):
            record = (supplier,contact.name,contact.email)
            if record not in seen:
                rows.append((list(record),False))
                seen.add(record)
    if rows:
        supplier_width=right_width*.46
        email_width=right_width-supplier_width
        for label,x,width in (("제안사(담당자)", right, supplier_width),("이메일",right+supplier_width,email_width)):
            box(slide,label,x,top,width,.35,12,BLUE,True,fill=PALE)
        y=top+.35
        for idx,((supplier,name,email),_) in enumerate(rows):
            fill=WHITE if idx%2==0 else DESIGN["surface3"]
            identity=" · ".join(filter(None,(supplier,name)))
            h=max(.43,max(len(wrap(identity,supplier_width-.22,12)),len(wrap(email,email_width-.22,12)))*12*1.12/72+.12)
            box(slide,identity,right,y,supplier_width,h,12,DEEP,True,fill=fill).name="quote-contact-identity"
            box(slide,email,right+supplier_width,y,email_width,h,12,GRAY,fill=fill).name="quote-contact-email"
            y+=h
    notes = list(dict.fromkeys(note for group in groups for plan in group for note in plan.notes))
    if notes:
        y = last_y(slide) + .22
        for label, value in [("유의사항", ""), *(("", note) for note in notes)]:
            value = label or value
            height = max(.25, len(wrap(value, WIDTH - .22, 12)) * .19 + .04)
            if y + height > CONTENT_BOTTOM:
                raise ValueError("확정된 유의사항이 총괄 장에 들어가지 않습니다. 견적안을 나누어 주세요.")
            box(slide, value, LEFT, y, WIDTH, height, 12, BLUE if label else GRAY, bool(label))
            y += height


def presentation_copy(plans, brief):
    """Keep source values for verification and apply reviewed copy to display lines."""
    copied=[]
    conditions=[]
    for plan in plans:
        rows=[]
        edits=brief.get("line_copy",{}).get(plan.id,{})
        for index,line in enumerate(plan.lines,1):
            edit=edits.get(str(index),{})
            terms=line.remark.splitlines()
            placements=[v.partition(":")[2].strip() for v in terms if re.match(r"^(?:광고형식|노출지면)\s*:",v)]
            terms=[v for v in terms if not re.match(r"^(?:광고형식|노출지면)\s*:",v)]
            product=edit.get("product") or " · ".join(dict.fromkeys([line.product,*filter(None,placements)]))
            if terms:
                paragraphs=edit.get("conditions") or terms
                conditions.append((line.media,paragraphs))
            tag=edit.get("tag","집행 조건 참조") if terms else ""
            rows.append(replace(line,product=product,target=edit.get("target",line.target),remark=tag))
        copied.append(replace(plan,lines=rows))
    return copied,conditions


def condition_pages(deck, conditions):
    page=None
    y=CONTENT_BOTTOM
    for media,paragraphs in conditions:
        for i,paragraph in enumerate(paragraphs):
            h=max(.32,len(wrap(paragraph,WIDTH-2.25,14))*.25+.08)
            if page is None or y+h>CONTENT_BOTTOM:
                page=deck.slide("집행 조건 및 유의사항","notes")
                y=CONTENT_TOP
                first=True
            else:
                first=i==0
            if first:
                box(page,media,LEFT,y,1.77,.36,15,BLUE,True)
            box(page,paragraph,LEFT+1.85,y,WIDTH-1.85,h,14,DEEP,bold="위약금" in paragraph)
            y+=h
        y+=.24


def build_deck(plans, brief, combine):
    deck = Deck()
    items = cover_and_brief(deck, brief, plans)
    plans,conditions=presentation_copy(plans,brief)
    groups = quote_sections(plans, combine)
    deck.subtitles = dict(summary="온라인·옥외 매체별 집행 기간과 제안 금액",detail="매체별 예상 노출·클릭·조회",
                          placement="",guide="매체별 영상·이미지·문구 제작 요건",
                          outdoor="",total="안별 견적 금액과 제안사 담당자 연락처")
    summary = summary_slide(deck, items, groups)
    online_details(deck, groups, summary)
    condition_pages(deck,conditions)
    media_guides(deck, plans, brief)
    gallery(deck, plans, groups, brief)
    outdoor_details(deck, plans, groups, brief)
    notes=list(dict.fromkeys(note for plan in plans for note in plan.notes))
    if notes:
        slide=deck.slide("집행 유의사항","notes")
        for i,note in enumerate(notes):box(slide,note,LEFT,CONTENT_TOP+i*.55,WIDTH,.5,14)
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
    allowed_contact["quote-contact-identity"]={" · ".join(filter(None,(supplier,contact.name)))
        for plan in plans for supplier,contact,_ in section_contacts([plan])}
    for number, slide in enumerate(built.slides, 1):
        for shape in slide.shapes:
            if shape.is_placeholder:
                continue
            if (shape.left < 0 or shape.top < 0 or shape.left + shape.width > Inches(PAGE_W + .005)
                    or shape.top + shape.height > Inches(PAGE_H)):
                raise ValueError(f"{number}쪽에 슬라이드 바깥 개체가 있습니다.")
            if shape.has_table:
                for ri,row in enumerate(shape.table.rows):
                    for ci,cell in enumerate(row.cells):
                        value=cell.text
                        first_party_col=len(shape.table.columns)-2
                        if shape.name=="quote-summary" and ri and ci>=first_party_col:
                            if ci==first_party_col and not cell.is_spanned and value:
                                record=tuple(" ".join(x.text.split()) for x in list(row.cells)[ci:])
                                expected={(supplier," ".join(filter(None,(c.name,c.phone,c.email)))) for plan in plans for supplier,c,_ in section_contacts([plan])}
                                expected.update((supplier_of(l),"") for plan in plans for l in plan.lines if supplier_of(l) not in plan.contacts)
                                if record not in expected:raise ValueError("요약표의 매체사 연락처가 원본과 다릅니다.")
                            continue
                        if value in {supplier_of(l) for p in plans for l in p.lines} and shape.table.cell(0,ci).text in ("제안사","매체사"):continue
                        if value and (PUBLIC_EXCLUSIONS.search(value) or EMAIL_ADDRESS.search(value) or any(not plan.safe(value) for plan in plans)):
                            raise ValueError(f"{number}쪽 표에 제안서 공개 범위를 벗어난 문구가 있습니다.")
            if not shape.has_text_frame or not shape.text:
                continue
            value = text(shape.text)
            if shape.name in allowed_contact:
                if value not in allowed_contact[shape.name]:
                    raise ValueError(f"{number}쪽에 원본에서 확인되지 않은 담당자 정보가 있습니다.")
                continue
            if EMAIL_ADDRESS.search(value):
                raise ValueError(f"{number}쪽의 연락처 표 밖에서 이메일이 검출됐습니다.")
            name = value if shape.name == "quote-supplier-cell" else ""
            if PUBLIC_EXCLUSIONS.search(value) or (name and seller_identity(name) not in declared):
                raise ValueError(f"{number}쪽에서 내부 문구나 확인되지 않은 제안사명이 검출됐습니다.")
            if not name and any(not plan.safe(value) for plan in plans):
                raise ValueError(f"{number}쪽에서 제안사 표시 영역 밖에 렙사명이 검출됐습니다.")
    if "summary" not in deck.pages or not (deck.pages["detail"] or deck.pages["outdoor"]):
        raise ValueError("집행 내역이나 총괄 견적 장표가 없습니다.")


def verify_gallery(page, slide):
    import pymupdf
    cards=[shape for shape in slide.shapes if shape.name in {"gallery-card","gallery-card-compact"}]
    if not cards:
        return
    scale=GALLERY_REVIEW_WIDTH/page.rect.width
    draws=[item["rect"] for item in page.get_drawings()]
    images=[pymupdf.Rect(item["bbox"]) for item in page.get_image_info()]
    def rendered(shape,rects):
        target=pymupdf.Rect(shape.left/12700,shape.top/12700,(shape.left+shape.width)/12700,(shape.top+shape.height)/12700)
        for rect in rects:
            if max(abs(a-b) for a,b in zip(rect,target))<.6:
                return rect
        raise ValueError(f"{page.number+1}쪽 PDF에서 게재 예시 개체의 위치를 확인할 수 없습니다.")
    edges=[rendered(shape,draws) for shape in cards]
    if cards[0].name=="gallery-card-compact":
        if abs(edges[0].x0-LEFT*72)>.6 or min(abs(edges[0].y0-t*72) for t in (1.51,2.04,1.59))>.6:
            raise ValueError("단독 화면 카드가 왼쪽 카드 시작점에 맞지 않습니다.")
    elif len(edges)==2 and (abs(edges[0].width-edges[1].width)*scale>2 or abs((edges[1].x0-edges[0].x1)*scale-40)>2):
        raise ValueError("두 카드의 폭 또는 간격을 확인해 주세요.")
    elif abs(edges[0].x0-LEFT*72)>.6 or (len(edges)>1 and abs(edges[-1].x1-(LEFT+WIDTH)*72)>.6):
        raise ValueError("게재 예시 카드가 본문 경계에 맞지 않습니다.")
    for shape in slide.shapes:
        if shape.name=="gallery-capture":
            rect=rendered(shape,images)
            w,h=shape.image.size
            if rect.width*scale>w+1 or rect.height*scale>h+1:
                raise ValueError("PDF에서 게재 예시 캡처가 원본보다 크게 표시됐습니다.")


def verify_rendered_words(pptx, pdf):
    """Compare each source line with the actual PDF text inside its table column."""
    import pymupdf
    with pymupdf.open(pdf) as document:
        for page, slide in zip(document, Presentation(pptx).slides):
            verify_gallery(page,slide)
            for frame in slide.shapes:
                if not frame.has_table:continue
                table=frame.table
                x=frame.left/12700
                for j,col in enumerate(table.columns):
                    right=x+col.width/12700
                    for i in range(len(table.rows)):
                        cell=table.cell(i,j)
                        if table.cell(0,j).text!="담당자" and (cell._tc.xpath(".//a:br") or len(cell.text_frame.paragraphs)>1 or any(c in cell.text for c in "\r\n\v")):
                            raise ValueError(f"{page.number+1}쪽 표 셀에 강제 줄바꿈이 있습니다.")
                        if cell.is_spanned or not cell.text.strip():continue
                        if i==0 and cell.text_frame.paragraphs[0].alignment!=PP_ALIGN.CENTER:
                            raise ValueError(f"{page.number+1}쪽 표 머리글이 가운데 정렬되지 않았습니다.")
                        end=x+sum(table.columns[k].width for k in range(j,j+cell.span_width))/12700
                        top=(frame.top+sum(r.height for r in list(table.rows)[:i]))/12700
                        bottom=top+sum(table.rows[k].height for k in range(i,i+cell.span_height))/12700
                        rect=pymupdf.Rect(x-1,top-2,end+1,bottom+2)
                        lines=page.get_text("text",clip=rect).splitlines()
                        if i and any(colcell.text=="소재" for colcell in table.rows[0].cells):
                            if any(line.rstrip().endswith(("·","/")) for line in lines) or re.search(r"\s·|·\s",cell.text):
                                raise ValueError(f"{page.number+1}쪽 {i+1}행 {j+1}열의 구분자 위치를 확인해 주세요.")
                        if i==0:
                            words=page.get_text("words",clip=rect)
                            if not words or abs(min(w[0] for w in words)+max(w[2] for w in words)-x-end)>4:
                                raise ValueError(f"{page.number+1}쪽 {j+1}열 머리글의 PDF 중심 위치가 어긋났습니다.")
                        rendered=["".join(t.split()) for t in lines]
                        for phrase in cell.text.split(" "):
                            if "\u00a0" in phrase and not any("".join(phrase.split()) in line for line in rendered):
                                raise ValueError(f"{page.number+1}쪽 {i+1}행 {j+1}열 PDF에서 묶음이 갈라졌습니다: {phrase}")
                        for group in KEEP_TOGETHER.findall(cell.text):
                            if not any("".join(group.split()) in line for line in rendered):
                                raise ValueError(f"{page.number+1}쪽 {i+1}행 {j+1}열에서 단위 또는 형식명이 갈라졌습니다.")
                        for token in cell.text.split():
                            if not any(token in line for line in rendered):
                                raise ValueError(f"{page.number+1}쪽 표 {i+1}행 {j+1}열의 PDF에서 원문 낱말이 분리되거나 누락됐습니다.")
                    x=right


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
        notices.extend(plan.period_warnings)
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
    plans, unmatched = read_quotes(args.input, brief.get("approved_notes"),brief.get("image_review"))
    if args.mode == "inspect":
        print(json.dumps({"plans": [quote_json(p) for p in plans], "unmatched_images": len(unmatched),
                          "unmatched_image_cells":sorted(unmatched),"excluded_notes":[n for p in plans for n in p.excluded_notes],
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
    proposal_name = re.fullmatch(r"[0-9]{2,3}_제안_([0-9]{6}_.+_.+)", output.stem)
    if proposal_name:
        pdf = output.parent / "공유용" / (proposal_name.group(1) + ".pdf")
    if output.exists() or pdf.exists():
        ap.error("기존 제안서를 유지합니다. 출력 이름에 새 버전을 붙여 주세요.")
    output.parent.mkdir(parents=True, exist_ok=True)
    deck = build_deck(plans, brief, args.combine)
    with TemporaryDirectory(prefix=".ppt-", dir=output.parent) as temp:
        staged = Path(temp) / "deck.pptx"
        staged_pdf = staged.with_suffix(".pdf")
        deck.save(staged)
        lint(staged, deck, plans)
        copy = Path(temp) / "copy.txt"
        copy.write_text("\n".join(s.text for page in Presentation(staged).slides for s in page.shapes
                                  if s.has_text_frame), encoding="utf-8")
        copy_lint = subprocess.run([sys.executable, str(KPF_PPT / "scripts/kpf_lint.py"), str(copy)],
                                   capture_output=True, encoding="utf-8", timeout=45)
        if copy_lint.returncode:
            raise ValueError("재단 PPT 문장 검사에 실패했습니다. 원문과 장표 문구를 확인해 주세요.")
        subprocess.run(["powershell.exe", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
                        "-File", str(HERE / "export.ps1"), "-Pptx", str(staged), "-Pdf", str(staged_pdf),
                        "-ExpectedPages", str(len(deck.presentation.slides))], check=True, timeout=180)
        if not staged_pdf.is_file():
            raise ValueError("PowerPoint에서 PDF가 만들어지지 않았습니다.")
        with staged_pdf.open("rb") as stream:
            if stream.read(5) != b"%PDF-":
                raise ValueError("PowerPoint의 출력 형식이 PDF가 아닙니다.")
        verify_rendered_words(staged, staged_pdf)
        pdf.parent.mkdir(exist_ok=True)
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
                      "unmatched_images": len(unmatched), "unmatched_image_cells":sorted(unmatched),
                      "excluded_notes":[n for p in plans for n in p.excluded_notes],"basis_warnings": basis_warnings(plans),
                      "supplier_warnings": supplier_warnings(plans),
                      "contact_warnings": contact_warnings(plans, args.combine),
                      "mixed_basis": any(len(by_basis(group)) > 1 for group in quote_sections(plans, args.combine))},
                     ensure_ascii=False))


if __name__ == "__main__":
    main()
