"""Read quote plans and native Excel drawing placements without opening Excel."""

from collections import defaultdict
from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
import posixpath
import re
import warnings
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter


PUBLIC_EXCLUSIONS = re.compile(
    r"공시\s*(?:가|단가)|(?:재\s*)?확인\s*필요|내부\s*(?:검토|공유|용)|기준\s*미표기|협의\s*증빙", re.I
)
TOTAL = re.compile(r"^(?:(?:grand|sub)\s*)?total$|^(?:총\s*합계|총\s*계|소\s*계|합\s*계|계)$", re.I)
PLACEMENT = re.compile(r"ad\s*position|애드\s*포지션|광고\s*게재면|게재\s*(?:화면|예시)|노출\s*예시", re.I)
OUTDOOR_IMAGES = re.compile(r"현장\s*사진|위치\s*(?:및\s*)?지도|설치\s*(?:사진|위치)")
GUIDE = re.compile(r"제작\s*가이드|소재\s*(?:가이드|규격|제작)|creative\s*spec", re.I)
MEDIA_HEADERS = {"media", "사이트", "매체", "매체명"}
IMAGE_EXTENSIONS = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff", ".webp"}
ALIASES = {
    "유튜브": r"유튜브|you\s*tube",
    "네이버": r"네이버|naver|\bGFA\b",
    "카카오": r"카카오|kakao|카톡",
    "인스타그램": r"인스타그램|instagram",
    "페이스북": r"페이스북|facebook",
    "틱톡": r"틱톡|tik\s*tok",
    "구글": r"구글|google",
    "애드버토리얼": r"애드버토리얼|advertorial",
}
DATE_TOKEN = re.compile(
    r"(?<!\d)(?:(?P<year>(?:19|20)\d{2})\s*(?:[./-]|년)\s*)?"
    r"(?P<month>0?[1-9]|1[0-2])\s*(?:[./-]|월)\s*(?P<day>0?[1-9]|[12]\d|3[01])"
    r"(?:\s*일)?(?!\d)"
)
DATE_SOURCE = re.compile(r"^(?:(?:캠페인|제안|집행|총광고)\s*)?기간$|^(?:견적|작성|제안)\s*일(?:자)?$")
PURCHASE = re.compile(r"\b(?:CPV|CPC|CPM|CPI|CPE|CPT|CPP|CPA)\b", re.I)


def text(value):
    if isinstance(value, (datetime, date)):
        return value.strftime("%Y-%m-%d")
    return re.sub(r"\s+", " ", str(value if value is not None else "")).strip()


def key(value):
    return re.sub(r"[^0-9a-z가-힣]", "", text(value).casefold())


def decimal(value):
    if isinstance(value, bool) or value is None:
        return None
    raw = text(value).replace(",", "").replace("원", "").strip()
    if not re.fullmatch(r"[+-]?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?", raw):
        return None
    try:
        n = Decimal(raw)
    except InvalidOperation:
        return None
    return n if n.is_finite() else None


def rounded(value):
    return int(value.quantize(Decimal("1"), rounding=ROUND_HALF_UP))


def normalize_period(value, context_years):
    matches = list(DATE_TOKEN.finditer(value))
    if not matches:
        return value
    local_years = {int(m["year"]) for m in matches if m["year"]}
    source_years = local_years or context_years
    implied = next(iter(source_years)) if len(source_years) == 1 else None
    months = [int(m["month"]) for m in matches]
    if len(months) > 1 and months[-1] < months[0] and any(not m["year"] for m in matches):
        implied = None

    def replace(match):
        year = int(match["year"]) if match["year"] else implied
        if year:
            try:
                return date(year, int(match["month"]), int(match["day"])).isoformat()
            except ValueError:
                pass
        return match.group(0)

    return DATE_TOKEN.sub(replace, value)


def sheet_years(sheet, header):
    years = set()
    for row in range(1, header):
        for label in sheet[row]:
            if not DATE_SOURCE.fullmatch(text(label.value).strip(": ")):
                continue
            for column in range(label.column + 1, min(label.column + 4, sheet.max_column + 1)):
                value = sheet.cell(row, column).value
                if value is None:
                    continue
                years.update(int(m["year"]) for m in DATE_TOKEN.finditer(text(value)) if m["year"])
                break
    return years


def excel_unit(value, cell, purchase):
    if value is None:
        return ""
    number_format = cell.number_format if cell else "General"
    prefix = PURCHASE.search(purchase) or PURCHASE.search(number_format)
    fmt = re.sub(r'"[^"]*"|\\.|\[[^\]]*\]|_.|\*.', "", number_format.split(";")[0])
    digits = re.search(r"[#0][#0,]*(?:\.([#0]+))?", fmt)
    if digits:
        decimal_places = len(digits[1] or "")
        required = (digits[1] or "").count("0")
        rounded_value = value.quantize(Decimal(1).scaleb(-decimal_places), rounding=ROUND_HALF_UP)
        shown = f"{rounded_value:,.{decimal_places}f}"
        if decimal_places > required:
            left, right = shown.split(".")
            while len(right) > required and right.endswith("0"):
                right = right[:-1]
            shown = left + ("." + right if right else "")
    else:
        shown = f"{value:,f}"
        if "." in shown:
            shown = shown.rstrip("0").rstrip(".")
    return f"{prefix.group(0).upper()} {shown}원" if prefix else f"{shown}원"


def matches(value, media):
    result = set()
    normalized = key(value)
    for name in media:
        alias = next((pattern for label, pattern in ALIASES.items() if re.search(pattern, name, re.I)), None)
        if (alias and re.search(alias, value, re.I)) or (len(key(name)) >= 3 and key(name) in normalized):
            result.add(name)
    return result


@dataclass
class Line:
    media: str
    product: str
    amount: Decimal
    period: str = ""
    impressions: str = ""
    clicks: str = ""
    views: str = ""
    unit_price: str = ""
    location: str = ""
    quantity: str = ""
    specification: str = ""
    target: str = ""


@dataclass
class Picture:
    sheet: str
    start: str
    end: str
    row: int
    column: int
    member: int
    data: bytes


@dataclass
class Plan:
    id: str
    source: int
    sheet: str
    header: int
    outdoor: bool
    basis: str
    total_cell: str
    source_total: Decimal
    lines: list
    sellers: set = field(default_factory=set)
    guides: dict = field(default_factory=lambda: defaultdict(list))
    guide_sources: dict = field(default_factory=lambda: defaultdict(list))
    pictures: dict = field(default_factory=lambda: defaultdict(list))
    reach: list = field(default_factory=list)
    notes: list = field(default_factory=list)

    @property
    def calculated_total(self):
        return sum((line.amount for line in self.lines), Decimal(0))

    def safe(self, value):
        value = text(value)
        if PUBLIC_EXCLUSIONS.search(value):
            return ""
        if any(seller.casefold() in value.casefold() for seller in self.sellers if seller):
            return ""
        return value


def relationship_path(part):
    parent, stem = posixpath.split(part)
    return posixpath.join(parent, "_rels", stem + ".rels")


def relationships(package, part):
    filename = relationship_path(part)
    if filename not in package.namelist():
        return {}
    result = {}
    for item in ET.fromstring(package.read(filename)):
        if item.get("TargetMode") == "External":
            continue
        target = item.attrib["Target"]
        resolved = posixpath.normpath(target.lstrip("/") if target.startswith("/")
                                      else posixpath.join(posixpath.dirname(part), target))
        if resolved.startswith("xl/"):
            result[item.attrib["Id"]] = resolved
    return result


REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"


def picture_placements(path, visible):
    """Preserve picture members inside group shapes and their enclosing anchor."""
    with ZipFile(path) as package:
        workbook = "xl/workbook.xml"
        sheet_links = relationships(package, workbook)
        for sheet in ET.fromstring(package.read(workbook)).findall(".//{*}sheet"):
            name = sheet.get("name")
            if name not in visible:
                continue
            part = sheet_links.get(sheet.get(REL + "id"))
            if not part:
                continue
            sheet_links_here = relationships(package, part)
            for pointer in ET.fromstring(package.read(part)).findall("./{*}drawing"):
                drawing = sheet_links_here.get(pointer.get(REL + "id"))
                if not drawing or not drawing.startswith("xl/drawings/"):
                    continue
                links = relationships(package, drawing)
                for anchor in ET.fromstring(package.read(drawing)):
                    first = anchor.find("{*}from")
                    if first is None:
                        continue
                    row = int(first.findtext("{*}row")) + 1
                    column = int(first.findtext("{*}col")) + 1
                    start = f"{get_column_letter(column)}{row}"
                    last = anchor.find("{*}to")
                    end = start if last is None else (
                        f"{get_column_letter(int(last.findtext('{*}col')) + 1)}{int(last.findtext('{*}row')) + 1}"
                    )
                    for member, picture in enumerate(anchor.findall(".//{*}pic"), 1):
                        blip = picture.find(".//{*}blip")
                        media = links.get(blip.get(REL + "embed")) if blip is not None else None
                        if not media or not media.startswith("xl/media/") or Path(media).suffix.lower() not in IMAGE_EXTENSIONS:
                            continue
                        if package.getinfo(media).file_size > 24 * 1024 * 1024:
                            raise ValueError("24MB를 넘는 견적 이미지는 확인이 필요합니다.")
                        yield Picture(name, start, end, row, column, member, package.read(media))


def merged_origin(sheet, row, column):
    if sheet.cell(row, column).value is not None:
        return sheet.cell(row, column).value
    for region in sheet.merged_cells.ranges:
        if region.min_row <= row <= region.max_row and region.min_col <= column <= region.max_col:
            return sheet.cell(region.min_row, region.min_col).value
    return None


def exact(headers, *options):
    return next((c for c, value in headers.items() if key(value) in options), None)


def by_pattern(headers, expression):
    return next((c for c, value in headers.items() if re.search(expression, value, re.I)), None)


def money_basis(header, evidence=""):
    h = re.sub(r"\s+", "", header.upper())
    e = re.sub(r"\s+", "", evidence.upper())
    vat = "포함" if re.search(r"VAT\+|VAT(?:모두)?포함|부가세포함", h) else ""
    vat = "별도" if re.search(r"VAT[-−]|VAT(?:제외|별도)|부가세(?:제외|별도)", h) else vat
    fee = "포함" if re.search(r"(?:재단)?수수료\+|(?:재단수수료|재단,|수수료).*포함|재단및VAT포함", h) else ""
    fee = "별도" if re.search(r"수수료[-−]|재단(?:수수료)?(?:및VAT)?(?:제외|별도)|수수료(?:제외|별도)", h) else fee
    if not fee and re.search(r"(?:대행)?수수료(?:10%)?포함", e):
        fee = "포함"
    if not vat and "VAT포함" in e:
        vat = "포함"
    if not vat and re.search(r"VAT(?:제외|별도)", e):
        vat = "별도"
    if vat == fee == "포함":
        return "VAT 및 재단수수료 포함"
    if vat == fee == "별도":
        return "VAT 및 재단수수료 별도"
    return f"VAT {vat or '기준 미표기'} · 재단수수료 {fee or '기준 미표기'}"


def candidate_tables(sheet):
    for row in range(1, sheet.max_row + 1):
        headers = {cell.column: text(cell.value) for cell in sheet[row] if cell.value is not None}
        media = exact(headers, "매체", "매체명", "매체종류", "광고매체")
        product = exact(headers, "상품명", "광고상품", "광고상품명", "상품")
        budgets = [c for c, value in headers.items() if key(value).startswith("예산")]
        if media and product and budgets:
            amount = next((c for c in budgets if money_basis(headers[c]) == "VAT 및 재단수수료 포함"), budgets[0])
            yield row, headers, media, product, amount, False
            continue
        location = by_pattern(headers, r"^장소|^매체\s*위치")
        if not location or not media:
            continue
        next_headers = {cell.column: text(cell.value) for cell in sheet[row + 1] if cell.value is not None}
        amount = by_pattern(next_headers, r"^합계\s*금액")
        if amount:
            yield row + 1, {**headers, **next_headers}, location, media, amount, True


def find_total(sheet, first, last, amount, outdoor):
    candidates = []
    for row in range(first, last + 1):
        values = [text(cell.value) for cell in sheet[row][:amount - 1]]
        if any(TOTAL.fullmatch(v) and not re.search("sub|소", v, re.I) for v in values):
            val = decimal(sheet.cell(row, amount).value)
            if val is not None:
                if not outdoor:
                    return row, val
                candidates.append(row)
                continue
        if outdoor and decimal(sheet.cell(row, amount).value) is not None:
            if not text(sheet.cell(row, 2).value) and not text(sheet.cell(row, 3).value):
                candidates.append(row)
            elif candidates:
                break
    if candidates:
        row = candidates[-1]
        return row, decimal(sheet.cell(row, amount).value)
    return None, None


def read_table(sheet, number, table, end):
    header, headers, media, product, amount, outdoor = table
    last, total = find_total(sheet, header + 1, end, amount, outdoor)
    if last is None:
        raise ValueError(f"파일 {number} {sheet.title} {header}행의 원본 합계를 읽을 수 없습니다.")
    evidence = " ".join(text(c.value) for row in range(last + 1, min(last + 4, end) + 1)
                        for c in sheet[row] if isinstance(c.value, str)) if outdoor else ""
    if outdoor:
        # The outdoor form may declare VAT for the entire quote above its table.
        evidence = " ".join(text(c.value) for row in range(1, header)
                            for c in sheet[row] if re.search(r"^모든\s*금액|^견적\s*금액", text(c.value))) + " " + evidence
    years = sheet_years(sheet, header)
    sellers_at = exact(headers, "미디어렙", "대행사", "렙사")
    sellers = {text(sheet.cell(r, sellers_at).value) for r in range(header + 1, last) if sellers_at}
    columns = {
        "period": by_pattern(headers, r"^기간\b|^집행기간"),
        "start": by_pattern(headers, r"^시작\s*(?:일|일자)"),
        "end": by_pattern(headers, r"^(?:종료|마감)\s*(?:일|일자)"),
        "impressions": by_pattern(headers, r"^(?:예상\s*|광고\s*)?노출\s*(?:수|량|횟수)"),
        "clicks": by_pattern(headers, r"^(?:예상\s*)?클릭\s*수"),
        "views": by_pattern(headers, r"^(?:예상\s*|광고\s*)?조회\s*(?:수|량|횟수)$"),
        "unit": by_pattern(headers, r"^제안\s*단가") or (
            None if outdoor else by_pattern(headers, r"^광고\s*단가|^단가\s*\(")
        ),
        "purchase": by_pattern(headers, r"^구매\s*단위|^과금\s*방식"),
        "target": by_pattern(headers, r"^타[기겟게]팅|^타깃"),
        "quantity": by_pattern(headers, r"^수량"),
        "spec": by_pattern(headers, r"^매체\s*규격"),
    }
    lines = []
    for row in range(header + 1, last):
        item = text(sheet.cell(row, product).value)
        channel = text(merged_origin(sheet, row, media))
        if not item or not channel or TOTAL.fullmatch(item) or TOTAL.fullmatch(channel):
            continue
        val = decimal(sheet.cell(row, amount).value)
        if val is None:
            raise ValueError(f"파일 {number} {sheet.title} {row}행에 원본 금액이 없습니다.")
        def value(field):
            c = columns[field]
            return text(sheet.cell(row, c).value) if c else ""

        period = value("period")
        from_day, to_day = value("start"), value("end")
        if from_day and to_day:
            period = f"{from_day} ~ {to_day}"
        elif period.isdigit():
            period += "개월" if outdoor else "일"
        unit = decimal(value("unit"))
        unit_cell = sheet.cell(row, columns["unit"]) if columns["unit"] else None
        site = ""
        if outdoor:
            site = text(merged_origin(sheet, row, 1))
            official_period = text(sheet.cell(header - 1, 11).value)
            if re.search(r"\d.*(?:~|∼|～).*\d", official_period):
                period = official_period
            if value("impressions"):
                period = f"{period} · {value('impressions')}" if period else value("impressions")
        number_text = lambda v: f"{rounded(decimal(v)):,}" if decimal(v) is not None else v
        target_cell = sheet.cell(row, columns["target"]).value if columns["target"] else None
        lines.append(Line(media=(site or item) if outdoor else channel, product=item, amount=val,
                          period=normalize_period(period, years), impressions=number_text(value("impressions")),
                          clicks=number_text(value("clicks")), views=number_text(value("views")),
                          unit_price=excel_unit(unit, unit_cell, value("purchase")),
                          location=channel if outdoor else "", quantity=value("quantity"),
                          specification=value("spec"), target=str(target_cell) if target_cell is not None else ""))
    if not lines:
        raise ValueError(f"파일 {number} {sheet.title} {header}행에 집행 항목이 없습니다.")
    plan = Plan(f"{number}:{sheet.title}:{header}", number, sheet.title, header, outdoor,
                money_basis(headers[amount], evidence), sheet.cell(last, amount).coordinate, total, lines, sellers - {""})
    if rounded(plan.calculated_total) != rounded(total):
        raise ValueError(f"파일 {number} {sheet.title}!{plan.total_cell} 원본 합계와 집행 내역의 합이 다릅니다.")
    for line in lines:
        for attr in ("media", "product", "location", "period", "specification"):
            setattr(line, attr, plan.safe(getattr(line, attr)))
        if not plan.safe(line.target):
            line.target = ""
        if not line.media or not line.product:
            raise ValueError(f"파일 {number}에서 광고주용 매체·상품명을 확인해 주세요.")
    return plan


def guide_content(value, public_line):
    """Keep embedded spec lines, removing references that lost all content."""
    kept = []
    for raw in str(value).splitlines():
        line = re.sub(r"https?://\S+", "", raw).strip(" -*\t")
        if not line or not public_line(line) or "@" in line:
            continue
        if re.search(r"(?:상세\s*가이드|URL).{0,15}(?:확인\s*필수|아래\s*링크\s*확인)\s*$", line):
            continue
        if re.search(r"[:：]$", line) and re.search(r"https?://", raw):
            continue
        indentation = len(raw) - len(raw.lstrip())
        kept.append((indentation, line))
    return "\n".join(
        ("· " if i and indentation > 1 else "") + line
        for i, (indentation, line) in enumerate(kept)
        if not re.search(r"[:：]$", line) or (i + 1 < len(kept) and kept[i + 1][0] > indentation)
    )


def attach_guides(plan, workbook):
    media = {line.media for line in plan.lines}
    for sheet in workbook.worksheets:
        if sheet.sheet_state != "visible" or not GUIDE.search(sheet.title):
            continue
        headers = {}
        media_column = None
        for index, row in enumerate(sheet, 1):
            values = {cell.column: cell.value for cell in row if cell.value is not None}
            if not values:
                continue
            if any(key(v) in MEDIA_HEADERS for v in values.values()) and any(
                    re.search(r"size|가이드|사이즈|규격|용량|형태|형식", text(v), re.I) for v in values.values()):
                headers = {column: text(value) for column, value in values.items()}
                media_column = next(column for column, value in headers.items() if key(value) in MEDIA_HEADERS)
                continue
            if media_column is None:
                continue
            # Only the explicit media column (including its merged continuation)
            # can assign a guideline. "YouTube" in the product field may be SMR.
            current = matches(text(merged_origin(sheet, index, media_column)), media)
            if len(current) != 1:
                continue
            name = next(iter(current))
            product_column = exact(headers, "adspec", "상품", "상품명") or exact(headers, "type")
            product = text(merged_origin(sheet, index, product_column)) if product_column else ""
            purpose_column = exact(headers, "용도")
            purpose = text(values.get(purpose_column))
            products = {line.product for line in plan.lines if line.media == name}
            def product_key(value):
                return key(value).replace("trueviewinstream", "트루뷰인스트림").replace("메인", "").replace("이미지형", "")
            continuations = {"smr", "유튜브"}
            if (product and key(name) not in continuations and not any(
                (product_key(product) in product_key(p) or product_key(p) in product_key(product)
                 or ("동영상" in product and "동영상" in p)) for p in products
            )):
                continue
            item = []
            for c, v in values.items():
                label = headers.get(c, "")
                if c in (media_column, product_column, purpose_column):
                    continue
                v = guide_content(v, plan.safe)
                if not v:
                    continue
                if re.search(r"^(?:비고|소재\s*가이드)$", label):
                    item.append(v)
                elif label and re.search(r"size|사이즈|규격|용량|형태|형식|길이|크기|제한|특이\s*사항", label, re.I):
                    size = re.fullmatch(r"size|사이즈|크기", label, re.I)
                    heading = purpose if purpose and size else "크기" if size else label
                    item.append(f"{heading}: {v}")
                elif re.search(r"\d\s*(?:px|초|MB|KB)|\b(?:MP4|MOV|PNG|JPG)\b|가로|세로|글자", v, re.I):
                    item.append(v)
            if item:
                plan.guides[name].append((product, item))
                plan.guide_sources[name].append(f"{sheet.title}!{index}")


def image_media(sheet, picture, media):
    candidates = {}
    for row in range(1, picture.row + 1):
        for column in range(1, 4):
            possible = matches(text(sheet.cell(row, column).value), media)
            if possible:
                candidates.setdefault(row, set()).update(possible)
    return next(iter(candidates[max(candidates)])) if candidates and len(candidates[max(candidates)]) == 1 else None


def read_quotes(paths, approved_notes=None):
    plans = []
    unmatched = set()
    for number, path in enumerate(paths, 1):
        with warnings.catch_warnings():
            warnings.filterwarnings("ignore", message="DrawingML support is incomplete.*", module="openpyxl")
            workbook = load_workbook(path, data_only=True, keep_links=False)
        try:
            batch = []
            for sheet in workbook.worksheets:
                if sheet.sheet_state != "visible" or GUIDE.search(sheet.title):
                    continue
                tables = list(candidate_tables(sheet))
                for i, table in enumerate(tables):
                    end = tables[i + 1][0] - 1 if i + 1 < len(tables) else sheet.max_row
                    batch.append(read_table(sheet, number, table, end))
            if not batch:
                raise ValueError(f"파일 {number}에서 보이는 견적 표를 찾지 못했습니다.")
            pictures = list(picture_placements(path, {s.title for s in workbook.worksheets if s.sheet_state == "visible"}))
            workbook_media = {line.media for plan in batch for line in plan.lines if not plan.outdoor}
            for plan in batch:
                attach_guides(plan, workbook)
                media = {line.media for line in plan.lines}
                for p in pictures:
                    if (p.sheet == plan.sheet and p.start == "H21" and plan.header == 11
                            and plan.total_cell == "D18" and re.fullmatch(r"MediaMIX_\d+안", p.sheet, re.I)):
                        plan.reach.append(p)
                    elif PLACEMENT.search(p.sheet) or (plan.outdoor and OUTDOOR_IMAGES.search(p.sheet)):
                        sheet = workbook[p.sheet]
                        match = (next(iter(media)) if plan.outdoor and len(media) == 1
                                 else image_media(sheet, p, workbook_media))
                        if match in media:
                            plan.pictures[match].append(p)
                        elif not match:
                            unmatched.add((number, p.sheet, p.start, p.member))
                for source in (approved_notes or {}).get(plan.id, []):
                    sheet_name, cell = source
                    sheet = workbook[sheet_name]
                    value = sheet[cell].value
                    if sheet.sheet_state != "visible" or not isinstance(value, str) or not plan.safe(value):
                        raise ValueError(f"파일 {number}에서 공개 조건으로 표시한 셀을 확인해 주세요.")
                    if value.strip() not in plan.notes:
                        plan.notes.append(value.strip())
            plans.extend(batch)
        finally:
            workbook.close()
    return plans, unmatched
