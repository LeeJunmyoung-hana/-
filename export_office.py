"""패키지 일정표 → A4 1장 인쇄용 엑셀(.xlsx) · 워드(.docx) 생성 모듈.

프론트엔드가 정리한 상품 데이터(dict)를 그대로 받아, 인쇄하면 A4 한 장에
들어가는 파일 바이트를 만든다.

- 엑셀: pageSetUpPr.fitToPage + fitToWidth/fitToHeight = 1 로 1페이지 맞춤
- 워드: A4 용지(210×297mm), 여백 10~11mm, 글자 크기를 줄여 한 장에 담는다
- 관광지 사진: 파싱 결과의 images / spot_images URL 최대 3장을 짧은 타임아웃으로
  받아 작은 썸네일로 넣는다. 실패하면 조용히 건너뛴다(파일 생성은 항상 성공).
"""
from __future__ import annotations

import io
import ipaddress
import math
from concurrent.futures import ThreadPoolExecutor
from urllib.parse import urlparse

import requests

try:  # openpyxl 의 이미지 삽입에 Pillow 가 필요하다.
    from PIL import Image, ImageOps
except Exception:  # pragma: no cover - Pillow 가 없으면 사진 없이 만든다
    Image = None
    ImageOps = None

UA = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
)

FONT = "맑은 고딕"
MAX_IMAGES = 3
THUMB_BOX = (300, 200)      # 3:2 비율 썸네일 (인쇄 품질용)
XLSX_IMG_PX = (150, 100)    # 엑셀에서 셀 위에 놓는 크기(픽셀)
DOCX_IMG_MM = (39.0, 26.0)  # 워드 인쇄 크기: 가로 3.9cm × 세로 2.6cm


# ---------------------------------------------------------------- 값 정리
def _s(v):
    return "" if v is None else str(v).strip()


def _won(n):
    try:
        n = int(n)
    except (TypeError, ValueError):
        return ""
    return (format(n, ",") + "원") if n > 0 else ""


def _disp_len(text):
    """한글·한자 등 넓은 글자는 2칸으로 세는 표시 폭."""
    return sum(2 if ord(ch) > 0x2E7F else 1 for ch in str(text))


def _lines(text, width_units):
    """열 폭(width_units) 안에서 몇 줄이 되는지 대략 계산."""
    text = _s(text)
    if not text:
        return 1
    n = 0
    for part in text.split("\n"):
        n += max(1, math.ceil(_disp_len(part) / max(8, width_units)))
    return n


def _title(data, brand_name):
    return _s(data.get("title_main") or data.get("title")) or brand_name


def _note(data):
    note = "가격·일정은 조회 시점 기준이며 여행사 사정으로 바뀔 수 있습니다."
    if data.get("past_departure"):
        note = "이미 출발일이 지난 상품입니다. " + note
    if data.get("fetched_at"):
        note += " (%s 조회)" % _s(data.get("fetched_at"))
    return note


# ---------------------------------------------------------------- 요약 · 일정
def _summary_rows(data):
    """핵심 요약 [(라벨, 값)] — 값이 빈 항목은 뺀다."""
    p = data.get("price") or {}
    rows = []

    name, code = _s(data.get("source_name")), _s(data.get("code"))
    if code:
        rows.append(("여행사 · 상품코드", (name + " · " + code) if name else code))
    elif name and name != "붙여넣기":
        rows.append(("여행사", name))

    dep, ret = _s(p.get("dep_date")), _s(p.get("return_date"))
    dur = _s(data.get("duration_text"))
    period = ""
    if dep and ret:
        period = "%s ~ %s" % (dep, ret)
    elif dep:
        period = dep + " 출발"
    if dur:
        period = (period + " · " if period else "") + dur
    if period:
        rows.append(("출발 · 기간", period))

    if p.get("adult"):
        price = _won(p.get("adult"))
        if p.get("note"):
            price += " (%s)" % _s(p.get("note"))
        rows.append(("성인 1인", price))

    flines = []
    for i, f in enumerate([x for x in (data.get("flights") or []) if isinstance(x, dict)][:2]):
        nm = "가는편" if i == 0 else "오는편"
        head = " ".join(b for b in (_s(f.get("airline")), _s(f.get("flight"))) if b)
        route = ""
        if _s(f.get("from")) or _s(f.get("to")):
            route = "%s %s → %s %s" % (
                _s(f.get("from")),
                _s(f.get("dep_time")),
                _s(f.get("arr_time")),
                _s(f.get("to")),
            )
        line = (nm + " " + head).strip()
        if route.strip(" →"):
            line += " · " + " ".join(route.split())
        flines.append(line)
    if flines:
        rows.append(("항공편", " / ".join(flines)))

    meet = _s(data.get("meeting"))
    meet_dt = _s(data.get("meeting_dt"))
    if meet or meet_dt:
        rows.append(("미팅", (meet + (" · " + meet_dt if meet_dt else "")).strip()))

    tags = [_s(t) for t in (data.get("tags") or []) if _s(t)]
    if tags:
        rows.append(("참고", " · ".join(tags[:6])))
    return rows


def _day_rows(data):
    """일차별 [(일차, 도시/지역, 주요 일정 요약, 식사·숙박)]."""
    out = []
    for it in data.get("itinerary") or []:
        if not isinstance(it, dict):
            continue
        day = it.get("day")
        head = ("%s일차" % day) if day not in (None, "") else ""
        date = _s(it.get("date"))
        if date:
            head = (head + " " + date).strip()
            if _s(it.get("dow")):
                head += "(%s)" % _s(it.get("dow"))
        city = _s(it.get("city"))

        parts = []
        for mv in (it.get("moves") or [])[:1]:
            if isinstance(mv, dict) and _s(mv.get("from")) and _s(mv.get("to")):
                parts.append("%s→%s" % (_s(mv.get("from")), _s(mv.get("to"))))
        for sp in it.get("spots") or []:
            if _s(sp):
                parts.append(_s(sp))
        sched = " → ".join(parts)
        if not sched:
            sched = " · ".join(_s(n) for n in (it.get("notes") or [])[:2] if _s(n)) or "-"

        meals = it.get("meals") or {}
        meal_bits = []
        if isinstance(meals, dict):
            for k in ("조식", "중식", "석식"):
                if _s(meals.get(k)):
                    meal_bits.append("%s %s" % (k[0], _s(meals.get(k))))
        etc = []
        if meal_bits:
            etc.append(" / ".join(meal_bits))
        hotels = [
            _s(h.get("name"))
            for h in (it.get("hotels") or [])
            if isinstance(h, dict) and _s(h.get("name"))
        ]
        hotel = hotels[0] if hotels else ""
        if _s(it.get("hotel_note")):
            hotel = (hotel + " " + _s(it.get("hotel_note"))).strip()
        if hotel:
            etc.append("숙박 " + hotel)
        out.append((head, city, sched, " · ".join(etc) or "-"))
    return out


# ---------------------------------------------------------------- 이미지
def _is_public_http(url):
    try:
        p = urlparse(url)
        if p.scheme not in ("http", "https"):
            return False
        host = (p.hostname or "").strip().lower()
        if not host or host == "localhost" or host.endswith(".local"):
            return False
        try:
            ip = ipaddress.ip_address(host)
            if ip.is_private or ip.is_loopback or ip.is_link_local or ip.is_reserved:
                return False
        except ValueError:
            pass
        return True
    except Exception:
        return False


def _download_thumb(item):
    """한 장 받아서 3:2 썸네일 JPEG 바이트로. 실패하면 None."""
    if not isinstance(item, dict) or Image is None:
        return None
    url = _s(item.get("url"))
    if not url or not _is_public_http(url):
        return None
    caption = _s(item.get("caption") or item.get("name"))
    try:
        r = requests.get(
            url,
            headers={"User-Agent": UA, "Accept": "image/*,*/*;q=0.8"},
            timeout=(2.0, 2.6),
        )
        if r.status_code >= 400:
            return None
        raw = r.content or b""
        if not raw or len(raw) > 5_000_000:
            return None
        im = Image.open(io.BytesIO(raw))
        im.load()
        # 로고·아이콘 같은 작은 이미지는 인쇄에 쓰지 않는다.
        if im.width < 200 or im.height < 120:
            return None
        im = im.convert("RGB")
        im = ImageOps.fit(im, THUMB_BOX, method=Image.LANCZOS, centering=(0.5, 0.5))
        buf = io.BytesIO()
        im.save(buf, format="JPEG", quality=80, optimize=True)
        return {"blob": buf.getvalue(), "caption": caption}
    except Exception:
        return None


def collect_images(data, limit=MAX_IMAGES):
    """images → spot_images 순서로 최대 limit 장을 병렬로 받아 온다."""
    items, seen = [], set()
    for key in ("images", "spot_images"):
        for it in data.get(key) or []:
            if not isinstance(it, dict):
                continue
            u = _s(it.get("url"))
            if not u or u in seen:
                continue
            seen.add(u)
            items.append(it)
            if len(items) >= limit + 3:
                break
        if len(items) >= limit + 3:
            break
    if not items or Image is None:
        return []
    try:
        with ThreadPoolExecutor(max_workers=min(6, len(items))) as ex:
            got = list(ex.map(_download_thumb, items))
    except Exception:
        return []
    return [g for g in got if g][:limit]


# ---------------------------------------------------------------- 엑셀
def _xlsx_image(ws, item, row, idx):
    from openpyxl.drawing.image import Image as XLImage
    from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
    from openpyxl.drawing.xdr import XDRPositiveSize2D
    from openpyxl.utils.units import pixels_to_EMU

    w, h = XLSX_IMG_PX
    img = XLImage(io.BytesIO(item["blob"]))
    img.width, img.height = w, h
    off_x = 4 + idx * (w + 10)
    img.anchor = OneCellAnchor(
        _from=AnchorMarker(col=1, colOff=pixels_to_EMU(off_x), row=row - 1, rowOff=pixels_to_EMU(3)),
        ext=XDRPositiveSize2D(pixels_to_EMU(w), pixels_to_EMU(h)),
    )
    ws.add_image(img)


def build_xlsx(data, brand_color="#5E2BB8", brand_name="패키지 일정표"):
    """A4 1페이지 맞춤 인쇄용 .xlsx 바이트."""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.worksheet.page import PageMargins
    from openpyxl.worksheet.properties import PageSetupProperties

    data = data or {}
    brand = brand_color.lstrip("#") or "1E3A8A"

    wb = Workbook()
    ws = wb.active
    ws.title = "일정표"

    # 기본 글꼴도 맑은 고딕으로 (열 폭 계산 기준)
    try:
        wb._named_styles["Normal"].font = Font(name=FONT, size=9)
    except Exception:
        pass

    widths = {"A": 9, "B": 15, "C": 56, "D": 30}
    for col, w in widths.items():
        ws.column_dimensions[col].width = w

    thin = Side(style="thin", color="D9D5E6")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    blank = Border()
    head_fill = PatternFill("solid", fgColor=brand)
    label_fill = PatternFill("solid", fgColor="F3F0FA")

    title_font = Font(name=FONT, size=15, bold=True, color=brand)
    sub_font = Font(name=FONT, size=9, color="666666")
    head_font = Font(name=FONT, size=9, bold=True, color="FFFFFF")
    label_font = Font(name=FONT, size=8.5, bold=True, color=brand)
    body_font = Font(name=FONT, size=9, color="222222")
    day_font = Font(name=FONT, size=9, bold=True, color=brand)
    small_font = Font(name=FONT, size=8, color="444444")

    r = 1

    # ① 상단 타이틀 (긴 상품명은 두 줄까지 높이를 늘린다)
    title_text = _title(data, brand_name)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
    c = ws.cell(row=r, column=1, value=title_text)
    c.font = title_font
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws.row_dimensions[r].height = max(26, _lines(title_text, 64) * 21 + 4)
    r += 1

    subtitle = _s(data.get("subtitle"))
    if len(subtitle) > 120:
        subtitle = subtitle[:118] + "…"
    sub_bits = [subtitle] if subtitle else []
    if sub_bits:
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
        c = ws.cell(row=r, column=1, value=" · ".join(sub_bits))
        c.font = sub_font
        c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws.row_dimensions[r].height = max(15, _lines(subtitle, 104) * 12 + 3)
        r += 1

    # ② 핵심 요약 표
    for label, value in _summary_rows(data):
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        lc = ws.cell(row=r, column=1, value=label)
        lc.font = label_font
        lc.fill = label_fill
        lc.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
        vc = ws.cell(row=r, column=3, value=value)
        vc.font = body_font
        vc.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        for col in range(1, 5):
            ws.cell(row=r, column=col).border = border
        ws.row_dimensions[r].height = max(15, _lines(value, 80) * 12.0 + 4)
        r += 1

    # ③ 관광지 사진 (최대 3장, 아주 작게 한 줄)
    imgs = collect_images(data)
    if imgs:
        ws.row_dimensions[r].height = 82
        for col in range(1, 5):
            ws.cell(row=r, column=col).border = blank
        for i, im in enumerate(imgs):
            try:
                _xlsx_image(ws, im, r, i)
            except Exception:
                pass
        r += 1

    # ④ 일차별 일정표
    for i, head in enumerate(("일차", "도시/지역", "주요 일정 요약", "식사 · 숙박"), start=1):
        c = ws.cell(row=r, column=i, value=head)
        c.font = head_font
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border
    ws.row_dimensions[r].height = 18
    r += 1

    days = _day_rows(data)
    for row in days:
        for i, val in enumerate(row, start=1):
            c = ws.cell(row=r, column=i, value=val)
            if i == 1:
                c.font = day_font
                c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            elif i == 2:
                c.font = body_font
                c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
            elif i == 3:
                c.font = body_font
                c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
            else:
                c.font = small_font
                c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
            c.border = border
        ws.row_dimensions[r].height = max(
            16, _lines(row[2], 50) * 11.8 + 4, _lines(row[3], 27) * 11.8 + 4
        )
        r += 1

    if not days:
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
        c = ws.cell(row=r, column=1, value="일차별 일정이 없습니다.")
        c.font = body_font
        c.alignment = Alignment(horizontal="left", vertical="center")
        r += 1

    # ⑤ 하단 안내
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
    c = ws.cell(row=r, column=1, value=_note(data))
    c.font = Font(name=FONT, size=7.5, color="777777")
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[r].height = 13
    last = r

    # 인쇄 설정: A4 세로 · 가로/세로 1페이지 맞춤 · 좁은 여백
    ws.print_area = "A1:D%d" % last
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = ws.ORIENTATION_PORTRAIT
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.page_margins = PageMargins(
        left=0.35, right=0.35, top=0.4, bottom=0.4, header=0.2, footer=0.2
    )
    ws.print_options.horizontalCentered = True
    ws.sheet_view.showGridLines = False

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ---------------------------------------------------------------- 워드
def _run(paragraph, text, size=8.5, bold=False, color=None):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Pt, RGBColor

    r = paragraph.add_run(str(text))
    r.font.size = Pt(size)
    r.bold = bool(bold)
    r.font.name = FONT
    rpr = r._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rfonts.set(qn(attr), FONT)
    if color:
        r.font.color.rgb = RGBColor.from_string(str(color).lstrip("#").upper())
    return r


def _shade(cell, hexcolor):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    tcpr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), str(hexcolor).lstrip("#").upper())
    tcpr.append(shd)


def _cell_text(cell, text, size=8.5, bold=False, color="222222", shade=None, center=False):
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Pt

    cell.text = ""
    p = cell.paragraphs[0]
    pf = p.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = 1.0
    if center:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _run(p, text if text not in (None, "") else "-", size, bold, color)
    if shade:
        _shade(cell, shade)


def _table_borders(table, color="D9D5E6", none=False):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    tblpr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement("w:" + edge)
        if none:
            el.set(qn("w:val"), "nil")
        else:
            el.set(qn("w:val"), "single")
            el.set(qn("w:sz"), "4")
            el.set(qn("w:space"), "0")
            el.set(qn("w:color"), str(color).lstrip("#").upper())
        borders.append(el)
    tblpr.append(borders)


def _cell_margins(table, top=8, bottom=8, left=45, right=45):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    tblpr = table._tbl.tblPr
    mar = OxmlElement("w:tblCellMar")
    for name, val in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        el = OxmlElement("w:" + name)
        el.set(qn("w:w"), str(val))
        el.set(qn("w:type"), "dxa")
        mar.append(el)
    tblpr.append(mar)


def _fit_widths(table, widths_mm):
    from docx.shared import Mm

    table.autofit = False
    for i, w in enumerate(widths_mm):
        try:
            table.columns[i].width = Mm(w)
        except Exception:
            pass
    for row in table.rows:
        for i, w in enumerate(widths_mm):
            if i < len(row.cells):
                try:
                    row.cells[i].width = Mm(w)
                except Exception:
                    pass


def _repeat_header(row):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    trpr = row._tr.get_or_add_trPr()
    el = OxmlElement("w:tblHeader")
    el.set(qn("w:val"), "true")
    trpr.append(el)


def build_docx(data, brand_color="#5E2BB8", brand_name="패키지 일정표"):
    """A4 한 장에 맞춘 인쇄용 .docx 바이트."""
    from docx import Document
    from docx.enum.table import WD_ALIGN_VERTICAL
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Mm, Pt

    data = data or {}
    brand = (brand_color.lstrip("#") or "1E3A8A").upper()

    doc = Document()

    # 용지 · 여백 (A4, 상하 10mm / 좌우 11mm)
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Mm(210), Mm(297)
    sec.left_margin = sec.right_margin = Mm(11)
    sec.top_margin = Mm(10)
    sec.bottom_margin = Mm(10)
    sec.header_distance = Mm(6)
    sec.footer_distance = Mm(6)

    # 기본 글꼴: 맑은 고딕 (한글 포함)
    normal = doc.styles["Normal"]
    normal.font.name = FONT
    normal.font.size = Pt(8.5)
    rpr = normal.element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rfonts.set(qn(attr), FONT)
    npf = normal.paragraph_format
    npf.space_before = Pt(0)
    npf.space_after = Pt(0)
    npf.line_spacing = 1.0

    # 일정이 길면 글자·사진을 조금 줄여 한 장에 담는다
    days = _day_rows(data)
    n_days = len(days)
    compact = n_days > 8
    dsize = 8.5 if n_days <= 8 else (8.0 if n_days <= 10 else (7.0 if n_days <= 13 else 6.5))
    base = 8.5 if not compact else 8.0
    img_w, img_h = DOCX_IMG_MM if not compact else (33.0, 22.0)

    # ① 제목
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(1)
    _run(p, _title(data, brand_name), 14 if not compact else 13, True, brand)

    subtitle = _s(data.get("subtitle"))
    if len(subtitle) > 120:
        subtitle = subtitle[:118] + "…"
    sub_bits = [subtitle] if subtitle else []
    if sub_bits:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_after = Pt(3)
        _run(sp, " · ".join(sub_bits), 8, False, "666666")

    # ② 핵심 요약 표
    rows = _summary_rows(data)
    if rows:
        t = doc.add_table(rows=0, cols=2)
        _table_borders(t, "D9D5E6")
        _cell_margins(t, 6, 6, 50, 50)
        for label, value in rows:
            cells = t.add_row().cells
            cells[0].vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            cells[1].vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            _cell_text(cells[0], label, base, True, brand, shade="F3F0FA", center=True)
            _cell_text(cells[1], value, base, False, "222222")
        _fit_widths(t, [32, 156])

    # ③ 관광지 사진 (최대 3장, 높이 2.6cm)
    imgs = collect_images(data)
    if imgs:
        spacer = doc.add_paragraph()
        spacer.paragraph_format.space_after = Pt(0)
        spacer.paragraph_format.line_spacing = 0.6
        it = doc.add_table(rows=1, cols=len(imgs))
        _table_borders(it, none=True)
        _cell_margins(it, 0, 0, 30, 30)
        for i, im in enumerate(imgs):
            cell = it.rows[0].cells[i]
            para = cell.paragraphs[0]
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            para.paragraph_format.space_before = Pt(0)
            para.paragraph_format.space_after = Pt(0)
            try:
                para.add_run().add_picture(
                    io.BytesIO(im["blob"]), width=Mm(img_w), height=Mm(img_h)
                )
            except Exception:
                pass
            if im.get("caption"):
                cp = cell.add_paragraph()
                cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
                cp.paragraph_format.space_before = Pt(0)
                cp.paragraph_format.space_after = Pt(0)
                _run(cp, _s(im["caption"])[:24], 6.5, False, "777777")
        _fit_widths(it, [62.0] * len(imgs))
        gap = doc.add_paragraph()
        gap.paragraph_format.space_after = Pt(0)
        gap.paragraph_format.line_spacing = 0.6

    # ④ 일차별 일정표
    t2 = doc.add_table(rows=0, cols=4)
    _table_borders(t2, "D9D5E6")
    _cell_margins(t2, 7 if not compact else 4, 7 if not compact else 4, 45, 45)
    hdr = t2.add_row()
    for i, head in enumerate(("일차", "도시/지역", "주요 일정 요약", "식사 · 숙박")):
        hdr.cells[i].vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        _cell_text(hdr.cells[i], head, dsize, True, "FFFFFF", shade=brand, center=True)
    _repeat_header(hdr)
    for row in days:
        cells = t2.add_row().cells
        cells[0].vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        _cell_text(cells[0], row[0], dsize - 0.5, True, brand, center=True)
        _cell_text(cells[1], row[1], dsize - 0.5, False, "222222", center=True)
        _cell_text(cells[2], row[2], dsize, False, "222222")
        _cell_text(cells[3], row[3], dsize - 0.5, False, "444444")
    if not days:
        cells = t2.add_row().cells
        _cell_text(cells[0], "-", dsize, False, "222222", center=True)
        for i in (1, 2, 3):
            _cell_text(cells[i], "", dsize, False, "222222")
    _fit_widths(t2, [14, 27, 103, 44])

    # ⑤ 하단 안내
    fp = doc.add_paragraph()
    fp.paragraph_format.space_before = Pt(2)
    _run(fp, _note(data), 7, False, "808080")

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


# ---------------------------------------------------------------- 파일명
def _slug(data):
    return _s((data or {}).get("code")) or "package"


MAX_FILE_BYTES = 180_000  # 미니앱 백엔드 응답 한도(192KB) 안쪽으로 유지


def without_images(data):
    """사진만 빼고 같은 데이터를 돌려준다 (파일이 너무 클 때 재생성용)."""
    sparse = dict(data or {})
    sparse["images"] = []
    sparse["spot_images"] = []
    return sparse


def xlsx_filename(data):
    return "패키지일정표_%s.xlsx" % _slug(data)


def docx_filename(data):
    return "패키지일정표_%s.docx" % _slug(data)
