"""패키지 일정표 → A4 1장 인쇄용 엑셀(.xlsx) · 워드(.docx) 생성 모듈.

프론트엔드가 정리한 상품 데이터(dict)를 그대로 받아, 인쇄하면 A4 한 장에
들어가는 파일 바이트를 만든다. 여행사 브로슈어 톤의 절제된 레이아웃을 쓴다.

- 상단: 브랜드 컬러 바 + 포인트 라인, 여행사 배지, 상품명, 부제
- 요약: 출발·기간 / 1인 요금 / 항공 / 미팅 / 포함 사항 / 참고 — 2열 카드형 표
- 일정: [일차 | 도시/이동 | 상세 일정 | 식사] 4열,
        일차마다 주 행 바로 아래에 얇은 숙박 행(🏨 숙박 | 호텔명)을 붙인 2행 구성
- 선은 진한 검정 격자 대신 연한 쿨그레이(#CBD5E1~#E8EBF1)만 쓰고,
  포인트 컬러 굵은 상·하단 구분선과 연한 틴트 배경으로 구분한다.
- 관광지 사진은 넣지 않는다. 그만큼 여백·행간을 넉넉히 준다.

- 엑셀: pageSetUpPr.fitToPage + fitToWidth/fitToHeight = 1 로 1페이지 맞춤
- 워드: A4 용지(210×297mm), 여백 10~11mm, 일정 길이에 따라 글자 크기를 줄여
  한 장에 담는다(13일까지 1장).
"""
from __future__ import annotations

import io
import math
import re

FONT = "맑은 고딕"

# 브랜드별 팔레트 — 브랜드 색만 바꿔 끼우면 나머지 톤이 따라간다.
THEMES = {
    "5E2BB8": {  # 하나투어 퍼플
        "accent": "08D1D9",   # 민트/시안 포인트 라인
        "tint": "F5F2FB",     # 라벨·강조 배경
        "soft": "F8F7FC",     # 숙박 행 배경
        "line": "E2E8F0",     # 표 바깥선
        "hair": "EDF0F4",     # 표 안쪽 실선
        "frame": "CBD5E1",    # 표 테두리
        "ink": "1E1230",
        "ink2": "38323F",
        "ink3": "6E6879",
        "on_band": "E7DEF8",  # 브랜드 바 위 보조 글자
    },
    "1E3A8A": {  # 통합 버전 남색
        "accent": "3B82F6",
        "tint": "EFF4FB",
        "soft": "F1F5F9",
        "line": "E2E8F0",
        "hair": "EDF0F4",
        "frame": "CBD5E1",
        "ink": "14203C",
        "ink2": "313C53",
        "ink3": "647089",
        "on_band": "DCE7FA",
    },
}

NO_MEAL = ("", "-", "없음", "불포함", "미포함", "x", "X")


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


def _short_date(text):
    """2027.01.01 → 01.01 (연도는 요약에만)."""
    s = _s(text).replace("-", ".").replace("/", ".")
    m = re.match(r"^(\d{4})\.(\d{1,2})\.(\d{1,2})", s)
    if m:
        return "%s.%s" % (m.group(2).zfill(2), m.group(3).zfill(2))
    return s


def _theme(brand_color, accent_color=None):
    brand = (_s(brand_color).lstrip("#") or "1E3A8A").upper()
    t = dict(THEMES.get(brand) or THEMES["1E3A8A"])
    t["brand"] = brand
    if accent_color:
        t["accent"] = _s(accent_color).lstrip("#").upper()
    return t


def _title(data, brand_name):
    return _s(data.get("title_main") or data.get("title")) or brand_name


def _agency(data):
    name = _s(data.get("source_name"))
    if not name or name == "붙여넣기":
        return ""
    return name


def _note(data):
    note = "가격·일정은 조회 시점 기준이며 여행사 사정으로 바뀔 수 있습니다."
    if data.get("past_departure"):
        note = "이미 출발일이 지난 상품입니다. " + note
    if data.get("fetched_at"):
        note += " (%s 조회)" % _s(data.get("fetched_at"))
    return note


# ---------------------------------------------------------------- 요약
def _flight_lines(data):
    """가는편 / 오는편을 나눠 한 줄씩."""
    out = []
    fl = [f for f in (data.get("flights") or []) if isinstance(f, dict)][:2]
    for i, f in enumerate(fl):
        nm = "가는편" if len(fl) > 1 and i == 0 else ("오는편" if len(fl) > 1 else "항공")
        head = " ".join(x for x in (_s(f.get("airline")), _s(f.get("flight"))) if x)
        left = " ".join(x for x in (_s(f.get("from")), _s(f.get("dep_time"))) if x)
        right = " ".join(x for x in (_s(f.get("arr_time")), _s(f.get("to"))) if x)
        route = (left + " → " + right) if (left and right) else (left or right)
        line = ("%s %s" % (nm, head)).strip()
        if route:
            line += " · " + " ".join(route.split())
        out.append(line)
    return out


def _list_line(items, limit=6):
    items = [_s(x) for x in (items or []) if _s(x)]
    if not items:
        return ""
    shown = items[:limit]
    txt = " · ".join(shown)
    if len(items) > limit:
        txt += " 외 %d" % (len(items) - limit)
    return txt


def _summary_rows(data):
    """핵심 요약 [(라벨, 값, 강조여부)] — 값이 빈 항목은 뺀다."""
    p = data.get("price") or {}
    rows = []

    name, code = _agency(data), _s(data.get("code"))
    if code:
        rows.append(("여행사 · 상품코드", (name + " · " + code) if name else code, False))
    elif name:
        rows.append(("여행사", name, False))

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
        rows.append(("출발 · 기간", period, False))

    if p.get("adult"):
        price = _won(p.get("adult"))
        if p.get("note"):
            price += " (%s)" % _s(p.get("note"))
        rows.append(("1인 요금", price, True))

    flines = _flight_lines(data)
    if flines:
        rows.append(("항공", "\n".join(flines), False))

    meet = _s(data.get("meeting"))
    meet = re.sub(r"\s*/\s*/\s*", " · ", meet).strip()   # '/ /' 같은 구분자 찌꺼기 정리
    meet_dt = _s(data.get("meeting_dt"))
    if meet or meet_dt:
        rows.append(("미팅", (meet + (" · " + meet_dt if meet_dt else "")).strip(), False))

    inc = _list_line(data.get("included"), 5)
    exc = _list_line(data.get("excluded"), 5)
    if inc and exc:
        rows.append(("포함 · 불포함", "포함 " + inc + "\n불포함 " + exc, False))
    elif inc:
        rows.append(("포함 사항", inc, False))
    elif exc:
        rows.append(("불포함", exc, False))

    tags = _list_line(data.get("tags"), 6)
    if tags:
        rows.append(("참고", tags, False))
    return rows


# ---------------------------------------------------------------- 일정
def _grade(h):
    g = _s(h.get("grade"))
    if not g:
        return ""
    return g if "성" in g else g + "성"


def _hotel_text(day, is_last, return_flight):
    """숙박 행에 넣을 문구 — 호텔명(등급) 또는 미정/기내박."""
    hotels = [h for h in (day.get("hotels") or []) if isinstance(h, dict) and _s(h.get("name"))]
    note = _s(day.get("hotel_note"))
    if hotels:
        def one(h):
            nm = _s(h.get("name"))
            g = _grade(h)
            if g and "성" not in nm:
                nm += " (%s)" % g
            return nm

        first = one(hotels[0])
        both = first
        if len(hotels) > 1:
            both += " 또는 " + one(hotels[1])
        if note:
            both += " · " + note
        # 한 줄에 들어가는 길이면 대안 호텔까지, 넘으면 '외 N'으로 줄인다
        if len(hotels) > 1 and _disp_len(both) > 80:
            txt = first + " 외 %d" % (len(hotels) - 1)
            if note:
                txt += " · " + note
            return txt
        return both

    if note:
        return note
    if is_last:
        ft = _s((return_flight or {}).get("dep_time"))
        m = re.match(r"^(\d{1,2})", ft)
        if m and int(m.group(1)) >= 20:
            return "기내박 (귀국편 탑승)"
        return "숙박 없음"
    return "숙소 미정"


def _day_rows(data, max_spots=6):
    """일차별 딕셔너리 묶음 — 일정표 2행 구조에 그대로 쓰인다."""
    its = [it for it in (data.get("itinerary") or []) if isinstance(it, dict)]
    flights = [f for f in (data.get("flights") or []) if isinstance(f, dict)]
    return_flight = flights[1] if len(flights) > 1 else (flights[0] if flights else {})

    out = []
    hotels_by_day = {}   # '1일차 호텔과 동일' 같은 표기를 실제 호텔명으로 풀어 준다
    for idx, it in enumerate(its):
        is_last = idx == len(its) - 1
        day = it.get("day")
        head = ("%s일차" % day) if day not in (None, "") else "%d일차" % (idx + 1)
        date = _short_date(it.get("date"))
        if date and _s(it.get("dow")):
            date += "(%s)" % _s(it.get("dow"))

        # 상세 일정: 이동 한 줄 + 핵심 방문지 불릿
        lines = []
        mv = None
        for m in (it.get("moves") or []):
            if isinstance(m, dict) and _s(m.get("from")) and _s(m.get("to")):
                mv = m
                break
        if mv:
            move = "%s → %s" % (_s(mv.get("from")), _s(mv.get("to")))
            if _s(mv.get("by")):
                move += " (%s)" % _s(mv.get("by"))
            lines.append("이동 · " + move)

        spots = [_s(x) for x in (it.get("spots") or []) if _s(x)]
        notes = [_s(x) for x in (it.get("notes") or []) if _s(x)]
        picked = spots[:max_spots]
        for sp in picked:
            lines.append("• " + sp)
        if len(spots) > len(picked):
            lines.append("• 외 %d곳" % (len(spots) - len(picked)))
        if not spots:
            for n in notes[:3]:
                lines.append("• " + n)
        if not lines:
            end_dep = _s(return_flight.get("dep_date")).replace("-", ".")
            if is_last and end_dep and end_dep == _s(it.get("date")).replace("-", "."):
                line = "• 귀국"
                if _s(return_flight.get("dep_time")):
                    line += " (%s 출발)" % _s(return_flight.get("dep_time"))
                lines.append(line)
            else:
                lines.append("• 자유 일정")

        meals = it.get("meals") or {}
        meal_lines = []
        if isinstance(meals, dict):
            for k in ("조식", "중식", "석식"):
                v = _s(meals.get(k))
                if v in NO_MEAL:
                    continue
                meal_lines.append("%s: %s" % (k[0], v))

        hotel = _hotel_text(it, is_last, return_flight)
        m = re.search(r"(\d+)\s*일차\s*호텔", hotel)
        if m and int(m.group(1)) in hotels_by_day and int(m.group(1)) != idx + 1:
            hotel = "%s (%s일차와 동일)" % (hotels_by_day[int(m.group(1))], m.group(1))
        elif hotel:
            hotels_by_day[idx + 1] = hotel

        out.append({
            "head": head,
            "date": date,
            "city": _s(it.get("city")),
            "detail": "\n".join(lines),
            "meals": "\n".join(meal_lines),
            "hotel": hotel,
        })
    return out


def _duration(days, data):
    """일정 섹션 오른쪽에 붙는 짧은 표기."""
    dur = _s(data.get("duration_text"))
    if dur:
        return re.sub(r"\s+", " ", dur)
    if days:
        return "%d일 일정" % len(days)
    return ""


# ---------------------------------------------------------------- 엑셀
def _xl_side(style, color):
    from openpyxl.styles import Side

    return Side(style=style, color=color) if style else None


def _xl_border(left=None, right=None, top=None, bottom=None):
    from openpyxl.styles import Border

    return Border(left=left, right=right, top=top, bottom=bottom)


def build_xlsx(data, brand_color="#5E2BB8", brand_name="패키지 일정표", accent_color=None):
    """A4 1페이지 맞춤 인쇄용 .xlsx 바이트."""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.worksheet.page import PageMargins
    from openpyxl.worksheet.properties import PageSetupProperties

    data = data or {}
    T = _theme(brand_color, accent_color)
    brand, accent = T["brand"], T["accent"]

    wb = Workbook()
    ws = wb.active
    ws.title = "일정표"
    try:
        wb._named_styles["Normal"].font = Font(name=FONT, size=9)
    except Exception:
        pass

    widths = {"A": 10.4, "B": 16.5, "C": 57.0, "D": 26.0}
    for col, w in widths.items():
        ws.column_dimensions[col].width = w

    fill = lambda h: PatternFill("solid", fgColor=h)  # noqa: E731
    fill_brand, fill_accent = fill(brand), fill(accent)
    fill_tint, fill_soft = fill(T["tint"]), fill(T["soft"])
    frame, line, hair = (
        _xl_side("thin", T["frame"]),
        _xl_side("thin", T["line"]),
        _xl_side("hair", T["hair"]),
    )

    def put(row, col, value=None, font=None, align=None, bg=None, border=None, span=None):
        """셀 하나(+병합)를 그리고, 병합 범위 전체에 서식·테두리를 채운다."""
        c1, c2 = col, (span or col)
        if c2 > c1:
            ws.merge_cells(start_row=row, start_column=c1, end_row=row, end_column=c2)
        for cc in range(c1, c2 + 1):
            cell = ws.cell(row=row, column=cc)
            if bg is not None:
                cell.fill = bg
            if font is not None:
                cell.font = font
            if align is not None:
                cell.alignment = align
            if border is not None:
                cell.border = border
        if value not in (None, ""):
            ws.cell(row=row, column=col).value = value
        return ws.cell(row=row, column=col)

    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    top = Alignment(horizontal="left", vertical="top", wrap_text=True, indent=1)

    title_font = Font(name=FONT, size=17, bold=True, color=brand)
    sub_font = Font(name=FONT, size=8.5, color=T["ink3"])
    band_font = Font(name=FONT, size=8, bold=True, color="FFFFFF")
    code_font = Font(name=FONT, size=7.5, color=T["ink3"])
    sec_font = Font(name=FONT, size=9.5, bold=True, color=T["ink"])
    sec_r_font = Font(name=FONT, size=7.5, color=T["ink3"])
    label_font = Font(name=FONT, size=8, bold=True, color=brand)
    value_font = Font(name=FONT, size=8.8, color=T["ink2"])
    price_font = Font(name=FONT, size=10.5, bold=True, color=brand)
    head_font = Font(name=FONT, size=8.2, bold=True, color="FFFFFF")
    day_font = Font(name=FONT, size=8.8, bold=True, color=brand)
    city_font = Font(name=FONT, size=8.4, color=T["ink2"])
    body_font = Font(name=FONT, size=8.6, color=T["ink2"])
    meal_font = Font(name=FONT, size=7.8, color=T["ink3"])
    hotel_label_font = Font(name=FONT, size=7.4, bold=True, color=brand)
    hotel_font = Font(name=FONT, size=7.8, color=T["ink2"])

    r = 1
    ncols = 4

    # ① 상단 브랜드 바 + 포인트 라인
    put(r, 1, bg=fill_brand, span=ncols)
    ws.row_dimensions[r].height = 5
    r += 1
    put(r, 1, bg=fill_accent, span=ncols)
    ws.row_dimensions[r].height = 2.5
    r += 1

    # ② 여행사 배지 + 상품코드
    agency = _agency(data) or brand_name
    put(r, 1, agency, band_font, Alignment(horizontal="center", vertical="center"), fill_brand)
    code = _s(data.get("code"))
    meta = []
    if code:
        meta.append("상품코드 " + code)
    if _s(data.get("fetched_at")):
        meta.append(_s(data.get("fetched_at")) + " 조회")
    put(r, 2, " · ".join(meta), code_font,
        Alignment(horizontal="right", vertical="center", indent=1), span=4)
    ws.row_dimensions[r].height = 15
    r += 1

    # ③ 상품명 + 부제
    title_text = _title(data, brand_name)
    put(r, 1, title_text, title_font,
        Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1), span=ncols)
    ws.row_dimensions[r].height = max(27, _lines(title_text, 44) * 24 + 6)
    r += 1

    subtitle = _s(data.get("subtitle"))
    if len(subtitle) > 150:
        subtitle = subtitle[:148] + "…"
    if subtitle:
        put(r, 1, subtitle, sub_font,
            Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1), span=ncols)
        ws.row_dimensions[r].height = max(14, _lines(subtitle, 78) * 12 + 3)
        r += 1

    # ④ 요약 섹션
    ws.row_dimensions[r].height = 4
    r += 1
    cities = [c for c in (_s(x) for x in (data.get("cities") or [])) if c]
    put(r, 1, "상품 개요", sec_font, Alignment(horizontal="left", vertical="bottom"),
        border=_xl_border(bottom=_xl_side("medium", brand)))
    put(r, 2, " → ".join(dict.fromkeys(cities))[:70], sec_r_font,
        Alignment(horizontal="right", vertical="bottom"),
        border=_xl_border(bottom=_xl_side("medium", T["line"])), span=4)
    ws.row_dimensions[r].height = 16
    r += 1

    rows = _summary_rows(data)
    for label, value, emph in rows:
        put(r, 1, label, label_font,
            Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1),
            bg=fill_tint, border=_xl_border(bottom=hair), span=2)
        put(r, 3, value, price_font if emph else value_font,
            Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1),
            border=_xl_border(bottom=hair), span=4)
        ws.row_dimensions[r].height = max(17, _lines(value, 72) * (14.5 if emph else 12.6) + 5)
        r += 1
    if rows:
        # 요약 블록 위·아래 옅은 괘선으로 카드처럼 마무리
        for cc in range(1, ncols + 1):
            c = ws.cell(row=r - len(rows), column=cc)
            c.border = _xl_border(top=_xl_side("thin", T["line"]), bottom=c.border.bottom)

    # ⑤ 여행 일정 섹션
    ws.row_dimensions[r].height = 6
    r += 1
    days = _day_rows(data)
    put(r, 1, "여행 일정", sec_font, Alignment(horizontal="left", vertical="bottom"),
        border=_xl_border(bottom=_xl_side("medium", brand)))
    put(r, 2, _duration(days, data), sec_r_font,
        Alignment(horizontal="right", vertical="bottom"),
        border=_xl_border(bottom=_xl_side("medium", T["line"])), span=4)
    ws.row_dimensions[r].height = 16
    r += 1

    # 표 머리
    for i, head in enumerate(("일차", "도시 / 이동", "상세 일정", "식사"), start=1):
        put(r, i, head, head_font, center, bg=fill_brand,
            border=_xl_border(left=frame if i == 1 else line, right=frame if i == ncols else line,
                              top=frame, bottom=frame))
    ws.row_dimensions[r].height = 19
    r += 1

    main_rows = []
    for idx, d in enumerate(days):
        first, lastd = idx == 0, idx == len(days) - 1
        rm, rh = r, r + 1
        main_rows.append(rm)
        ws.row_dimensions[rm].height = max(
            30,
            _lines(d["detail"], 52) * 12.6 + 9,
            _lines(d["meals"], 17) * 12.6 + 9,
            _lines(d["city"], 14) * 12.6 + 9,
        )
        ws.row_dimensions[rh].height = max(15, _lines(d["hotel"], 70) * 12 + 6)

        # 업무 행: 일차(세로 병합) | 도시/이동 | 상세 일정 | 식사(세로 병합)
        for cc in range(1, ncols + 1):
            cell = ws.cell(row=rm, column=cc)
            cell.border = _xl_border(
                left=frame if cc == 1 else line,
                right=frame if cc == ncols else line,
                top=frame if first else line,
                bottom=hair,
            )
        for cc in range(1, ncols + 1):
            cell = ws.cell(row=rh, column=cc)
            cell.border = _xl_border(
                left=frame if cc == 1 else line,
                right=frame if cc == ncols else line,
                top=hair,
                bottom=frame if lastd else line,
            )

        ws.merge_cells(start_row=rm, start_column=1, end_row=rh, end_column=1)
        ws.merge_cells(start_row=rm, start_column=4, end_row=rh, end_column=4)

        # 일차 셀: 1일차 / 01.01(금) 두 줄
        head_text = d["head"] + ("\n" + d["date"] if d["date"] else "")
        put(rm, 1, head_text, day_font,
            Alignment(horizontal="center", vertical="center", wrap_text=True), bg=fill_soft)
        put(rm, 2, d["city"], city_font, top)
        put(rm, 3, d["detail"], body_font, top)
        put(rm, 4, d["meals"] or "–", meal_font,
            Alignment(horizontal="center", vertical="center", wrap_text=True), bg=fill_soft)
        put(rh, 2, "🏨 숙박", hotel_label_font,
            Alignment(horizontal="center", vertical="center"), bg=fill_soft)
        put(rh, 3, d["hotel"], hotel_font,
            Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1), bg=fill_soft)
        r += 2

    if not days:
        put(r, 1, "일차별 일정이 없습니다.", body_font, top, span=ncols,
            border=_xl_border(top=line, bottom=line, left=frame, right=frame))
        ws.row_dimensions[r].height = 26
        r += 1
    elif main_rows:
        # 남는 페이지 높이를 일정 행에 조금씩 나눠 A4를 고르게 채운다
        used = sum(ws.row_dimensions[x].height or 15 for x in range(1, r))
        spare = max(0.0, 742.0 - used)
        bonus = min(13.0, spare / len(main_rows))
        if bonus > 0.5:
            for x in main_rows:
                ws.row_dimensions[x].height += bonus

    # ⑥ 하단 안내
    ws.row_dimensions[r].height = 5
    r += 1
    put(r, 1, _note(data), Font(name=FONT, size=7, color="8A8F9C"),
        Alignment(horizontal="left", vertical="center", wrap_text=True),
        border=_xl_border(top=_xl_side("thin", T["line"])), span=ncols)
    ws.row_dimensions[r].height = max(13, _lines(_note(data), 100) * 10 + 5)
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
        rpr.insert(0, rfonts)
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rfonts.set(qn(attr), FONT)
    if color:
        r.font.color.rgb = RGBColor.from_string(str(color).lstrip("#").upper())
    return r


def _shade(cell, hexcolor):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    tcpr = cell._tc.get_or_add_tcPr()
    old_shd = tcpr.find(qn("w:shd"))
    if old_shd is not None:
        tcpr.remove(old_shd)
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), str(hexcolor).lstrip("#").upper())
    # w:tcPr 자식 순서(tcW → tcBorders → shd → … → vAlign) 유지
    tcpr.insert_element_before(
        shd, "w:noWrap", "w:tcMar", "w:textDirection", "w:tcFitText", "w:vAlign",
        "w:hideMark", "w:headers", "w:cellIns", "w:cellDel", "w:cellMerge",
        "w:tcPrChange",
    )


def _cell_border(cell, edge, color, size=6, style="single", space=0):
    """셀 한 변의 테두리를 지정 (위/아래 구분선에 사용)."""
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    tcpr = cell._tc.get_or_add_tcPr()
    borders = tcpr.find(qn("w:tcBorders"))
    if borders is None:
        borders = OxmlElement("w:tcBorders")
        tcpr.insert_element_before(
            borders, "w:shd", "w:noWrap", "w:tcMar", "w:textDirection", "w:tcFitText",
            "w:vAlign", "w:hideMark", "w:headers", "w:cellIns", "w:cellDel",
            "w:cellMerge", "w:tcPrChange",
        )
    tag = {"top": "w:top", "bottom": "w:bottom", "left": "w:left", "right": "w:right"}[edge]
    old = borders.find(qn(tag))
    if old is not None:
        borders.remove(old)
    el = OxmlElement(tag)
    el.set(qn("w:val"), style)
    el.set(qn("w:sz"), str(size))
    el.set(qn("w:space"), str(space))
    el.set(qn("w:color"), str(color).lstrip("#").upper())
    borders.append(el)
    # tcBorders 자식 순서(top → left → bottom → right …) 유지
    order = {qn("w:" + x): i for i, x in enumerate(
        ("top", "left", "bottom", "right", "insideH", "insideV", "tl2br", "tr2bl"))}
    for child in sorted(list(borders), key=lambda e: order.get(e.tag, 99)):
        borders.remove(child)
        borders.append(child)


def _cell_text(cell, text, size=8.5, bold=False, color="222222", shade=None, center=False,
               line=1.15, space_after=0):
    """셀 내용 — 줄바꿈은 문단으로 나눠 정확히 제어한다."""
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Pt

    cell.text = ""
    parts = [p for p in str(text if text not in (None, "") else "-").split("\n")]
    for i, part in enumerate(parts):
        p = cell.paragraphs[0] if i == 0 else cell.add_paragraph()
        pf = p.paragraph_format
        pf.space_before = Pt(0)
        pf.space_after = Pt(space_after if i == len(parts) - 1 else 0)
        pf.line_spacing = line
        if center:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _run(p, part if part else " ", size, bold, color)
    if shade:
        _shade(cell, shade)


def _set_borders(table, spec):
    """표 테두리 — spec: {edge: (sz, color, val)}."""
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    tblpr = table._tbl.tblPr
    old = tblpr.find(qn("w:tblBorders"))
    if old is not None:
        tblpr.remove(old)
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement("w:" + edge)
        conf = spec.get(edge)
        if conf is None:
            el.set(qn("w:val"), "nil")
        else:
            sz, color, val = conf
            el.set(qn("w:val"), val)
            el.set(qn("w:sz"), str(sz))
            el.set(qn("w:space"), "0")
            el.set(qn("w:color"), str(color).lstrip("#").upper())
        borders.append(el)
    tblpr.insert_element_before(
        borders, "w:shd", "w:tblLayout", "w:tblCellMar", "w:tblLook",
        "w:tblCaption", "w:tblDescription", "w:tblPrChange",
    )


def _cell_margins(table, top=8, bottom=8, left=60, right=60):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    tblpr = table._tbl.tblPr
    old = tblpr.find(qn("w:tblCellMar"))
    if old is not None:
        tblpr.remove(old)
    mar = OxmlElement("w:tblCellMar")
    for name, val in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        el = OxmlElement("w:" + name)
        el.set(qn("w:w"), str(val))
        el.set(qn("w:type"), "dxa")
        mar.append(el)
    tblpr.insert_element_before(mar, "w:tblLook", "w:tblCaption", "w:tblDescription", "w:tblPrChange")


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


def _para_rule(paragraph, color, size=8):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    ppr = paragraph._p.get_or_add_pPr()
    old = ppr.find(qn("w:pBdr"))
    if old is not None:
        ppr.remove(old)
    pbdr = OxmlElement("w:pBdr")
    el = OxmlElement("w:bottom")
    el.set(qn("w:val"), "single")
    el.set(qn("w:sz"), str(size))
    el.set(qn("w:space"), "2")
    el.set(qn("w:color"), str(color).lstrip("#").upper())
    pbdr.append(el)
    ppr.insert_element_before(
        pbdr, "w:shd", "w:tabs", "w:suppressAutoHyphens", "w:kinsoku", "w:wordWrap",
        "w:overflowPunct", "w:topLinePunct", "w:autoSpaceDE", "w:autoSpaceDN", "w:bidi",
        "w:adjustRightInd", "w:snapToGrid", "w:spacing", "w:ind", "w:contextualSpacing",
        "w:mirrorIndents", "w:suppressOverlap", "w:jc", "w:textDirection",
        "w:textAlignment", "w:textboxTightWrap", "w:outlineLvl", "w:divId",
        "w:cnfStyle", "w:rPr", "w:sectPr", "w:pPrChange",
    )


def _gap(doc, pt=3.0):
    from docx.shared import Pt

    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = Pt(pt)
    r = p.add_run("")
    r.font.size = Pt(max(1, pt / 2.4))


def _docx_sizes(n_days):
    """일정 길이에 따른 글자 크기 단계 — 짧은 일정은 넉넉하게, 긴 일정은 촘촘하게."""
    return DOCX_TIERS[min(len(DOCX_TIERS) - 1, max(0, _tier_index(n_days)))]


DOCX_TIERS = [
    {"title": 16.5, "sub": 8.0, "body": 9.4, "day": 9.6, "small": 8.4,
     "hotel": 8.2, "head": 8.4, "date": 7.4, "pad": 84, "space": 1.30},
    {"title": 15.5, "sub": 7.6, "body": 8.8, "day": 9.0, "small": 7.9,
     "hotel": 7.7, "head": 8.0, "date": 7.0, "pad": 68, "space": 1.20},
    {"title": 15.0, "sub": 7.3, "body": 8.2, "day": 8.4, "small": 7.4,
     "hotel": 7.2, "head": 7.6, "date": 6.7, "pad": 52, "space": 1.12},
    {"title": 14.0, "sub": 7.0, "body": 7.6, "day": 7.8, "small": 6.9,
     "hotel": 6.7, "head": 7.2, "date": 6.3, "pad": 40, "space": 1.06},
    {"title": 13.0, "sub": 6.8, "body": 6.9, "day": 7.1, "small": 6.3,
     "hotel": 6.1, "head": 6.7, "date": 6.0, "pad": 30, "space": 1.00},
    {"title": 12.5, "sub": 6.6, "body": 6.4, "day": 6.6, "small": 6.0,
     "hotel": 5.8, "head": 6.4, "date": 5.8, "pad": 24, "space": 0.96},
    {"title": 12.0, "sub": 6.4, "body": 6.1, "day": 6.3, "small": 5.7,
     "hotel": 5.5, "head": 6.0, "date": 5.5, "pad": 18, "space": 0.93},
]


LINE_FACTOR = 1.34   # 맑은 고딕 한 줄 높이 ≈ 글자 크기 × 1.34


def _block_mm(text, width_mm, size, space, pad_mm=0.0):
    """글자 크기·폭으로 몇 줄이 되는지 보고 mm 높이를 어림한다."""
    if not text:
        return 0.0
    per_line = max(6.0, 2.0 * width_mm / (size * 0.355))  # 표시 폭 단위(한글=2)
    n = sum(max(1, math.ceil(_disp_len(x) / per_line)) for x in str(text).split("\n"))
    return n * size * 0.3528 * LINE_FACTOR * space + pad_mm


def _row_mm(d, S):
    """한 일차의 (주 행 + 숙박 행) 높이 어림 — 가장 높은 칸이 행을 정한다."""
    main = max(
        _block_mm(d["detail"], 100, S["body"], S["space"], 2.0),
        _block_mm(d["meals"], 40, S["small"], S["space"], 1.6),
        _block_mm(d["city"], 23, S["small"], S["space"], 1.6),
    )
    return main + max(4.8, _block_mm(d["hotel"], 96, S["hotel"], S["space"], 1.6))


def _est_height_mm(data, days, S):
    """A4 한 장(277mm)에 들어가는지 어림 — 글자 크기 단계 선택용."""
    usable = 188.0
    h = 0.0
    h += 1.6 + 3.0                                  # 브랜드 바 + 포인트 라인 + 여백
    h += _block_mm(_title(data, ""), usable - 14, S["title"], S["space"], 4.0)
    h += _block_mm(_s(data.get("subtitle")), usable - 14, S["sub"], S["space"], 1.5) + 1.0
    h += 7.0                                        # 상품 개요 머리
    for label, value, emph in _summary_rows(data):
        size = 9.6 if emph else S["body"]
        h += _block_mm(value, usable - 36, size, S["space"], 2.0) + 0.4
    h += 5.0 + 7.0 + 6.4                            # 간격 + 일정 머리 + 표 머리
    for d in days:
        h += _row_mm(d, S)
    h += _block_mm(_note(data), usable - 4, 7.0, S["space"], 1.5) + 5.0
    return h


def _pick_sizes(data, days_all, width_ok=262.0):
    """한 장에 들어가는 가장 넉넉한 단계를 고른다."""
    n = len(days_all)
    cap = _spot_cap(n)
    days = _day_rows(data, cap)
    for S in DOCX_TIERS:
        if _est_height_mm(data, days, S) <= width_ok:
            return S, cap
    return DOCX_TIERS[-1], cap


def _spot_cap(n_days):
    """일정이 길수록 하루 방문지 줄 수를 줄여 한 장에 담는다."""
    if n_days <= 8:
        return 6
    if n_days <= 10:
        return 4
    if n_days <= 12:
        return 3
    return 2


def _tier_index(n_days):
    return 0 if n_days <= 8 else (1 if n_days <= 10 else (2 if n_days <= 12 else 3))


def build_docx(data, brand_color="#5E2BB8", brand_name="패키지 일정표", accent_color=None):
    """A4 한 장에 맞춘 인쇄용 .docx 바이트."""
    from docx import Document
    from docx.enum.table import WD_ALIGN_VERTICAL, WD_ROW_HEIGHT_RULE
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Mm, Pt

    data = data or {}
    T = _theme(brand_color, accent_color)
    brand, accent = T["brand"], T["accent"]

    days_all = _day_rows(data, 6)
    S, cap = _pick_sizes(data, days_all)
    days = _day_rows(data, cap)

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
    normal.font.size = Pt(S["body"])
    rpr = normal.element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rfonts.set(qn(attr), FONT)
    npf = normal.paragraph_format
    npf.space_before = Pt(0)
    npf.space_after = Pt(0)
    npf.line_spacing = S["space"]

    usable = 188.0

    # ① 헤더 밴드 — 브랜드 컬러 바 + 포인트 라인
    band = doc.add_table(rows=2, cols=1)
    _fit_widths(band, [usable])
    _set_borders(band, {})
    _cell_margins(band, top=110, bottom=100, left=170, right=170)

    top = band.rows[0].cells[0]
    top.text = ""
    _shade(top, brand)
    p = top.paragraphs[0]
    p.paragraph_format.space_after = Pt(1.5)
    p.paragraph_format.line_spacing = 1.0
    p.paragraph_format.tab_stops.add_tab_stop(Mm(usable - 12), WD_TAB_ALIGNMENT.RIGHT)
    _run(p, _agency(data) or brand_name, S["sub"], True, "FFFFFF")
    meta = []
    if _s(data.get("code")):
        meta.append("상품코드 " + _s(data.get("code")))
    if _s(data.get("fetched_at")):
        meta.append(_s(data.get("fetched_at")) + " 조회")
    if meta:
        _run(p, "   " + " · ".join(meta), S["small"] - 0.6, False, T["on_band"])

    tp = top.add_paragraph()
    tp.paragraph_format.space_before = Pt(0)
    tp.paragraph_format.space_after = Pt(1.0)
    tp.paragraph_format.line_spacing = 1.05
    _run(tp, _title(data, brand_name), S["title"], True, "FFFFFF")

    subtitle = _s(data.get("subtitle"))
    if len(subtitle) > 150:
        subtitle = subtitle[:148] + "…"
    if subtitle:
        sp = top.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(0)
        sp.paragraph_format.line_spacing = 1.15
        _run(sp, subtitle, S["sub"], False, T["on_band"])

    bar = band.rows[1].cells[0]
    bar.text = ""
    _shade(bar, accent)
    bp = bar.paragraphs[0]
    bp.paragraph_format.space_before = Pt(0)
    bp.paragraph_format.space_after = Pt(0)
    bp.paragraph_format.line_spacing = Pt(1.4)
    _run(bp, "", 1, False, accent)
    band.rows[1].height = Mm(1.6)
    band.rows[1].height_rule = WD_ROW_HEIGHT_RULE.EXACTLY

    _gap(doc, 4.0)

    # ② 상품 개요 (2열 카드형)
    def section(doc, title, right=""):
        p = doc.add_paragraph()
        pf = p.paragraph_format
        pf.space_before = Pt(0)
        pf.space_after = Pt(2.0)
        pf.line_spacing = 1.0
        pf.tab_stops.add_tab_stop(Mm(usable), WD_TAB_ALIGNMENT.RIGHT)
        _run(p, title, S["day"], True, T["ink"])
        if right:
            _run(p, "\t" + right, S["small"] - 0.4, False, T["ink3"])
        _para_rule(p, brand, 10)
        return p

    cities = list(dict.fromkeys(c for c in (_s(x) for x in (data.get("cities") or [])) if c))
    section(doc, "상품 개요", " → ".join(cities)[:60])

    rows = _summary_rows(data)
    if rows:
        t = doc.add_table(rows=0, cols=2)
        _fit_widths(t, [30, 158])
        _set_borders(t, {
            "top": (6, T["line"], "single"), "bottom": (6, T["line"], "single"),
            "insideH": (4, T["hair"], "single"),
        })
        _cell_margins(t, top=S["pad"], bottom=S["pad"], left=80, right=80)
        for label, value, emph in rows:
            cells = t.add_row().cells
            cells[0].vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            cells[1].vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            _cell_text(cells[0], label, S["small"], True, brand, shade=T["tint"],
                       line=1.0)
            _cell_text(cells[1], value, 9.6 if emph else S["body"], emph,
                       brand if emph else T["ink2"], line=1.12)
        _fit_widths(t, [30, 158])

    _gap(doc, 5.0)

    # ③ 여행 일정 — 일차별 2행(주 행 + 숙박 행)
    section(doc, "여행 일정", _duration(days, data))

    # 짧은 일정은 남는 페이지 높이만큼 행을 넓혀 A4를 고르게 채운다
    # (254mm 를 목표로 두어 아래 20mm 남짓은 여유로 남긴다)
    est = _est_height_mm(data, days, S)
    table_est = sum(_row_mm(d, S) for d in days) or 1.0
    overhead = max(0.0, est - table_est)
    per_day = (254.0 - overhead) / max(1, len(days))
    main_h = min(42.0, max(0.0, per_day - 4.8)) if days else 0.0

    w = [17, 25, 102, 44]
    t2 = doc.add_table(rows=0, cols=4)
    _fit_widths(t2, w)
    _set_borders(t2, {
        "top": (6, T["frame"], "single"), "bottom": (6, T["frame"], "single"),
        "left": (6, T["frame"], "single"), "right": (6, T["frame"], "single"),
        "insideH": (4, T["line"], "single"), "insideV": (4, T["line"], "single"),
    })
    _cell_margins(t2, top=S["pad"], bottom=S["pad"], left=70, right=70)

    hdr = t2.add_row()
    hdr.height = Mm(6.2)
    hdr.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
    for i, head in enumerate(("일차", "도시 / 이동", "상세 일정", "식사")):
        c = hdr.cells[i]
        c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        _cell_text(c, head, S["head"], True, "FFFFFF", shade=brand, center=True, line=1.0)
    trpr = hdr._tr.get_or_add_trPr()
    el = OxmlElement("w:tblHeader")
    el.set(qn("w:val"), "true")
    trpr.append(el)

    for d in days:
        rm = t2.add_row()
        rh = t2.add_row()
        rm.height = Mm(main_h)
        rm.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
        rh.height = Mm(4.8)
        rh.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST

        # 세로 병합 뒤에 내용을 넣어 빈 문단이 끼지 않게 한다
        head_cell = rm.cells[0].merge(rh.cells[0])
        meal_cell = rm.cells[3].merge(rh.cells[3])

        # 주 행
        city_cell = rm.cells[1]
        detail_cell = rm.cells[2]
        city_cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        detail_cell.vertical_alignment = WD_ALIGN_VERTICAL.TOP
        meal_cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        head_cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        _shade(head_cell, T["soft"])
        _shade(meal_cell, T["soft"])
        _cell_text(head_cell, d["head"], S["day"], True, brand, center=True, line=1.05)
        if d["date"]:
            dp = head_cell.add_paragraph()
            dp.alignment = WD_ALIGN_PARAGRAPH.CENTER
            dp.paragraph_format.space_before = Pt(0.5)
            dp.paragraph_format.space_after = Pt(0)
            dp.paragraph_format.line_spacing = 1.0
            _run(dp, d["date"], S.get("date", S["small"] - 1.0), False, T["ink3"])
        _cell_text(city_cell, d["city"], S["small"], False, T["ink2"], center=True, line=1.1)
        _cell_text(detail_cell, d["detail"], S["body"], False, T["ink2"], line=S["space"])
        _cell_text(meal_cell, d["meals"] or "–", S["small"], False, T["ink3"], center=True, line=1.1)

        # 숙박 행 — 도시~상세 일정 칸에 🏨 숙박 | 호텔명
        hl = rh.cells[1]
        hv = rh.cells[2]
        _shade(hl, T["soft"])
        _shade(hv, T["soft"])
        hl.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        hv.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        _cell_text(hl, "🏨 숙박", S["hotel"] - 0.4, True, brand, center=True, line=1.0)
        _cell_text(hv, d["hotel"], S["hotel"], False, T["ink2"], line=1.05)
        # 숙박 행 윗변만 점선 (세로 병합된 일차·식사 칸은 전체 위쪽 변이라 건드리지 않는다)
        _cell_border(hv, "top", T["hair"], 4, "dotted")
        _cell_border(hl, "top", T["hair"], 4, "dotted")

    if not days:
        cells = t2.add_row().cells
        _cell_text(cells[0], "–", S["body"], False, T["ink2"], center=True, line=1.0)
        for i in (1, 2, 3):
            _cell_text(cells[i], "일차별 일정이 없습니다." if i == 2 else "", S["body"],
                       False, T["ink2"], line=1.0)

    _gap(doc, 4.0)

    # ④ 하단 안내
    fp = doc.add_paragraph()
    fp.paragraph_format.space_before = Pt(0)
    fp.paragraph_format.space_after = Pt(0)
    fp.paragraph_format.line_spacing = 1.0
    _run(fp, _note(data), 7, False, "8A8F9C")

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


# ---------------------------------------------------------------- 파일명
def _slug(data):
    return _s((data or {}).get("code")) or "package"


MAX_FILE_BYTES = 180_000  # 미니앱 백엔드 응답 한도(192KB) 안쪽으로 유지


def without_images(data):
    """사진 관련 키만 빈 값으로 (사진을 넣지 않으므로 사실상 그대로 돌려준다)."""
    sparse = dict(data or {})
    sparse["images"] = []
    sparse["spot_images"] = []
    return sparse


def xlsx_filename(data):
    return "패키지일정표_%s.xlsx" % _slug(data)


def docx_filename(data):
    return "패키지일정표_%s.docx" % _slug(data)
