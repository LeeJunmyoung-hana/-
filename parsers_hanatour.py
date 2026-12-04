"""하나투어 패키지 상품 파서.

상품 URL 의 pkgCd(상품코드)와 ptnCd(출발일 코드)로 하나투어 게이트웨이
(gw.hanatour.com)의 공개 B2C API 를 조회해 '아주 간단한 일정표' 데이터를 만든다.

- POST /package/pkg/api/common/pkgcomprod/getPkgProdInfo/v1.00     (상품/가격/항공)
- POST /package/pkg/api/common/pkgcomprod/getPkgProdItnrInfo/v1.00 (일차별 일정/호텔)
"""
import html
import re
import time

import requests

GW = "https://gw.hanatour.com"
INFO_PATH = "/package/pkg/api/common/pkgcomprod/getPkgProdInfo/v1.00"
ITNR_PATH = "/package/pkg/api/common/pkgcomprod/getPkgProdItnrInfo/v1.00"

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Linux; Android 13; SM-G991B) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/120.0.0.0 Mobile Safari/537.36"
    ),
    "Content-Type": "application/json",
    "Accept": "application/json, text/plain, */*",
    "Origin": "https://www.hanatour.com",
    "Referer": "https://www.hanatour.com/",
}

PKG_CODE_RE = re.compile(r"pkgCd=([A-Za-z0-9]+)", re.I)
PTN_CODE_RE = re.compile(r"ptnCd=([A-Za-z0-9]+)", re.I)

# 관광지 카드가 아니라 안내/정보 카드인 것을 걸러내는 표현
INFO_WORDS = (
    "정보", "안내", "유의", "주의", "절차", "서류", "준비물", "규정", "방법",
    "필수", "읽어", "연락처", "비상", "세관", "통관", "환전", "매너", "복장",
    "체크", "여행 전", "여행전", "출입국", "입국심사", "비자", "수화물",
    "알아두", "챙기", "설명", "소개", "꿀팁", "TIP", "tip", "필독", "참고",
    "라운지",
)

EMOJI_RE = re.compile("[\U0001F000-\U0001FAFF\u2600-\u27BF\u2B00-\u2BFF\uFE0F]")


def _ok_spot(name):
    """관광지 이름으로 쓸 만한 짧은 고유명사만 남긴다."""
    n = (name or "").strip()
    if not n or len(n) > 28:
        return False
    if any(w in n for w in INFO_WORDS):
        return False
    if re.search(r"[!！]", n):
        return False
    if any(ch in n for ch in "『』「」\"“”"):
        return False
    if EMOJI_RE.search(n):
        return False
    if re.match(r"^(오늘의|TIP|tip|※|\*)\b", n):
        return False
    return True


def _soft_spot(name):
    """이모지만 붙은 관광지 이름(빈 날 보충용)."""
    n = EMOJI_RE.sub("", (name or "")).strip()
    if not n or len(n) > 24:
        return ""
    if any(w in n for w in INFO_WORDS):
        return ""
    if re.search(r"[!！]", n) or any(ch in n for ch in "『』「」\"“”"):
        return ""
    if re.match(r"^(오늘의|TIP|tip|※|\*)\b", n):
        return ""
    return n


def extract_codes(url):
    """상품 URL 에서 pkgCd / ptnCd 를 뽑는다."""
    pkg = None
    ptn = None
    m = PKG_CODE_RE.search(url or "")
    if m:
        pkg = m.group(1)
    m = PTN_CODE_RE.search(url or "")
    if m:
        ptn = m.group(1)
    if not pkg:
        m = re.search(r"/pkg/([A-Z]{2,3}\d{6,}[A-Z0-9]+)", url or "")
        if m:
            pkg = m.group(1)
    return pkg, ptn


IMG_SRC_RE = re.compile(r"<img[^>]+src=[\"']([^\"']+)[\"']", re.I)
SKIP_IMG_WORDS = ("logo", "icon", "banner", "blank", "spacer", "loading", "btn_", "/common/")


def _img_srcs(html_text):
    """카드 HTML 안의 사진 주소 목록(로고·아이콘·gif 제외)."""
    out = []
    for u in IMG_SRC_RE.findall(html_text or ""):
        u = u.strip()
        low = u.lower()
        if not low.startswith("http"):
            continue
        if low.endswith((".gif", ".svg")):
            continue
        if any(w in low for w in SKIP_IMG_WORDS):
            continue
        if u not in out:
            out.append(u)
    return out


def _strip_tags(text):
    if not text:
        return ""
    text = re.sub(r"<br\s*/?>", " / ", text, flags=re.I)
    text = re.sub(r"<[^>]+>", " ", text)
    text = html.unescape(text)
    text = text.replace("\xa0", " ")
    text = re.sub(r"\s+", " ", text)
    return text.strip(" /·-")


def _won(n):
    try:
        n = int(n)
    except (TypeError, ValueError):
        return None
    return n if n > 0 else None


def _ymd(s):
    s = str(s or "")
    if len(s) < 8 or not s[:8].isdigit():
        return None
    return "%s.%s.%s" % (s[0:4], s[4:6], s[6:8])


def _hm(s):
    s = str(s or "").strip()
    if len(s) == 4 and s.isdigit():
        return "%s:%s" % (s[0:2], s[2:4])
    return s


def _apt_city(city_nm, apt_nm):
    """공항도시명이 '서울'처럼 넓게 잡혀 있으면 공항 이름의 첫 단어를 쓴다."""
    city_nm = (city_nm or "").strip()
    apt_nm = (apt_nm or "").strip()
    if city_nm in ("서울", "서울특별시") and apt_nm:
        return apt_nm.split()[0]
    return city_nm or (apt_nm.split()[0] if apt_nm else "")


def _post(path, payload, timeout):
    r = requests.post(GW + path, json=payload, headers=HEADERS, timeout=timeout)
    if r.status_code >= 400:
        msg = ""
        try:
            msg = ((r.json() or {}).get("data") or {}).get("message") or ""
        except Exception:
            msg = ""
        if "상품코드" in msg or "조회 결과가 없" in msg:
            raise ValueError("하나투어에 해당 상품코드가 없어요. 링크를 다시 확인해 주세요. (판매 종료 상품일 수 있어요)")
        raise ValueError("하나투어 상품 정보를 받지 못했어요. (HTTP %d)" % r.status_code)
    return r.json()


def _clean_meal(text):
    text = _strip_tags(text)
    text = re.sub(r"\[[^\]]*\]", "", text).strip()
    return text


def parse(url, budget=8.0):
    """하나투어 상품을 조회해 표준 일정표 dict 로 돌려준다."""
    started = time.time()
    pkg, ptn = extract_codes(url)
    if not pkg:
        raise ValueError("하나투어 상품코드(pkgCd)를 URL에서 찾지 못했습니다.")

    timeout = max(2.0, min(6.0, budget - (time.time() - started)))
    info = _post(
        INFO_PATH,
        {"pkgCd": pkg, "inpPathCd": "DCM", "smplYn": "N", "coopYn": "N", "ptnCd": ptn or ""},
        timeout,
    ).get("data") or {}
    if not info.get("saleProdCd"):
        raise ValueError("하나투어에서 상품 정보를 받지 못했습니다. 판매가 끝난 상품일 수 있어요.")

    timeout = max(2.0, min(6.0, budget - (time.time() - started)))
    itnr = _post(ITNR_PATH, {"pkgCd": pkg, "ptnCd": ptn or ""}, timeout).get("data") or {}

    return build(info, itnr, pkg, ptn)


def build(info, itnr, pkg, ptn):
    days_cnt = info.get("trvlDayCnt") or len(itnr.get("schdInfoList") or [])
    nights = info.get("trvlNgtCnt")

    # ---- 가격 -------------------------------------------------------------
    adult_total = _won(info.get("adtTotlAmt"))
    adult_base = _won(info.get("adtAmt"))
    fuel = _won(info.get("fuelExchgAmt"))
    tax = _won(info.get("adtTaduAmt"))
    total = adult_total or adult_base
    note_parts = []
    if total and adult_base and total > adult_base:
        rest = total - adult_base
        if fuel and fuel <= rest:
            note_parts.append("유류할증료 %s원" % format(fuel, ","))
            rest -= fuel
        if tax and tax <= rest:
            note_parts.append("제세공과금 %s원" % format(tax, ","))
            rest -= tax
        if rest > 0:
            note_parts.append("기타 %s원" % format(rest, ","))
    price = {
        "adult": total,
        "base": adult_base,
        "fuel": fuel,
        "tax": tax,
        "note": (", ".join(note_parts) + " 포함") if note_parts else None,
        "dep_date": _ymd(info.get("depDay")),
        "return_date": _ymd(info.get("arrDay")),
        "child": _won(info.get("chdTotlAmt")) or _won(info.get("chdAmt")),
        "infant": _won(info.get("infTotlAmt")) or _won(info.get("infAmt")),
    }

    # ---- 항공 -------------------------------------------------------------
    segments = []
    for seg in info.get("pkgAirSeqList") or []:
        segments.append(
            {
                "schdSeq": seg.get("schdSeq"),
                "airline": seg.get("airlNm") or "",
                "flight": "%s%s" % (seg.get("airlCd") or "", seg.get("flgtNm") or ""),
                "from": _apt_city(seg.get("depAptCityNm"), seg.get("depAptNm")),
                "from_apt": seg.get("depAptNm") or "",
                "to": _apt_city(seg.get("arrAptCityNm"), seg.get("arrAptNm")),
                "to_apt": seg.get("arrAptNm") or "",
                "dep_time": _hm(seg.get("depHm")),
                "arr_time": _hm(seg.get("arrHm")),
            }
        )

    # 같은 출발일(구간) 묶음 = 가는편 / 오는편
    groups = []
    for seg in segments:
        key = seg.get("schdSeq")
        if groups and groups[-1]["key"] == key:
            groups[-1]["segs"].append(seg)
        else:
            groups.append({"key": key, "segs": [seg]})

    flights = []
    for gi, g in enumerate(groups):
        segs = g["segs"]
        flights.append(
            {
                "airline": segs[0]["airline"],
                "flight": " / ".join(s["flight"] for s in segs if s["flight"]),
                "from": segs[0]["from"],
                "from_apt": segs[0]["from_apt"],
                "to": segs[-1]["to"],
                "to_apt": segs[-1]["to_apt"],
                "dep_time": segs[0]["dep_time"],
                "arr_time": segs[-1]["arr_time"],
                "stops": max(0, len(segs) - 1),
                "dep_date": None,
                "arr_date": None,
            }
        )

    dep_date = _ymd(info.get("depDay"))
    arr_date = _ymd(info.get("arrDay"))
    if flights:
        flights[0]["dep_date"] = dep_date
        flights[0]["arr_date"] = dep_date
        if len(flights) > 1:
            flights[-1]["dep_date"] = arr_date
            flights[-1]["arr_date"] = arr_date
    elif groups:
        pass

    # ---- 태그 -------------------------------------------------------------
    tags = []
    shop_cnt = info.get("shpnCntrVistCnt")
    if shop_cnt in (0, "0", None, ""):
        tags.append("노쇼핑")
    else:
        try:
            tags.append("쇼핑 %d회" % int(shop_cnt))
        except (TypeError, ValueError):
            pass
    if info.get("noptYn") == "N":
        tags.append("노옵션")
    elif info.get("noptYn") == "Y":
        tags.append("선택관광 있음")
    for key in ("brndNm", "thmNm"):
        v = (info.get(key) or "").strip()
        if v and v != "브랜드미적용" and v != "관광":
            tags.append(v)
    for h in re.findall(r"#([^\s#]+)", info.get("saleProdNm") or ""):
        tags.append(h)

    uniq = []
    for t in tags:
        t = t.strip()
        if not t:
            continue
        if any(t.lower() == u.lower() for u in uniq):
            continue
        if any(t != u and (t in u or u in t) for u in uniq):
            continue
        uniq.append(t)
    tags = uniq[:8]

    # ---- 포함 / 불포함 ----------------------------------------------------
    incl, excl = [], []
    for row in info.get("trvlExpnInclList") or []:
        txt = _strip_tags(row.get("trvlExpnDesc") or "")
        if txt and txt not in incl:
            incl.append(txt)
    for row in info.get("trvlExpnNoneInclList") or []:
        txt = _strip_tags(row.get("trvlExpnDesc") or "")
        if txt and txt not in excl:
            excl.append(txt)

    # ---- 일차별 일정 ------------------------------------------------------
    schd = itnr.get("schdInfoList") or []
    day_list = []
    spot_images = []  # 일차별 관광지 사진 (인쇄용)
    prev_city = ""
    for d in schd:
        hotels, seen = [], set()
        hotel_fixed = False
        for h in d.get("htlInfoList") or []:
            nm = (h.get("htlKoNm") or "").strip()
            if h.get("htlFixYn") == "Y":
                hotel_fixed = True
            if not nm or nm in seen:
                continue
            seen.add(nm)
            hotels.append({"name": nm, "grade": (h.get("htlGradCd") or "").strip()})

        meals = {}
        spots, soft, moves, notes = [], [], [], []
        city = None

        for it in d.get("schdMainInfoList") or []:
            cat = it.get("schdCatgCd")
            if cat == "004":  # 식사
                slot = (it.get("dtlMealDvNm") or "")[:2]
                if slot in ("조식", "중식", "석식"):
                    val = _strip_tags(it.get("mealCont") or "")
                    kind = _clean_meal(it.get("mealTypeNm") or "")
                    if val and kind and kind not in val:
                        val = "%s (%s)" % (val, kind)
                    meals[slot] = val or kind or "-"
            elif cat == "001":  # 관광지 카드
                nm = _strip_tags(it.get("cardNm") or "")
                if not nm:
                    continue
                if _ok_spot(nm):
                    spots.append(nm)
                    if len(spot_images) < 12:
                        for u in _img_srcs(it.get("cardCntntPc"))[:1]:
                            spot_images.append({"day": d.get("schdDay"), "name": nm, "url": u})
                else:
                    s2 = _soft_spot(nm)
                    if s2:
                        soft.append(s2)
            elif cat == "002":  # 도시간 이동
                a = (it.get("depCityNm") or "").strip()
                b = (it.get("arriveCityNm") or "").strip()
                way = (it.get("trfcMensNm") or "").strip()
                if a and b:
                    moves.append({"from": a, "to": b, "by": way})
                    city = b
                elif b:
                    city = b
                elif a and not city:
                    city = a
            elif cat == "099":  # 텍스트 메모
                txt = _strip_tags(it.get("memoTitlNm") or "")
                if txt and len(txt) <= 30:
                    notes.append(txt)

        if not city:
            city = prev_city or (flights[0]["from"] if flights else "")
        prev_city = city

        if not spots and soft:
            spots = soft[:3]

        day_list.append(
            {
                "day": d.get("schdDay"),
                "date": _ymd(d.get("strtDt")),
                "dow": d.get("strDow") or "",
                "city": city or "",
                "spots": spots[:7],
                "meals": meals,
                "hotels": hotels,
                "hotel_note": ("예정 호텔" if (hotels and not hotel_fixed) else ""),
                "moves": moves,
                "notes": notes[:3],
            }
        )

    cities = []
    for d in day_list:
        c = d.get("city")
        if c and (not cities or cities[-1] != c):
            cities.append(c)

    meeting = _strip_tags((itnr.get("meetInfoBcVo") or {}).get("fstMeetCont") or "")
    meeting_dt = None
    mvo = itnr.get("meetInfoBcVo") or {}
    if mvo.get("sndgMeetDt"):
        meeting_dt = "%s %s" % (_ymd(mvo.get("sndgMeetDt")), _hm(mvo.get("sndgMeetTm")))

    title = _strip_tags(info.get("saleProdNm") or "")
    title_main = re.split(r"\s+#", title)[0].strip() or title

    # ---- 사진 (인쇄용) -----------------------------------------------------
    # 상품 대표 이미지 → 없으면 일차별 관광지 사진 순서로 최대 3장.
    images = []
    seen_urls = set()
    for row in info.get("rppdCntntInfoList") or []:
        u = (row.get("rprsProdCntntUrlAdrs") or "").strip()
        low = u.lower()
        if not low.startswith("http") or u in seen_urls:
            continue
        if low.endswith((".gif", ".svg")):
            continue
        seen_urls.add(u)
        images.append({"url": u, "caption": _strip_tags(row.get("rprsProdCntntNm") or "")})
        if len(images) >= 3:
            break
    if not images:
        for s in spot_images:
            if s["url"] in seen_urls:
                continue
            seen_urls.add(s["url"])
            images.append({"url": s["url"], "caption": s.get("name") or ""})
            if len(images) >= 3:
                break

    return {
        "source": "hanatour",
        "source_name": "하나투어",
        "url": "https://www.hanatour.com/trp/pkg/CHPC0PKG0200M200?pkgCd=%s%s"
        % (pkg, ("&ptnCd=" + ptn) if ptn else ""),
        "code": pkg,
        "title": _strip_tags(info.get("saleProdNm") or ""),
        "title_main": title_main,
        "subtitle": _strip_tags(info.get("prodSbttNm") or ""),
        "days": days_cnt,
        "nights": nights,
        "duration_text": ("%s박 %s일" % (nights, days_cnt))
        if nights is not None and days_cnt
        else ("%s일" % days_cnt if days_cnt else ""),
        "cities": cities,
        "tags": tags,
        "price": price,
        "flights": flights,
        "included": incl[:12],
        "excluded": excl[:8],
        "meeting": meeting,
        "meeting_dt": meeting_dt,
        "min_dep": info.get("minDepNop"),
        "itinerary": day_list,
        "images": images,
        "spot_images": spot_images[:12],
        "fetched_note": None,
    }
