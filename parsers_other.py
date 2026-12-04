"""하나투어 외 여행사(모두투어·노랑풍선·교원투어·참좋은여행) 파서와 범용 폴백."""
import base64
import html
import json
import re
import time

import requests

BROWSER_UA = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
)
MOBILE_UA = (
    "Mozilla/5.0 (Linux; Android 13; SM-G991B) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/120.0.0.0 Mobile Safari/537.36"
)

INFO_WORDS = (
    "정보", "안내", "유의", "주의", "절차", "서류", "준비물", "규정", "방법",
    "필수", "읽어", "연락처", "비상", "세관", "통관", "환전", "매너", "복장",
    "체크", "여행 전", "여행전", "출입국", "입국심사", "비자", "수화물",
    "알아두", "챙기", "설명", "소개", "꿀팁", "필독", "참고", "라운지",
)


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
        n = int(float(n))
    except (TypeError, ValueError):
        return None
    return n if n > 0 else None


def _is_info(text):
    return any(w in (text or "") for w in INFO_WORDS)


def _clean_spot(name, limit=34):
    name = _strip_tags(name)
    name = re.sub(r"^[▶•·\-\s]+", "", name)
    name = name.strip()
    if not name or len(name) > limit * 2:
        return ""
    return name


IMG_SRC_RE = re.compile(r"<img[^>]+(?:src|data-src|data-original)=[\"']([^\"']+)[\"']", re.I)
SKIP_IMG_WORDS = ("logo", "icon", "banner", "blank", "spacer", "loading", "/common/", "btn_")


def _images_from_html(text, limit=3):
    """페이지 HTML 의 og:image → 본문 사진 순으로 최대 limit 장."""
    out, seen = [], set()
    bad_hosts = ("facebook.com", "acecounter", "doubleclick", "google-analytics", "googletagmanager", "ad.naver.com")
    img_ext = re.compile(r"\.(?:jpe?g|png|webp)(?:\?|$)", re.I)

    def add(u, cap="", trusted=False):
        u = _strip_tags(u)
        low = u.lower()
        if not low.startswith("http") or u in seen:
            return
        if low.endswith((".gif", ".svg")):
            return
        if any(h in low for h in bad_hosts):
            return
        if any(w in low for w in SKIP_IMG_WORDS):
            return
        if not trusted and not img_ext.search(low):
            return
        seen.add(u)
        out.append({"url": u, "caption": cap})

    body = text or ""
    m = re.search(r'property=["\']og:image["\']\s+content=["\']([^"\']+)["\']', body, re.I)
    if not m:
        m = re.search(
            r'content=["\']([^"\']+)["\'][^>]*property=["\']og:image["\']', body, re.I
        )
    if m:
        add(m.group(1), trusted=True)
    for u in IMG_SRC_RE.findall(body):
        if len(out) >= limit:
            break
        add(u)
    return out[:limit]


def _fmt_date(iso):
    iso = str(iso or "")
    m = re.match(r"(\d{4})-(\d{2})-(\d{2})", iso)
    if m:
        return "%s.%s.%s" % m.groups()
    m = re.match(r"(\d{4})(\d{2})(\d{2})", iso)
    if m:
        return "%s.%s.%s" % m.groups()
    return None


def _hm(t):
    t = str(t or "").strip()
    if len(t) == 4 and t.isdigit():
        return "%s:%s" % (t[0:2], t[2:4])
    if len(t) == 6 and t.isdigit():
        return "%s:%s" % (t[0:2], t[2:4])
    m = re.search(r"(\d{2})(\d{2})(\d{2})$", t)
    if m:
        return "%s:%s" % (m.group(1), m.group(2))
    return t


def _common(source, name, url, code):
    return {
        "source": source,
        "source_name": name,
        "url": url,
        "code": code,
        "title": "",
        "subtitle": "",
        "days": None,
        "nights": None,
        "duration_text": "",
        "cities": [],
        "tags": [],
        "price": {"adult": None, "base": None, "fuel": None, "tax": None, "note": None, "dep_date": None},
        "flights": [],
        "included": [],
        "excluded": [],
        "meeting": "",
        "meeting_dt": None,
        "min_dep": None,
        "itinerary": [],
        "images": [],
        "spot_images": [],
        "fetched_note": None,
    }


# ---------------------------------------------------------------- 모두투어
_MODE_CACHE = {"at": 0.0, "header": None}
_MODE_FILE = "modetour_mode.json"


def _mode_cache_path():
    import os

    base = os.environ.get("DATA_DIR")
    if not base:
        return None
    return os.path.join(base, _MODE_FILE)


def _modetour_header():
    import os

    now = time.time()
    if _MODE_CACHE["header"] and now - _MODE_CACHE["at"] < 1800:
        return _MODE_CACHE["header"]

    path = _mode_cache_path()
    try:
        if path and os.path.exists(path) and now - os.path.getmtime(path) < 1800:
            with open(path, encoding="utf-8") as f:
                header = json.load(f).get("header")
            if header:
                _MODE_CACHE.update({"at": now, "header": header})
                return header
    except Exception:
        pass
    r = requests.get(
        "https://www.modetour.com/api/website/mode-header",
        params={"domain": "https://www.modetour.com/", "deviceType": "DVTPC"},
        headers={"User-Agent": BROWSER_UA, "Accept": "application/json"},
        timeout=5,
    )
    if "json" not in (r.headers.get("content-type") or ""):
        raise ValueError("모두투어가 잠시 접속을 제한하고 있어요(대기열). 잠시 후 다시 시도해 주세요.")
    r.raise_for_status()
    mode = (r.json() or {}).get("result") or {}
    if not mode.get("apiKey"):
        raise ValueError("모두투어 상품 조회 준비에 실패했어요. 잠시 후 다시 시도해 주세요.")
    payload = {
        "WebSiteNo": mode.get("webSiteNo"),
        "CompanyNo": mode.get("companyNo"),
        "DeviceType": mode.get("deviceType") or "DVTPC",
        "ApiKey": mode.get("apiKey"),
    }
    header = base64.b64encode(json.dumps(payload, separators=(",", ":")).encode()).decode()
    _MODE_CACHE.update({"at": now, "header": header})
    try:
        if path:
            with open(path, "w", encoding="utf-8") as f:
                json.dump({"header": header, "at": now}, f)
    except Exception:
        pass
    return header


def _modetour_get(path, params, timeout):
    headers = {
        "User-Agent": BROWSER_UA,
        "Accept": "application/json",
        "modewebapireqheader": _modetour_header(),
        "Origin": "https://www.modetour.com",
        "Referer": "https://www.modetour.com/",
    }
    r = requests.get("https://b2c-api.modetour.com" + path, params=params, headers=headers, timeout=timeout)
    if r.status_code == 401:
        raise ValueError("모두투어가 API 응답을 거절했습니다(헤더 만료). 잠시 후 다시 시도해 주세요.")
    r.raise_for_status()
    return r.json()


def parse_modetour(url, budget=8.0):
    started = time.time()
    m = re.search(r"[?&]PNum=(\d+)", url) or re.search(r"/package/(\d+)", url)
    if not m:
        raise ValueError("모두투어 상품번호(PNum)를 URL에서 찾지 못했습니다.")
    no = m.group(1)
    data = _common("modetour", "모두투어", "https://www.modetour.com/package?PNum=%s" % no, no)

    det = (_modetour_get(
        "/Package/GetProductDetailInfo", {"productNo": no}, max(2.0, budget - (time.time() - started))
    ).get("result") or {})
    if not det.get("productName"):
        raise ValueError("모두투어에서 상품 정보를 받지 못했습니다.")

    data["title"] = _strip_tags(det.get("productName"))
    data["days"] = det.get("daysNumber")
    data["nights"] = det.get("nightNumber")
    data["duration_text"] = det.get("travelPeriod") or (
        "%s박 %s일" % (det.get("nightNumber"), det.get("daysNumber"))
        if det.get("nightNumber") is not None and det.get("daysNumber")
        else ""
    )
    total = _won(det.get("sellingPriceAdultTotalAmount")) or _won(det.get("sellingPriceAdult"))
    base = _won(det.get("productPriceAdult")) or _won(det.get("sellingPriceAdult"))
    fuel = _won(det.get("fuelSurchargeFeeAdult"))
    tax = _won(det.get("publicFacilitiesTaxAdult"))
    parts = []
    if fuel:
        parts.append("유류할증료 %s원" % format(fuel, ","))
    if tax:
        parts.append("제세공과금 %s원" % format(tax, ","))
    data["price"] = {
        "adult": total,
        "base": base,
        "fuel": fuel,
        "tax": tax,
        "note": (", ".join(parts) + " 포함") if parts else None,
        "dep_date": _fmt_date(det.get("departureDate")),
        "return_date": _fmt_date(det.get("arrivalDate")),
        "child": _won(det.get("sellingPriceKidNTotalAmount")),
        "infant": _won(det.get("sellingPriceToddlerTotalAmount")),
    }

    flights = []
    if det.get("departureFlight"):
        flights.append(
            {
                "airline": det.get("departureAirlineName") or det.get("transportName") or "",
                "flight": det.get("departureFlight") or "",
                "from": det.get("koreanDepartureCityName") or det.get("departureCityName") or "",
                "from_apt": det.get("departureAirportName") or "",
                "to": det.get("koreanArrivalCityName") or det.get("arrivalCityName") or "",
                "to_apt": "",
                "dep_time": _hm(det.get("departureTime")),
                "arr_time": _hm(det.get("localArrivalTime")),
                "dep_date": _fmt_date(det.get("departureDate")),
                "arr_date": _fmt_date(det.get("departureFlightArrivalDate")) or _fmt_date(det.get("departureDate")),
            }
        )
    if det.get("arrivalFlight"):
        flights.append(
            {
                "airline": det.get("arrivalAirlineName") or det.get("transportName") or "",
                "flight": det.get("arrivalFlight") or "",
                "from": det.get("koreanArrivalCityName") or det.get("arrivalCityName") or "",
                "from_apt": "",
                "to": det.get("koreanDepartureCityName") or det.get("departureCityName") or "",
                "to_apt": "",
                "dep_time": _hm(det.get("localDepartureTime")),
                "arr_time": _hm(det.get("arrivalTime")),
                "dep_date": _fmt_date(det.get("returnToHomelandFlightDepartureDate")) or _fmt_date(det.get("arrivalDate")),
                "arr_date": _fmt_date(det.get("arrivalDate")),
            }
        )
    data["flights"] = flights

    # 대표 이미지 (관광지 사진 최대 3장 — 인쇄용)
    imgs, seen = [], set()
    for row in det.get("representativeProduct") or []:
        u = _strip_tags(row.get("url") or "")
        low = u.lower()
        if not low.startswith("http") or u in seen:
            continue
        if low.endswith((".gif", ".svg")):
            continue
        seen.add(u)
        imgs.append({"url": u, "caption": _strip_tags(row.get("placeName") or "")})
        if len(imgs) >= 3:
            break
    data["images"] = imgs

    tags = []
    try:
        st = int(det.get("shoppingTimes") or 0)
        tags.append("노쇼핑" if st == 0 else "쇼핑 %d회" % st)
    except (TypeError, ValueError):
        pass
    if det.get("optionalTourOrNot") in ("N", False):
        tags.append("노옵션")
    elif det.get("optionalTourOrNot") in ("Y", True):
        tags.append("선택관광 있음")
    if det.get("groupClassification"):
        tags.append(str(det["groupClassification"]))
    for h in re.findall(r"#([^\s#]+)", data["title"]):
        tags.append(h)
    uniq = []
    for t in tags:
        if t and not any(t.lower() == u.lower() for u in uniq):
            uniq.append(t)
    data["tags"] = uniq[:8]
    data["included"] = [
        _strip_tags(x) for x in re.split(r"[\r\n]+", det.get("includedNote") or "") if _strip_tags(x)
    ][:12]
    data["excluded"] = [
        _strip_tags(x) for x in re.split(r"[\r\n]+", det.get("unincludedNote") or "") if _strip_tags(x)
    ][:8]
    data["meeting"] = _strip_tags(det.get("meetingInfo") or det.get("meetingPlace2") or "")
    data["meeting_dt"] = _strip_tags(det.get("meetingTime") or "") or None
    data["min_dep"] = det.get("minimumDepartureNumberOfPeople")

    sched = (_modetour_get(
        "/Package/GetScheduleList", {"productNo": no}, max(2.0, budget - (time.time() - started))
    ).get("result") or {}).get("scheduleItemList") or []

    days = []
    for idx, it in enumerate(sched, start=1):
        cities = [c for c in (it.get("placeHeader") or []) if c]
        spots, meals = [], {}
        for a in it.get("ortherActions") or []:
            svc = a.get("itiServiceName") or ""
            if "관광" in svc:
                nm = _clean_spot(a.get("placeNameK") or a.get("itiPlaceName") or "")
                if nm and not _is_info(nm):
                    spots.append(nm)
        for mp in it.get("listMealPlace") or []:
            slot = (mp.get("itiServiceName") or "").strip()
            if slot in ("조식", "중식", "석식"):
                meals[slot] = _strip_tags(mp.get("itiSummaryDes") or "") or "-"
        hotels = []
        for hp in it.get("listHotelPlace") or []:
            nm = _strip_tags(hp.get("itiPlaceName") or hp.get("placeNameK") or "")
            if nm and "기내" not in nm and nm not in hotels:
                hotels.append(nm)
        days.append(
            {
                "day": idx,
                "date": _fmt_date(it.get("date")),
                "dow": "",
                "city": cities[-1] if cities else (days[-1]["city"] if days else ""),
                "spots": spots[:7],
                "meals": meals,
                "hotels": [{"name": h, "grade": ""} for h in hotels[:2]],
                "moves": [],
                "notes": ([c for c in cities] if len(cities) > 1 else [])[:3],
                "hotel_note": _strip_tags(it.get("scheduleHotel") or "") if not hotels else "",
            }
        )
        if len(cities) > 1:
            days[-1]["moves"] = [{"from": cities[0], "to": cities[-1], "by": ""}]
    data["itinerary"] = days

    cities = []
    for d in days:
        for c in ([d["city"]] if d["city"] else []):
            if not cities or cities[-1] != c:
                cities.append(c)
    data["cities"] = cities

    # 걸러진 값 정리
    data["included"] = [x for x in data["included"] if len(x) <= 40]
    data["excluded"] = [x for x in data["excluded"] if len(x) <= 40]
    return data


# --------------------------------------------------------------- 노랑풍선
def parse_ybtour(url, budget=8.0):
    started = time.time()
    m = re.search(r"[?&]goodsCd=([A-Za-z0-9]+)", url) or re.search(r"/([A-Z]{2,4}\d{4,})", url)
    if not m:
        raise ValueError("노랑풍선 상품코드(goodsCd)를 URL에서 찾지 못했습니다.")
    goods = m.group(1)
    data = _common(
        "ybtour", "노랑풍선", "https://prdt.ybtour.co.kr/product/detailPackage?goodsCd=%s" % goods, goods
    )

    page = requests.get(
        "https://prdt.ybtour.co.kr/product/detailPackage",
        params={"goodsCd": goods},
        headers={"User-Agent": BROWSER_UA, "Accept-Language": "ko"},
        timeout=max(2.0, budget - (time.time() - started)),
    )
    page.raise_for_status()
    mm = re.search(r'id="__NEXT_DATA__" type="application/json">(.*?)</script>', page.text, re.S)
    if not mm:
        raise ValueError("노랑풍선 상품 페이지 구조를 읽지 못했습니다.")
    props = json.loads(mm.group(1))["props"]["pageProps"]
    ev = props.get("eventDetail") or {}
    gd = props.get("goodsDetail") or {}
    if not gd.get("goodsCd"):
        raise ValueError("노랑풍선에서 상품 정보를 받지 못했습니다.")
    ev_cd = (props.get("query") or {}).get("evCd") or ev.get("evCd")

    data["title"] = _strip_tags(gd.get("goodsNm") or ev.get("evNm") or "")
    data["subtitle"] = _strip_tags(gd.get("goodsContents") or "")[:200]
    data["days"] = ev.get("dayCnt") or None
    stay = ev.get("dayStayInfo") or ""
    data["duration_text"] = stay
    if stay:
        mm2 = re.search(r"(\d+)\s*박\s*(\d+)\s*일", stay)
        if mm2:
            data["nights"] = int(mm2.group(1))
            data["days"] = data["days"] or int(mm2.group(2))

    price_info = {}
    if ev_cd:
        try:
            price_info = (
                requests.get(
                    "https://papi.ybtour.co.kr/pkg/event/%s/price" % ev_cd,
                    headers={"User-Agent": BROWSER_UA, "Accept": "application/json"},
                    timeout=max(2.0, min(5.0, budget - (time.time() - started))),
                ).json()
                or {}
            ).get("body") or {}
        except Exception:
            price_info = {}
    adt = _won(price_info.get("adtPrice")) or _won(gd.get("minPrice"))
    fuel = _won(price_info.get("bafAdtCost"))
    tax = _won(price_info.get("airTaxAdtCost"))
    total = (adt or 0) + (fuel or 0) + (tax or 0) if adt else adt
    parts = []
    if fuel:
        parts.append("유류할증료 %s원" % format(fuel, ","))
    if tax:
        parts.append("제세공과금 %s원" % format(tax, ","))
    data["price"] = {
        "adult": total,
        "base": adt,
        "fuel": fuel,
        "tax": tax,
        "note": (", ".join(parts) + " 포함") if parts else None,
        "dep_date": _fmt_date(ev.get("evStartDt")),
        "return_date": _fmt_date(ev.get("evArriveDt")),
        "child": _won(price_info.get("chdPrice")),
        "infant": _won(price_info.get("infPrice")),
    }

    if ev.get("outFlightNm"):
        data["flights"].append(
            {
                "airline": ev.get("outAirNm") or ev.get("trCompanyNm") or "",
                "flight": ev.get("outFlightNm"),
                "from": ev.get("outDepartCityNm") or "",
                "from_apt": "",
                "to": ev.get("outArrvCityNm") or "",
                "to_apt": "",
                "dep_time": _hm(ev.get("outDeprtTm")),
                "arr_time": _hm(ev.get("outArrvTm")),
                "dep_date": _fmt_date(ev.get("evStartDt")),
                "arr_date": _fmt_date(ev.get("evStartDt")),
            }
        )
    if ev.get("inFlightNm"):
        data["flights"].append(
            {
                "airline": ev.get("inAirNm") or ev.get("trCompanyNm") or "",
                "flight": ev.get("inFlightNm"),
                "from": ev.get("inDepartCityNm") or "",
                "from_apt": "",
                "to": ev.get("inArrvCityNm") or "",
                "to_apt": "",
                "dep_time": _hm(ev.get("inDeprtTm")),
                "arr_time": _hm(ev.get("inArrvTm")),
                "dep_date": _fmt_date(ev.get("evArriveDt")),
                "arr_date": _fmt_date(ev.get("evArriveDt")),
            }
        )

    tags = []
    try:
        sc = int(ev.get("shopCnt") or 0)
        tags.append("노쇼핑" if sc == 0 else "쇼핑 %d회" % sc)
    except (TypeError, ValueError):
        pass
    if (ev.get("simpleScheYn") or "N") == "Y":
        tags.append("자유일정 포함")
    if ev.get("guideExpAmt"):
        tags.append("가이드경비 %s %s" % (ev.get("expCurrCd") or "", ev.get("guideExpAmt")))
    for h in re.findall(r"#([^\s#]+)", data["title"]):
        tags.append(h)
    uniq = []
    for t in tags:
        if t and not any(t.lower() == u.lower() for u in uniq):
            uniq.append(t)
    data["tags"] = uniq[:8]
    data["included"] = [x for x in re.split(r"[\r\n]+", (props.get("eventDetail") or {}).get("webGuidConfYn") and "" or "") if x]
    data["meeting"] = _strip_tags(ev.get("meetAirNote") or "")
    data["min_dep"] = ev.get("minCnt")

    # 일차별 일정
    days = []
    if ev_cd:
        try:
            sched = (
                requests.get(
                    "https://papi.ybtour.co.kr/pkg/event-schedule/%s/%s" % (ev_cd, goods),
                    headers={"User-Agent": BROWSER_UA, "Accept": "application/json"},
                    timeout=max(2.0, min(5.0, budget - (time.time() - started))),
                ).json()
                or {}
            ).get("body") or {}
        except Exception:
            sched = {}
        rows = sched.get("scheduleDetail") or []
        tms = sched.get("scheduleDetailTm") or []
        by_day = {}
        for t in tms:
            by_day.setdefault(t.get("dayNo"), []).append(t)
        for i, row in enumerate(rows, start=1):
            day_no = row.get("dayNo") or i
            items = by_day.get(day_no, [])
            spots, notes = [], []
            city = ""
            for t in items:
                title = _strip_tags(t.get("tmTitle") or "")
                title = re.sub(r"^[▶•·\-\s]+", "", title).strip()
                if t.get("cityNm") and not city:
                    city = t["cityNm"]
                if not title:
                    continue
                if re.search(
                    r"(미팅|출발|도착|이동|휴식|귀환|투숙|공항|체크아웃|쇼핑|조식|중식|석식|자유시간|선택 일정)",
                    title,
                ):
                    if len(title) <= 22:
                        notes.append(title)
                    continue
                if _is_info(title):
                    continue
                title = re.sub(r"\s*관광\s*$", "", title)
                spots.append(_clean_spot(title, 32))
            hotel = _strip_tags(row.get("accommNm") or "")
            days.append(
                {
                    "day": day_no,
                    "date": _fmt_date((items[0].get("evStartDt") if items else None)),
                    "dow": "",
                    "city": city or (days[-1]["city"] if days else ""),
                    "spots": [s for s in spots if s][:7],
                    "meals": {},
                    "hotels": [{"name": hotel, "grade": ""}] if hotel else [],
                    "moves": [],
                    "notes": notes[:3],
                }
            )
    # 날짜 보정: 출발일 + (day-1)
    dep = data["price"]["dep_date"]
    if dep:
        try:
            import datetime

            y, mo, d = [int(x) for x in dep.split(".")]
            base = datetime.date(y, mo, d)
            for row in days:
                row["date"] = (base + datetime.timedelta(days=row["day"] - 1)).strftime("%Y.%m.%d")
        except Exception:
            pass
    data["itinerary"] = days
    cities = []
    for d in days:
        if d["city"] and (not cities or cities[-1] != d["city"]):
            cities.append(d["city"])
    data["cities"] = cities

    # 대표 이미지 (최대 3장 — 인쇄용, 630×410 썸네일)
    imgs, seen = [], set()
    for row in props.get("goodsImage") or []:
        u = _strip_tags(row.get("imageThum4") or row.get("imageThum3") or "")
        low = u.lower()
        if not low.startswith("http") or u in seen:
            continue
        seen.add(u)
        imgs.append({"url": u, "caption": _strip_tags(row.get("imageNm") or "")})
        if len(imgs) >= 3:
            break
    data["images"] = imgs
    return data


# --------------------------------------------------------------- 교원투어
def parse_kyowontour(url, budget=8.0):
    started = time.time()
    m = re.search(r"[?&]tourCode=([A-Za-z0-9]+)", url)
    if not m:
        raise ValueError("교원투어 상품코드(tourCode)를 URL에서 찾지 못했습니다.")
    tour_code = m.group(1)
    detail_url = "https://www.kyowontour.com/goods/goodsEventDetail?tourCode=%s" % tour_code
    data = _common("kyowontour", "교원투어", detail_url, tour_code)

    page = requests.get(
        detail_url, headers={"User-Agent": BROWSER_UA, "Accept-Language": "ko"}, timeout=max(2.0, budget - (time.time() - started))
    )
    page.raise_for_status()
    text = page.text

    def hidden(_id):
        mm = re.search(r'id="%s"\s+value="([^"]*)"' % _id, text)
        return mm.group(1) if mm else ""

    tour_id = hidden("tourId")
    master_id = hidden("masterId")
    master_code = hidden("masterCode")
    if not tour_id:
        raise ValueError("교원투어 상품 정보를 읽지 못했습니다. (판매 종료 상품일 수 있습니다)")

    mm = re.search(r"const tourTitle\s*=\s*'([^']+)'", text)
    title = mm.group(1) if mm else ""
    if not title:
        mm = re.search(r'property="og:title"\s+content="([^"]*)"', text)
        title = mm.group(1) if mm else ""
    data["title"] = _strip_tags(title)

    adult = _won(hidden("adultPrice"))
    infant = _won(hidden("infantPrice"))
    dep_ymd = hidden("departDateYmd")
    days_cnt = hidden("tourDay")
    try:
        data["days"] = int(days_cnt)
    except (TypeError, ValueError):
        data["days"] = None
    if data["days"]:
        data["nights"] = max(0, data["days"] - 1)
        data["duration_text"] = "%d박 %d일" % (data["nights"], data["days"]) if data["nights"] else "%d일" % data["days"]

    # 항공: 이용교통 블록
    flights = []
    traffic = re.search(r'<div class="item-traffic">(.*?)</div>\s*</div>', text, re.S)
    blk = traffic.group(1) if traffic else ""
    for dt, dd in re.findall(r"<dt>([^<]+)</dt>\s*<dd>(.*?)</dd>", blk, re.S):
        dd_txt = _strip_tags(dd)
        fno = re.search(r'>([A-Z0-9]{2}\d{2,4})<', dd)
        flights.append(
            {
                "airline": "",
                "flight": fno.group(1) if fno else "",
                "from": "",
                "to": "",
                "label": _strip_tags(dt),
                "time_text": dd_txt,
                "dep_time": "",
                "arr_time": "",
                "dep_date": None,
                "arr_date": None,
            }
        )

    payload = {
        "menuCode": "",
        "tourId": tour_id,
        "tourCode": tour_code,
        "masterId": master_id,
        "masterCode": master_code,
        "tabId": ["goodsEvtTab_2"],
    }
    tab = requests.post(
        "https://www.kyowontour.com/goods/tourEventTabData",
        data={"data": json.dumps(payload)},
        headers={
            "User-Agent": BROWSER_UA,
            "X-Requested-With": "XMLHttpRequest",
            "Content-Type": "application/x-www-form-urlencoded; charset=UTF-8",
            "Accept": "application/json",
            "Referer": detail_url,
        },
        timeout=max(2.0, min(6.0, budget - (time.time() - started))),
    ).json()
    detail = ((tab.get("data") or {}).get("goodsEvtTab_2") or {}).get("detail") or {}
    sch_air = (detail.get("schAir") or [{}])[0]

    dep_date = _fmt_date(sch_air.get("departDate") or dep_ymd)
    ret_date = _fmt_date(sch_air.get("endDate"))
    if sch_air.get("departFlight"):
        data["flights"] = [
            {
                "airline": sch_air.get("departFlightName") or "",
                "flight": sch_air.get("departFlight"),
                "from": sch_air.get("departPlaceStartName") or "",
                "from_apt": "",
                "to": sch_air.get("departPlaceEndName") or "",
                "to_apt": "",
                "dep_time": _hm(sch_air.get("departTime")),
                "arr_time": _hm(sch_air.get("departArriveTime")),
                "dep_date": dep_date,
                "arr_date": _fmt_date(sch_air.get("departArrivalDate")),
            },
            {
                "airline": sch_air.get("returnFlightName") or "",
                "flight": sch_air.get("returnFlight"),
                "from": sch_air.get("returnPlaceStartName") or "",
                "from_apt": "",
                "to": sch_air.get("returnPlaceEndName") or "",
                "to_apt": "",
                "dep_time": _hm(sch_air.get("returnTime")),
                "arr_time": _hm(sch_air.get("returnArriveTime")),
                "dep_date": _fmt_date(sch_air.get("returnDepartDate")),
                "arr_date": _fmt_date(sch_air.get("returnArrivalDate")),
            },
        ]

    data["price"] = {
        "adult": adult,
        "base": adult,
        "fuel": None,
        "tax": None,
        "note": None,
        "dep_date": dep_date,
        "return_date": ret_date,
        "child": None,
        "infant": infant,
    }

    tags = []
    if "노쇼핑" in text:
        tags.append("노쇼핑")
    if "노옵션" in text:
        tags.append("노옵션")
    if "노팁" in text:
        tags.append("노팁")
    for h in re.findall(r"#([^\s#]+)", data["title"]):
        tags.append(h)
    uniq = []
    for t in tags:
        if t and not any(t.lower() == u.lower() for u in uniq):
            uniq.append(t)
    data["tags"] = uniq[:8]
    data["meeting"] = _strip_tags((detail.get("meeting") or {}).get("nameKo") or "")

    meal_by_day = {r.get("day"): r for r in detail.get("scheduleMeal") or []}
    schedule = detail.get("schedule") or []
    by_day = {}
    for item in schedule:
        by_day.setdefault(item.get("day"), []).append(item)

    itinerary = []
    for day_no in sorted(by_day.keys()):
        items = sorted(by_day[day_no], key=lambda x: x.get("step") or 0)
        city, spots, notes, hotels = "", [], [], []
        for it in items:
            typ_id = it.get("typeId")
            nm = _strip_tags(it.get("nameKo") or it.get("etc2Desc") or "")
            if typ_id == 5:  # 국가/도시
                if it.get("etc2Desc"):
                    city = it["etc2Desc"]
                continue
            if typ_id == 4 and nm:  # 관광지
                spots.append(nm[:32])
            elif typ_id == 2 and nm:  # 호텔
                hotels.append({"name": nm[:48], "grade": ""})
            elif typ_id == 7 and nm:  # 직접입력 메모
                t = re.sub(r"^[▶•·※★\-\s]+", "", nm).strip()
                if t and len(t) <= 30 and not _is_info(t) and not re.search(r"(조식|중식|석식|투숙|휴식|이동)", t):
                    notes.append(t)
        row = meal_by_day.get(day_no) or {}
        meals = {}
        for slot, key in (("조식", "breakfast"), ("중식", "lunch"), ("석식", "dinner")):
            v = _strip_tags(row.get(key) or "")
            if v:
                meals[slot] = v
        itinerary.append(
            {
                "day": day_no,
                "date": None,
                "dow": "",
                "city": city or (itinerary[-1]["city"] if itinerary else ""),
                "spots": spots[:7],
                "meals": meals,
                "hotels": hotels[:2],
                "moves": [],
                "notes": notes[:3],
            }
        )
    if dep_date:
        try:
            import datetime

            y, mo, d = [int(x) for x in dep_date.split(".")]
            base = datetime.date(y, mo, d)
            for row in itinerary:
                row["date"] = (base + datetime.timedelta(days=(row["day"] or 1) - 1)).strftime("%Y.%m.%d")
        except Exception:
            pass
    data["itinerary"] = itinerary
    cities = []
    for d in itinerary:
        if d["city"] and (not cities or cities[-1] != d["city"]):
            cities.append(d["city"])
    data["cities"] = cities
    data["images"] = _images_from_html(text)
    return data


# ------------------------------------------------------------ 참좋은여행
def parse_verygoodtour(url, budget=8.0):
    started = time.time()
    m = re.search(r"[?&]ProCode=([A-Za-z0-9\-]+)", url)
    if not m:
        raise ValueError("참좋은여행 상품코드(ProCode)를 URL에서 찾지 못했습니다.")
    code = m.group(1)
    seq = re.search(r"[?&]PriceSeq=(\d+)", url)
    seq = seq.group(1) if seq else "1"
    data = _common(
        "verygoodtour",
        "참좋은여행",
        "https://www.verygoodtour.com/Product/PackageDetail?PriceSeq=%s&ProCode=%s" % (seq, code),
        code,
    )

    pc = None
    mob = None
    from concurrent.futures import ThreadPoolExecutor

    def fetch(host, ua, timeout):
        return requests.get(
            "https://%s/Product/PackageDetail" % host,
            params={"PriceSeq": seq, "ProCode": code},
            headers={"User-Agent": ua, "Accept-Language": "ko"},
            timeout=timeout,
        )

    with ThreadPoolExecutor(max_workers=2) as ex:
        f1 = ex.submit(fetch, "www.verygoodtour.com", BROWSER_UA, 7.0)
        f2 = ex.submit(fetch, "m.verygoodtour.com", MOBILE_UA, 7.0)
        try:
            pc = f1.result()
        except Exception as exc:
            raise ValueError("참좋은여행 페이지를 불러오지 못했어요. (%s)" % exc)
        try:
            mob = f2.result()
        except Exception:
            mob = None  # 가격만 못 읽고 일정은 계속 정리한다

    if pc.status_code >= 400:
        raise ValueError("참좋은여행 상품 페이지를 열지 못했어요. (HTTP %d)" % pc.status_code)
    pc_text = pc.text
    mob_text = mob.text if (mob is not None and mob.status_code < 400) else ""

    mm = re.search(r'property="og:title"\s+content="([^"]*)"', pc_text)
    data["title"] = _strip_tags(mm.group(1)) if mm else ""

    if not data["title"]:
        raise ValueError("참좋은여행 상품 정보를 읽지 못했습니다. (판매 종료 상품일 수 있습니다)")
    m2 = re.search(r"(\d+)\s*박\s*(\d+)\s*일", _strip_tags(mob_text or pc_text))
    if m2:
        data["nights"] = int(m2.group(1))
        data["days"] = int(m2.group(2))
        data["duration_text"] = "%s박 %s일" % (data["nights"], data["days"])

    # 가격 (모바일 페이지)
    price = None
    fuel = None
    mob_plain = _strip_tags(mob_text or "")
    pm = re.search(r"성인\s*\(만 12세 이상\)[\s\S]{0,400}?([\d,]{5,})\s*원", mob_plain)
    if pm:
        price = _won(pm.group(1).replace(",", ""))
    fm = re.search(r"유류할증료\s*([\d,]{3,})\s*원\s*포함", mob_plain)
    if fm:
        fuel = _won(fm.group(1).replace(",", ""))
    dm = re.search(r"한국출발\s*(\d{4}\.\d{2}\.\d{2})", mob_plain)
    dep_date = dm.group(1) if dm else None
    data["price"] = {
        "adult": price,
        "base": (price - fuel) if price and fuel else price,
        "fuel": fuel,
        "tax": None,
        "note": ("유류할증료 %s원 포함" % format(fuel, ",")) if fuel else None,
        "dep_date": dep_date,
        "return_date": None,
        "child": None,
        "infant": None,
    }

    # 항공 (모바일 페이지)
    ftxt = mob_plain
    fms = re.findall(r"([가-힣A-Za-z]+항공)\s*([A-Z0-9]{2}\d{2,4})편", ftxt)
    out_dep = re.search(r"(\d{2}:\d{2})\s*인천 출발", ftxt)
    out_arr = re.search(r"인천 출발.{0,40}?(\d{2}:\d{2})\s*([^\s\d]{1,6})", ftxt)
    ret_dep = re.search(r"(\d{2}:\d{2})\s*마카오 출발", ftxt)
    ret_arr = re.search(r"마카오 출발.{0,40}?(\d{2}:\d{2})\s*인천", ftxt)
    if fms:
        data["flights"].append(
            {
                "airline": fms[0][0],
                "flight": fms[0][1],
                "from": "인천",
                "from_apt": "",
                "to": out_arr.group(2) if out_arr else "",
                "to_apt": "",
                "dep_time": out_dep.group(1) if out_dep else "",
                "arr_time": out_arr.group(1) if out_arr else "",
                "dep_date": dep_date,
                "arr_date": dep_date,
            }
        )
    if len(fms) > 1:
        data["flights"].append(
            {
                "airline": fms[1][0],
                "flight": fms[1][1],
                "from": out_arr.group(2) if out_arr else "",
                "from_apt": "",
                "to": "인천",
                "to_apt": "",
                "dep_time": ret_dep.group(1) if ret_dep else "",
                "arr_time": ret_arr.group(1) if ret_arr else "",
                "dep_date": None,
                "arr_date": None,
            }
        )

    tags = []
    for kw in ("노쇼핑", "노옵션", "노팁"):
        if kw in ftxt:
            tags.append(kw)
    shop = re.search(r"쇼핑\s*(\d+)\s*회", ftxt)
    if shop:
        tags = [t for t in tags if t != "노쇼핑"]
        tags.append("쇼핑 %s회" % shop.group(1))
    for h in re.findall(r"#([^\s#]+)", data["title"]):
        tags.append(h)
    uniq = []
    for t in tags:
        if t and not any(t.lower() == u.lower() for u in uniq):
            uniq.append(t)
    data["tags"] = uniq[:8]

    inc = re.search(r"포함사항\s*(.*?)\s*불포함사항(.*?)(?:여행약관|상품평점|$)", ftxt, re.S)
    data["meeting"] = ""
    mt = re.search(r"미팅장소(.{0,80})", ftxt)
    if mt:
        data["meeting"] = _strip_tags(mt.group(1))[:80]

    # 일차별 일정 (PC 페이지)
    blocks = re.split(r'<div id="product-day-(\d+)" class="scheduleItem">', pc_text)
    itinerary = []
    for i in range(1, len(blocks) - 1, 2):
        day_no = int(blocks[i])
        if day_no <= 0:
            continue
        seg = blocks[i + 1]
        seg = seg.split('<div id="product-day-')[0]
        city = ""
        cm = re.search(r'<div class="course region">.*?<h4>(.*?)</h4>', seg, re.S)
        if cm:
            city = _strip_tags(cm.group(1))
        date = ""
        dm2 = re.search(r'<p class="info date">\s*([^<]+)</p>', seg)
        if dm2:
            d = _strip_tags(dm2.group(1))
            dm3 = re.search(r"(\d{4})년\s*(\d{2})월\s*(\d{2})일", d)
            if dm3:
                date = "%s.%s.%s" % dm3.groups()

        spots, lines = [], []
        for m3 in re.finditer(r'<a href="javascript:" class="accordion-head"[^>]*>\s*<p>(.*?)</p>', seg, re.S):
            nm = _clean_spot(m3.group(1), 34)
            if not nm or _is_info(nm) or nm in spots:
                continue
            if re.search(r"(미팅|공항|출발|도착|편\]|탑승|수속|이동)", nm):
                continue
            spots.append(nm)
        for m4 in re.finditer(r'<div class="mb10">(.*?)</div>', seg, re.S):
            t = _strip_tags(m4.group(1))
            if not t or len(t) > 40:
                continue
            if _is_info(t):
                continue
            lines.append(t)

        meals = {}
        for m5 in re.finditer(r'<p class="meal_info">\s*<span>([^<]+)</span>\s*([^<]*)</p>', seg):
            slot = _strip_tags(m5.group(1))
            if slot in ("조식", "중식", "석식"):
                meals[slot] = _strip_tags(m5.group(2)) or "-"
        hotels = []
        hm = re.search(r'<div class="course hotel"[^>]*>\s*<h4>[^<]*</h4>\s*<div class="con">(.*?)</div>', seg, re.S)
        if hm:
            hn = _strip_tags(hm.group(1))
            if hn and hn not in ("-", "없음") and "기내" not in hn:
                hotels.append({"name": hn[:60], "grade": ""})

        itinerary.append(
            {
                "day": day_no,
                "date": date or None,
                "dow": "",
                "city": city,
                "spots": spots[:7],
                "meals": meals,
                "hotels": hotels,
                "moves": [],
                "notes": lines[:3],
            }
        )
    data["itinerary"] = itinerary
    cities = []
    for d in itinerary:
        if d["city"] and (not cities or cities[-1] != d["city"]):
            cities.append(d["city"])
    data["cities"] = cities
    if not data["days"] and itinerary:
        data["days"] = len(itinerary)
    data["images"] = _images_from_html(mob_text or pc_text)
    return data


# ------------------------------------------------------------ 범용 폴백
def parse_generic(url, budget=8.0):
    started = time.time()
    r = requests.get(
        url,
        headers={"User-Agent": BROWSER_UA, "Accept-Language": "ko,en;q=0.8"},
        timeout=max(3.0, min(6.0, budget - (time.time() - started))),
        allow_redirects=True,
    )
    if r.status_code >= 400:
        raise ValueError(
            "상품 페이지를 열지 못했어요 (HTTP %d). 주소가 맞는지 확인해 주세요." % r.status_code
        )
    r.raise_for_status()
    text = r.text
    host = re.sub(r"^www\.", "", re.sub(r"https?://", "", url).split("/")[0])
    data = _common("generic", host, url, "")

    def meta(prop):
        mm = re.search(r'<meta[^>]+(?:property|name)="%s"[^>]+content="([^"]*)"' % prop, text)
        return _strip_tags(mm.group(1)) if mm else ""

    title = meta("og:title") or ""
    if not title:
        mm = re.search(r"<title[^>]*>(.*?)</title>", text, re.S)
        title = _strip_tags(mm.group(1)) if mm else host
    data["title"] = title
    desc = meta("og:description")
    data["subtitle"] = desc[:200]

    # JSON-LD 상품 가격
    for m in re.finditer(r'<script[^>]*application/ld\+json[^>]*>(.*?)</script>', text, re.S):
        try:
            obj = json.loads(m.group(1))
        except Exception:
            continue
        stack = [obj]
        while stack:
            cur = stack.pop()
            if isinstance(cur, dict):
                if cur.get("@type") in ("Product", "Offer"):
                    offers = cur.get("offers") or cur
                    if isinstance(offers, list):
                        offers = offers[0] if offers else {}
                    if isinstance(offers, dict):
                        p = _won(offers.get("price"))
                        if p and not data["price"]["adult"]:
                            data["price"]["adult"] = p
                stack.extend(cur.values())
            elif isinstance(cur, list):
                stack.extend(cur)

    # 본문 텍스트에서 기간/가격/항공편 힌트
    plain = _strip_tags(re.sub(r"<(script|style)[^>]*>.*?</\1>", " ", text, flags=re.S | re.I))
    m2 = re.search(r"(\d)\s*박\s*(\d)\s*일", plain)
    if m2:
        data["nights"] = int(m2.group(1))
        data["days"] = int(m2.group(2))
        data["duration_text"] = "%s박 %s일" % m2.groups()
    if not data["price"]["adult"]:
        pm = re.search(r"성인[^\d]{0,30}([\d,]{6,})\s*원", plain)
        if pm:
            data["price"]["adult"] = _won(pm.group(1).replace(",", ""))
    fm = re.findall(r"\b([A-Z]{2}\d{3,4})\b", plain)
    if fm:
        data["tags"].append("항공편 " + fm[0])

    days = _days_from_text(plain)
    data["itinerary"] = days
    if days:
        data["days"] = data["days"] or len(days)
    note = "이 여행사는 자동 파싱을 지원하지 않아 페이지에서 읽을 수 있는 정보만 정리했어요. 일정 상세는 '붙여넣기'로 정리해 주세요."
    data["fetched_note"] = note
    data["images"] = _images_from_html(text)
    return data


# ------------------------------------------------- 텍스트 붙여넣기 정리
DAY_RE = re.compile(r"(?:(?<=\n)|^)\s*(?:제\s*)?(\d{1,2})\s*(?:일차|일\s*차|DAY)\s*[:.\-]?", re.I)


def _split_days(text):
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    marks = list(DAY_RE.finditer(text))
    if not marks:
        return []
    out = []
    for i, m in enumerate(marks):
        end = marks[i + 1].start() if i + 1 < len(marks) else len(text)
        out.append((int(m.group(1)), text[m.end():end]))
    return out


def _meals_in(lines):
    meals = {}
    for line in lines:
        for slot in ("조식", "중식", "석식"):
            # 같은 줄에 '조식: - 중식: 현지식' 처럼 이어 붙은 경우 다음 표기 앞에서 끊는다
            mm = re.search(
                slot + r"\s*[:：]?\s*(.+?)(?=\s*(?:조식|중식|석식)\s*[:：]|$)", line
            )
            if mm and slot not in meals:
                v = mm.group(1).strip(" -·:/")
                if v and len(v) <= 40:
                    meals[slot] = v
    return meals


def _days_from_text(text):
    days = []
    prev_city = ""
    for day_no, body in _split_days(text):
        lines = [l.strip(" \t·•-") for l in body.split("\n")]
        lines = [l for l in lines if l]
        spots, notes, moves = [], [], []
        city = ""
        for line in lines:
            if len(line) > 60:
                continue
            if re.search(r"(조식|중식|석식|숙박|호텔)\s*[:：]", line):
                continue
            arrow = re.search(r"^\s*([^\d\s][^→\-]{0,18}?)\s*(?:→|->|~)\s*([^\d\s][^→]{0,18}?)\s*(?:\(([^)]{0,10})\))?\s*$", line)
            if arrow:
                moves.append({"from": arrow.group(1).strip(), "to": arrow.group(2).strip(), "by": (arrow.group(3) or "").strip()})
                city = arrow.group(2).strip()
                continue
            if re.search(r"(미팅|출발|도착|이동|휴식|귀환|투숙|공항|체크아웃)", line):
                if len(line) <= 24:
                    notes.append(line)
                    pm = re.match(r"^([가-힣]{2,12})\s*(?:출발|도착)", line)
                    if pm and not city:
                        city = pm.group(1)
                continue
            if _is_info(line):
                continue
            spots.append(line)
        hotel = ""
        for line in lines:
            mm = re.search(r"(?:숙박|호텔)\s*[:：]\s*(.+)", line)
            if mm:
                hotel = mm.group(1).strip()[:60]
                break
        if not city:
            city = prev_city
        prev_city = city
        days.append(
            {
                "day": day_no,
                "date": None,
                "dow": "",
                "city": city,
                "spots": spots[:6],
                "meals": _meals_in(lines),
                "hotels": [{"name": hotel, "grade": ""}] if hotel else [],
                "moves": moves[:2],
                "notes": notes[:3],
            }
        )
    return days


def parse_text(text, budget=5.0):
    text = (text or "").strip()
    if len(text) < 20:
        raise ValueError("붙여넣은 내용이 너무 짧아요. 상품 페이지의 일정 부분을 통째로 붙여넣어 주세요.")
    plain = text.replace("\r\n", "\n")
    data = _common("text", "붙여넣기", "", "")

    lines = [l.strip() for l in plain.split("\n") if l.strip()]
    data["title"] = lines[0][:80] if lines else "붙여넣은 일정"

    m = re.search(r"(\d)\s*박\s*(\d)\s*일", plain)
    if m:
        data["nights"], data["days"] = int(m.group(1)), int(m.group(2))
        data["duration_text"] = "%s박 %s일" % m.groups()

    price = None
    pm = re.search(r"성인[^\d]{0,20}([\d,]{6,})\s*원", plain) or re.search(r"([\d,]{6,})\s*원", plain)
    if pm:
        price = _won(pm.group(1).replace(",", ""))
    fuel = None
    fm = re.search(r"유류[^\d]{0,6}([\d,]{3,})\s*원", plain)
    if fm:
        fuel = _won(fm.group(1).replace(",", ""))
    data["price"] = {
        "adult": price,
        "base": price,
        "fuel": fuel,
        "tax": None,
        "note": ("유류할증료 %s원" % format(fuel, ",")) if fuel else None,
        "dep_date": None,
        "return_date": None,
        "child": None,
        "infant": None,
    }

    dep = re.search(r"(20\d{2})[.\-년]\s*(\d{1,2})[.\-월]\s*(\d{1,2})", plain)
    if dep:
        data["price"]["dep_date"] = "%s.%02d.%02d" % (dep.group(1), int(dep.group(2)), int(dep.group(3)))

    fnos = re.findall(r"\b([A-Z]{2}\d{3,4})\b", plain)
    if fnos:
        data["flights"].append(
            {
                "airline": "",
                "flight": fnos[0],
                "from": "",
                "to": "",
                "from_apt": "",
                "to_apt": "",
                "dep_time": "",
                "arr_time": "",
                "dep_date": data["price"]["dep_date"],
                "arr_date": None,
            }
        )

    tags = []
    for kw in ("노쇼핑", "노옵션", "노팁"):
        if kw in plain:
            tags.append(kw)
    for h in re.findall(r"#([^\s#]+)", data["title"]):
        tags.append(h)
    data["tags"] = tags[:6]

    data["itinerary"] = _days_from_text(plain)
    if data["itinerary"]:
        data["days"] = data["days"] or len(data["itinerary"])
    else:
        raise ValueError("일차 구분(예: 1일차, 2일차)을 찾지 못했어요. 일정 부분을 그대로 붙여넣어 주세요.")
    return data
