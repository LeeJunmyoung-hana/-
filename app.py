"""패키지 간단 일정표 — 백엔드.

여행사 패키지 상품 URL 을 받아 '아주 간단한 일정표'로 정리해 돌려준다.
/ api/parse  : URL 조회 후 파싱
/ api/paste  : 페이지 내용 붙여넣기 정리
/ api/guide  : 고객 안내용 여행 준비사항(날씨·시차·준비물) 문구
/ api/load   : 첫 화면용 예시 목록
/ api/export/xlsx : 정리된 일정 → A4 1장 인쇄용 엑셀 파일
/ api/export/docx : 정리된 일정 → A4 1장 인쇄용 워드 파일
"""
import os
import re
import time
import traceback
from urllib.parse import quote, urlparse

import requests
from flask import Flask, jsonify, request

import export_office
import guide
import parsers_hanatour
import parsers_other

app = Flask(__name__)

# 인쇄용 파일 브랜드 색 (통합 버전 포인트 색)
BRAND_COLOR = "#1E3A8A"
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"

DATA_DIR = os.environ.get("DATA_DIR") or os.getcwd()

# 10초 제한 안에서 안전하게 끝내기 위한 조회 예산
LOOKUP_BUDGET = 8.2

SAMPLES = [
    {
        "label": "하나투어 · 시솽반나/쿤밍 5일",
        "source": "hanatour",
        "url": "https://www.hanatour.com/trp/pkg/CHPC0PKG0200M200?pkgCd=CSP184270101KE1",
    },
    {
        "label": "하나투어 · 나트랑/무이네 5일",
        "source": "hanatour",
        "url": "https://www.hanatour.com/trp/pkg/CHPC0PKG0200M200?pkgCd=AVP326260901VNA",
    },
    {
        "label": "노랑풍선 · 발리 5일",
        "source": "ybtour",
        "url": "https://prdt.ybtour.co.kr/product/detailPackage?goodsCd=AIP1132",
    },
    {
        "label": "교원투어 · 푸꾸옥 5일",
        "source": "kyowontour",
        "url": "https://www.kyowontour.com/goods/goodsEventDetail?tourCode=AVP347261208TW01",
    },
    {
        "label": "참좋은여행 · 마카오 4일",
        "source": "verygoodtour",
        "url": "https://www.verygoodtour.com/Product/PackageDetail?PriceSeq=1&ProCode=APP5770-260720NX",
    },
]

SUPPORTED = {
    "hanatour": "하나투어",
    "modetour": "모두투어",
    "ybtour": "노랑풍선",
    "kyowontour": "교원투어",
    "verygoodtour": "참좋은여행",
}


def _host(url):
    try:
        return (urlparse(url).hostname or "").lower()
    except Exception:
        return ""


def _detect(url):
    host = _host(url)
    if "hanatour.com" in host:
        return "hanatour"
    if "modetour.com" in host:
        return "modetour"
    if "ybtour.co.kr" in host:
        return "ybtour"
    if "kyowontour.com" in host:
        return "kyowontour"
    if "verygoodtour.com" in host:
        return "verygoodtour"
    return "generic"


def _has_key(source, url):
    """그 여행사 파서가 필요로 하는 상품코드가 URL 에 있는지."""
    if source == "hanatour":
        return bool(re.search(r"pkgCd=[A-Za-z0-9]+", url, re.I))
    if source == "modetour":
        return bool(re.search(r"[?&]PNum=\d+", url) or re.search(r"/package/\d+", url))
    if source == "ybtour":
        return bool(re.search(r"[?&]goodsCd=[A-Za-z0-9]+", url, re.I))
    if source == "kyowontour":
        return bool(re.search(r"[?&]tourCode=[A-Za-z0-9]+", url, re.I))
    if source == "verygoodtour":
        return bool(re.search(r"[?&]ProCode=[A-Za-z0-9\-]+", url, re.I))
    return True


def _norm_url(url):
    """모바일/PC 주소를 파서가 다루는 형태로 살짝 다듬는다."""
    url = url.strip()
    if not re.match(r"^https?://", url, re.I):
        url = "https://" + url
    if "ybtour.co.kr" in _host(url) and "goodsCd=" in url:
        m = re.search(r"[?&]goodsCd=([A-Za-z0-9]+)", url)
        if m:
            return "https://prdt.ybtour.co.kr/product/detailPackage?goodsCd=" + m.group(1)
    return url


def _looks_like_url(text):
    return bool(re.match(r"^(https?://)?[\w.-]+\.[a-z]{2,}(/|$|\?)", text.strip(), re.I))


def _error(message, hint=None, source=None):
    return jsonify(ok=False, error=message, hint=hint, source=source)


@app.get("/api/load")
def load():
    return jsonify(
        samples=SAMPLES,
        supported=SUPPORTED,
        max_history=20,
        note="가격·일정은 조회한 시점의 상품 페이지 기준입니다.",
    )


@app.post("/api/parse")
def parse_url():
    started = time.time()
    body = request.get_json(silent=True) or {}
    raw = (body.get("url") or "").strip()

    if not raw:
        return _error("상품 링크를 넣어 주세요.", "예: https://www.hanatour.com/trp/pkg/... ?pkgCd=XXXX")
    if len(raw) > 600:
        return _error("링크가 너무 길어요. 상품 주소만 넣어 주세요.")

    url = _norm_url(raw)
    if not _looks_like_url(url):
        # 링크가 아니라 붙여넣은 글이면 붙여넣기 정리로 안내
        return _error(
            "주소 형태가 아니에요.",
            "상품 페이지의 '내용 붙여넣기' 탭을 이용하면 일정 글을 바로 정리할 수 있어요.",
        )

    source = _detect(url)
    if source != "generic" and not _has_key(source, url):
        # 여행사 홈/목록 주소처럼 상품코드가 없는 경우
        return _error(
            "%s 상품 주소가 아니에요." % (SUPPORTED.get(source) or "여행사"),
            "상품 상세 페이지의 주소 전체를 넣어 주세요. (예: …?pkgCd=XXXX, …?PNum=12345678)",
            source,
        )
    budget = max(3.0, LOOKUP_BUDGET - (time.time() - started))

    try:
        if source == "hanatour":
            data = parsers_hanatour.parse(url, budget=budget)
        elif source == "modetour":
            data = parsers_other.parse_modetour(url, budget=budget)
        elif source == "ybtour":
            data = parsers_other.parse_ybtour(url, budget=budget)
        elif source == "kyowontour":
            data = parsers_other.parse_kyowontour(url, budget=budget)
        elif source == "verygoodtour":
            data = parsers_other.parse_verygoodtour(url, budget=budget)
        else:
            data = parsers_other.parse_generic(url, budget=budget)
    except requests.exceptions.Timeout:
        return _error(
            "여행사 페이지 응답이 늦어 10초 안에 못 끝냈어요.",
            "잠시 후 다시 눌러 보시거나, '내용 붙여넣기' 탭에 일정을 붙여넣어 주세요.",
            source,
        )
    except requests.exceptions.ConnectionError:
        return _error("여행사 사이트에 연결하지 못했어요.", "잠시 후 다시 시도해 주세요.", source)
    except requests.exceptions.HTTPError as exc:
        return _error(
            "상품 페이지를 열지 못했어요. (HTTP %s)" % getattr(getattr(exc, "response", None), "status_code", ""),
            "주소가 정확한지 확인해 주시고, 계속 안 되면 '내용 붙여넣기' 탭을 이용해 주세요.",
            source,
        )
    except ValueError as exc:
        return _error(
            str(exc),
            "주소가 정확한지 확인해 주시고, 계속 안 되면 '내용 붙여넣기' 탭을 이용해 주세요.",
            source,
        )
    except Exception:
        traceback.print_exc()
        return _error(
            "일정을 정리하다 문제가 생겼어요.",
            "잠시 후 다시 시도하시거나, '내용 붙여넣기' 탭에 일정을 붙여넣어 주세요.",
            source,
        )

    if not data.get("itinerary") and source != "generic":
        return _error(
            "%s에서 일차별 일정을 찾지 못했어요." % (SUPPORTED.get(source) or "상품 페이지"),
            "'내용 붙여넣기' 탭에 일정 부분을 붙여넣으면 자동으로 정리해 드려요.",
            source,
        )

    if not data.get("title_main"):
        t = data.get("title") or ""
        data["title_main"] = re.split(r"\s+#", t)[0].strip() or t

    # 이미 지난 출발일(판매 종료) 상품인지 표시
    dep = (data.get("price") or {}).get("dep_date")
    today = time.strftime("%Y.%m.%d")
    if dep and re.match(r"\d{4}\.\d{2}\.\d{2}$", dep) and dep < today:
        data["past_departure"] = True

    if data.get("duration_text"):
        data["duration_text"] = re.sub(
            r"(\d+)\s*박\s*(\d+)\s*일", r"\1박 \2일", data["duration_text"]
        )

    data["elapsed"] = round(time.time() - started, 2)
    data["fetched_at"] = time.strftime("%Y-%m-%d %H:%M")
    return jsonify(ok=True, data=data)


@app.post("/api/paste")
def parse_paste():
    body = request.get_json(silent=True) or {}
    text = body.get("text") or ""
    if len(text) > 120000:
        return _error("붙여넣은 내용이 너무 길어요. 일정 부분만 잘라서 넣어 주세요.")
    try:
        data = parsers_other.parse_text(text)
    except ValueError as exc:
        return _error(str(exc), "1일차, 2일차처럼 일차 구분이 보이게 붙여넣어 주세요.")
    except Exception:
        traceback.print_exc()
        return _error("붙여넣은 내용을 정리하지 못했어요.", "일정 부분을 조금 더 넣어 다시 시도해 주세요.")
    data["fetched_at"] = time.strftime("%Y-%m-%d %H:%M")
    data["elapsed"] = None
    data["title_main"] = re.split(r"\s+#", data.get("title") or "")[0].strip() or data.get("title", "")
    return jsonify(ok=True, data=data)


@app.post("/api/guide")
def guide_text():
    """상품 요약 → 고객에게 보낼 '여행 준비사항' 텍스트."""
    started = time.time()
    body = request.get_json(silent=True) or {}

    cities = body.get("cities") or []
    flights = body.get("flights") or []
    ctx = {
        "cities": cities if isinstance(cities, list) else [],
        "title": body.get("title") or "",
        "dep_date": body.get("dep_date"),
        "days": body.get("days"),
        "nights": body.get("nights"),
        "duration_text": body.get("duration_text") or "",
        "meeting": body.get("meeting") or "",
        "meeting_dt": body.get("meeting_dt") or "",
        "flights": flights if isinstance(flights, list) else [],
        "dest": (body.get("dest") or "").strip(),
    }
    try:
        result = guide.build_guide(ctx, budget=7.5)
    except Exception:
        traceback.print_exc()
        return _error(
            "준비사항 문구를 만들지 못했어요.",
            "잠시 후 다시 시도해 주세요.",
        )
    result["elapsed"] = round(time.time() - started, 2)
    return jsonify(ok=True, **result)


def _attachment(blob, filename, mime, ascii_name):
    """한글 파일명(filename*)과 ASCII 파일명(filename)을 함께 붙인 첨부 응답."""
    resp = app.response_class(blob, mimetype=mime)
    resp.headers["Content-Disposition"] = (
        'attachment; filename="%s"; filename*=UTF-8\'\'%s' % (ascii_name, quote(filename))
    )
    resp.headers["Content-Length"] = str(len(blob))
    resp.headers["Cache-Control"] = "no-store"
    return resp


def _export_data():
    """요청 본문에서 정리된 상품 데이터(dict)를 꺼낸다. 없으면 (None, 오류응답)."""
    body = request.get_json(silent=True) or {}
    data = body.get("data")
    if not isinstance(data, dict) or not data:
        return None, (jsonify(ok=False, error="내보낼 일정 데이터가 없어요.", hint="일정표를 먼저 조회해 주세요."), 400)
    return data, None


@app.post("/api/export/xlsx")
def export_xlsx():
    data, err = _export_data()
    if err:
        return err
    try:
        blob = export_office.build_xlsx(data, brand_color=BRAND_COLOR)
        if len(blob) > export_office.MAX_FILE_BYTES:  # 사진 때문에 커지면 작은 사진으로 다시
            blob = export_office.build_xlsx(data, brand_color=BRAND_COLOR, photo_scale=0.78)
        if len(blob) > export_office.MAX_FILE_BYTES:  # 그래도 커지면 사진 없이
            blob = export_office.build_xlsx(
                export_office.without_images(data), brand_color=BRAND_COLOR
            )
    except Exception:
        traceback.print_exc()
        return jsonify(ok=False, error="엑셀 파일을 만들지 못했어요.", hint="잠시 후 다시 시도해 주세요."), 500
    return _attachment(blob, export_office.xlsx_filename(data), XLSX_MIME, "itinerary.xlsx")


@app.post("/api/export/docx")
def export_docx():
    data, err = _export_data()
    if err:
        return err
    try:
        blob = export_office.build_docx(data, brand_color=BRAND_COLOR)
        if len(blob) > export_office.MAX_FILE_BYTES:  # 사진 때문에 커지면 작은 사진으로 다시
            blob = export_office.build_docx(data, brand_color=BRAND_COLOR, photo_scale=0.78)
        if len(blob) > export_office.MAX_FILE_BYTES:  # 그래도 커지면 사진 없이
            blob = export_office.build_docx(
                export_office.without_images(data), brand_color=BRAND_COLOR
            )
    except Exception:
        traceback.print_exc()
        return jsonify(ok=False, error="워드 파일을 만들지 못했어요.", hint="잠시 후 다시 시도해 주세요."), 500
    return _attachment(blob, export_office.docx_filename(data), DOCX_MIME, "itinerary.docx")


@app.get("/")
def home():
    # 로컬 미리보기용 (미니앱은 index.html 을 직접 화면으로 띄운다)
    path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "index.html")
    with open(path, encoding="utf-8") as f:
        return app.response_class(f.read(), mimetype="text/html")


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 8000)))
