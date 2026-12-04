# 패키지 간단 일정표 (미니앱)

여행사 패키지 상품 링크를 넣으면 **상품 요약 + 일차별 초간단 일정 + 카톡 공유용 텍스트 + 카톡용 일정표 이미지 + A4 1장 인쇄용 엑셀·워드**로 정리해 주는 미니앱.

## 파일

| 파일 | 역할 |
| --- | --- |
| `index.html` | 화면 (링크/붙여넣기 탭, 결과 카드, **일정표 이미지 생성·미리보기·저장·공유**, 일차별 타임라인, 카카오 공유용 텍스트 복사, **고객 안내용 준비사항 카드**, 최근 조회) + `PkgPoster`(캔버스 이미지 생성기) |
| `app.py` | Flask 백엔드 — `/api/load`, `/api/parse`, `/api/paste`, `/api/guide`, `/api/export/xlsx`, `/api/export/docx` |
| `export_office.py` | A4 1장 인쇄용 `.xlsx`·`.docx` 생성 (openpyxl · python-docx · Pillow) |
| `guide.py` | **고객 안내용 여행 준비사항 문구 생성** — 날씨(Open-Meteo)·시차·전압·준비물·입국/세관 안내 |
| `parsers_hanatour.py` | 하나투어 파서 (메인) |
| `parsers_other.py` | 모두투어·노랑풍선·교원투어·참좋은여행 파서 + 범용 폴백 + 붙여넣기 파서 |

## 일정표 이미지 (`PkgPoster`)

결과 카드의 **🖼️ 일정표 이미지 만들기** 버튼을 누르면 카톡으로 바로 보낼 수 있는 세로 카드형 PNG 를 만든다.

- **방식**: `index.html` 안의 `<canvas>` 2D. 폭 1080px 고정, 높이는 내용(일차 수·줄바꿈)에 맞춰 자동. 서버·폰트 파일·CDN 의존 없음(시스템 한글 고딕 조합).
- **금지 API**: `navigator.clipboard`(미니앱 `clipboard_blocked` 경고), `alert()` / `confirm()` / `prompt()` 사용 안 함.
- **구성**
  - 헤더: 여행사 배지(하나투어는 `#5e2bb8` 보라/인디고, 타사는 네이비·틸) + 박수/일수 배지 + 상품명(해시태그 제거, 최대 3줄) + 방문 도시 · 출발일
  - 가격 박스: 성인 1인 가격(유류할증료 note 포함) + 가는편/오는편 항공편·시간
  - 일차별 카드: `N일차 · 날짜(요일) · 도시` + 이동 + 주요 방문지(최대 5곳, 넘치면 `외 N곳`) + 조/중/석 식사 배지 + 숙박
  - 푸터: 미팅 정보 + `조회 기준일 · 가격과 일정은 여행사 사정으로 변동될 수 있습니다`
- **줄바꿈/높이**: 모든 텍스트를 `measureText` 로 재서 자동 줄바꿈하고, 블록 높이를 먼저 계산한 뒤 캔버스를 만든다(긴 일정도 잘리지 않음). 일정은 최대 16일까지 그리고 나머지는 텍스트 안내로 넘긴다.
- **저장/공유**: 생성 후 카드 아래 전용 박스에 `<img>` 로 미리보기 + `⬇️ 이미지 저장`(`<a download>` + data URL) + 지원 기기에서는 `📤 카톡/공유`(`navigator.share({files})` — `navigator.canShare` 확인 후에만 노출). 웹뷰에서 저장이 막히면 "사진을 길게 눌러 저장" 안내.
- **개인정보**: 사내 직원 명함·연락처 같은 정보는 넣지 않는다. 상품 페이지가 주는 상품 정보(가격·항공·일정·미팅·상품번호)만 담는다.
- 기존 **📋 일정표 카톡 복사** 버튼과 **🧳 고객 안내용 여행 준비사항** 카드는 그대로 유지된다.

### 검증 (2026-12-04)

- `esprima` 로 두 `<script>` 블록 문법 검사 통과.
- 실제 파싱 결과 4건(하나투어 2 · 노랑풍선 · 교원투어) + 경계 케이스 3건(유럽 9일 · 붙여넣기(출처·가격 없음) · 일정 없는 최소 데이터)으로 `PkgPoster.render()` 호출 → **오류 0건**, 캔버스 밖 텍스트 넘침 0건. (quickjs + 가짜 canvas + PIL 렌더로 1080px PNG 확인)
- 페이지 스크립트 스모크 테스트: `renderResult()` → 이미지 버튼 클릭 → 미리보기·저장 링크·공유 버튼 세팅까지 통과.

## 고객 안내용 준비사항 (`/api/guide`)

상품이 정리되면 결과 카드 아래 **🧳 고객 안내용 여행 준비사항** 카드가 붙는다. 미리보기 텍스트를 화면에서 고친 뒤 `준비사항 복사`로 카톡에 붙여넣는다(복사는 `document.execCommand` + 실패 시 텍스트 시트, `navigator.clipboard` 미사용).

입력: `{cities, title, dep_date, days, nights, duration_text, meeting, meeting_dt, flights, dest}` (dest 는 수동 지정용)
출력: `{ok, text, dest, dest_found, weather, timediff, elapsed}`

문구 구성
1. 인사말 + 상품명 · 출발일 · 항공
2. 공항 미팅 (없으면 "출발 2시간 30분~3시간 전 도착 권장 + 담당자 안내")
3. 현지 날씨 & 옷차림 — 출발일이 14일 이내면 Open-Meteo 예보, 그 밖에는 최근 3년 실측으로 월별 평년값, 실패 시 지역·계절 폴백
4. 시차(도시 표 + IANA 시간대, DST 반영) & 전압/콘센트
5. 여행준비물 — 필수 + 계절·지역 맞춤
6. 입국/비자 안내 + **해당 국가의 세관 반입 제한**(육류·육가공품, 육류 성분 라면 스프, 생과일·채소 등 — 대만·호주·뉴질랜드·일본 등은 고액 벌금 경고)

- 수하물 일반 규정(보조배터리 기내, 액체류 100ml)과 여권 유효기간 문구는 넣지 않는다(사용자 요청).
- 도시 표(`_CITIES`)에 없는 도시는 Open-Meteo 지오코딩 1회로 보완하고, 그래도 못 찾으면 카드 안에서 여행지를 직접 입력받아 다시 만든다.
- 일정 없이 왼쪽 `일정 없이 여행지·출발일만으로 만들기` 로도 생성 가능.

## 엑셀 · 워드 (A4 1장 인쇄)

결과 카드의 **📊 엑셀(.xlsx)** / **📄 워드(.docx)** 버튼을 누르면 지금 화면의 일정을 A4 한 장 인쇄용 파일로 즉시 내려받는다(서버 생성).

- **엔드포인트**: `POST /api/export/xlsx`, `POST /api/export/docx` — 본문 `{"data": <파싱 결과>}`
- **응답**: `Content-Disposition: attachment; filename="itinerary.xlsx"; filename*=UTF-8''…`(한글 파일명), 각 MIME 타입 지정
- **엑셀**: A4 세로 · `fitToPage` + `fitToWidth=1`·`fitToHeight=1` · 여백 0.35/0.4in · 맑은 고딕 · 헤더 `#1E3A8A`. ① 상품명 ② 요약 표 ③ 관광지 사진 2~3장 ④ 일차별 표(일차 | 도시/지역 | 주요 일정 | 식사·숙박, 글자 수 기반 행 높이) ⑤ 안내문.
- **워드**: A4(210×297mm) · 여백 10~11mm · 제목 14pt / 요약·일정 8.5pt · `w:eastAsia=맑은 고딕` · 사진 가로 3.9cm × 세로 2.6cm 한 줄.
- **긴 일정**: 엑셀은 `fitToPage` 로 한 장에 맞춘다. 워드는 9일 이상이면 글자·사진을 자동으로 줄여(8→7pt, 사진 2.2cm) 13일까지 한 장, 그보다 길면 두 장.
- **크기 상한**: 응답이 180KB 를 넘으면 사진을 빼고 다시 생성(백엔드 응답 한도 192KB). 5일 상품 기준 엑셀 68KB · 워드 98KB.
- **사진 출처**: 파싱 결과의 `images` → `spot_images` 순서로 최대 3장. 2.6초 타임아웃·병렬 다운로드 후 320×214 썸네일(JPEG)로 넣는다. 실패·로고급 작은 이미지는 건너뛰고 파일은 정상 생성.

### 검증 (2026-12-05)

- 실제 상품 파싱 결과 3건(모두투어 `110352321` · 참좋은여행 `APP5770-260720NX` · 교원투어 `AVP347261208TW01`)과 붙여넣기 데이터로 엑셀·워드 생성 → 전부 200 OK, 재열기 성공, 사진 3장.
- 하나투어 상품 `CSP184270101KE1` 포함 4개사 데이터 모두 행 높이 합계 < 784pt(1페이지), `fitToWidth/Height=1`.
- 깨진 이미지 URL·이미지 필드 없음 → 200 + 사진 없이 생성(fallback). 빈 본문 → 400.
- quickjs 가짜 DOM 스모크: 결과 HTML 에 엑셀·워드 버튼 생성 → 클릭 시 해당 API 호출 + `<a download>` + 토스트.

## 사용하는 공개 엔드포인트 (2026-12 확인)

### 하나투어 (우선 지원)
상품 URL: `https://www.hanatour.com/trp/pkg/CHPC0PKG0200M200?pkgCd=XXXX&ptnCd=YYYY`
(모바일 `m.hanatour.com/trp/pkg/CHPC0PKG0200M100?...` 도 같은 코드)

- `POST https://gw.hanatour.com/package/pkg/api/common/pkgcomprod/getPkgProdInfo/v1.00`
  body `{pkgCd, inpPathCd:"DCM", smplYn:"N", coopYn:"N", ptnCd}`
  → 상품명, 3박5일, 성인가(`adtTotlAmt`/`adtAmt`), 유류할증료(`fuelExchgAmt`), 항공구간(`pkgAirSeqList`), 쇼핑 횟수, 선택관광 여부, 포함/불포함
- `POST https://gw.hanatour.com/package/pkg/api/common/pkgcomprod/getPkgProdItnrInfo/v1.00`
  body `{pkgCd, ptnCd}`
  → 일차별 `schdInfoList` (관광지 카드, 식사, 도시 이동, 일자별 예정 호텔 `htlInfoList`), 미팅 장소

로그인 없이 조회되고 1초 안팎에 응답한다. (출발일별 가격 달력 `/front/package/calendar/departure-dates` 는 로그인이 필요해 쓰지 않음 → 상품의 대표 출발일 가격만 표시)

### 모두투어
상품 URL: `https://www.modetour.com/package?PNum=74672173` 또는 `/package/74672173`
- 헤더용 키: `GET https://www.modetour.com/api/website/mode-header?domain=https://www.modetour.com/&deviceType=DVTPC`
- `GET https://b2c-api.modetour.com/Package/GetProductDetailInfo?productNo=…`
- `GET https://b2c-api.modetour.com/Package/GetScheduleList?productNo=…`
- 필수 헤더 `modewebapireqheader` = base64(JSON `{WebSiteNo, CompanyNo, DeviceType, ApiKey}`)

### 노랑풍선
상품 URL: `https://prdt.ybtour.co.kr/product/detailPackage?goodsCd=AIP1132`
- 상품 SSR: 페이지의 `__NEXT_DATA__` → 상품명/기간/항공/최저가, `query.evCd`
- `GET https://papi.ybtour.co.kr/pkg/event/{evCd}/price` (성인가+유류할증료+제세금)
- `GET https://papi.ybtour.co.kr/pkg/event-schedule/{evCd}/{goodsCd}` (일차별 일정, 호텔)
- 일정 식사 정보는 API에 없어 표시하지 않음

### 교원투어
상품 URL: `https://www.kyowontour.com/goods/goodsEventDetail?tourCode=AVP347261208TW01`
- 상품 페이지 HTML의 hidden input(`tourId`, `masterId`, `masterCode`, `tourDay`, `adultPrice`) + 이용교통 블록
- `POST https://www.kyowontour.com/goods/tourEventTabData`
  body `data={"menuCode":"", "tourId":…, "tourCode":…, "masterId":…, "masterCode":…, "tabId":["goodsEvtTab_2"]}`
  → `schedule`(관광지 typeId 4, 호텔 2, 식사 3, 도시 5), `scheduleMeal`, `schAir`(항공), `meeting`

### 참좋은여행
상품 URL: `https://www.verygoodtour.com/Product/PackageDetail?PriceSeq=1&ProCode=APP5770-260720NX`
- PC 페이지: `#product-day-N` 블록에서 일차별 일정/식사/호텔
- 모바일 페이지(`m.verygoodtour.com`): 성인가·유류할증료·항공 시간 (PC에는 가격이 없음)
- 두 페이지를 동시에 받아 합쳐 쓴다 (가장 느린 소스, 약 6초)

### 그 외 여행사
`og:title`, `og:description`, JSON-LD 상품 가격, 본문의 `N박N일`·가격·항공편을 읽어 **부분 정리**만 하고, 화면에 "일정 상세는 붙여넣기로" 안내를 붙인다.

## 실패 시
- 상품코드가 없으면(여행사 홈/목록) 범용 파서로 내려간다.
- 자동 파싱이 안 되면 '내용 붙여넣기' 탭: `1일차 … 2일차 …` 구분과 `조식: 호텔식`, `숙박: OO호텔`, `A → B (기차)` 패턴을 읽어 일정표로 만든다.

## 제약
- 요청당 10초 제한 → 조회 예산 8.2초(`/api/parse`), 준비사항 예산 7.5초(`/api/guide`). 소스별 타임아웃을 나눠 잡았다.
- 가격·일정은 **조회 시점** 기준. 출발일을 바꾸면 가격이 달라진다(대표 출발일 표시).
- 미니앱 페이지는 외부 CDN을 쓰지 않는다(폰트는 시스템/Pretendard 이름 지정만).
- 일정표 이미지도 외부 리소스를 쓰지 않는다. 폰트는 `Pretendard → Apple SD Gothic Neo → Malgun Gothic → Noto Sans KR` 순 폴백.
