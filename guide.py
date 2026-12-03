# -*- coding: utf-8 -*-
"""고객 안내용 여행 준비사항 텍스트 생성.

상품 파싱 결과(도시·출발일·미팅·항공)를 받아 카톡으로 바로 보낼 수 있는
'여행 준비사항' 안내문을 만든다.

 - 현지 날씨: 출발일이 14일 이내면 Open-Meteo 예보, 그 밖에는 최근 3년
   실측 자료로 월별 평년값을 계산해 안내 (실패 시 지역/계절 폴백)
 - 시차·전압: 도시 표 + 국가 표
 - 입국/비자, 세관 반입 제한: 국가별 문구
 - 여행준비물: 필수 + 해당 지역·계절 맞춤

외부 API 는 geocoding-api / api / archive-api.open-meteo.com 세 개만 쓴다.
"""

import json
import os
import re
import time
from datetime import date, datetime, time as dtime, timedelta

import requests

try:
    from zoneinfo import ZoneInfo
except Exception:  # pragma: no cover
    ZoneInfo = None

GEO_URL = "https://geocoding-api.open-meteo.com/v1/search"
FC_URL = "https://api.open-meteo.com/v1/forecast"
ARCH_URL = "https://archive-api.open-meteo.com/v1/archive"
HEADERS = {"User-Agent": "package-itinerary-guide/1.0"}


# ---------------------------------------------------------------- 도시 표
# (표시 이름, 국가코드, 위도, 경도, 시간대, [별칭...])
_CITIES = [
    # 일본
    ("도쿄", "JP", 35.68, 139.69, "Asia/Tokyo", ["도쿄", "동경", "tokyo", "시부야", "신주쿠", "하네다", "나리타"]),
    ("오사카", "JP", 34.69, 135.50, "Asia/Tokyo", ["오사카", "osaka", "간사이", "난바", "교토/오사카"]),
    ("교토", "JP", 35.01, 135.77, "Asia/Tokyo", ["교토", "kyoto", "아라시야마"]),
    ("후쿠오카", "JP", 33.59, 130.40, "Asia/Tokyo", ["후쿠오카", "fukuoka", "하카타", "규슈"]),
    ("삿포로", "JP", 43.06, 141.35, "Asia/Tokyo", ["삿포로", "sapporo", "홋카이도", "북해도", "오타루", "비에이"]),
    ("하코다테", "JP", 41.77, 140.73, "Asia/Tokyo", ["하코다테", "hakodate"]),
    ("오키나와", "JP", 26.21, 127.68, "Asia/Tokyo", ["오키나와", "okinawa", "나하", "나하시"]),
    ("나고야", "JP", 35.18, 136.91, "Asia/Tokyo", ["나고야", "nagoya"]),
    ("히로시마", "JP", 34.39, 132.46, "Asia/Tokyo", ["히로시마", "hiroshima"]),
    ("마쓰야마", "JP", 33.84, 132.77, "Asia/Tokyo", ["마쓰야마", "matsuyama", "시코쿠"]),
    ("다카마쓰", "JP", 34.34, 134.05, "Asia/Tokyo", ["다카마쓰", "takamatsu"]),
    ("구마모토", "JP", 32.80, 130.71, "Asia/Tokyo", ["구마모토", "kumamoto"]),
    ("가고시마", "JP", 31.60, 130.56, "Asia/Tokyo", ["가고시마", "kagoshima"]),
    ("나가사키", "JP", 32.75, 129.88, "Asia/Tokyo", ["나가사키", "nagasaki"]),
    ("오이타", "JP", 33.24, 131.61, "Asia/Tokyo", ["오이타", "oita", "벳푸", "유후인"]),
    ("센다이", "JP", 38.27, 140.87, "Asia/Tokyo", ["센다이", "sendai"]),
    ("가나자와", "JP", 36.56, 136.66, "Asia/Tokyo", ["가나자와", "kanazawa", "시라카와고"]),
    ("도야마", "JP", 36.70, 137.21, "Asia/Tokyo", ["도야마", "toyama", "다테야마"]),
    ("니가타", "JP", 37.90, 139.02, "Asia/Tokyo", ["니가타", "niigata"]),
    ("시즈오카", "JP", 34.98, 138.38, "Asia/Tokyo", ["시즈오카", "shizuoka", "후지", "하코네"]),
    ("아오모리", "JP", 40.82, 140.74, "Asia/Tokyo", ["아오모리", "aomori"]),
    ("요나고", "JP", 35.43, 133.34, "Asia/Tokyo", ["요나고", "yonago", "돗토리"]),
    # 중국
    ("베이징", "CN", 39.90, 116.40, "Asia/Shanghai", ["베이징", "북경", "beijing"]),
    ("상하이", "CN", 31.23, 121.47, "Asia/Shanghai", ["상하이", "상해", "shanghai", "항저우/상하이"]),
    ("항저우", "CN", 30.27, 120.15, "Asia/Shanghai", ["항저우", "hangzhou", "수저우"]),
    ("쑤저우", "CN", 31.30, 120.58, "Asia/Shanghai", ["쑤저우", "suzhou"]),
    ("난징", "CN", 32.06, 118.80, "Asia/Shanghai", ["난징", "nanjing"]),
    ("칭다오", "CN", 36.07, 120.38, "Asia/Shanghai", ["칭다오", "청도", "qingdao"]),
    ("옌타이", "CN", 37.46, 121.45, "Asia/Shanghai", ["옌타이", "yantai", "연대"]),
    ("다롄", "CN", 38.91, 121.61, "Asia/Shanghai", ["다롄", "대련", "dalian"]),
    ("선양", "CN", 41.80, 123.43, "Asia/Shanghai", ["선양", "심양", "shenyang"]),
    ("하얼빈", "CN", 45.80, 126.53, "Asia/Shanghai", ["하얼빈", "harbin"]),
    ("연길", "CN", 42.89, 129.51, "Asia/Shanghai", ["연길", "yanji", "연변"]),
    ("백두산", "CN", 42.42, 128.20, "Asia/Shanghai", ["백두산", "장백산", "changbaishan"]),
    ("시안", "CN", 34.34, 108.94, "Asia/Shanghai", ["시안", "서안", "xian"]),
    ("정저우", "CN", 34.75, 113.63, "Asia/Shanghai", ["정저우", "zhengzhou", "뤄양", "낙양"]),
    ("청두", "CN", 30.57, 104.07, "Asia/Shanghai", ["청두", "성도", "chengdu", "판다"]),
    ("충칭", "CN", 29.56, 106.55, "Asia/Shanghai", ["충칭", "중경", "chongqing"]),
    ("우한", "CN", 30.59, 114.31, "Asia/Shanghai", ["우한", "wuhan"]),
    ("창사", "CN", 28.23, 112.94, "Asia/Shanghai", ["창사", "changsha", "장가계"]),
    ("장자제", "CN", 29.13, 110.48, "Asia/Shanghai", ["장자제", "장가계", "zhangjiajie"]),
    ("황산", "CN", 29.71, 118.34, "Asia/Shanghai", ["황산", "huangshan"]),
    ("구이린", "CN", 25.27, 110.29, "Asia/Shanghai", ["구이린", "계림", "guilin", "양삭"]),
    ("쿤밍", "CN", 25.04, 102.72, "Asia/Shanghai", ["쿤밍", "kunming"]),
    ("시솽반나", "CN", 22.00, 100.80, "Asia/Shanghai", ["시솽반나", "xishuangbanna", "징홍", "판나"]),
    ("리장", "CN", 26.87, 100.23, "Asia/Shanghai", ["리장", "lijiang"]),
    ("다리", "CN", 25.61, 100.27, "Asia/Shanghai", ["다리", "dali", "대리"]),
    ("샹그릴라", "CN", 27.83, 99.70, "Asia/Shanghai", ["샹그릴라", "shangrila", "향그리라"]),
    ("광저우", "CN", 23.13, 113.26, "Asia/Shanghai", ["광저우", "광주", "guangzhou"]),
    ("선전", "CN", 22.54, 114.06, "Asia/Shanghai", ["선전", "심천", "shenzhen"]),
    ("샤먼", "CN", 24.48, 118.09, "Asia/Shanghai", ["샤먼", "하문", "xiamen"]),
    ("푸저우", "CN", 26.07, 119.30, "Asia/Shanghai", ["푸저우", "fuzhou"]),
    ("닝보", "CN", 29.87, 121.55, "Asia/Shanghai", ["닝보", "ningbo"]),
    ("우시", "CN", 31.49, 120.31, "Asia/Shanghai", ["우시", "wuxi"]),
    ("하이커우", "CN", 20.04, 110.32, "Asia/Shanghai", ["하이커우", "haikou", "하이난"]),
    ("싼야", "CN", 18.25, 109.51, "Asia/Shanghai", ["싼야", "sanya", "산야"]),
    ("난닝", "CN", 22.82, 108.32, "Asia/Shanghai", ["난닝", "nanning"]),
    ("톈진", "CN", 39.13, 117.20, "Asia/Shanghai", ["톈진", "천진", "tianjin"]),
    # 대만
    ("타이베이", "TW", 25.03, 121.57, "Asia/Taipei", ["타이베이", "대만", "타이페이", "taipei", "지우펀", "예류", "스린"]),
    ("가오슝", "TW", 22.63, 120.30, "Asia/Taipei", ["가오슝", "고웅", "kaohsiung", "컨딩"]),
    ("타이중", "TW", 24.15, 120.68, "Asia/Taipei", ["타이중", "taichung", "일월담", "선월"]),
    ("타이난", "TW", 22.99, 120.21, "Asia/Taipei", ["타이난", "tainan"]),
    ("화롄", "TW", 23.99, 121.60, "Asia/Taipei", ["화롄", "화련", "hualien", "타로코"]),
    # 홍콩·마카오
    ("홍콩", "HK", 22.32, 114.17, "Asia/Hong_Kong", ["홍콩", "hongkong", "홍콩/마카오"]),
    ("마카오", "MO", 22.20, 113.54, "Asia/Macau", ["마카오", "macau", "마카우"]),
    # 태국
    ("방콕", "TH", 13.76, 100.50, "Asia/Bangkok", ["방콕", "bangkok", "파타야", "방콕/파타야"]),
    ("파타야", "TH", 12.93, 100.88, "Asia/Bangkok", ["파타야", "pattaya"]),
    ("치앙마이", "TH", 18.79, 98.99, "Asia/Bangkok", ["치앙마이", "chiangmai", "치앙라이"]),
    ("푸켓", "TH", 7.88, 98.39, "Asia/Bangkok", ["푸켓", "phuket", "피피섬"]),
    ("코사무이", "TH", 9.51, 100.01, "Asia/Bangkok", ["코사무이", "사무이", "kohsamui"]),
    ("끄라비", "TH", 8.09, 98.91, "Asia/Bangkok", ["끄라비", "krabi", "피피"]),
    ("후아힌", "TH", 12.57, 99.96, "Asia/Bangkok", ["후아힌", "huahin"]),
    # 베트남
    ("하노이", "VN", 21.03, 105.85, "Asia/Ho_Chi_Minh", ["하노이", "hanoi", "하롱베이", "하노이/하롱"]),
    ("하롱베이", "VN", 20.95, 107.08, "Asia/Ho_Chi_Minh", ["하롱베이", "하롱", "halong"]),
    ("호찌민", "VN", 10.82, 106.63, "Asia/Ho_Chi_Minh", ["호찌민", "호치민", "hochiminh", "사이공"]),
    ("다낭", "VN", 16.05, 108.22, "Asia/Ho_Chi_Minh", ["다낭", "danang", "호이안", "다낭/호이안", "후에"]),
    ("호이안", "VN", 15.88, 108.33, "Asia/Ho_Chi_Minh", ["호이안", "hoian"]),
    ("나트랑", "VN", 12.24, 109.19, "Asia/Ho_Chi_Minh", ["나트랑", "냐짱", "nhatrang"]),
    ("푸꾸옥", "VN", 10.22, 103.96, "Asia/Ho_Chi_Minh", ["푸꾸옥", "phuquoc"]),
    ("달랏", "VN", 11.94, 108.44, "Asia/Ho_Chi_Minh", ["달랏", "달랏/무이네", "dalat", "무이네"]),
    ("사파", "VN", 22.34, 103.84, "Asia/Ho_Chi_Minh", ["사파", "sapa"]),
    # 필리핀
    ("마닐라", "PH", 14.60, 120.98, "Asia/Manila", ["마닐라", "manila"]),
    ("세부", "PH", 10.32, 123.89, "Asia/Manila", ["세부", "cebu", "막탄"]),
    ("보홀", "PH", 9.65, 123.85, "Asia/Manila", ["보홀", "bohol", "타그빌라란"]),
    ("보라카이", "PH", 11.97, 121.92, "Asia/Manila", ["보라카이", "boracay", "칼리보"]),
    ("클락", "PH", 15.19, 120.56, "Asia/Manila", ["클락", "clark"]),
    ("다바오", "PH", 7.07, 125.61, "Asia/Manila", ["다바오", "davao"]),
    ("푸에르토프린세사", "PH", 9.74, 118.74, "Asia/Manila", ["푸에르토프린세사", "팔라완", "palawan"]),
    # 인도네시아·싱가포르·말레이시아
    ("발리", "ID", -8.65, 115.22, "Asia/Makassar", ["발리", "bali", "덴파사르", "우붓"]),
    ("자카르타", "ID", -6.21, 106.85, "Asia/Jakarta", ["자카르타", "jakarta"]),
    ("족자카르타", "ID", -7.80, 110.36, "Asia/Jakarta", ["족자", "yogyakarta", "보로부두르"]),
    ("싱가포르", "SG", 1.35, 103.82, "Asia/Singapore", ["싱가포르", "singapore"]),
    ("쿠알라룸푸르", "MY", 3.14, 101.69, "Asia/Kuala_Lumpur", ["쿠알라룸푸르", "kualalumpur", "쿠알라", "말레이시아"]),
    ("코타키나발루", "MY", 5.98, 116.07, "Asia/Kuala_Lumpur", ["코타키나발루", "kotakinabalu", "사바"]),
    ("페낭", "MY", 5.41, 100.33, "Asia/Kuala_Lumpur", ["페낭", "penang"]),
    ("랑카위", "MY", 6.35, 99.80, "Asia/Kuala_Lumpur", ["랑카위", "langkawi"]),
    # 캄보디아·라오스·미얀마·몽골
    ("씨엠립", "KH", 13.36, 103.86, "Asia/Phnom_Penh", ["씨엠립", "시엠립", "siemreap", "앙코르"]),
    ("프놈펜", "KH", 11.56, 104.92, "Asia/Phnom_Penh", ["프놈펜", "phnompenh", "캄보디아"]),
    ("비엔티안", "LA", 17.97, 102.63, "Asia/Vientiane", ["비엔티안", "vientiane", "라오스"]),
    ("루앙프라방", "LA", 19.89, 102.14, "Asia/Vientiane", ["루앙프라방", "luangprabang"]),
    ("양곤", "MM", 16.87, 96.20, "Asia/Yangon", ["양곤", "yangon", "미얀마"]),
    ("바간", "MM", 21.17, 94.86, "Asia/Yangon", ["바간", "bagan", "만달레이"]),
    ("울란바토르", "MN", 47.89, 106.91, "Asia/Ulaanbaatar", ["울란바토르", "ulaanbaatar", "몽골", "테를지"]),
    # 괌·사이판·하와이
    ("괌", "GU", 13.44, 144.79, "Pacific/Guam", ["괌", "guam"]),
    ("사이판", "MP", 15.19, 145.75, "Pacific/Saipan", ["사이판", "saipan", "마리아나"]),
    ("호놀룰루", "US", 21.31, -157.86, "Pacific/Honolulu", ["하와이", "호놀룰루", "honolulu", "hawaii", "마우이"]),
    # 미주
    ("뉴욕", "US", 40.71, -74.01, "America/New_York", ["뉴욕", "newyork"]),
    ("로스앤젤레스", "US", 34.05, -118.24, "America/Los_Angeles", ["로스앤젤레스", "la", "losangeles", "미서부"]),
    ("샌프란시스코", "US", 37.77, -122.42, "America/Los_Angeles", ["샌프란시스코", "sanfrancisco", "실리콘밸리"]),
    ("라스베이거스", "US", 36.17, -115.14, "America/Los_Angeles", ["라스베이거스", "lasvegas", "그랜드캐년"]),
    ("시애틀", "US", 47.61, -122.33, "America/Los_Angeles", ["시애틀", "seattle"]),
    ("시카고", "US", 41.88, -87.63, "America/Chicago", ["시카고", "chicago"]),
    ("워싱턴", "US", 38.91, -77.04, "America/New_York", ["워싱턴", "washington", "뉴욕/워싱턴"]),
    ("밴쿠버", "CA", 49.28, -123.12, "America/Vancouver", ["밴쿠버", "vancouver", "캘거리"]),
    ("토론토", "CA", 43.65, -79.38, "America/Toronto", ["토론토", "toronto", "나이아가라"]),
    # 유럽
    ("파리", "FR", 48.86, 2.35, "Europe/Paris", ["파리", "paris"]),
    ("로마", "IT", 41.90, 12.50, "Europe/Rome", ["로마", "rome", "바티칸"]),
    ("밀라노", "IT", 45.46, 9.19, "Europe/Rome", ["밀라노", "milan", "코모"]),
    ("베네치아", "IT", 45.44, 12.32, "Europe/Rome", ["베네치아", "베니스", "venice"]),
    ("피렌체", "IT", 43.77, 11.26, "Europe/Rome", ["피렌체", "florence", "토스카나"]),
    ("나폴리", "IT", 40.85, 14.27, "Europe/Rome", ["나폴리", "naples", "아말피", "포지타노", "소렌토", "폴리냐노"]),
    ("바르셀로나", "ES", 41.39, 2.17, "Europe/Madrid", ["바르셀로나", "barcelona"]),
    ("마드리드", "ES", 40.42, -3.70, "Europe/Madrid", ["마드리드", "madrid", "스페인"]),
    ("리스본", "PT", 38.72, -9.14, "Europe/Lisbon", ["리스본", "lisbon", "포르투갈", "포르투"]),
    ("런던", "GB", 51.51, -0.13, "Europe/London", ["런던", "london", "영국"]),
    ("에든버러", "GB", 55.95, -3.19, "Europe/London", ["에든버러", "edinburgh", "스코틀랜드"]),
    ("암스테르담", "NL", 52.37, 4.90, "Europe/Amsterdam", ["암스테르담", "amsterdam", "네덜란드"]),
    ("브뤼셀", "BE", 50.85, 4.35, "Europe/Brussels", ["브뤼셀", "brussels", "벨기에"]),
    ("프라하", "CZ", 50.08, 14.44, "Europe/Prague", ["프라하", "prague", "체코"]),
    ("비엔나", "AT", 48.21, 16.37, "Europe/Vienna", ["비엔나", "빈", "vienna", "오스트리아", "할슈타트"]),
    ("부다페스트", "HU", 47.50, 19.04, "Europe/Budapest", ["부다페스트", "budapest", "헝가리"]),
    ("뮌헨", "DE", 48.14, 11.58, "Europe/Berlin", ["뮌헨", "munich", "독일"]),
    ("베를린", "DE", 52.52, 13.41, "Europe/Berlin", ["베를린", "berlin"]),
    ("프랑크푸르트", "DE", 50.11, 8.68, "Europe/Berlin", ["프랑크푸르트", "frankfurt"]),
    ("취리히", "CH", 47.38, 8.54, "Europe/Zurich", ["취리히", "zurich", "스위스", "인터라켄", "루체른", "융프라우"]),
    ("잘츠부르크", "AT", 47.81, 13.05, "Europe/Vienna", ["잘츠부르크", "salzburg"]),
    ("두브로브니크", "HR", 42.65, 18.09, "Europe/Zagreb", ["두브로브니크", "dubrovnik", "크로아티아", "자그레브", "발칸"]),
    ("아테네", "GR", 37.98, 23.73, "Europe/Athens", ["아테네", "athens", "그리스", "산토리니", "미코노스"]),
    ("이스탄불", "TR", 41.01, 28.98, "Europe/Istanbul", ["이스탄불", "istanbul", "튀르키예", "터키", "카파도키아"]),
    ("스톡홀름", "SE", 59.33, 18.07, "Europe/Stockholm", ["스톡홀름", "stockholm", "스웨덴", "북유럽"]),
    ("코펜하겐", "DK", 55.68, 12.57, "Europe/Copenhagen", ["코펜하겐", "copenhagen", "덴마크"]),
    ("오슬로", "NO", 59.91, 10.75, "Europe/Oslo", ["오슬로", "oslo", "노르웨이", "피오르"]),
    ("헬싱키", "FI", 60.17, 24.94, "Europe/Helsinki", ["헬싱키", "helsinki", "핀란드"]),
    ("레이캬비크", "IS", 64.15, -21.94, "Atlantic/Reykjavik", ["레이캬비크", "아이슬란드", "iceland"]),
    ("모스크바", "RU", 55.75, 37.62, "Europe/Moscow", ["모스크바", "moscow", "러시아"]),
    ("블라디보스토크", "RU", 43.12, 131.89, "Asia/Vladivostok", ["블라디보스토크", "vladivostok", "연해주"]),
    ("상트페테르부르크", "RU", 59.94, 30.31, "Europe/Moscow", ["상트페테르부르크", "saintpetersburg"]),
    ("바르샤바", "PL", 52.23, 21.01, "Europe/Warsaw", ["바르샤바", "warsaw", "폴란드"]),
    # 중동·아프리카
    ("두바이", "AE", 25.20, 55.27, "Asia/Dubai", ["두바이", "dubai", "아랍에미리트"]),
    ("아부다비", "AE", 24.45, 54.38, "Asia/Dubai", ["아부다비", "abudhabi"]),
    ("도하", "QA", 25.29, 51.53, "Asia/Qatar", ["도하", "doha", "카타르"]),
    ("텔아비브", "IL", 32.09, 34.78, "Asia/Jerusalem", ["텔아비브", "이스라엘", "예루살렘"]),
    ("페트라", "JO", 30.32, 35.48, "Asia/Amman", ["요르단", "페트라", "petra", "와디럼"]),
    ("카이로", "EG", 30.04, 31.24, "Africa/Cairo", ["카이로", "이집트", "cairo"]),
    ("룩소르", "EG", 25.69, 32.64, "Africa/Cairo", ["룩소르", "luxor"]),
    ("마라케시", "MA", 31.63, -7.99, "Africa/Casablanca", ["마라케시", "모로코", "marrakech"]),
    ("나이로비", "KE", -1.29, 36.82, "Africa/Nairobi", ["케냐", "나이로비", "사파리"]),
    ("케이프타운", "ZA", -33.92, 18.42, "Africa/Johannesburg", ["케이프타운", "남아공", "capetown"]),
    ("몰디브", "MV", 4.18, 73.51, "Indian/Maldives", ["몰디브", "말레", "maldives"]),
    ("콜롬보", "LK", 6.93, 79.85, "Asia/Colombo", ["스리랑카", "콜롬보", "srilanka"]),
    # 오세아니아
    ("시드니", "AU", -33.87, 151.21, "Australia/Sydney", ["시드니", "sydney", "호주"]),
    ("멜버른", "AU", -37.81, 144.96, "Australia/Melbourne", ["멜버른", "melbourne"]),
    ("브리즈번", "AU", -27.47, 153.03, "Australia/Brisbane", ["브리즈번", "brisbane", "골드코스트"]),
    ("케언스", "AU", -16.92, 145.77, "Australia/Brisbane", ["케언스", "cairns", "그레이트배리어리프"]),
    ("오클랜드", "NZ", -36.85, 174.76, "Pacific/Auckland", ["뉴질랜드", "오클랜드", "auckland"]),
    ("퀸스타운", "NZ", -45.03, 168.66, "Pacific/Auckland", ["퀸스타운", "queenstown"]),
    # 남미
    ("상파울루", "BR", -23.55, -46.63, "America/Sao_Paulo", ["브라질", "상파울루", "brazil"]),
    ("리마", "PE", -12.05, -77.04, "America/Lima", ["페루", "리마", "마추픽추"]),
    ("칸쿤", "MX", 21.16, -86.85, "America/Cancun", ["칸쿤", "멕시코", "cancun"]),
]

SCHENGEN = {"FR", "IT", "ES", "PT", "NL", "BE", "CZ", "AT", "HU", "DE", "CH", "HR", "GR", "SE", "DK", "NO", "FI", "IS", "PL"}

# 국가 정보: 이름 / 전압 / 플러그 / 어댑터 안내 / 입국(비자) / 세관(반입 제한)
_COUNTRIES = {
    "JP": {
        "name": "일본", "volt": "100V", "plug": "A형(납작 2핀)",
        "adapter": "돼지코(변환 플러그)를 챙겨 주세요",
        "visa": "무비자 90일. '비짓재팬웹'에 입국 정보를 미리 등록하면 수속이 빨라요.",
        "customs": "일본은 육류·육가공품(소시지·육포·베이컨 등)과 육류 성분이 든 라면 스프를 반입할 수 없어요. 적발되면 벌금(최대 100만엔)이나 입국 거부 사례가 있으니 가방에 넣지 마세요.",
    },
    "CN": {
        "name": "중국", "volt": "220V", "plug": "A·C·I형",
        "adapter": "콘센트 모양이 달라 멀티어댑터를 챙겨 주세요",
        "visa": "관광 목적 30일 무비자 (2028.12.31까지 연장, 2026.12.1 발표). 출발 전 온라인 입국신고서 안내를 여행사에 확인해 주세요.",
        "customs": "중국은 육류·육가공품과 생과일·채소 반입이 제한돼요. 라면 등 가공식품은 소량만 가져가고, 육류 성분 스프는 신고 대상입니다.",
    },
    "TW": {
        "name": "대만", "volt": "110V", "plug": "A·B형",
        "adapter": "110V라 변압기와 어댑터를 함께 준비해 주세요(호텔 220V 겸용 여부 확인)",
        "visa": "무비자 90일. 출발 전 여권과 항공권 정보를 확인해 주세요.",
        "customs": "대만은 검역이 아주 엄격해요. 육류·육가공품(소시지·육포)과 육류 성분이 든 라면 스프, 생과일·채소는 반입 금지이며 적발 시 최대 100만 대만달러 벌금이 부과될 수 있어요.",
    },
    "HK": {
        "name": "홍콩", "volt": "220V", "plug": "G형(영국식 3핀)",
        "adapter": "영국식 콘센트라 어댑터가 필요해요",
        "visa": "무비자 90일.",
        "customs": "홍콩은 육류·가금류 제품 반입이 제한돼요. 소량이라도 신고를 권장합니다.",
    },
    "MO": {
        "name": "마카오", "volt": "220V", "plug": "G형(영국식 3핀)",
        "adapter": "영국식 콘센트라 어댑터가 필요해요",
        "visa": "무비자 90일.",
        "customs": "마카오는 육류·가공육 반입에 제한이 있어요.",
    },
    "TH": {
        "name": "태국", "volt": "220V", "plug": "A·B·C형",
        "adapter": "한국 플러그가 대체로 맞지만 멀티어댑터를 권장해요",
        "visa": "무비자 입국. 도착 3일 이내 'TDAC(태국 디지털 도착카드)'를 온라인으로 작성해야 해요(무료).",
        "customs": "태국은 육류·육가공품 반입에 제한이 있어요. 라면 스프 등은 소량만 가져가세요.",
    },
    "VN": {
        "name": "베트남", "volt": "220V", "plug": "A·C형",
        "adapter": "한국 플러그가 대체로 맞지만 멀티어댑터를 권장해요",
        "visa": "무비자 45일. 전자비자(e-visa)로도 입국할 수 있어요.",
        "customs": "베트남은 육류·가공육 반입에 제한이 있어요.",
    },
    "PH": {
        "name": "필리핀", "volt": "220V", "plug": "A·B형",
        "adapter": "모양이 달라 어댑터를 권장해요(일부 지역 110V)",
        "visa": "무비자 30일. 입국 전 'eTravel' 온라인 등록이 필요해요.",
        "customs": "필리핀은 육류·육가공품 반입이 엄격히 제한돼요.",
    },
    "SG": {
        "name": "싱가포르", "volt": "230V", "plug": "G형(영국식 3핀)",
        "adapter": "영국식 콘센트라 어댑터가 필요해요",
        "visa": "무비자 90일. 도착 3일 이내 'SG Arrival Card'를 온라인으로 작성해 주세요(무료).",
        "customs": "싱가포르는 육류 반입이 제한되고 껌 반입도 금지돼 있어요(치료용 예외).",
    },
    "MY": {
        "name": "말레이시아", "volt": "240V", "plug": "G형(영국식 3핀)",
        "adapter": "영국식 콘센트라 어댑터가 필요해요",
        "visa": "무비자 90일. 도착 3일 이내 'MDAC(전자입국카드)'를 온라인으로 작성해 주세요(무료, 대행 사이트 사기 주의).",
        "customs": "말레이시아는 육류·육가공품 반입에 제한이 있어요.",
    },
    "ID": {
        "name": "인도네시아", "volt": "230V", "plug": "C·F형",
        "adapter": "한국 플러그를 그대로 쓸 수 있어요",
        "visa": "무비자 30일. 발리 방문 시 관광세(1인 15만 루피아)를 별도로 내야 해요.",
        "customs": "인도네시아는 육류·가공육 반입에 제한이 있어요.",
    },
    "KH": {
        "name": "캄보디아", "volt": "230V", "plug": "A·C형",
        "adapter": "멀티어댑터를 챙겨 주세요",
        "visa": "무비자 30일. 입국 전 'e-Arrival Card' 온라인 작성이 필요해요.",
        "customs": "캄보디아는 육류·가공육 반입에 제한이 있어요.",
    },
    "LA": {
        "name": "라오스", "volt": "230V", "plug": "A·B·C형",
        "adapter": "멀티어댑터를 챙겨 주세요",
        "visa": "무비자 30일.",
        "customs": "라오스는 육류·가공육 반입에 제한이 있어요.",
    },
    "MM": {
        "name": "미얀마", "volt": "230V", "plug": "A·C·D·F·G형",
        "adapter": "멀티어댑터를 챙겨 주세요",
        "visa": "비자가 필요해요(전자비자 가능) — 여행사 안내를 확인해 주세요.",
        "customs": "미얀마는 육류·가공육 반입에 제한이 있어요.",
    },
    "MN": {
        "name": "몽골", "volt": "220V", "plug": "C·F형",
        "adapter": "한국 플러그를 그대로 쓸 수 있어요",
        "visa": "무비자 90일.",
    },
    "GU": {
        "name": "괌(미국령)", "volt": "120V", "plug": "A·B형",
        "adapter": "120V라 변압기와 어댑터를 준비해 주세요",
        "visa": "미국령이에요. 미국 비자가 없으면 'ESTA' 사전 승인이 필요해요.",
        "customs": "미국 규정이 적용돼 육류·육가공품, 생과일·채소·씨앗 반입이 금지돼요. 신고하지 않으면 벌금이 부과될 수 있어요.",
    },
    "MP": {
        "name": "사이판(미국령)", "volt": "120V", "plug": "A·B형",
        "adapter": "120V라 변압기와 어댑터를 준비해 주세요",
        "visa": "미국령이에요. 미국 비자가 없으면 'ESTA' 사전 승인이 필요해요.",
        "customs": "미국 규정이 적용돼 육류·육가공품, 생과일·채소·씨앗 반입이 금지돼요. 신고하지 않으면 벌금이 부과될 수 있어요.",
    },
    "US": {
        "name": "미국", "volt": "120V", "plug": "A·B형",
        "adapter": "120V라 변압기와 어댑터를 준비해 주세요",
        "visa": "미국 비자가 없으면 'ESTA' 사전 승인이 필요해요.",
        "customs": "미국은 육류·육가공품, 생과일·채소·씨앗 반입이 금지돼요. 신고하지 않으면 1,000달러 이상 벌금이 부과될 수 있어요.",
    },
    "CA": {
        "name": "캐나다", "volt": "120V", "plug": "A·B형",
        "adapter": "120V라 변압기와 어댑터를 준비해 주세요",
        "visa": "전자여행허가(eTA)가 필요해요.",
        "customs": "캐나다는 육류·유제품·생과일·채소를 반드시 신고해야 하고, 신고하지 않으면 벌금이 부과될 수 있어요.",
    },
    "AU": {
        "name": "호주", "volt": "230V(240V)", "plug": "I형",
        "adapter": "호주식 콘센트라 어댑터가 필요해요",
        "visa": "호주 전자여행허가(ETA)가 필요해요.",
        "customs": "호주는 세계에서 검역이 가장 엄격한 나라예요. 육류·육가공품, 육류 성분 라면 스프, 생과일·채소·씨앗·견과류는 반입 금지이거나 신고 대상이고, 신고하지 않으면 고액 벌금과 비자 취소까지 가능해요.",
    },
    "NZ": {
        "name": "뉴질랜드", "volt": "230V", "plug": "I형",
        "adapter": "호주식 콘센트라 어댑터가 필요해요",
        "visa": "뉴질랜드 전자여행허가(NZeTA)가 필요해요.",
        "customs": "뉴질랜드도 검역이 매우 엄격해요. 육류·육가공품, 육류 성분 라면 스프, 생과일·채소·꿀·씨앗은 반입 금지 또는 신고 대상이며, 미신고 시 현장 과태료(NZD 400부터)가 부과돼요.",
    },
    "GB": {
        "name": "영국", "volt": "230V", "plug": "G형(영국식 3핀)",
        "adapter": "영국식 콘센트라 어댑터가 필요해요",
        "visa": "무비자 90일. 전자여행허가(UK ETA)를 출발 전 신청해야 해요.",
        "customs": "영국은 육류·유제품·생과일 반입이 제한돼요. 라면 스프 등 육류 성분 제품은 신고 대상입니다.",
    },
    "TR": {
        "name": "튀르키예", "volt": "220V", "plug": "C·F형",
        "adapter": "한국 플러그를 그대로 쓸 수 있어요",
        "visa": "무비자 90일.",
        "customs": "튀르키예는 육류·유제품 반입에 제한이 있어요.",
    },
    "AE": {
        "name": "아랍에미리트", "volt": "230V", "plug": "G형(영국식 3핀)",
        "adapter": "영국식 콘센트라 어댑터가 필요해요",
        "visa": "무비자 90일.",
        "customs": "아랍에미리트는 돼지고기 제품 반입이 제한돼요.",
    },
    "QA": {
        "name": "카타르", "volt": "240V", "plug": "G형(영국식 3핀)",
        "adapter": "영국식 콘센트라 어댑터가 필요해요",
        "visa": "무비자 90일.",
        "customs": "카타르는 돼지고기 제품과 주류 반입이 제한돼요.",
    },
    "IL": {
        "name": "이스라엘", "volt": "230V", "plug": "C·H형",
        "adapter": "H형 콘센트가 많아 어댑터를 권장해요",
        "visa": "무비자 90일.",
        "customs": "이스라엘은 육류·유제품 반입에 제한이 있어요.",
    },
    "JO": {
        "name": "요르단", "volt": "230V", "plug": "C·D·F·G·J형",
        "adapter": "멀티어댑터를 챙겨 주세요",
        "visa": "비자 필요(도착비자 또는 전자비자) — 여행사 안내를 확인해 주세요.",
        "customs": "요르단은 돼지고기 제품 반입이 제한돼요.",
    },
    "EG": {
        "name": "이집트", "volt": "220V", "plug": "C·F형",
        "adapter": "한국 플러그를 그대로 쓸 수 있어요",
        "visa": "비자가 필요해요(도착비자 발급 가능) — 여행사 안내를 확인해 주세요.",
        "customs": "이집트는 육류·유제품 반입에 제한이 있어요.",
    },
    "MA": {
        "name": "모로코", "volt": "220V", "plug": "C·E형",
        "adapter": "한국 플러그가 대체로 맞아요",
        "visa": "무비자 90일.",
    },
    "KE": {
        "name": "케냐", "volt": "240V", "plug": "G형(영국식 3핀)",
        "adapter": "영국식 콘센트라 어댑터가 필요해요",
        "visa": "전자여행허가(eTA)가 필요해요.",
        "customs": "케냐는 육류·식물류 반입이 엄격히 제한돼요.",
    },
    "ZA": {
        "name": "남아프리카공화국", "volt": "230V", "plug": "M·N·C형",
        "adapter": "둥근 3핀(M형) 어댑터가 필요해요",
        "visa": "무비자 90일.",
        "customs": "남아공은 육류·유제품·생과일 반입이 제한돼요.",
    },
    "MV": {
        "name": "몰디브", "volt": "230V", "plug": "G·A·D·J형",
        "adapter": "리조트에 따라 달라 멀티어댑터를 권장해요",
        "visa": "무비자 30일. 'IMUGA' 입국신고서를 온라인으로 작성해 주세요.",
        "customs": "몰디브는 돼지고기 제품과 주류 반입이 금지돼 있어요.",
    },
    "LK": {
        "name": "스리랑카", "volt": "230V", "plug": "D·G·M형",
        "adapter": "멀티어댑터를 챙겨 주세요",
        "visa": "전자여행허가(ETA)가 필요해요.",
        "customs": "스리랑카는 육류·유제품 반입에 제한이 있어요.",
    },
    "RU": {
        "name": "러시아", "volt": "220V", "plug": "C·F형",
        "adapter": "한국 플러그를 그대로 쓸 수 있어요",
        "visa": "비자 또는 전자비자 필요 — 여행사 안내를 확인해 주세요.",
        "customs": "러시아는 육류·유제품 반입에 제한이 있어요.",
    },
    "BR": {
        "name": "브라질", "volt": "127V", "plug": "N·C형",
        "adapter": "127V라 변압기와 어댑터가 필요해요",
        "visa": "무비자 90일.",
    },
    "PE": {
        "name": "페루", "volt": "220V", "plug": "A·C형",
        "adapter": "모양이 달라 어댑터를 권장해요",
        "visa": "무비자 90일.",
    },
    "MX": {
        "name": "멕시코", "volt": "127V", "plug": "A·B형",
        "adapter": "127V라 변압기와 어댑터가 필요해요",
        "visa": "무비자 90일(여행 목적).",
    },
}

_SCHENGEN_DEFAULT = {
    "volt": "230V", "plug": "C·F형", "adapter": "한국 플러그를 대체로 그대로 쓸 수 있어요(접지형 주의)",
    "visa": "무비자 90일(180일 중 90일). 2026년부터 시행되는 EES(입국·출국 자동등록) 안내를 출발 전 확인해 주세요.",
    "customs": "EU는 한국에서 출발할 때 육류·육가공품과 유제품을 개인 소지품으로도 반입할 수 없어요. 라면 스프의 육류 성분도 주의하고, 생과일·채소도 제한됩니다.",
}


def country_info(cc):
    """국가 코드 → 전압·플러그·입국·세관 정보 (없으면 셰겐 기본값/일반값)."""
    info = _COUNTRIES.get(cc)
    if info:
        return info
    if cc in SCHENGEN:
        base = {"name": "유럽", "customs": _SCHENGEN_DEFAULT["customs"]}
        base.update(_SCHENGEN_DEFAULT)
        return base
    return {
        "name": cc,
        "volt": None, "plug": None, "adapter": "멀티어댑터를 챙기시면 대부분 해결돼요",
        "visa": "입국 규정은 여행사 최종 안내를 확인해 주세요.",
        "customs": None,
    }


# ---------------------------------------------------------------- 유틸
def _key(s):
    return re.sub(r"[\s\-/·,\.\(\)]", "", str(s or "")).lower()


_ALIASES = {}
for _idx, _ct in enumerate(_CITIES):
    for _name in set(_ct[5]) | {_ct[0]}:
        _ALIASES[_key(_name)] = _idx


def _pct(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def parse_date(value):
    """'2026.12.20' / '2026-12-20' / '20261220' / '2026.12.20 토' → date"""
    if isinstance(value, date) and not isinstance(value, datetime):
        return value
    s = str(value or "")
    m = re.search(r"(20\d{2})[.\-/년\s]*(\d{1,2})[.\-/월\s]*(\d{1,2})", s)
    if not m:
        return None
    try:
        return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError:
        return None


def _fmt_md(d):
    return "%d.%02d" % (d.month, d.day)


def _fmt_ymd_dow(d):
    return "%d.%02d.%02d(%s)" % (d.year, d.month, d.day, "월화수목금토일"[d.weekday()])


# ---------------------------------------------------------------- 캐시
def _cache_path(name="guide_cache.json"):
    base = os.environ.get("DATA_DIR") or os.getcwd()
    return os.path.join(base, name)


def _cache_read():
    try:
        with open(_cache_path(), encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def _cache_write(data):
    try:
        path = _cache_path()
        tmp = path + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False)
        os.replace(tmp, path)
    except Exception:
        pass


def _cache_get(key, ttl):
    data = _cache_read()
    item = data.get(key)
    if not item:
        return None
    if time.time() - (item.get("ts") or 0) > ttl:
        return None
    return item.get("v")


def _cache_put(key, value):
    data = _cache_read()
    data[key] = {"ts": time.time(), "v": value}
    if len(data) > 400:  # 오래된 것 정리
        items = sorted(data.items(), key=lambda kv: kv[1].get("ts") or 0, reverse=True)[:300]
        data = dict(items)
    _cache_write(data)


# ---------------------------------------------------------------- 장소 찾기
def _from_table(text):
    k = _key(text)
    if not k:
        return None
    if k in _ALIASES:
        return _ALIASES[k]
    # 부분 일치 (긴 별칭 우선)
    best = None
    for alias, idx in _ALIASES.items():
        if len(alias) >= 2 and (alias in k or k in alias):
            if best is None or len(alias) > best[0]:
                best = (len(alias), idx)
    return best[1] if best else None


def _from_geo(name, timeout):
    try:
        r = requests.get(
            GEO_URL,
            params={"name": name, "count": 1, "language": "ko"},
            timeout=timeout,
            headers=HEADERS,
        )
        r.raise_for_status()
        res = (r.json() or {}).get("results") or []
        if not res:
            return None
        g = res[0]
        lat, lon = g.get("latitude"), g.get("longitude")
        if lat is None or lon is None:
            return None
        return {
            "name": g.get("name") or name,
            "cc": (g.get("country_code") or "").upper(),
            "lat": float(lat),
            "lon": float(lon),
            "tz": g.get("timezone") or "UTC",
            "source": "geocode",
        }
    except Exception:
        return None


def resolve_destination(cities, title, override, remain):
    """여행지 후보 → {name, cc, lat, lon, tz, source} 또는 None"""
    skip = {"인천", "서울", "김포", "부산", "대구", "청주", "무안", "양양", "제주", "한국"}
    cands = []
    if override:
        cands.append(str(override).strip())
    for c in cities or []:
        c = str(c or "").strip()
        if c and c not in cands and _key(c) not in skip:
            cands.append(c)
    # 도시명이 없으면 제목에서 찾는다
    title = str(title or "")
    for cand in list(cands):
        idx = _from_table(cand)
        if idx is not None:
            ct = _CITIES[idx]
            return {
                "name": ct[0], "cc": ct[1], "lat": ct[2], "lon": ct[3], "tz": ct[4],
                "source": "table", "matched": cand,
            }
    if title:
        idx = _from_table(title)
        if idx is not None:
            ct = _CITIES[idx]
            return {
                "name": ct[0], "cc": ct[1], "lat": ct[2], "lon": ct[3], "tz": ct[4],
                "source": "table", "matched": "title",
            }
    # 표에 없으면 지오코딩 1회
    for cand in cands:
        if not cand:
            continue
        g = _from_geo(cand, max(1.2, min(3.0, remain())))
        if g:
            g["matched"] = cand
            return g
    return None


# ---------------------------------------------------------------- 날씨
_WMO = {
    0: "맑음", 1: "대체로 맑음", 2: "구름 조금", 3: "구름 많음",
    45: "안개", 48: "안개",
    51: "이슬비", 53: "이슬비", 55: "이슬비",
    56: "어는 이슬비", 57: "어는 이슬비",
    61: "비", 63: "비", 65: "강한 비",
    66: "어는 비", 67: "어는 비",
    71: "눈", 73: "눈", 75: "많은 눈", 77: "눈",
    80: "소나기", 81: "소나기", 82: "강한 소나기",
    85: "소나기 눈", 86: "많은 눈",
    95: "뇌우", 96: "뇌우·우박", 99: "뇌우·우박",
}


def _wmo_text(code):
    try:
        return _WMO.get(int(code), "")
    except (TypeError, ValueError):
        return ""


def _get_json(url, params, timeout):
    r = requests.get(url, params=params, timeout=timeout, headers=HEADERS)
    r.raise_for_status()
    return r.json() or {}


def _forecast(dest, dep, trip_days, timeout):
    """출발일이 가까우면 실제 예보 (출발일부터 최대 3일)."""
    today = date.today()
    end = dep + timedelta(days=max(0, min(trip_days - 1, 2)))
    horizon = today + timedelta(days=14)  # Open-Meteo 예보 제공 범위
    if end > horizon:
        end = horizon
    if end < dep:
        return None
    key = "fc:%s:%s:%.2f:%.2f" % (dep.isoformat(), end.isoformat(), round(dest["lat"], 2), round(dest["lon"], 2))
    cached = _cache_get(key, 3 * 3600)
    if cached:
        return cached
    data = _get_json(
        FC_URL,
        {
            "latitude": round(dest["lat"], 4),
            "longitude": round(dest["lon"], 4),
            "daily": "temperature_2m_max,temperature_2m_min,precipitation_probability_max,weather_code",
            "timezone": "auto",
            "start_date": dep.isoformat(),
            "end_date": end.isoformat(),
        },
        timeout,
    )
    daily = data.get("daily") or {}
    days = daily.get("time") or []
    if not days:
        return None
    rows = []
    for i, t in enumerate(days):
        hi = _pct((daily.get("temperature_2m_max") or [None] * len(days))[i])
        lo = _pct((daily.get("temperature_2m_min") or [None] * len(days))[i])
        pop = _pct((daily.get("precipitation_probability_max") or [None] * len(days))[i])
        code = (daily.get("weather_code") or [None] * len(days))[i]
        if hi is None and lo is None:
            continue
        rows.append({"date": t, "hi": hi, "lo": lo, "pop": pop, "code": code})
    if not rows:
        return None
    out = {"kind": "forecast", "rows": rows, "asof": today.isoformat()}
    _cache_put(key, out)
    return out


def _normals(dest, month, timeout):
    """14일 밖이면 최근 3년 실측으로 그 달 평년값을 계산."""
    key = "nm:%02d:%.2f:%.2f" % (month, round(dest["lat"], 2), round(dest["lon"], 2))
    cached = _cache_get(key, 30 * 24 * 3600)
    if cached:
        return cached
    today = date.today()
    start = date(today.year - 3, 1, 1)
    end = today - timedelta(days=7)
    if end <= start:
        return None
    data = _get_json(
        ARCH_URL,
        {
            "latitude": round(dest["lat"], 4),
            "longitude": round(dest["lon"], 4),
            "daily": "temperature_2m_max,temperature_2m_min,precipitation_sum",
            "timezone": "auto",
            "start_date": start.isoformat(),
            "end_date": end.isoformat(),
        },
        timeout,
    )
    daily = data.get("daily") or {}
    times = daily.get("time") or []
    his = daily.get("temperature_2m_max") or []
    los = daily.get("temperature_2m_min") or []
    prs = daily.get("precipitation_sum") or []
    hi_sum = lo_sum = 0.0
    hi_n = lo_n = 0
    rainy = 0
    per_year = {}
    for i, t in enumerate(times):
        try:
            m = int(str(t)[5:7])
            y = str(t)[:4]
        except Exception:
            continue
        if m != month:
            continue
        per_year.setdefault(y, {"n": 0, "rain": 0})
        per_year[y]["n"] += 1
        hi = _pct(his[i] if i < len(his) else None)
        lo = _pct(los[i] if i < len(los) else None)
        pr = _pct(prs[i] if i < len(prs) else None)
        if hi is not None:
            hi_sum += hi
            hi_n += 1
        if lo is not None:
            lo_sum += lo
            lo_n += 1
        if pr is not None and pr >= 1.0:
            rainy += 1
            per_year[y]["rain"] += 1
    if not hi_n and not lo_n:
        return None
    # 한 달에 비 온 날: 한 달 치 자료가 거의 다 있는 해만 평균
    full_years = [v for v in per_year.values() if v["n"] >= 25]
    if full_years:
        rainy_days = round(sum(v["rain"] for v in full_years) / float(len(full_years)))
    else:
        rainy_days = round(rainy / max(1, len(per_year)))
    out = {
        "kind": "normal",
        "month": month,
        "hi": round(hi_sum / hi_n, 1) if hi_n else None,
        "lo": round(lo_sum / lo_n, 1) if lo_n else None,
        "rainy_days": rainy_days,
        "samples": sum(v["n"] for v in per_year.values()),
        "years": len(per_year),
    }
    _cache_put(key, out)
    return out


def _season_hint(month, lat):
    """날씨 API 실패 시 지역·계절 폴백 문구."""
    north = lat >= 0
    m = month if north else ((month + 5) % 12) + 1
    abslat = abs(lat)
    if abslat < 15:
        return "연중 덥고 습한 편이에요. 얇고 통풍 잘 되는 옷과 자외선 차단제를 챙겨 주세요."
    if abslat < 25:
        if m in (12, 1, 2):
            return "건기로 낮은 따뜻하고 아침저녁은 선선해요. 얇은 겉옷을 챙겨 주세요."
        if m in (6, 7, 8, 9):
            return "우기로 소나기가 잦고 습해요. 우산과 얇은 옷을 챙겨 주세요."
        return "낮에는 덥고 습해요. 얇은 옷과 우산을 챙겨 주세요."
    if m in (12, 1, 2):
        return "겨울로 쌀쌀하거나 추워요. 두꺼운 겉옷과 방한용품을 챙겨 주세요."
    if m in (3, 4, 5):
        return "봄 날씨로 일교차가 커요. 얇은 겉옷을 꼭 챙겨 주세요."
    if m in (6, 7, 8):
        return "여름으로 덥고 습해요. 얇은 옷과 자외선 차단제를 챙겨 주세요."
    return "가을로 선선하고 일교차가 커요. 겉옷을 챙겨 주세요."


def _clothes(hi, lo):
    tips = []
    ref = hi if hi is not None else lo
    if ref is None:
        return ""
    if ref >= 28:
        tips.append("반팔·반바지 같은 얇은 옷")
    elif ref >= 23:
        tips.append("반팔이나 얇은 긴팔")
    elif ref >= 17:
        tips.append("긴팔에 얇은 가디건")
    elif ref >= 10:
        tips.append("니트나 재킷")
    elif ref >= 3:
        tips.append("코트나 두꺼운 재킷")
    else:
        tips.append("패딩·장갑·목도리 같은 방한용품")
    if hi is not None and lo is not None and (hi - lo) >= 8 and lo <= 20:
        tips.append("얇은 겉옷 챙기기(일교차 큼)")
    elif lo is not None and lo <= 3 and ref >= 10:
        tips.append("아침저녁 겉옷")
    return " / ".join(tips)


def get_weather(dest, dep, trip_days, remain):
    """(weather dict) — 실패해도 예외 없이 kind='none' 또는 'hint'."""
    timeout = max(1.5, min(6.0, remain()))
    if not dest:
        return {"kind": "none", "reason": "dest"}
    if not dep:
        return {"kind": "none", "reason": "date"}
    try:
        days_until = (dep - date.today()).days
        if -1 <= days_until <= 14:
            fc = _forecast(dest, dep, trip_days, timeout)
            if fc:
                return fc
    except Exception:
        pass
    try:
        month = (dep + timedelta(days=max(0, trip_days // 2))).month
        nm = _normals(dest, month, max(1.5, min(6.0, remain())))
        if nm:
            return nm
    except Exception:
        pass
    return {"kind": "hint", "month": dep.month if dep else date.today().month,
            "hint": _season_hint(dep.month if dep else date.today().month, dest.get("lat") or 35)}


# ---------------------------------------------------------------- 시차·전압
def time_diff_text(dest, dep):
    tz = (dest or {}).get("tz")
    if not tz or ZoneInfo is None:
        return None
    try:
        day = dep or date.today()
        probe = datetime.combine(day, dtime(12, 0))
        local = probe.replace(tzinfo=ZoneInfo(tz))
        seoul = probe.replace(tzinfo=ZoneInfo("Asia/Seoul"))
        diff = (local.utcoffset() - seoul.utcoffset()).total_seconds() / 3600.0
    except Exception:
        return None
    diff = round(diff * 2) / 2.0
    if diff == 0:
        return {"hours": 0, "text": "시차 없음 (한국과 같아요)", "example": None}
    h = abs(int(diff))
    half = abs(diff - int(diff)) > 0.1
    amount = "%d시간" % h + (" 30분" if half else "")
    fast = "빠름" if diff > 0 else "느림"
    # 한국 12:00 기준 현지 시각
    local_hour = 12 + diff
    lh = int(local_hour)
    lm = int(round((local_hour - lh) * 60))
    ex = "(한국 12:00 = 현지 %02d:%02d)" % (lh % 24, lm)
    return {"hours": diff, "text": "한국보다 %s %s" % (amount, fast), "example": ex}


def plug_line(dest):
    if not dest:
        return None
    info = country_info(dest.get("cc"))
    volt = info.get("volt")
    plug = info.get("plug")
    adapter = info.get("adapter")
    if not volt and not plug:
        return adapter
    bits = []
    if volt:
        bits.append(volt)
    if plug:
        bits.append(plug)
    head = " · ".join(bits)
    return "%s, %s" % (head, adapter) if adapter else head


# ---------------------------------------------------------------- 준비물
def packing_list(dest, weather, title):
    items = ["여권 · 전자항공권 · 여권 사본"]
    items.append("해외결제 카드 + 소액 현지화폐")
    items.append("상비약(소화제·진통제·밴드·멀미약), 개인 복용약")
    items.append("로밍·유심·eSIM 중 하나 (출발 전 개통 확인)")
    items.append("보조배터리·충전기·멀티어댑터")

    hi = weather.get("hi")
    lo = weather.get("lo")
    if weather.get("kind") == "forecast":
        rows = weather.get("rows") or []
        his = [r["hi"] for r in rows if r.get("hi") is not None]
        los = [r["lo"] for r in rows if r.get("lo") is not None]
        hi = max(his) if his else None
        lo = min(los) if los else None
        if any((r.get("pop") or 0) >= 50 for r in rows):
            items.append("접이식 우산 (비 예보)")
    if hi is None and lo is None:
        pass
    else:
        if hi is not None and hi >= 27:
            items.append("선크림·모자·선글라스")
        if lo is not None and lo <= 3:
            items.append("핫팩·장갑·목도리")
        elif lo is not None and lo <= 10:
            items.append("따뜻한 겉옷")
        if weather.get("kind") == "normal" and (weather.get("rainy_days") or 0) >= 8:
            items.append("접이식 우산")
    cc = (dest or {}).get("cc")
    lat = (dest or {}).get("lat") or 0
    if abs(lat) < 25 and cc not in ("AU", "NZ", "ZA", "BR", "PE"):
        items.append("모기 기피제·벌레 물림 약")
    t = str(title or "")
    if re.search(r"워터파크|리조트|해변|비치|풀빌라|호핑", t):
        items.append("수영복·아쿠아슈즈·방수팩")
    # 중복 정리, 7개까지
    out = []
    for it in items:
        if it not in out:
            out.append(it)
    return out[:7]


# ---------------------------------------------------------------- 본문
def _flight_line(flights, label):
    if not flights:
        return None
    f = flights[0] if label == "가는편" else flights[-1]
    if not f:
        return None
    bits = []
    if f.get("flight"):
        bits.append(str(f["flight"]))
    if f.get("from"):
        bits.append(str(f["from"]))
    if f.get("dep_time"):
        bits.append(str(f["dep_time"]))
    if f.get("to"):
        bits.append("→ " + str(f["to"]))
    if f.get("arr_time"):
        bits.append(str(f["arr_time"]))
    if len(bits) < 2:
        return None
    return " ".join(bits)


def _trip_len_text(ctx, dep):
    dur = ctx.get("duration_text") or ""
    if dur:
        return dur
    days = ctx.get("days")
    nights = ctx.get("nights")
    if days and nights is not None:
        return "%s박 %s일" % (nights, days)
    return ""


def build_guide(ctx, budget=7.0):
    """ctx: cities, title, dep_date, days, nights, duration_text, meeting, meeting_dt, flights, dest(수동)"""
    started = time.time()

    def remain():
        return max(0.8, budget - (time.time() - started))

    title = str(ctx.get("title") or "").strip()
    title = re.sub(r"^\s*(상품명|상품|제목|이벤트명)\s*[:：]\s*", "", title)
    dep = parse_date(ctx.get("dep_date"))
    trip_days = ctx.get("days") or (ctx.get("nights") or 0) + 1 or 1
    try:
        trip_days = max(1, int(trip_days))
    except (TypeError, ValueError):
        trip_days = 1

    dest = resolve_destination(ctx.get("cities"), title, ctx.get("dest"), remain)
    weather = get_weather(dest, dep, trip_days, remain)
    tdiff = time_diff_text(dest, dep)
    plug = plug_line(dest)
    cc = (dest or {}).get("cc") or ""
    cinfo = country_info(cc) if cc else {}
    visa = cinfo.get("visa")
    customs = cinfo.get("customs")

    L = []
    # 1) 인사말
    hello = "안녕하세요 😊"
    if title:
        L.append(hello)
        L.append("%s 여행 준비사항 안내드립니다." % title)
    else:
        L.append(hello)
        L.append("여행 준비사항 안내드립니다.")
    L.append("")

    # 상품 요약
    head = []
    if dep:
        head.append("출발일 %s" % _fmt_ymd_dow(dep))
    trip = _trip_len_text(ctx, dep)
    if trip:
        head.append(trip)
    if head:
        L.append("📅 " + " · ".join(head))
    out_fl = _flight_line(ctx.get("flights") or [], "가는편")
    ret_fl = _flight_line(ctx.get("flights") or [], "오는편")
    if out_fl:
        L.append("✈️ " + out_fl)
    if ret_fl and ret_fl != out_fl:
        L.append("   (귀국) " + ret_fl)
    if dep or out_fl:
        L.append("")

    # 2) 공항 미팅
    L.append("📍 공항 미팅")
    meeting = str(ctx.get("meeting") or "").strip()
    meeting_dt = str(ctx.get("meeting_dt") or "").strip()
    if meeting or meeting_dt:
        meeting = re.sub(r"\s+", " ", meeting)
        if len(meeting) > 160:
            meeting = meeting[:158] + "…"
        line = " ".join(x for x in [meeting_dt, meeting] if x)
        L.append(line)
    else:
        L.append("출발 2시간 30분~3시간 전까지 공항에 도착해 주세요.")
        L.append("정확한 미팅 장소·시간은 담당자가 따로 안내드립니다.")
    L.append("")

    # 3) 날씨 & 옷차림
    dname = (dest or {}).get("name") or ""
    cname = cinfo.get("name") or ""
    where = dname + ("(%s)" % cname if cname and cname != dname else "")
    L.append("☀️ 현지 날씨 · 옷차림")
    if weather.get("kind") == "forecast" and weather.get("rows"):
        rows = weather["rows"]
        r0 = rows[0]
        label = "%s %s 예보" % (where or "현지", _fmt_md(parse_date(r0["date"]) or dep or date.today()))
        bits = []
        if r0.get("hi") is not None:
            bits.append("낮 %d℃" % round(r0["hi"]))
        if r0.get("lo") is not None:
            bits.append("밤 %d℃" % round(r0["lo"]))
        wt = _wmo_text(r0.get("code"))
        if wt:
            bits.append(wt)
        L.append(label + " : " + " / ".join(bits))
        if len(rows) > 1:
            extra = []
            for r in rows[1:]:
                d2 = parse_date(r["date"])
                if not d2:
                    continue
                seg = _fmt_md(d2)
                if r.get("hi") is not None and r.get("lo") is not None:
                    seg += " %d~%d℃" % (round(r["lo"]), round(r["hi"]))
                extra.append(seg)
            if extra:
                L.append("여행 기간 : " + " · ".join(extra))
        clothes = _clothes(r0.get("hi"), r0.get("lo"))
        if clothes:
            L.append("→ 옷차림 : " + clothes)
        L.append("※ 출발일 예보예요. 출발 전 최신 예보로 다시 안내드릴게요.")
    elif weather.get("kind") == "normal":
        m = weather.get("month") or (dep.month if dep else date.today().month)
        bits = []
        if weather.get("hi") is not None:
            bits.append("낮 %d℃" % round(weather["hi"]))
        if weather.get("lo") is not None:
            bits.append("밤 %d℃" % round(weather["lo"]))
        line = "%s %d월 평년 기후 : %s" % (where or "현지", m, " / ".join(bits))
        if weather.get("rainy_days"):
            line += " (비 온 날 한 달에 %d일 정도)" % weather["rainy_days"]
        L.append(line)
        clothes = _clothes(weather.get("hi"), weather.get("lo"))
        if clothes:
            L.append("→ 옷차림 : " + clothes)
        L.append("※ 출발일 예보는 아직 나오지 않아 최근 3년 평년값으로 안내드려요.")
    elif weather.get("kind") == "hint":
        L.append("현지 날씨 정보를 불러오지 못했어요.")
        L.append("→ " + (weather.get("hint") or "출발 전 현지 날씨를 확인해 주세요."))
    else:
        L.append("출발일이 정해지면 그날 날씨와 옷차림을 채워 드릴게요.")
        L.append("→ " + _season_hint(date.today().month, (dest or {}).get("lat") or 35))
    L.append("")

    # 4) 시차 & 전압
    L.append("🕐 시차 · 전압")
    if tdiff:
        if tdiff.get("example"):
            L.append("· 시차 : %s %s" % (tdiff["text"], tdiff["example"]))
        else:
            L.append("· 시차 : %s" % tdiff["text"])
    else:
        L.append("· 시차 : 현지 시간을 출발 전 확인해 주세요")
    if plug:
        L.append("· 전압 : " + plug)
    else:
        L.append("· 전압 : 220V 국가여도 콘센트 모양이 다를 수 있어 멀티어댑터를 권장해요")
    L.append("")

    # 5) 준비물
    L.append("🎒 여행 준비물")
    for it in packing_list(dest, weather, title):
        L.append("· " + it)
    L.append("")

    # 6) 입국·세관
    notes = []
    if visa:
        notes.append("· 입국 : " + visa)
    if customs:
        notes.append("· 세관 : " + customs)
    if notes:
        L.append("📌 꼭 확인해 주세요")
        L.extend(notes)
        L.append("")

    # 마무리
    L.append("궁금하신 점은 언제든 연락 주세요.")
    L.append("즐거운 여행 되세요! 🙌")

    text = "\n".join(L).strip() + "\n"

    summary = None
    if weather.get("kind") == "forecast" and weather.get("rows"):
        r0 = weather["rows"][0]
        summary = "출발일 예보 낮 %s℃ / 밤 %s℃" % (
            round(r0["hi"]) if r0.get("hi") is not None else "-",
            round(r0["lo"]) if r0.get("lo") is not None else "-",
        )
    elif weather.get("kind") == "normal":
        summary = "%d월 평년 낮 %s℃ / 밤 %s℃" % (
            weather.get("month") or 0,
            round(weather["hi"]) if weather.get("hi") is not None else "-",
            round(weather["lo"]) if weather.get("lo") is not None else "-",
        )

    return {
        "text": text,
        "dest": {
            "name": (dest or {}).get("name"),
            "country": cinfo.get("name") if cc else None,
            "cc": cc or None,
            "source": (dest or {}).get("source"),
        },
        "dest_found": bool(dest),
        "weather": {
            "kind": weather.get("kind"),
            "summary": summary,
        },
        "timediff": tdiff.get("text") if tdiff else None,
        "elapsed": round(time.time() - started, 2),
    }
