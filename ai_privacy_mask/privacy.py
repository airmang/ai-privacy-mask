"""이름, 연락처, 학번을 PC 안에서 가명으로 바꾸고 되돌린다. 일 하나가 대응표 하나를 쓴다.

자동으로 찾는 것이라 놓칠 수 있다. 놓치는 비율은 measure_privacy.py로 잰다.
"""

from __future__ import annotations

import csv
import gzip
import io
import json
import mimetypes
import os
import re
import sys
import time
import zipfile
from bisect import bisect, bisect_left
from collections import Counter
from copy import copy, deepcopy
from datetime import date
from decimal import Decimal
from functools import lru_cache
from hashlib import blake2b, sha256
from html import escape, unescape
from itertools import accumulate, groupby, zip_longest
from pathlib import Path
from threading import Lock
from unicodedata import normalize
from urllib.parse import quote, unquote
from uuid import uuid4

os.environ["HWPX_NO_UPDATE_CHECK"] = "1"  # 새 판이 나왔는지 인터넷에 묻는 것을 막는다. 부르기 전에 적어야 한다
from hwpx import HwpxDocument
from hwpx_automation.office.compliance.pii import detect_pii
from openpyxl.styles.numbers import is_date_format
from openpyxl.utils.datetime import to_excel
from pptx import Presentation

import called
from called import FAMILY as CALLED_FAMILY
from called import SPOT as CALLED_SPOT
import cells as xlsx
from cells import load_workbook
import local
import ner
from edit import EditError, _nodes, _replace, _wrapper, _wrappers
import slides
import torn
from spots import _MARKS, _characters, beside, own_text, paragraphs
import word as docx

WEB, CODE = {".html", ".htm", ".svg", ".xml"}, {".py", ".js", ".ts", ".css"}
TEXT = (
    {
        ".txt",
        ".md",
        ".csv",
        ".tsv",
        ".json",
        ".yaml",
        ".yml",
        ".ini",
        ".log",
        ".srt",
        ".vtt",
        ".ics",
        ".sql",
        ".r",
        ".sh",
        ".bat",
        ".ps1",
        ".vbs",
    }
    | WEB
    | CODE
)
OFFICE = {".hwpx", ".xlsx", ".pptx", ".docx"}
READABLE = TEXT | OFFICE
# 글이지만 한글이 다른 꼴로 적혀 있어 이름을 찾지 못하는 것: 서식 있는 글(rtf)과 PDF, 내용을 부호로 바꿔 적은 메일과
# 연락처
CODED = re.compile(
    rb"\A\s*(?:\{\\rtf|%PDF-)|^Content-Transfer-Encoding:\s*(?:base64|quoted-printable)|^[A-Z.]+;[^:\r\n]*ENCODING=(?:QUOTED-PRINTABLE|B(?:ASE64)?)\b",
    re.I | re.M,
)

SURNAMES = "김이박최정강조윤장임한오서신권황안송류유전홍고문양손배백허남심노하곽성차주우구민진나지엄채원천방공현함변염여추도소석선설마길연위표명기반왕금옥육인맹제모탁국어은편용예봉경사부피"
OURS = {"아테나", "헤르메스"}
# 한자로 적은 이름의 성
HANJA = "金李朴崔梁楊太卜睦彭承鄭丁程姜康彊强趙曺曹尹張章蔣林任韓吳徐西申辛愼權黃安宋柳劉兪庾全田錢洪高文孫裵裴白許南沈盧魯路河夏成郭車朱周禹具閔陳秦晋羅池智嚴元袁蔡菜千天方房邦孔公玄咸卞邊廉呂余汝秋都陶道蘇邵石昔宣薛偰吉馬麻延燕連魏韋表明箕奇潘班王琴玉陸印孟諸牟毛卓鞠國魚殷片龍芮奉鳳景慶史舍夫皮"
HAN = "一-鿿\uf900-\ufaff々ぁ-ヿ"  # 한자와 일본 글자. '이'를 바꾼 李(U+F9E1)처럼 부호가 겹친 한자도 본다
DOUBLE = ("남궁", "황보", "제갈", "사공", "선우", "서문", "독고", "동방")
NOT_NAMES = set(
    """한글 한컴 구글 유튜브 나이스 에듀파인 이지에듀 정보 안전 학년 학반 반장 부반장 학생 교사 담임 보호자 학부모 연락처 주소 성명 이름 번호 비고 관계 성별 남자 여자 소속
직위 직급 학교 서명 날짜 일시 장소 내용 구분 해당 없음 미상 확인 피해 가해 관련 목격 신고 본인 부모 모친 부친 조부 조모 보호 위원 위원장 간사 교감 교장 전담기구 사안 학폭 상담
기타 이상 이하 합계 인원 명단 전학 정학 출석 결석 지도 조치 도움 주의 공개 비공개 부분공개 인솔 담당 미정 추후 전체 공동 주무관 행정실 교무실 보건실 위클래스 성탄절 추석 설날 기안 기안문 세특 경기도
한국사 세계사 국어 영어 수학 과학 사회 도덕 음악 미술 체육 기술 가정 진로 유관순 이순신 세종대왕 남다름""".split()
)
TEACHER = r"선생|쌤|교사|담임|교감|교장|부장|주무관|강사|코치"
FAMILY = r"보호자|학부모|어머니|아버지|모친|부친|친권자"

STRICT = re.compile(
    r"^(?:성명|이름|학생명|학생성명|학생이름|교사명|교사성명|보호자명|보호자성명|보호자이름|보호자성함|학부모명|학부모성명|학부모성함|성함|학생성함|피해학생|가해학생|관련학생|목격학생|신고학생|대상학생|수상자|내담자|참가자명?)$"
)
ROLE_HEAD = re.compile(
    r"^(?:신고자|담임|담임교사|담당|담당자|담당교사|작성자|상담자|상담교사|지도교사|인솔교사|인솔자|보호자|학부모|학생)$"
)
# 비밀번호라고 적은 말. '**비밀번호:** '나 '"password": '처럼 꾸미는 부호가 낄 수 있다
PASSWORD = "비밀번호|비번|암호|패스워드|(?P<en>password|passwd|pw)"
PASSWORD_LABEL = re.compile(rf"(/\s?)?(?:{PASSWORD})(?:\s?\([^()\n]*\))?[\"'*]*+\s*+[:：=]\**+[ \t\xa0]*+", re.I)
# 그 값. '없음'처럼 영문도 숫자도 없는 말과 바꾸는 곳의 주소는 값이 아니다
SECRET = re.compile(r"(?!https?://)(?=.*[a-z\d]).{4}", re.I | re.S)
QUOTED = {'"': '"', "'": "'", "“": "”", "‘": "’", "`": "`"}
# 여권, 운전면허, 차량 번호의 흔한 꼴. 꼴만으로는 물건의 번호와 가를 수 없어 글에서 이름표 바로 곁에 적힌 것만
# 가린다. 표의 열로는 읽지 않는다. 비밀번호 열의 칸에 적힌 '차량번호 뒷4자리'가 새 열의 머리글로 읽혀 그 아래
# 비밀번호가 나갔다. 차량 번호에는 정해진 글자만 쓴다('12대 3000'은 아니다)
OWNED = {
    "여권": r"(?:[A-Z]{1,2}(?=(?:[A-Z]?\d){6})[A-Z\d]{6,8}|\d{9})",
    "면허": r"\d\d(?:[ -]{0,3}\d\d)?[ -]{0,3}\d{6}[ -]{0,3}\d\d",
    "차량": r"\d{2,3}[ -]{0,3}[가나다라마거너더러머버서어저고노도로모보소오조구누두루무부수우주아바사자하허호배][ -]{0,3}\d{4}",
}
# 뒤에 값이 더 이어지면 주민번호나 비밀번호의 앞부분일 수 있어 보지 않는다. 앞만 가리면 나머지가 나간다
_ENDED = r"(?![A-Z\d!@#$%^&*_+=~–—-])"
# 이름표와 값의 사이. '운전면허(1종 보통)', '여권 No.'
_SIDE = r"(?:증?\s?번호)?(?:\s?\([^()\n]{0,12}\))?\s?(?:은|는|[:：])?\s?(?:No\.?\s?)?"
_NEXT = r"\s?[,/·]\s?"  # 한 이름표에 여럿을 이어 적은 사이
HEADS = {
    # '메일 비밀번호'는 메일이 아니라서 맨 앞에 둔다
    "비밀번호": re.compile(rf"(?:{PASSWORD})(?:\(.*\))?[:：*]*$", re.I),
    "전화": re.compile(r"연락처|전화|휴대폰|핸드폰|모바일|연락망"),
    "전자우편": re.compile(r"이메일|전자우편|메일|e-?mail", re.I),
    "학번": re.compile(r"학번|학생(?:개인)?번호|학교에서쓰는번호|대출번호|회원번호"),
    "주소": re.compile(r"주소|거주지|사는곳"),
    "생년월일": re.compile(r"생년|생일|(?<!저)출생|태어난날"),
    "주민번호": re.compile(r"주민등?록?번호"),
    "계좌": re.compile(r"계좌"),
}
# 주소로 읽히는 칸
PLACED = re.compile(
    r"(?:[가-힣\d](?:시|군|구|읍|면|동|리|로|길)|아파트|빌라|\d가|\d호)(?![가-힣])|^(?:서울|부산|대구|인천|광주|대전|울산|세종|경기|강원|충[북남]|전[북남]|경[북남]|제주)(?=\s|$)"
)
# 영문 이름을 적는 칸
ROMAN = re.compile(
    r"^(?:(?:영문|영어|로마자|여권상?의?(?:영문)?)(?:성명|이름|명)|(?:성명|이름)\((?:영문|영어|로마자).*\)|(?:English)?Name)(?:\(.*\))?$",
    re.I,
)
NAME_HEAD = re.compile(
    r"(?:이름|성명|성함)$|^(?:학생|수강생|참가자|신청자|부원|조원|팀원|예금주|대출자|수상자|보호자|학부모|담임|담당교사|지도교사|인솔교사)(?:이름|성명|성함|명)?(?:\(.*\))?$"
)
# 사람의 이름만 적는 열. '맡은 학생'처럼 꾸미는 말이 앞에 붙어도 본다
NAME_COLUMN = re.compile(r"(?:학생명?|이름|성명|성함)$")
THING = re.compile(r"학교|기관|단체|행사|책|도서|과목|강좌|동아리|^상이름")  # 사람이 아닌 것의 이름


def _person_head(key: str) -> bool:
    """사람의 이름을 적는 칸의 제목인지"""
    return bool(STRICT.match(key) or ROLE_HEAD.match(key) or NAME_HEAD.search(key) and not THING.search(key))


_ID = r"(?!20\d\d(?:\s?학?년|\.\s?\d{1,2}\.))\d{4,12}(?!\d|[개명])"  # 2026학년도, 2026. 3. 2., 1000개는 번호가 아니다
_AREA = r"(?:(?:[가-힣]{2,8}(?:특별시|광역시|특별자치시|특별자치도|도|시)|서울|부산|대구|인천|광주|대전|울산|세종|경기|강원|충북|충남|전북|전남|경북|경남|제주)\s+)?"
# 번지 뒤의 건물과 동, 호
_HOUSE = r"(?:\s?,?\s?[가-힣A-Za-z]{2,12}(?:(?:아파트|빌라|주택|오피스텔|맨션|타운|빌)|(?=\s?\d+(?:동|층|호))))?(?:\s?,?\s?\d+(?:동|층))?(?:\s?,?\s?\d+호)?"
PATTERNS = [
    ("전화", re.compile(r"(?<!\d)\(?0(?:2|[3-6]\d|70|50\d)\)?[-. \xa0)]\s?\d{3,4}[-. \xa0]\d{4}(?!\d)")),
    # '010·1234·5678', 엑셀에서 앞의 0이 빠진 '10-1234-5678'
    ("전화", re.compile(r"(?<!\d)(?:01[016-9][)·/]|10-)\d{3,4}[-·/~]\d{4}(?!\d)")),
    # 붙여 넣은 글에서 줄이 갈라진 번호
    ("전화", re.compile(r"(?<!\d)01[016-9]-[ \t]?(?:\r?\n[ \t]?)?\d{3,4}-[ \t]?(?:\r?\n[ \t]?)?\d{4}(?!\d)")),
    ("주민번호", re.compile(r"(?<![\d-])\d{6}\s?-\s?\d{7}(?!\d)")),
    # 날짜와 시각이 붙어 읽힌 것은 뺀다(2026-10-0815:12)
    (
        "계좌",
        re.compile(
            r"(?<![\d-])(?!\d{3}-\d{4}-\d{4}(?![\d-]))(?!20\d\d-(?:0[1-9]|1[0-2])-(?:0[1-9]|[12]\d|3[01])(?:[01]\d|2[0-3]):[0-5]\d)(?=(?:\d-?){10,})(?:\d{3,6}-\d{2,6}-\d{3,8}(?:-\d{1,6})?|\d{3,6}-\d{2,6}-\d{2}-\d{3,8})(?![\d-])"
        ),
    ),
    (
        "학번",
        re.compile(rf"(?:학번|학생\s?번호|개인\s?번호)\s*[은는이가을를]?\s*[:：=(-]?\s*(?P<v>{_ID}(?:\s?,\s?{_ID})*)"),
    ),
    (
        "주소",
        re.compile(
            _AREA
            + r"(?:[가-힣]{1,8}(?:시|군|구)\s+){1,2}(?:[가-힣]{1,8}(?:읍|면|동)\s+)?[가-힣\d]{1,10}(?:로|길)\s?\d+(?:번길\s?\d+)?(?:-\d+)?"
            + _HOUSE
        ),
    ),
    # '정자동 178-1'. 뒤에 '3개', '10분'처럼 세는 말이 붙거나 '3,000', '10:00', '2027. 3. 2.'처럼 수가 이어지면 번지가
    # 아니다
    (
        "주소",
        re.compile(
            f"(?P<area>{_AREA})"
            + r"(?:(?P<gu>[가-힣]{1,8}(?:시|군|구))\s+){1,2}(?:[가-힣]{1,8}[읍면]\s+[가-힣]{1,8}리|(?P<dong>[가-힣][가-힣\d]{0,7}동|[가-힣\d]{1,8}\d가))\s?(?:산\s?)?(?P<lot>\d{1,4})(?:-\d{1,4})?(?:번지)?(?!\d|-\d|[,.:/~]\d|\.\s\d{1,2}\.|%|(?!이?[에고며라]|입니|으?로|[이의와과은는을를](?![가-힣]))[가-힣])"
            + _HOUSE
        ),
    ),
    ("번호", re.compile(r"(?<!\d)(?P<v>\d{1,2}반\s*\d{1,2}번)(?!째|\s*문)")),
    # 붙여 적은 계좌. 띄어 적은 것은 금액과 가를 수 없어 보지 않는다
    (
        "계좌",
        re.compile(
            rf"(?:계좌|통장|은행|뱅크|농협|수협|신협|금고)[^\d\n]{{0,12}}(?P<v>\d{{10,14}}(?:{_NEXT}\d{{10,14}})*)(?![\d-]|[원명개건]|\s원)"
        ),
    ),
    *(
        ("번호", re.compile(rf"{name}{_SIDE}(?P<v>{shape}{_ENDED}(?:{_NEXT}{shape}{_ENDED})*)", re.I))
        for name, shape in OWNED.items()
    ),
    (
        "생년월일",
        re.compile(
            r"(?:생년월일|(?<!발)생일|출생\s?(?:날짜|일)?)(?:은|이)?\s*[:：]?\s*(?P<v>\d{2,4}[-./년]\s?\d{1,2}[-./월]\s?\d{1,2}일?|(?:19|20)?\d{6}(?!\d|-))"
        ),
    ),
]
# 줄바꿈이나 탭에 걸쳐 적힌 것을 이어 볼 번호(torn.py)
LONG = [rule for kind, rule in PATTERNS if kind in ("전화", "주민번호")]
# 생년월일에서 가릴 해. 달과 날은 보내야 AI가 생일표를 만든다(선생님 결정 2026-12-26). 날짜 말고 다른 글이 든 값은
# 통째로 가린다. 다섯 자리 수는 앞의 0이 빠진 090304인지 엑셀이 날짜를 세는 40304인지 가를 수 없고, 요일은 해를 알려
# 주어 그것도 통째로 가린다.
BORN = re.compile(
    r"((?:19|20)?\d\d)(?:\s?[-./년·–．]\s?(?:0?[1-9]|1[0-2])\s?[-./월·–．]\s?(?:0?[1-9]|[12]\d|3[01])|(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01]))\s?일?\.?(?:[ T]00:00(?::00)?)?\s?생?\s?(?:\([음양]력?\))?"
)
# 뒤에 "생"이 붙은 날짜. 이름 곁의 날짜는 이름을 찾은 뒤에 본다(_find_numbers). 그냥 옛 날짜(법령, 고시, 역사)는 생일로
# 보지 않는다.
_DAY = r"\d{2}\s?[-./년]\s?\d{1,2}\s?[-./월]\s?\d{1,2}(?!\d)일?"
# 이름 곁의 날짜. 연도가 두 자리면 0으로 시작하거나 '10.03.04'처럼 자리를 채워 적은 것만 본다('10/5/8'은 점수다). 뒤에
# '임용', '자', '~', '09:30' 같은 것이 오면 그 일의 날짜다.
_NEAR_DAY = r"(?P<v>(?P<y>(?:19|20)\d{2}|0\d) ?(?P<at>[-./년·–．]) ?(?:0?[1-9]|1[0-2]) ?(?:(?!년)(?P=at)|월) ?(?:0?[1-9]|[12]\d|3[01])|(?P<s>\d{2})(?P<by>[-.])(?:0[1-9]|1[0-2])(?P=by)(?:0[1-9]|[12]\d|3[01]))(?!\d|[-./]\d|일?\.?(?:자(?![가-힣])| ?(?![생남여]|출생)[가-힣]{2}| ?[~∼]| (?!00?:00)\d{1,2}:))"
BIRTH = re.compile(
    rf"(?<!\d)(?P<v>(?:19|20)?(?:{_DAY}|\d\d(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])))(?=\s?\.?\s?생(?:으로|이|인|의|은|[^가-힣]|$))"
)
_LABELS = "교사 학생 담임 보호자 학부모 작성자 작성 상담자 담당자 담당 신고자 성명 이름 선생님 어머니 아버지".split()
# 이름표 바로 뒤. 성이 없는 이름은 아래 LABEL이 받지 않아 모델이 본다
LABELED = re.compile(rf"(?:{'|'.join(_LABELS)})명?\s?[:：]\s?$")
LABEL = re.compile("(?:" + "|".join(_LABELS) + r")\s?[:：]\s?([가-힣]{2,4})(?=\s*(?:$|[,/(|·]|학생|교사|선생))", re.M)
# 서식에는 '성 명 홍 길 동'처럼 이름표와 이름을 한 글자씩 띄어 적는다. '보 호 자 성 명'은 이름표 둘이 이어진 것이라
# 통째로 건너뛴다
_GAP = "[^\\S\n]"
SPACED_LABEL = re.compile(
    rf"((?:(?:{'|'.join(f'{_GAP}?'.join(w) for w in _LABELS)}){_GAP}*)++)(?:(?<=\s)|[:：]{_GAP}*)(?=([가-힣](?:{_GAP}{{1,3}}[가-힣]){{2,}})(?![가-힣]))"
)
# 학년 한 자리, 반 두 자리, 번호 두 자리. 금액이나 수량은 뺀다.
BARE = [
    ("학번", re.compile(r"(?<![A-Za-z\d])[A-Z]\d?-\d{2}-\d{2,3}(?!\d)")),
    (
        "학번",
        re.compile(
            r"(?<![\d,.A-Za-z])(?:[A-Za-z]{1,6}-?)?[1-3](?:0[1-9]|1\d|2[0-5])(?:0[1-9]|[1-4]\d)(?![\d,.]\d|\d|[A-Za-z]|\s*(?:원|명|개|권|부|매|장|점|건|회|쪽|km|m|kg|g|년))"
        ),
    ),
]
PII = {"rrn": "주민번호", "phone": "전화", "email": "전자우편", "card": "카드", "account": "계좌", "address": "주소"}
PERSON = {"학생", "교사", "보호자", "이름"}
TITLES = ("담임", "교사", "학생", "보호자", "학부모", "어머니", "아버지", "교장", "교감", "부장", "강사")
BLANK = re.compile(r"^[\s_○◯〇OＯoㅇ*＊×xX.\-–—()·/]*$|[○◯〇＊]{1,}|\*{2,}|_{2,}")
PHONE = re.compile(r"^(1[016-9])(\d{3,4})(\d{4})$")  # 엑셀에 숫자로 넣어 앞의 0이 빠진 휴대전화
# 보호자 칸의 '부: 문명희', '모 문명희'에서 이름 앞에 적은 관계
KIN = r"(?<![가-힣])(?:부|모|父|母|외?조[부모]|외?할머니|외?할아버지|아버지|어머니|아빠|엄마)(?![가-힣])\s*[:：-]?"
DATED = re.compile(r"(?<!\d)((?:\d\d){1,2}\s?[-./년]\s?)?(?:0?[1-9]|1[0-2])\s?[-./월]\s?(?:0?[1-9]|[12]\d|3[01])(?!\d)")
JOSA = [
    ("은", "는"),
    ("이", "가"),
    ("을", "를"),
    ("과", "와"),
    ("아", "야"),
    ("으로", "로"),
    ("이랑", "랑"),
    ("이나", "나"),
    ("이라고", "라고"),
    ("으로부터", "로부터"),
    ("으로서", "로서"),
    ("이라는", "라는"),
    ("이라며", "라며"),
    ("이라도", "라도"),
    ("이며", "며"),
    ("이에요", "예요"),
    ("이었", "였"),
]
# 짧은 이름은 앞이 BEFORE이고 뒤가 AFTER인 자리에서만 바꾼다
BEFORE = r"(?:(?<![가-힣])|" + "|".join(f"(?<={w})" for w in TITLES) + ")"
AFTER = r"(?=(?:임(?![가-힣])|쌤|샘|선생님|학생|어머니|아버지|하고(?![가-힣])|입니다|이며|이고|이라|라[고는며]|이에요|예요|으?로(?![가-힣]|\s?\d)|이?(?:는|가|를|와|랑|도|의|에게|한테|만|야|네|보다|처럼|까지|부터)|[은을과]|이|아|께|,|\.|·|\s|$|[^가-힣]))"
WHOLE = re.compile(BEFORE), re.compile(AFTER)
CELL = r'(?:(?<![^,\t|\r\n"<>])|(?<=\| ))', r'(?= ?[,\t|\r\n"<>]|\Z)'  # 칸에 홀로 적힌 말
SENSITIVE = re.compile(
    r"학교폭력|학폭|가해\s?학생|피해\s?학생|상담|(?<![가-힣])자해|자살|우울|ADHD|진단서|병명|투약|지병|정신과|건강기록|특수교육대상|가정폭력|이혼|(?<![가-힣])사별|조손|한부모|가정\s?형편|아동학대|알레르기|알러지|천식|질환|복용|보건\s?기록|수급자|차상위|교육급여|장애(?:인|학생|등급|진단)|가출|임신",
    re.I,
)


def _surname(word: str) -> int:
    """성의 길이. 성으로 시작하지 않으면 0."""
    if len(word) >= 3 and word.startswith(DOUBLE):
        return 2
    return 1 if word[:1] and word[0] in SURNAMES else 0


def _looks_name(word: str) -> bool:
    return bool(re.fullmatch(r"[가-힣]{2,4}", word)) and 0 < _surname(word) < len(word) and word not in NOT_NAMES


def _closed(letter: str) -> bool:
    """받침이 있는지"""
    return (ord(letter) - ord("가")) % 28 > 0


def _common(word: str, among=None) -> bool:
    """'기안문을'과 '기안 전', '성 명'처럼 조사가 붙거나 뒷말과 이어지거나 띄어 적은 흔한 말도 이름이 아니다."""
    first = word.split()[0] if word.split() else word
    return bool({word, word.replace(" ", ""), first, TAIL.sub("", first)} & (NOT_NAMES if among is None else among))


@lru_cache(1)
def _nouns() -> str:
    """공개 한국어 사전의 보통 명사와 부사를 한 줄에 하나씩 이은 글. 사람 이름으로도 흔한 말은 만들 때 뺐다(names/README.md). 낱말마다 나누어 담으면 메모리를 열 배 넘게 쓴다."""
    return gzip.decompress((ner.HERE / "nouns.txt.gz").read_bytes()).decode()


@lru_cache(1)
def _figures() -> str:
    """위키데이터에서 뽑은 역사 인물의 이름을 빈칸 없이 한 줄에 하나씩 이은 글(names/README.md). 여기 있다고 가림을 저절로 풀지 않는다. 같은 이름의 학생이 많다."""
    return gzip.decompress((ner.HERE / "figures.txt.gz").read_bytes()).decode()


APART = "띄어 적기도 하는 이름"


def _apart(names: list[tuple[str, str]]) -> str:
    """(성, 이름)들을 '김민준'과 '김 민준'으로 찾는 규칙. '김민준이 서연이를'의 '이 서연'은 앞말의 끝과 이름이라 띄어 적은 것은 앞을 본다. 석 자부터인 이름만 받으므로 붙여 적은 것과 띄어 적은 것은 같은 자리에서 함께 맞지 않아, 따로 모아 적어도 차례가 달라지지 않는다."""
    spaced = (
        f"{last}[ \u00a0](?:{'|'.join(name for _, name in group)})"
        for last, group in groupby(names, lambda name: name[0])
    )
    return f"{'|'.join(map(''.join, names))}|(?<![가-힣])(?:{'|'.join(spaced)})"


def _branches(parts: list[tuple[str, str, str, str]], depth: int = 1) -> str:
    """긴 것부터 놓은 (원래 값, 앞에서 볼 것, 규칙, 뒤에서 볼 것)을 첫 글자가 같은 것끼리 묶는다. 묶지 않으면 글자마다 수천 개를 다 대 본다."""
    # 한글 이름은 성과 이름 사이를 띄기도 해서 첫 글자로만 묶는다
    if len(parts) < 8 or depth > 1 and "가" <= parts[0][0][0] <= "힣":
        # 앞뒤에서 볼 것이 같은 이웃은 한 번만 적는다. 이름마다 AFTER를 되풀이하면 규칙을 만드는 데만 몇 초가 걸린다
        return "|".join(
            _apart([part[2] for part in group])
            if before == APART
            else f"{before}(?:{'|'.join(part[2] for part in group)}){after}"
            for (before, after), group in groupby(parts, lambda part: (part[1], part[3]))
        )
    groups: dict[str, list] = {}
    for part in parts:
        groups.setdefault(part[0][:depth], []).append(part)
    return "|".join(f"(?={re.escape(key)})(?:{_branches(group, depth + 1)})" for key, group in groups.items())


# 가명의 꼴. [학생1], [학생이름1], [학번1]. 서류가 사람을 부르는 "학생 A", "가해 관련 학생 B"와 겹치지 않게 대괄호와
# 숫자로만 준다.
KINDS = [
    "학생",
    "교사",
    "보호자",
    "학생이름",
    "교사이름",
    "보호자이름",
    *HEADS,
    "생년",
    "카드",
    "번호",
    "학번자리",
    "조각",
    "표기",
]
PEOPLE = r"(?:학생|교사|보호자|이름)(?:이름)?"
FAKE = r"\[[^\W\d_]+[1-9][0-9]{0,5}\]"
# 예전 판이 준 학생A, A학생. 하던 일의 이름표에 적혀 있는 것만 글자 그대로 되돌린다.
OLD = r"(?:학생|교사|보호자|이름)[A-Z]+|[A-Z]+(?:학생|교사|보호자|이름)"
SHOWN = re.compile(f"({FAKE})")
MONTHDAY = r"\[생년\d+\]\d{4}(?!\d)"  # 해만 가리고 남은 '[생년1]1224'의 1224는 학번이 아니다
# '솔.txt', '솔 (2).txt'처럼 한 글자뿐인 파일 이름. 앞에 다른 말이 있으면 '학교 가는 길.hwp'의 끝일 수 있어 보지 않는다
LONE_FILE = re.compile(
    r"(?<![가-힣A-Za-z0-9])(?<![가-힣A-Za-z][ _])([가-힣])(?:[ _]|\(\d+\))*"
    r"\.(?=[A-Za-z0-9]*[A-Za-z])[A-Za-z0-9]{2,8}(?![A-Za-z0-9])"
)
SENT = re.compile(f"({MONTHDAY}|{FAKE})")
# AI가 "[학생 1]", "[학생1, 학생2]", "［학생1］", "\[학생1\]"처럼 조금 다르게 쓴 것까지. 문서의 "[붙임1]"은 아니다.
ITEM = rf"(?:{PEOPLE}|전화|학번(?:자리)?|번호|전자우편|주소|생년(?:월일)?|주민번호|계좌|카드|비밀번호|조각|표기)[ \u00a0]?[1-9][0-9]{{0,5}}"
_ITEMS = rf"[ \u00a0]*{ITEM}(?:[ \u00a0]*[,，·/~∼〜-][ \u00a0]*(?:{ITEM}|[1-9][0-9]{{0,5}}))*[ \u00a0]*"
LOOSE = re.compile(rf"\\\[({_ITEMS})\\\]|[\[［〔]({_ITEMS})[\]］〕]")  # 〔학생1〕은 엑셀의 시트 이름에 적는 꼴이다
# 뒤에 조사가 하나 더 붙은 "[학생1]와의", "[학생1]로는"도 본다.
# "**[학생1]**은"처럼 굵게나 닫는 따옴표가 사이에 있어도 조사로 본다. 닫는 소괄호는 넣지 않는다. "[학생1](보호자
# [보호자1])은"의 조사는 괄호 앞의 말에 붙은 것이다.
# 웹 문서에서는 "<b>[학생1]</b>은"처럼 글자 모양의 닫는 태그도 사이에 있다. 칸이나 문단의 태그는 넣지 않는다.
CLOSE = r"(?:[*\"'”’」』》〉\]]|</(?:b|strong|em|i|u|span|a|mark|font)>)*"
JOSAS = f"({CLOSE}(?:으?로(?:부터|서)?|이?라[고는며도]|이?며|이에요|예요|이랑|이나|이었(?=[가-힣])|였(?=[가-힣])|은|는|이|가|을|를|과|와|아|야|랑|나))?(?:(?![가-힣])|(?<=[었였])|(?<=[과와로랑고서터])(?=[의은는도만](?![가-힣])))"
FAKES = re.compile(f"({FAKE}){JOSAS}|({FAKE})")
# "민준이가", "민준이한테는"처럼 이름에 붙여 부르는 '이'. 뒤의 말이 거기서 끝날 때만 그렇게 본다. "이의신청서",
# "이야기"는 다른 낱말이다.
SUFFIXED = "이(?=(?:가|는|를|와|랑|도|의|한테|에게|네|만|야)[의은는도만]?(?![가-힣]))"

NUMBER = re.compile(r"-?(?:0|[1-9]\d*)(?:\.\d+)?(?:[eE][-+]?\d+)?")


def _cells(line: str) -> tuple[str, list[int]]:
    """칸을 나누는 말을 하나로 모은 줄의 지문과, 글자마다 그 줄에서의 자리. 탭으로 나눈 줄과 ' | '로 이은 줄이 같고, 빈칸으로 띄운 글은 다르다."""
    out, places = [], []
    for char in line:
        if char in ' \t\u00a0\r|│,"':
            if char in "\t|│,":
                out[-1 if out and out[-1] in " |" else len(out) :] = "|"
            elif out and out[-1] not in " |":
                out.append(" ")
        else:
            out.append(char)
        places.append(len(out) - 1)
    return _mark("".join(out).rstrip(" ")), places


def _spans(spans) -> list[tuple[int, int]]:
    """겹치거나 맞닿은 구간을 잇는다."""
    out = []
    for a, b in sorted(spans):
        if out and a <= out[-1][1]:
            out[-1] = out[-1][0], max(out[-1][1], b)
        else:
            out.append((a, b))
    return out


class Book:
    """원래 값과 가명의 짝. 교사 PC에만 둔다."""

    def __init__(self, path: str | None = None):
        self.path = Path(path) if path else None
        self.pairs: list[dict] = []
        self.keep: list[str] = []
        self.short: set[str] = set()  # keep에 둔 사람의 성을 뗀 이름. 보낼 때마다 다시 정한다
        self.seen: list[str] = []
        self.stray: list[str] = []  # AI가 지어낸 표시. 답에 남아 있어, 뒤에 찾은 사람에게 주면 그 사람으로 읽힌다
        self.plain: set[str] = set()
        self.links: set[str] = set()  # 교사의 원본에 있던 링크의 지문
        self.coded: dict[str, str] = {}  # 퍼센트로 적혀 있어 풀어서 가린 링크. {가린 꼴: 원래 주소}
        self.stuck: set[str] = set()  # 되돌리지 않고 둔 링크
        self.exact = False  # 예전 판이 놓은 일. 원문에 "[학생 1]"이 있었는지 적어 두지 않아 비슷한 표시를 펴지 않는다
        self.commits = {}
        self.read: list[str] = []
        self.named: list[str] = []  # AI 폴더에 놓은 파일의 이름
        self._sources: dict[str, str] = {}  # 놓은 파일의 이름마다 원래 이름
        # 앞뒤 글과 함께 읽고 정한 한 글자 이름. {줄의 지문: {자리: 이름이면 True, 이름이 아니면 False나 그때 그렇게 부를 수 있던 사람들}}
        self.heard: dict[str, dict[str, bool | str]] = {}
        if self.path and self.path.exists():
            data = json.loads(self.path.read_text(encoding="utf-8"))
            self.commits = data.get("commits", {})
            for p in data["pairs"]:  # 부호를 떼어 적은 José를 그대로 적어 둔 옛 이름표. 글은 모아 적고 견준다
                p["real"] = compose(p["real"])
            self.pairs, self.keep, self.seen = data["pairs"], data.get("keep", []), data.get("seen", [])
            self.plain, self.links = set(data.get("plain", [])), set(data.get("links", []))
            self.coded = data.get("coded", {})
            self.stray = data.get("stray", [])
            self.exact = data.get("exact", "links" not in data)
            self.read, self.named = data.get("read", []), data.get("named", [])
            self.heard = data.get("heard", {})
        self.taken = ""
        self._signs = None, set()  # 어느 taken에서 뽑았는지와, 거기 적힌 대괄호 표기
        self._make()
        # 0.3.8은 '윤 선생님'의 표시를 김윤 학생의 '윤이가'에도 썼다. 이제부터는 학생의 표시로 가린다
        for old in [p for p in self.pairs if p["kind"] in PERSON and (p.get("also") or p.get("called"))]:
            people = [p for p in self._people() if p["real"][_surname(p["real"]) or 1 :] == old["real"]]
            if any(p["real"] == old["real"] and "spot" in p for p in self.pairs):  # 이미 옮겼다
                continue
            self.call(old["real"], [p["real"] for p in people])
            if "cell" in old.get("also", ()):
                for p in people:
                    self.single(old["real"], p)
            if old.get("explicit") and old["real"] in self._real:  # 교사가 가리라고 고른 말이다
                self._real[old["real"]]["explicit"] = True

    def _people(self) -> list[dict]:
        """한 글자로 부를 수 있는 사람들. 성을 떼면 한 글자가 남는 학생이다."""
        return [
            p
            for p in self.pairs
            if p["kind"] in ("학생", "이름")
            and not p.get("given")
            and re.fullmatch("[가-힣]{2,3}", p["real"])
            and len(p["real"]) - (_surname(p["real"]) or 1) == 1
        ]

    @classmethod
    def other(cls, path) -> "Book":
        """다른 일의 이름표. 그 일에서만 푼 이름(가린 말)도 여기서는 아는 이름으로 두고 가린다."""
        book = cls(path)
        book.named = []  # 그 일에 놓은 파일의 이름은 여기 놓는 파일과 상관없다
        if book.keep:
            book.keep = []
            book._make()
        return book

    def _make(self) -> None:
        # 0.3.8이 앞뒤 글자(near)로만 알던 한 글자 이름은 이미 보낸 표시를 되돌리는 데만 쓴다
        self._rest = {p["real"]: p for p in self.pairs if p["kind"] == "조각"}
        self._real = {
            p["real"]: p
            for p in self.pairs
            if p["kind"] != "조각"
            and not p.get("literal")
            and (not (p.get("near") or "spot" in p) or p.get("cell") or p.get("explicit"))
        }
        # 가려 보낸 뒤 교사가 이 일에서 풀어 준 이름(가린 말). 짝은 남겨 이미 쓴 표시를 되돌리고, 새로 가리지만 않는다.
        # 이름만 부른 말은 같은 이름의 다른 사람이 없을 때 함께 푼다
        if opened := {p["fake"] for real, p in self._real.items() if real in self.keep}:
            others = {
                p["real"][_surname(p["real"]) :]
                for real, p in self._real.items()
                if p["kind"] in PERSON and not p.get("given") and real not in self.keep
            }
            self._real = {
                real: p
                for real, p in self._real.items()
                if real not in self.keep
                and not (p.get("given") and p["fake"].replace("이름", "", 1) in opened and real not in others)
            }
        self._fake = {p["fake"]: p for p in self.pairs}
        # 한 글자로 부른 사람의 표시. 부를 수 있는 사람이 달라지면 새 표시를 쓰고, 보낸 표시는 그대로 되돌린다
        self._spots = {
            p["real"]: p
            for p in self.pairs
            if "spot" in p and p["real"] not in self.keep and not any(name in self.keep for name in p["spot"])
        }
        self._count = Counter("생년" if p.get("year") else p["kind"] for p in self.pairs)
        self._found = self._amounts = self._files = None
        old = sorted((p["fake"] for p in self.pairs if re.fullmatch(OLD, p["fake"])), key=len, reverse=True)
        shape = FAKE + "".join(f"|{'(?<![A-Za-z])' * fake[0].isascii()}{re.escape(fake)}(?![A-Za-z])" for fake in old)
        self._fakes = re.compile(f"({shape}){JOSAS}|({shape})") if old else FAKES
        self._called = re.compile(f"({shape})({CLOSE}){SUFFIXED}")

    def _mask(self):
        """원래 값을 찾는 규칙. 명단이 길면 만드는 데 오래 걸려서 이름표가 바뀐 뒤 처음 쓸 때만 만든다."""
        if self._found is None and self._real:
            parts, self._joined = [], {}
            ends: dict[str, list[str]] = {}  # 번호의 앞부분마다 남은 뒷부분
            for real, p in self._real.items():
                if p["kind"] in ("전화", "주민번호", "계좌"):
                    for n in range(1, len(real)):
                        ends.setdefault(real[:n], []).append(real[n:])
            for p in sorted(self._real.values(), key=lambda p: -len(p["real"])):
                before, real, after = "", re.escape(p["real"]), ""
                if p["kind"] in PERSON:
                    if re.fullmatch(r"[가-힣]+", p["real"]):
                        # 성 목록에 없는 드문 성(옹, 팽)이어도 이름표에 오른 온전한 이름이다
                        n = _surname(p["real"]) or 1
                        if not p.get("given") and len(p["real"]) > 2:
                            # '김민준이 서연이를'의 '이 서연'은 앞말의 끝과 이름이다
                            if p.get("explicit") or p.get("cell"):
                                real = f"(?:{real}|(?<![가-힣]){real[:n]}[ \u00a0]{real[n:]})"
                            else:  # 붙여 적은 것도 띄어 적은 것도 이름 그대로다. _branches가 함께 묶어 적는다
                                before, real = APART, (real[:n], real[n:])
                        spots = [CELL] * bool(p.get("cell"))
                        if spots and p.get("given"):
                            before, after = spots.pop()
                        elif (
                            len(p["real"]) == 1
                        ):  # 성만 적은 말은 '노 선생님'처럼 부르는 자리에서만 본다. '노아람'이나 '노트북'의 앞 글자가 아니다
                            before, after = "(?<![가-힣])", f"(?={CALLED.pattern})"
                        elif (
                            p.get("given") or len(p["real"]) == 2
                        ):  # 짧은 이름은 다른 낱말 속에 있을 수 있어 앞뒤를 본다
                            before, after = BEFORE, AFTER
                            for head, tail in p.get("joined", []):  # '김솔세특', '3반김솔'(joined)
                                parts.append(
                                    (
                                        p["real"],
                                        f"(?<={head})" if head else BEFORE,
                                        real,
                                        f"(?={tail})" if tail else AFTER,
                                    )
                                )
                        parts += [(p["real"], head, real, tail) for head, tail in spots]
                    else:
                        before, after = r"(?<![A-Za-z])", r"(?![A-Za-z])"
                        # 표의 'Kim, J. Park'은 'Kim, J.'가 아니라 이웃한 칸의 'J. Park'이다
                        given = p["real"].partition(", ")[2]
                        if given and (
                            next_to := [n[len(given) :] for n in self._real if n.startswith((given + " ", given + "-"))]
                        ):
                            after += f"(?!(?:{'|'.join(map(re.escape, next_to))})(?![A-Za-z]))"
                        # 벌려 적은 '이 안'과 '이 서연'을 '학생이 안내문'과 '민준이 서연이를'에서 찾지 않는다
                        if _surname(p["real"]) and re.fullmatch(r"[가-힣]\s+[가-힣]{1,2}", p["real"]):
                            before, after = "(?<![가-힣])", AFTER if len(p["real"].split()[1]) == 1 else ""
                elif (
                    p["real"].isdigit()
                    or NUMBER.fullmatch(p["real"])
                    or p["kind"] == "생년월일"
                    and p["real"][-1].isdigit()
                ):
                    before, after = r"(?<!\d)", r"(?!\d)"
                elif p["kind"] == "주소" and (tail := re.search(r"\d[\d\W]*$", p["real"])):
                    # 0.1.13은 '한빛로 010-0000-1234'의 앞부분을 주소로 적어 두었다. 아는 번호를 자르는 자리에서는 쓰지 않는다
                    cut = ends.get(tail[0], ())
                    after = f"(?!{'|'.join(map(re.escape, cut))})" * bool(cut)
                elif p["kind"] == "비밀번호":  # 'test'를 'latest'에서 찾지 않는다
                    before = r"(?<![A-Za-z\d])" * p["real"][0].isalnum()
                    after = r"(?![A-Za-z\d])" * p["real"][-1].isalnum()
                elif p["kind"] == "번호" and p["real"][0].isdigit():  # "11반 5번"은 "1반 5번"이 아니다
                    before = r"(?<!\d)"
                if p.get("explicit"):
                    word = re.escape(p["real"])
                    if len(p["real"]) == 1:  # 한 글자는 홀로 적힌 곳만. 어디서나 가리면 "이"가 든 글이 모두 깨진다
                        word = r"(?<!\w)" + word + r"(?!\w)"
                    elif "0" <= p["real"][0] <= "9" or "0" <= p["real"][-1] <= "9":  # 더 긴 수의 일부는 다른 수다
                        word = r"(?<!\d)" * p["real"][0].isdigit() + word + r"(?!\d)" * p["real"][-1].isdigit()
                    # 사람이 직접 지정한 말은 "민준보고서"처럼 붙어 있어도 가린다
                    before, real, after = (
                        "",
                        before + real + after + "|" + word if re.search("[가-힣]", before + real + after) else word,
                        "",
                    )
                # 교사가 본 답에는 이어 적혀 있다
                if p["kind"] not in PERSON and len(lines := [*filter(None, re.split("<br ?/?>", p["real"]))]) > 1:
                    one = "".join(lines)
                    parts.append(
                        (
                            one,
                            r"(?<!\d)" * one[:1].isdigit(),
                            r"\s?".join(map(re.escape, lines)),
                            r"(?!\d)" * one[-1:].isdigit(),
                        )
                    )
                    self._joined[re.sub(r"\s", "", one)] = p
                parts.append((p["real"], before, real, after))
            parts.sort(key=lambda part: -len(part[0]))
            self._found = re.compile(_branches(parts))
        return self._found

    def holds(self, value) -> bool:
        """숫자 칸의 수가 가릴 값인지. 87.50과 87.5처럼 적는 법만 다른 같은 수도 본다."""
        if self._amounts is None:
            self._amounts = {Decimal(real) for real in self._real if NUMBER.fullmatch(real)}
        return self.mask(str(value)) != str(value) or Decimal(str(value)) in self._amounts

    def add(
        self,
        value: str,
        kind: str,
        role: str = "학생",
        number: bool = False,
        given: str = "",
        unsure: bool = False,
        explicit: bool = False,
    ) -> None:
        """unsure: 이름 칸이나 호칭 없이 모델만 보고 받은 말. 확인 창에서 교사가 먼저 보게 한다."""
        value = value.strip()
        if explicit and value in self._real:
            # 해만 가리던 생일을 가리라고 했다. 이미 보낸 표시는 두고 새로 통째로 가린다
            if self._real[value].get("year"):
                del self._real[value]
            else:
                self._real[value]["explicit"] = True
            self._found = None
        if not value or value in self._real or value in self.keep or value in self.short or value in self._fake:
            return
        # 이름이 같은 다른 사람을 찾았으면 이름만 부른 말은 다시 가린다
        self.short.discard(value[_surname(value) :].strip())
        self._amounts = None
        if any((m[1] or m[3]) in self._fake for m in self._fakes.finditer(value)):
            return
        year = BORN.fullmatch(value) if kind == "생년월일" and not explicit else None
        base = "생년" if year else role if kind == "이름" else kind
        n = self._count[base]
        if given and (given in self._fake or self._used(given)):
            given = ""  # 문서에 원래 있던 표기와 겹치면 따로 새 가명을 준다
        while True:
            fake = given or f"[{base}{n + 1}]"
            if fake not in self._fake and (given or not self._used(fake) and not self._used(f"[{base}이름{n + 1}]")):
                break
            n += 1
        pair = (
            {"kind": kind if year else base, "fake": fake, "real": value}
            | ({"year": year[1]} if year else {})
            | ({"number": True} if number else {})
            | ({"given": True} if given else {})
            | ({"unsure": True} if unsure else {})
        )
        if explicit:
            pair["explicit"] = True
        self.pairs.append(pair)
        self._real[value] = self._fake[fake] = pair
        self._count[base] += 1
        self._found = None
        if re.fullmatch(OLD, fake):
            self._make()

    def note(self, text: str, loose: bool = False) -> None:
        """자료에 원래 적혀 있던 "[학생1]" 같은 글자를 적어 둔다. 이 일에서는 그 글자를 누구의 가명으로도 주지 않는다.
        이번에 보내는 글만 보면, 먼저 놓인 양식의 "[학생1]"이 나중에 찾은 학생의 가명이 되어 결과에서 실명으로 바뀐다.
        loose: AI의 손을 타지 않은 원문이면 "[학생 1]"처럼 비슷하게 적힌 것도 적어 두어 실명으로 펴지 않는다."""
        found = re.findall(FAKE, text) + [m[0] for m in LOOSE.finditer(text) if loose]
        self.seen = sorted({*self.seen, *(word for word in found if word not in self._fake)})

    def _used(self, fake: str) -> bool:
        """이번에 보내는 글이나 전에 본 자료에 글자 그대로 있는 표기인지."""
        if self._signs[0] is not self.taken:  # 값을 더할 때마다 자료를 처음부터 훑지 않게 표기만 한 번 뽑아 둔다
            self._signs = self.taken, set(re.findall(r"\[[^\[\]]*\]", self.taken))
        return fake in (self._signs[1] if fake[0] == "[" else self.taken) or fake in (*self.seen, *self.stray)

    def align(self, rows: list[str], before: int) -> None:
        """명단의 줄마다 이번에 찾은 학번에 그 학생의 차례를 준다. [학생3]의 학번은 되도록 [학번3]이 되어 헷갈리지 않는다."""
        # 집합에 모으면 밀려난 학번의 번호가 실행할 때마다 달라진다
        fresh, pairs = {p["fake"]: p for p in self.pairs[before:] if p["kind"] == "학번"}, {}
        for row in rows if fresh else ():
            masked = self.mask(row)
            people, numbers = (
                set(re.findall(r"\[학생(?:이름)?(\d+)\]", masked)),
                set(re.findall(r"\[학번\d+\]", masked)),
            )
            if len(people) == len(numbers) == 1:
                pairs[numbers.pop(), f"[학번{people.pop()}]"] = None
        # 동명이인처럼 짝이 하나가 아니면 그대로 둔다
        numbers, people = Counter(a for a, _ in pairs), Counter(b for _, b in pairs)
        want = {
            a: b
            for a, b in pairs
            if a in fresh and numbers[a] == people[b] == 1 and (b not in self._fake or b in fresh) and not self._used(b)
        }
        spare = [fake for fake in want if fake not in want.values()]  # 짝을 찾아 떠난 자리는 밀려난 학번이 쓴다
        for fake, pair in fresh.items():
            pair["fake"] = want.get(fake) or (spare.pop() if fake in want.values() else fake)
        self._make()
        self._seat(before)

    def _seat(self, before: int) -> None:
        """이번에 찾은 '3반 17번'을 정한다. 엑셀의 반, 번호 칸처럼 그대로 보낸다(선생님 결정 2026-12-25). 글에서만 가리면 AI가 명단과 잇지 못해 되묻거나 짐작했다.
        다만 가려 둔 학번 하나(30317)의 자리면 그 학번을 드러내지 않게 [학번41]과 같은 번호의 [학번자리41]로 바꾼다. 다른 학년에 같은 자리가 있거나 바로 앞에 다른 학년이 적혀 있으면 그 학생이 아니다."""
        plain, said = [], {}
        # "2학년 3반 17번", "2-3반 17번", "고2 3반 17번"
        for *grades, place in re.findall(
            r"(?:([1-6])학년|[초중고]([1-6])|(?<!\d)([1-6])-)\W*+의?\W*+(\d{1,2}반\d{1,2}번)",
            re.sub(r"\s", "", self.taken),
        ):
            said.setdefault(place, set()).update(filter(None, grades))
        for pair in self.pairs[before:]:
            place = (
                pair["kind"] == "번호"
                and not pair.get("explicit")
                and re.fullmatch(r"(\d{1,2})반\s*(\d{1,2})번", pair["real"])
            )
            if not place:
                continue
            owners = [
                p
                for p in self.pairs
                if p["kind"] == "학번" and re.fullmatch(rf"[1-6]0?{int(place[1])}{int(place[2]):02}", p["real"])
            ]
            grades = said.get(re.sub(r"\s", "", pair["real"]), set())
            fake = (
                owners[0]["fake"].replace("학번", "학번자리")
                if len(owners) == 1 and grades <= {owners[0]["real"][0]}
                else ""
            )
            if re.fullmatch(FAKE, fake) and fake not in self._fake and not self._used(fake):
                pair["fake"] = fake
                self._fake[fake] = pair
            else:
                plain.append(id(pair))
        self.pairs = [p for p in self.pairs if id(p) not in plain]
        self._make()

    def _swap(self, text: str, put) -> str:
        """글에서 이름표에 있는 가명만 put(짝, 찾은 곳)으로 바꾼다."""
        out, at = [], 0
        while m := self._fakes.search(text, at):
            pair, end = self._fake.get(m[1] or m[3]), m.end()
            if not pair:
                end = m.start() + 1
            out += [text[at : m.start()], put(pair, m) if pair else text[m.start() : end]]
            at = end
        return "".join(out) + text[at:]

    def guard(self, text: str, changes=None) -> str:
        """새 문서에 원래 적혀 있던 "[학생1]"이 이미 다른 학생의 가명이면 [표기1]로 바꿔 둔다. 그대로 두면 되돌릴 때 실명이 들어간다."""

        def put(pair, match):
            word = match[1] or match[3]
            own = next((p for p in self.pairs if p.get("literal") and p["real"] == word), None)
            if not own:
                n = 1 + sum(p["kind"] == "표기" for p in self.pairs)
                # 자료에 원래 그렇게 적힌 표시와 이미 준 번호는 건너뛴다
                while self._used(f"[표기{n}]") or any(p["fake"] == f"[표기{n}]" for p in self.pairs):
                    n += 1
                own = {"kind": "표기", "fake": f"[표기{n}]", "real": word, "literal": True}
                self.pairs.append(own)
            if changes is not None:
                changes.append((match.start(), match.start() + len(word), len(own["fake"])))
            return own["fake"] + (match[2] or "")

        text = self._swap(text, put)
        if len(self._fake) < len(self.pairs):
            self._make()
        return text

    def single(self, name: str, person: dict) -> None:
        """이름 칸에 따로 적힌 '김솔'의 '솔'. 다른 글에서는 이름인지 알 수 없어 칸에 홀로 적힌 것만 가린다."""
        shared = any(
            p["kind"] in PERSON
            and not p.get("given")
            and p is not person
            and p["real"] != name
            and p["real"][_surname(p["real"]) :] == name
            for p in self.pairs
        )
        # '김솔'과 '한솔'의 '솔'은 누구의 것인지 모르므로 따로 가린다
        fake = "" if shared else re.sub(r"^\[(\D+)(\d+)\]$", r"[\1이름\2]", person["fake"])
        old = self._real.get(name, {})
        # 앞의 자료에서는 다른 한 사람의 것이었다. 이미 보낸 표시는 그대로 되돌아온다
        if old.get("given") and old["fake"] != fake:
            del self._real[name]
        self.add(name, "이름", person["kind"], given=fake)
        if pair := self._real.get(name):
            pair["cell"] = True
            self._found = None

    def link_given(self, names=None) -> None:
        """김민준이 있으면 '민준이'처럼 이름만 부른 곳도 같은 사람으로 잇는다. 이름이 겹치면 잇지 않고 따로 가린다.
        names를 주면 '하늘', '바다'처럼 낱말과 같은 이름은 그 글에서 사람을 부르는 꼴로 나오거나 모델이 이름 같다고 본 자리가 있을 때만 잇는다."""
        owners: dict[str, list[dict]] = {}
        for p in self.pairs:
            if p["real"] in self.keep:
                continue
            if (
                p["kind"] in PERSON
                and not p.get("given")
                and " " in p["real"]
                and len(p["real"].split()[0]) >= 2
                and p["real"].split()[0][-1] != ","  # 'Carter, Emily'의 앞말은 성이다
                and _surname(p["real"].split()[0]) != len(p["real"].split()[0])
            ):
                owners.setdefault(p["real"].split()[0], []).append(p)
            n = _surname(p["real"])
            if p["kind"] in PERSON and not p.get("given") and re.fullmatch(r"[가-힣]{3,4}", p["real"]) and n:
                owners.setdefault(p["real"][n:], []).append(p)
        for given, people in owners.items():
            if (
                given
                and len(given) >= 2
                and given not in self._real
                and given not in NOT_NAMES
                and (names is None or _person_somewhere(names, given))
            ):
                # 같은 사람임을 AI가 알게 번호를 맞춘다. [학생1]의 이름만 부른 곳은 [학생이름1]이다.
                fake = (
                    re.sub(r"^\[(\D+)(\d+)\]$", r"[\1이름\2]", re.sub(r"^(\D+?)([A-Z]+)$", r"\2\1", people[0]["fake"]))
                    if len(people) == 1
                    else ""
                )
                self.add(
                    given,
                    "이름",
                    people[0]["kind"] if people[0]["kind"] in ("학생", "교사", "보호자") else "학생",
                    given=fake,
                )

    def learn(self, other: "Book", text: str, given: bool) -> None:
        """다른 대화의 이름표가 이미 아는 값이 이 글에 있으면 여기서도 가린다. 명단의 학번처럼 글만 보아서는 다시 찾지 못하는 것이 있다."""
        joined = lambda word: word.replace(" ", "").replace("\u00a0", "")
        bare = joined(text)
        if not any(joined(real) in bare for real, p in other._real.items() if bool(p.get("given")) == given):
            # 규칙은 적힌 값을 빈칸만 달리해 찾는다. 값이 글에 없으면 규칙도 만들지 않는다. 일이 쌓이면 이름표가 수백
            # 개라 만드는 데 오래 걸린다
            return
        for m in other._mask().finditer(text):
            p = other._real.get(m[0]) or other._real[re.sub("[ \u00a0]", "", m[0])]
            if bool(p.get("given")) == given:
                self.add(
                    p["real"],
                    "이름" if p["kind"] in PERSON else p["kind"],
                    p["kind"],
                    number=bool(p.get("number")),
                    explicit=bool(p.get("explicit")),
                )
                if p.get("cell") and (mine := self._real.get(p["real"])) and not mine.get("cell"):
                    mine["cell"], self._found = True, None

    def spans(self, text: str) -> list[tuple[int, int]]:
        """mask가 바꾸는 자리. measure_privacy.py가 쓴다."""
        return [(a, b) for a, b, _ in self._places(text, self.calls(text))]

    def call(self, letter: str, names) -> None:
        """letter로 부를 수 있는 사람이 names일 때 쓸 표시를 정한다. 한 사람이면 그 사람의 번호를 따르고, 여럿이거나 모르면 따로 준다."""
        names = sorted(names)
        if letter in self._spots and self._spots[letter]["spot"] == names:
            return
        old = next((p for p in self.pairs if p["real"] == letter and p.get("spot") == names), None)
        if old:  # 앞에서 쓰던 표시로 돌아간다. 뒤에 있는 것을 쓴다
            self.pairs.remove(old)
            self.pairs.append(old)
            self._make()
            return
        person = self._real.get(names[0]) if len(names) == 1 else None
        if person and person.get("given"):  # '한솔'이 김한솔을 부른 말이기도 하면 그 표시로는 누구인지 모른다
            person = None
        fake = re.sub(r"^\[(\D+)(\d+)\]$", r"[\1이름\2]", person["fake"]) if person else ""
        mine = self._fake.get(fake)
        if mine and mine["real"] == letter:  # 이름 칸에 홀로 적힌 것과 같은 사람이다
            mine["spot"] = names
        else:
            n = self._count["학생"] + 1
            while not fake or fake in self._fake or self._used(fake):
                fake, n = f"[학생{n}]", n + 1
                if self._used(fake.replace("학생", "학생이름")):
                    fake = ""
            self.pairs.append(
                {"kind": "학생", "fake": fake, "real": letter, "spot": names} | ({"given": True} if person else {})
            )
        self._make()

    def people(self) -> set[str]:
        """이 일이 아는 사람의 온전한 이름과 성을 뗀 이름."""
        full = {p["real"] for p in self.pairs if p["kind"] in PERSON and len(p["real"]) > 1}
        return (
            full
            | {name[_surname(name) :] for name in full if len(name) > 2}
            | {name for name, p in self._spots.items() if p["spot"]}
        )

    def shown(self, line: str) -> tuple[str, list[int]]:
        """가린 표시를 원래 값으로 펼친 줄과, 펼친 글자마다 line에서의 자리. 펼쳐 넣은 글자는 -1이다."""
        out, places, at = [], [], 0
        for m in self._fakes.finditer(line) if "[" in line or self._fakes is not FAKES else ():
            fake = m[1] or m[3]
            if pair := self._fake.get(fake):
                out.append(line[at : m.start()] + _hid(pair))
                places += [*range(at, m.start()), *[-1] * len(_hid(pair))]
                at = m.start() + len(fake)
        return "".join(out) + line[at:], [*places, *range(at, len(line))]

    def callers(self, letter: str) -> str:
        """letter로 부를 수 있는 사람들."""
        return "|".join(self._spots[letter]["spot"])

    def hear(self, line: str, named: dict[int, bool | str]) -> None:
        """앞뒤 글과 함께 읽어 자리마다 정한 것을 적어 둔다. 같은 줄이 다시 오면 그대로 따르고, 한 번 가린 자리는 풀지 않는다.
        이름이 아니라고 본 것은 그렇게 부를 수 있는 사람(callers)이 달라지면 다시 본다."""
        key, places = _cells(line)
        heard = self.heard.setdefault(key, {})
        for spot, is_name in named.items():
            at = str(places[spot])
            if heard.get(at) is not True:
                heard[at] = is_name

    def _filed(self, line: str) -> set[int]:
        """줄에 적힌 파일 이름에서 이름으로 보는 한 글자의 자리. '솔.txt'처럼 이미 이름으로 아는 글자뿐이거나, 사본을 놓을 때 이름으로 보아 가린 파일이다."""
        if "." not in line:
            return set()
        found = {m.start(1) for m in LONE_FILE.finditer(line) if m[1] in self._spots}
        if self._files is None:
            at = {}
            for name in self.named if self._spots else ():
                whole = self.shown(name)[0].replace("_", " ")
                at.setdefault(whole, set()).update(
                    len(self.shown(name[: m.start()])[0])
                    for m in self._fakes.finditer(name)
                    if "spot" in (pair := self._fake.get(m[1] or m[3], {})) and pair["real"] in self._spots
                )
            # 가리지 않은 이름도 함께 찾는다. '학교 가는 길.txt'의 끝을 따로 놓은 '길.txt'로 보지 않게 긴 것부터 맞춘다
            names = [_spaced(name) for name in sorted(at, key=len, reverse=True)] if any(at.values()) else []
            self._files = (
                at,
                re.compile(f"(?<![가-힣A-Za-z0-9])(?:{'|'.join(names)})(?![A-Za-z0-9])") if names else None,
            )
        at, rule = self._files
        for m in rule.finditer(line) if rule else ():
            found |= {m.start() + n for n in at[m[0].replace("_", " ")]}
        return found

    def place_files(self, names) -> None:
        """AI 폴더에 놓을 파일의 이름을 적어 둔다. 말이나 다른 자료에 적힌 같은 이름도 똑같이 가리고, 되돌릴 때는 조사를 맞추지 않는다."""
        self.named = [*dict.fromkeys([*self.named, *names])]
        self.plain |= {_mark(name) for name in names if self.unmask(name) != self._back(name, True, True)}
        self._files = None

    def calls(self, text: str) -> dict[int, dict]:
        """글에서 한 글자로 부른 이름의 자리와 짝. 가린 표시는 펼친 줄로 읽어, 가린 글이든 원래 글이든 같게 정한다."""
        out, start = {}, 0
        people = self.people() if self._spots else ()
        known = {letter for letter, p in self._spots.items() if p["spot"]}
        for line in text.split("\n") if self._spots else ():
            if any(letter in line for letter in self._spots):
                whole, places = self.shown(line)
                key, kept = _cells(whole) if self.heard else ("", ())
                heard = self.heard.get(key, {})
                filed = self._filed(whole)

                def settled(spot, letter):
                    # '길이'는 이름이 아니라고 교사가 풀었다. '길이가 결석했다'까지 풀지는 않는다
                    if places[spot] < 0 or re.match("[가-힣]+", whole[spot:])[0] in self.keep:
                        return False
                    if spot in filed:
                        return True
                    said = heard.get(str(kept[spot])) if heard else None
                    return said if isinstance(said, bool) else False if said == self.callers(letter) else None

                for spot, letter, is_name in called.spots(whole, self._spots, people, known, settled):
                    if is_name:
                        out[start + places[spot]] = self._spots[letter]
            start += len(line) + 1
        return out

    def _places(self, text: str, calls: dict[int, dict], start: int = 0) -> list[tuple[int, int, dict]]:
        """글에서 바꿀 자리와 짝. 온전한 이름과 겹치면 온전한 이름을 따른다. start는 text가 전체 글에서 시작하는 자리다."""
        out, rule = [], self._mask()
        for m in rule.finditer(text) if rule else ():
            pair = self._pair(m[0])
            # 성이 아닌 글자로 부른 '솔 학생'은 '솔이가'와 같은 표시를 쓴다
            if (
                m[0] in self._spots
                and pair["kind"] in ("학생", "이름")
                and not _surname(m[0] + "가")
                and not pair.get("explicit")
            ):
                pair = self._spots[m[0]]
            out.append((m.start(), m.end(), pair))
        taken = {n for a, b, _ in out for n in range(a, b)} if calls else ()
        ordered = list(calls)  # 앞에서부터 적혀 있다
        out += [
            (at - start, at - start + 1, calls[at])
            for at in ordered[bisect_left(ordered, start) : bisect_left(ordered, start + len(text))]
            if at - start not in taken
        ]
        return sorted(out, key=lambda one: one[:2])

    def _sites(self, text: str, called: bool = True) -> list[tuple[int, int, dict]]:
        """글에서 바꿀 자리와 짝. 이미 넣은 표시는 다시 보지 않는다. 안 그러면 [학번41]의 41이 또 바뀐다. '[가동1]'처럼 표시를 닮은 글은 그냥 글이다."""
        rule, calls = self._mask(), self.calls(text) if called else {}
        if not rule and not calls:
            return []
        out, rest, start = [], "", 0
        for part in [*SENT.split(text), None]:
            # 원래 적힌 [학번20315]의 20315가 가릴 값이면 가린다
            if (
                part is None
                or part[: part.find("]") + 1] in self._fake
                or part in self.seen
                and part[1:-1].rstrip("0123456789") in KINDS
                and not (rule and rule.search(part[1:-1]))
            ):
                out += [(start + a, start + b, pair) for a, b, pair in self._places(rest, calls, start)]
                start += len(rest) + len(part or "")
                rest = ""
            else:
                rest += part
        return out

    @staticmethod
    def _put(text: str, sites) -> str:
        done, at = [], 0
        for a, b, pair in sites:
            year = pair.get("year", "")
            done += [text[at:a], pair["fake"] + text[a + len(year) : b] * bool(year)]
            at = b
        return "".join(done) + text[at:]

    def _pair(self, word: str) -> dict:
        return (
            self._real.get(word)
            or self._joined.get(re.sub(r"\s", "", word))
            or self._real[re.sub("[ \u00a0]", "", word)]
        )

    def _runs(self, text: str, exact: bool = False) -> list[tuple[int, int]]:
        """이름표의 값이 적힌 구간. 정규식은 앞에서부터 하나만 잡으므로, 잡은 값 안에서 시작해 더 뒤에서 끝나는 값까지 잇는다."""
        out, start, rule = [], 0, self._mask()
        for n, part in enumerate(SENT.split(text)) if rule else ():
            for m in rule.finditer(part) if not n % 2 else ():
                if out and start + m.end() <= out[-1][1]:
                    continue
                at, end, person = m.start() + 1, m.end(), self._pair(m[0])["kind"] in PERSON
                while at < end:
                    more = rule.match(part, at)
                    # '김 민준이'의 '이'는 이름에 붙은 말이다. '민준이'라는 사람이 있어도 더 가릴 글자가 없다
                    if more and more.end() > end and not (person and part[end : more.end()] == "이"):
                        end = more.end()
                    at += 1
                if not exact or m[0] in self._real:
                    out.append((start + m.start(), start + end))
            start += len(part)
        return out

    def _piece(self, text: str) -> dict:
        """겹친 값에서 남은 글자의 짝. 되돌리는 데만 쓰고 다른 글에서 찾지 않는다."""
        if not (pair := self._rest.get(text)):
            n = self._count["조각"] + 1
            while (fake := f"[조각{n}]") in self._fake or self._used(fake):
                n += 1
            pair = self._rest[text] = self._fake[fake] = {"kind": "조각", "fake": fake, "real": text}
            self.pairs.append(pair)
            self._count["조각"] = n
        return pair

    def _all(self, text: str, find, rest: bool) -> str:
        """find가 찾는 자리를 더 없을 때까지 바꾼다. 겹친 값은 하나만 바뀌므로, rest면 다른 값에서 남은 글자를 맨 나중에 따로 가린다.

        되풀이하는 까닭: 옆 글자가 표시로 바뀌면 그 옆의 짧은 말이 이제야 이름 꼴이 된다('하늘이 선생님'의 '이'). 다시 보아도
        그대로일 때까지 가려야 살피는 쪽과 답이 같다. 붙은 말까지 가려도 되돌리면 원래 글이다."""
        left = []  # 가려야 하는데 아직 글자로 남은 구간
        while True:
            sites, runs = find(text)
            left += runs if rest else []
            if not sites:
                sites = [
                    (a + m.start(), a + m.end(), self._piece(m[0]))
                    for a, b in _spans(left)
                    # 줄과 표의 칸은 넘지 않는다. 부호만 남았으면 둔다
                    for m in re.finditer(r"[^\s,;|\"<>](?:[^\n\r\t,;|\"<>]*[^\s,;|\"<>])?", text[a:b])
                    if re.search(r"\w", m[0].replace("_", ""))
                ]
                if not sites:
                    return text
                left, runs = [], []
            made, kept, at, moved = [], [], 0, 0
            left = _spans(left)
            n = 0
            for a, b, pair in [*sites, (len(text), len(text), None)]:
                while n < len(left) and left[n][0] < a:
                    x, y = max(left[n][0], at), min(left[n][1], a)
                    if x < y:
                        kept.append((x + moved, y + moved))
                    if left[n][1] > a:  # 이 구간의 나머지는 다음 자리 뒤에서 본다
                        break
                    n += 1
                made.append(text[at:a])
                if pair:
                    year = pair.get("year", "")
                    made.append(new := pair["fake"] + text[a + len(year) : b] * bool(year))
                    moved += len(new) - (b - a)
                at = b
            text, left = "".join(made), kept

    def mask(self, text: str, trace=None, called: bool = True, rest: bool = False) -> str:
        """rest는 AI에게 보낼 글에만 준다. 이름표를 저장해야 되돌릴 수 있다. 찾거나 살피는 동안에는 겹친 값 옆의 글자를 읽어야 한다."""
        if trace:
            edges, spans = trace
            for a, b, pair in self._sites(text, called):
                year = pair.get("year", "")
                spans.append([edges[a], edges[a + len(year) if year else b], pair["real"]])
            return self._put(text, self._sites(text, called))
        return self._all(text, lambda text: (self._sites(text, called), self._overlaps(text) if rest else []), rest)

    def _overlaps(self, text: str) -> list[tuple[int, int]]:
        """글에서 가릴 구간. 글에 적힌 놓은 파일의 이름은 그 사본의 이름과 같아지게 밑줄을 빈칸으로도 본다(mask_file)."""
        runs = self._runs(text)
        for made in self.named if "_" in text else ():
            name = self._sources.get(made) or self._sources.setdefault(made, self._back(made, True, True))
            if "_" in name and name in text:
                more = self._runs(name.replace("_", " "), exact=True)
                runs += [(m.start() + a, m.start() + b) for m in re.finditer(re.escape(name), text) for a, b in more]
        return runs

    def mask_file(self, name: str) -> str:
        """파일 이름을 가린다. 밑줄은 글의 빈칸과 같아 '2반_15번'도 한 값이므로, 적힌 이름과 밑줄을 빈칸으로 본 이름에서 함께 찾는다.
        둘이 겹치면 적힌 대로 찾은 것을 따르고, 빈칸으로 본 쪽이 그것을 통째로 품은 온전한 값이면 그 값을 따른다."""

        def find(name):
            spaced, sites = name.replace("_", " "), self._sites(name)
            for a, b, pair in self._sites(spaced):
                over = [site for site in sites if a < site[1] and site[0] < b]
                if not over or spaced[a:b] == pair["real"] and all(a <= x and y <= b for x, y, _ in over):
                    sites = [site for site in sites if site not in over] + [(a, b, pair)]
            return sorted(sites, key=lambda site: site[0]), self._runs(name) + self._runs(spaced, exact=True)

        return self._all(name, find, True)

    def mask_words(self, text: str, trace=None) -> str:
        """교사의 말을 바꾼다. '민준이 보호자'의 '이'는 이름에 붙은 말이라 뗀다. 남기면 AI가 '민준이가'로 읽는다."""
        for p in self._real.values():
            if p.get("given") and re.fullmatch(r"[가-힣]{2,}", p["real"]) and (ord(p["real"][-1]) - 0xAC00) % 28:
                rule = re.compile(
                    r"(?<![가-힣])"
                    + p["real"]
                    + r"이(?=가|는|를|랑|도|와|한테|에게|의|네|만|\s(?:"
                    + FAMILY
                    + r"|부모|엄마|아빠|담임|학생))"
                )
                if trace:
                    for m in reversed(list(rule.finditer(text))):
                        del trace[0][m.end() - 1]  # ‘이’의 끝을 이름의 새 끝으로 쓴다.
                text = rule.sub(p["real"], text)
        return self.mask(text, trace, rest=True)

    def unguard(self, text: str) -> str:
        return self._swap(text, lambda p, m: p["real"] + (m[2] or "") if p.get("literal") else m[0])

    def place(self, text: str, cells: re.Pattern | None = None) -> str:
        """AI 폴더에 놓을 사본의 글을 바꾼다. 되돌릴 때 조사를 맞추면 원래 글과 달라질 줄을 적어 두어, AI가 손대지 않으면 원래 글 그대로 돌아오게 한다."""
        found = [
            link
            for piece in (cells.findall(text) if cells else [text])
            for rule in (FILE_LINKS, CODE_LINKS)
            for link in rule.findall(piece)
        ]
        # 빈칸이나 따옴표가 든 마크다운 링크까지, 되돌릴 때 자르는 대로
        shown = [link.strip("<>") for rules in (LINKS, SHOWN_LINKS) for link in _shown_links(text, rules)[1::2]]
        source = text
        text = cells.sub(lambda m: self.addressed(m[0]), text) if cells else self.addressed(text)
        made = self.mask(text, rest=True)
        if cells:  # 줄이 바뀌는 칸은 파일의 줄로는 옆 칸과 잘려 있다. 칸만 따로 본다
            made = cells.sub(
                lambda m: (
                    '"' + new.replace('"', '""') + '"'
                    if "\n" in m[0] and (new := self.mask(old := _cell(m[0]), rest=True)) != old
                    else m[0]
                ),
                made,
            )
        if made != source:
            self.links.update(
                _mark(one)
                for part in (*shown, *(part for link in found for part in (link, *link.split("|"))))
                for one in (part, _core(part)[0])
            )
        if made != text:
            pairs = [*zip(text.split("\n"), made.split("\n"))]
            if cells:  # 칸마다 되돌리기도 한다(_filling)
                pairs += [
                    (old, new)
                    for cell in cells.findall(text)
                    if (new := self.mask(old := _cell(cell), rest=True)) != old
                ]
            for old, new in pairs:
                if new != old and self.unmask(new) != self.unmask(old) == self._back(new, True, True):
                    self.plain.add(_mark(new))
        return made

    def addressed(self, text: str) -> str:
        """'%ED%91%9C'처럼 적힌 주소와 파일 이름에 가릴 값이 있으면 풀어서 가린다."""
        return PERCENT.sub(lambda m: self._address(m[0]), text) if "%" in text else text

    def _address(self, url: str) -> str:
        """주소는 퍼센트로 적힌 글자를 풀어서 가리고, 원래 주소를 적어 둔다. 되돌릴 때는 이것과 똑같은 주소만 원래대로 돌린다(link)."""
        url, tail = _core(url)
        shown = _decoded(url.replace("+", " "))  # 찾는 주소는 빈칸을 +로 적는다
        if "%" not in url or (made := self.mask(shown, rest=True)) == shown:
            return url + tail
        if re.match(_START, url, re.I):
            made = re.sub(r"[\s<>\"'`|%]", "_", made)
        else:  # 폴더 안의 파일 이름. 본문에 적힌 같은 이름과 섞이지 않게 표시가 아닌 글자는 퍼센트로 둔다
            made = "".join(
                part if n % 2 else quote(part, safe="/~+=&#") for n, part in enumerate(re.split(f"({FAKE})", made))
            )
            if "%" not in made and "/" not in made:
                return made + tail
        self.coded[made] = url
        return made + tail

    def quoted(self, text: str, quote) -> str:
        """그대로 넣으면 문법이 깨질 값(따옴표가 든 이름 따위)만 quote로 적어 먼저 채운다."""
        return self._swap(
            text,
            lambda p, m: (
                quote(p["real"]) + (m[2] or "")
                if not p.get("literal") and not p.get("year") and quote(p["real"]) != p["real"]
                else m[0]
            ),
        )

    def unmask(self, text: str, literal: bool = True) -> str:
        """이름에 맞춰 조사도 고친다. 놓은 그대로인 줄(plain)의 조사는 원래 글의 것이라 고치지 않는다."""
        if not self.plain:
            return self._back(text, literal, False)
        return "\n".join(self._back(line, literal, _untouched(line, self.plain)) for line in text.split("\n"))

    def link(self, text: str) -> str | None:
        """교사의 원본에 있던 링크면 원래 글로, 아니면 None. 되돌렸을 때 원본의 링크와 글자까지 같아야 한다. 링크 뒤에 붙은 문장 부호는 보지 않는다."""

        def one(text):
            core, tail = _core(text)
            if core in self.coded:
                return self.coded[core] + tail
            real = self._back(text, False, True)
            return real if _mark(real) in self.links or _mark(_core(real)[0]) in self.links else None

        if (real := one(text)) is not None:
            return real
        # 표의 옆 칸과 '|'로 붙은 링크는 모두 원본의 것일 때만
        parts = [one(part) if part else "" for part in text.split("|")]
        return None if None in parts else "|".join(parts)

    def _strange(self, text: str) -> set[str]:
        """글에 든 표시 가운데 이름표에 없는 것. 표시마다 부르므로 이름표를 훑지 않고 있는지만 묻는다."""
        return {mark for mark in _marks(text) if mark not in self._fake}

    def _even(self, m) -> str:
        """조금 다르게 쓴 표시를 "[학생1]" 꼴로 편다. 번호를 모두 알 때만 펴고, 원문에 적혀 있던 것과 "[학생1~2]"는 그대로 둔다."""
        if self.exact or m[0] in self.seen or self._strange(m[0]) or re.search("[0-9~∼〜-]", re.sub(ITEM, "", m[0])):
            return m[0]
        return re.sub(ITEM, lambda item: _marks(item[0]).pop(), m[1] or m[2]).strip()

    def _back(self, text: str, literal: bool, asis: bool) -> str:
        if asis:
            return self._swap(
                text, lambda pair, m: m[0] if pair.get("literal") and not literal else _hid(pair) + (m[2] or "")
            )

        def back(pair, m):
            if pair.get("literal") and not literal:
                return m[0]
            real, josa = _hid(pair), re.sub(f"^{CLOSE}", "", m[2] or "")
            marks = (m[2] or "").removesuffix(josa)
            if pair["kind"] not in PERSON:  # PDF의 좁은 칸에서 줄이 갈린 주소와 번호는 새 글에서 잇는다
                real = re.sub("<br ?/?>", "", re.sub(r"(?<=[가-힣])<br ?/?>(?=\d)", " ", real))
            if pair.get("number") and pair["kind"] == "전화":  # AI가 새로 쓴 글에는 엑셀에서 보이던 대로 적는다
                real = PHONE.sub(r"0\1-\2-\3", real)
            if (
                len(real) == 1
                and not pair.get("cell")
                and not pair.get("near")
                and pair.get("spot") is None  # 적힌 글자 그대로 되돌린다
                and not (
                    pair.get("also") or pair.get("called")
                )  # 0.3.9까지 만든 이름표에서는 한 글자로 부른 말에도 썼다
                and (owner := self._fake.get(pair["fake"].replace("이름", "")))
                and (josa or not CALLED.match(m.string, m.end()))
            ):
                real = owner["real"]  # 호칭 없이 성만 남으면 "노가 알림"이 된다
            if josa and pair["kind"] in PERSON and "가" <= real[-1] <= "힣":
                end = (ord(real[-1]) - 0xAC00) % 28
                for closed, opened in JOSA:
                    if josa in (closed, opened):
                        # "은(는)", "을/를"은 고를 것이 없다
                        if re.match(
                            rf"\((?:{closed}|{opened})\)|/(?:{closed}|{opened})(?![가-힣])",
                            m.string[m.end() : m.end() + 9],
                        ):
                            break
                        josa = closed if end and not (closed.startswith("으로") and end == 8) else opened
                        break
            return real + marks + josa

        text = LOOSE.sub(self._even, text)
        # AI가 "[학생이름1]이가"로 쓴 것. 받침 없는 이름이면 '이'를 빼야 "지우이가"가 아니라 "지우가"가 된다.
        open_ended = lambda fake: (
            (p := self._fake.get(fake))
            and p["kind"] in PERSON
            and p.get("spot") is None  # '주이가'의 '이'는 원래 글에 있던 것이다
            and "가" <= p["real"][-1] <= "힣"
            and not (ord(p["real"][-1]) - 0xAC00) % 28
        )
        text = self._called.sub(lambda m: m[1] + m[2] if open_ended(m[1]) else m[0], text)
        return self._swap(text, back)

    def unknown(self, text: str) -> list[str]:
        """대응표에 없는 가명. AI가 지어낸 것이다. 자료에 원래 적혀 있던 표기는 뺀다.
        "[학생1, 학생9]"나 "[학생1~2]"처럼 펴지 못한 것은 그 안의 표시를 "[학생9]" 꼴로 알린다. 모르는 번호가 없으면 든 것을 모두 알린다."""
        found = set()
        for m in LOOSE.finditer(text):
            if m[0] not in self._fake and m[0] not in self.seen and self._even(m) == m[0]:
                found |= self._strange(m[0]) or _marks(m[0])
        return sorted(found)

    def save(self) -> None:
        if self.path:
            temporary = self.path.with_suffix(".tmp")
            settle(
                temporary,
                json.dumps(
                    {
                        "주의": "실명이 든 파일입니다. 다른 사람이나 AI에게 보내지 마세요.",
                        "pairs": self.pairs,
                        "keep": self.keep,
                        "seen": self.seen,
                        "stray": self.stray,
                        "plain": sorted(self.plain),
                        "links": sorted(self.links),
                        "coded": self.coded,
                        "exact": self.exact,
                        "commits": self.commits,
                        "read": self.read,
                        "named": self.named,
                        "heard": self.heard,
                    },
                    ensure_ascii=False,
                    indent=1,
                ),
            )
            patient(lambda: os.replace(temporary, self.path))


def _hid(pair: dict) -> str:
    """표시 자리에 되돌릴 글. 생년월일은 해만 가렸다."""
    return pair.get("year") or pair["real"]


def shown_as(pair: dict) -> str:
    """값 자리에 실제로 나가는 글. 생년월일은 "[생년1]-07-09"이다."""
    return pair["fake"] + pair["real"][len(pair.get("year", pair["real"])) :]


def numbered(book: Book) -> dict[str, int | float]:
    """숫자 칸에 놓인 표시와 원래 수."""
    return {shown_as(p): json.loads(p["real"]) for p in book.pairs if p.get("number") and NUMBER.fullmatch(p["real"])}


def _decoded(url: str) -> str:
    """퍼센트로 적힌 글자를 푼다. 오래된 한국 사이트의 주소는 UTF-8이 아니라 cp949로 적혀 있다."""
    for code in ("utf-8", "cp949"):
        try:
            return compose(unquote(url, code, "strict"))
        except UnicodeDecodeError:
            pass
    return compose(unquote(url))


def settle(path, text: str) -> None:
    """디스크에 다 내려쓰고 돌아온다. 이름을 바꾸기 전에 부르면 전원이 나가도 이름표가 빈 파일이 되지 않는다."""
    with open(path, "w", encoding="utf-8") as file:
        file.write(text)
        file.flush()
        os.fsync(file.fileno())


def patient(job) -> None:
    """다른 일이 이 이름표를 읽는 짧은 사이에 윈도는 바꿔 놓거나 지우지 못하게 막는다. 조금 뒤에 다시 한다."""
    for wait in (0.05, 0.2, 0.5, 1):
        try:
            return job()
        except PermissionError:
            time.sleep(wait)
    job()


def _marks(text: str) -> set[str]:
    return {f"[{re.sub('[ \u00a0]', '', item)}]" for item in re.findall(ITEM, text)}


def _mark(line: str) -> str:
    """줄의 지문. 윈도에서 만든 글을 AI가 줄 바꿈만 바꿔 써도 같은 줄로 본다."""
    return blake2b(line.removesuffix("\r").encode("utf-8", "surrogatepass"), digest_size=8).hexdigest()


def _untouched(line: str, plain: set[str]) -> bool:
    """AI가 손대지 않은 줄인지. 0.2.1까지는 줄 바꿈의 \\r까지 지문에 넣어 적었다."""
    return (
        _mark(line) in plain
        or line.endswith("\r")
        and blake2b(line.encode("utf-8", "surrogatepass"), digest_size=8).hexdigest() in plain
    )


def _person_somewhere(names, word: str) -> bool:
    """성을 뗀 이름이 이 글 어딘가에서 사람을 부르는 꼴로 나오거나, 모델이 이름 같다고 본 자리가 있는지."""
    import roster

    if word not in names.people:
        names.people[word] = (
            roster._called(word, names.text, names.word_starts) or roster._likely(names, word) >= roster.LIKELY
        )
    return names.people[word]


# ── 찾기 ─────────────────────────────────────────────────────────────────────

# '김 민 준', '김·민·준', '김-민-준'. 전각 빈칸과 얇은 빈칸도 본다
SPACED = [
    re.compile("(?<![가-힣])(?=([가-힣](?:(?:[ \u00a0\u2000-\u200b\u3000]{1,3}|[·ㆍ-])[가-힣]){%d})" % n + AFTER + ")")
    for n in (2, 3)
]
# PDF의 표에서 칸이 좁아 줄이 갈린 '독고시<br>온'
BROKEN = re.compile("(?<![가-힣])(?=(([가-힣]{1,4})<br ?/?>([가-힣]{1,4}))(?![가-힣]))")
BR = re.compile("(?<![가-힣>])([가-힣]{1,3})<br ?/?>([가-힣]{1,3})(?![가-힣<])")
SPACED.append(BROKEN)
# 한 줄에 적은 웹 표의 줄. 칸 밖이나 태그 속에 글이 있으면 표에서 읽은 것과 같지 않다
ROW = re.compile(r"\s*<tr\b[^<>가-힣]*>(?:\s*<t[dh]\b[^<>가-힣]*>(?:[^<>]|<br ?/?>)*</t[dh]>)+\s*</tr>\s*\Z", re.I)
INTRODUCED = re.compile(
    r"(?<![가-힣])((?:나는|저는|담임|교사|담당자?|작성자?) )([가-힣]{3,4}?)(?=입니다|이에요|예요|[,.\n]|$)", re.M
)
SEATED = re.compile(
    r"(?<![\d.,/~-])([1-3](?:0[1-9]|1\d|2[0-5])(?:0[1-9]|[1-4]\d)|[1-6]-\d{1,2}|[1-6]학년 ?\d{1,2}반(?: ?\d{1,2}번)?) {1,2}([가-힣]{2,4})(?![가-힣])"
)
NUMBERED = re.compile("(?=([가-힣]{2,4}[A-Z]{1,3})(?![A-Za-z]))")
ENGLISH = re.compile(
    r"(?<![A-Za-z])([A-Z][a-z]{2,}(?: [A-Z][a-z]+){0,2}) ?(학생|군|양|선생님|어머니|아버지|보호자|학부모)(?![가-힣]*(?:용|계정|증))"
)


def _packed(text: str) -> bool:
    """줄이고 묶은 코드나 글자로 적은 그림처럼 띄어쓰기 없이 길게 이어진 줄. 사람의 글이 아니라서 모델에 보이지 않는다. 보이면 웹 문서 하나에 몇 분이 든다. 연락처와 번호는 그대로 찾는다."""
    return len(text) > 2000 and text.count(" ") * 20 < len(text) and not re.search("[가-힣]", text)


PIECE = "\x1f"  # 웹 문서의 한 칸에서 태그로 나뉜 조각의 사이


def _mended(text: str) -> str:
    """줄이 갈린 석 자 말을 이어 읽고, 웹 문서의 칸에서 태그로 나뉜 조각은 줄로 나눈다. '강솔<br>이슬'처럼 두 사람일 수 있는 넉 자는 두 글자 성만 잇는다."""
    return (
        BR.sub(lambda m: whole if len(whole := m[1] + m[2]) == 3 + whole.startswith(DOUBLE) else m[0], text)
        if "<br" in text
        else text.replace(PIECE, "\n")
    )


def _filled(row: list) -> tuple[str, ...]:
    return tuple(str(v).strip() for v in row if v not in (None, "") and str(v).strip())


def lined(texts: list[str], tables: list[list[list]], where: tuple[list, list] | None = None) -> ner.Names:
    """글과 표를 모델에 읽힌다. 표는 줄마다 칸을 이어 읽고 칸의 자리를 cells에 적는다."""
    # 이름 칸과 이름표는 규칙으로, 그냥 글 속의 이름은 모델이 문맥을 보고 찾는다. 표의 칸은 줄로 이어 옆 칸과 함께 본다.
    # 표의 줄은 칸을 이은 것만 모델에 보인다. 표를 그대로 적은 원래 줄을 따로 또 보이면 앞뒤 문맥 없이 읽혀 아무 말이나
    # 이름으로 보기 쉽다.
    rows = {_filled(row) for grid in tables for row in grid}
    split = lambda t: tuple(
        c.strip()
        for c in (
            _html_table(t)[0]
            if ROW.match(t)
            else t.strip().strip("|").split("|")
            if t.count("|") >= 2
            else t.split("\t")
        )
        if c.strip()
    )
    # 한글과 파워포인트는 칸의 글도 글로 따로 준다
    cells = {
        line.strip() for grid in tables for row in grid for v in row if isinstance(v, str) for line in v.split("\n")
    }
    # 표에서 읽은 줄과 칸이 같을 때만 뺀다. 교사가 탭을 넣어 쓴 말은 그대로 읽는다
    alone = [
        ""
        if t.strip() in cells or (t.count("|") >= 2 or "\t" in t or ROW.match(t)) and split(t) in rows or _packed(t)
        else t
        for t in texts
    ]
    names = ner.Names(
        [*alone, *(" | ".join(str(v) for v in row if v not in (None, "")) for grid in tables for row in grid)],
        where and [*where[0], *(source for source, grid in zip(where[1], tables) for _ in grid)],
    )
    at = sum(len(t) + 1 for t in alone)
    for grid in tables:
        for row in grid:
            line = [(c, str(v)) for c, v in enumerate(row) if v not in (None, "")]
            for c, v in line:
                names.cells.append((at + len(v) - len(v.lstrip()), v.strip(), grid, c))
                at += len(v) + 3
            at -= 2 if line else -1  # 마지막 칸 뒤에는 " | "가 아니라 줄바꿈이 온다
    return names


def find(book: Book, texts: list[str], tables: list[list[list]], where: tuple[list, list] | None = None) -> ner.Names:
    """where는 글마다, 표마다 어느 자료에서 왔는지다. 주면 모델이 자료를 하나씩 따로 읽어, 같은 자료는 무엇과 함께 보내든 같게 읽는다."""
    known, raw, written = len(book.pairs), texts, tables
    texts, tables = (
        [_mended(t) for t in texts],
        [[[_mended(v) if isinstance(v, str) else v for v in row] for row in grid] for grid in tables],
    )
    names = lined(texts, tables, where)
    # 교사가 푼 "에탄올"의 토막 "탄올"을 다시 이름으로 보거나 묻지 않는다. "하늘"은 토막이 없고 "김 하늘"의 이름일 수
    # 있다
    for word in (word for word in book.keep if len(word) > 2):
        for m in re.finditer(rf"(?<![가-힣]){re.escape(word)}{AFTER}", names.text):
            names.chances[m.start() : m.end()] = 0
    names.places = _places(tables)
    typed = [grid for t in texts for grid in _written_tables(t, commas=True)]  # 쉼표나 탭으로 말에 적은 표
    halves = dict.fromkeys(pair for grid in [*tables, *typed] for pair in split_names(grid).values())
    for last, name in halves:
        book.add(last + name, "이름")
        names.people[name] = True  # 이름 칸에 적힌 말이라 성을 이은 사람과 같은 사람이다
    for last, name in halves:
        if len(name) == 1 and (one := book._real.get(last + name)):
            book.single(name, one)
    book.link_given(names)
    for n, grid in enumerate(tables):  # 표의 꼴(명단인지 옆에 적는 양식인지)은 그 자료에서 읽힌 대로만 정한다
        _find_table(
            book,
            names.only(where[1][n]) if where else names,
            grid,
            written[n],
            names.groups[where[1][n]][0][1] if where else "",
        )
    names.listed = {p["real"] for p in book.pairs[known:]}  # 이름 칸에 적힌 사람
    # csv의 '…:10,20301 도하윤'은 한 줄로 읽으면 학번이 앞 칸의 수에 이어진다
    mixed = [
        v
        for grid in tables
        for row in grid
        for v in row
        if isinstance(v, str) and re.search(r"[가-힣]", v) and re.search(r"\d{4}", v)
    ]
    things = _things(tables)
    for text in mixed:
        _find_shapes(book, text, things=things)
    joints = {(a[-6:], b[:2]) for grid in tables for row in map(_filled, grid) for a, b in zip(row, row[1:])}
    for text in texts:
        _find_shapes(book, text, things=things, joints=joints)
        for m in LABEL.finditer(text):
            # '인솔교사: 차량·모둠 확인'이나 '교사: 고쳐줘'처럼 하는 일이나 한 말을 적기도 하므로 교사와 담당 뒤의 말은
            # 모델에 묻는다
            if (
                m[1] not in NOT_NAMES
                and _surname(m[1])
                and (not m[0].startswith(("교사", "담당")) or names.chance(m[1]) >= MAYBE)
            ):
                book.add(m[1], "이름", _whose(text[max(0, m.start(1) - 10) : m.start(1)], text[m.end(1) :][:10]))
        for m in SPACED_LABEL.finditer(text):
            # 모델은 한 글자씩 띄어 쓴 글을 잘 읽지 못한다. 붙여 적어 물어야 '백 승 호'와 '주 의 사 항'을 가른다
            label, run = re.sub(r"[\s:：]", "", m[1]), re.sub(r"\s", "", m[2])
            # 더 길면 '홍 길 동 학 번'처럼 다음 이름표가 이어진 것이다. '성 명' 뒤의 넉 자는 '홍 길 동 남'일 수도 있어
            # 앞의 석 자도 묻는다
            named = label.endswith(("성명", "이름"))
            asked = [run[:4]] if run.startswith(DOUBLE) else [run, run[:3]][: 1 + named] if len(run) == 4 else [run[:3]]
            at = len(label) + 1
            own = [
                name
                for name in asked
                if _looks_name(name)
                and ner.Names([f"{label} {name} {run[len(name) :]}"]).chances[at : at + len(name)].min() >= MAYBE
            ]
            if own:
                # '성 명' 뒤가 아니면 붙여 적은 말은 글에서 이름 같을 때만 함께 가린다. '교 사 선 발 기 준' 아래의
                # '선발기준은'은 이름이 아니다
                joined = (
                    own
                    if named
                    else [
                        name
                        for name in own
                        if (spot := names.text.find(name)) < 0 or names.mostly(name, spot, SURE, AFTER)
                    ]
                )
                for word in (re.match(rf"(?:\S\s*){{{len(own[0])}}}", m[2])[0], *joined):
                    book.add(word, "이름", _whose(label, ""))
        for m in ENGLISH.finditer(text):
            book.add(m[1], "이름", _role(m[2]))
    lines = texts
    texts = texts + [str(v) for grid in tables for row in grid for v in row if isinstance(v, str)]
    # 온전한 이름을 먼저 모두 찾고, 이름만 부른 곳을 같은 사람으로 이은 다음, 남은 두 글자 이름을 찾는다.
    _find_people(book, names, whole=True)
    for grid in tables:
        _find_columns(book, grid)
    # '서연이가'를 성이 서씨인 '서연이'로 본 것은 버린다. 이서연과 다른 사람이 되어 버린다.
    people = {
        p["real"][_surname(p["real"]) :]
        for p in book.pairs
        if p["kind"] in PERSON and len(p["real"]) >= 3 and not p["real"].endswith("이")
    }
    book.pairs = [
        p
        for i, p in enumerate(book.pairs)
        if i < known
        or p["kind"] not in PERSON
        or not (len(p["real"]) == 3 and p["real"][2] == "이" and p["real"][:2] in people)
    ]
    book._make()
    book.link_given(names)
    _find_variants(book, texts)
    _find_people(book, names, whole=False)
    _find_introduced(book, texts)
    _find_seated(book, names)
    book.link_given(names)
    _find_variants(book, [t for t in raw if "<br" in t])
    people = [p["real"] for p in book.pairs if p["kind"] in PERSON]
    # 엑셀에서 복사해 말에 붙인 명단에서도 번호, 주소, 생년월일은 머리글을 읽고 찾는다. 사람도 없고 개인정보 머리글도
    # 하나뿐인 표의 '주소'는 셀이나 웹의 주소이기 쉬워 읽지 않는다. 파일의 글은 줄마다 따로라 한 줄짜리이고, 표는 위에서
    # 보았다
    for n, (text, given) in enumerate(zip(lines, raw)):
        for grid, cells in (
            zip(_written_tables(text, pasted=True), _written_tables(given, pasted=True)) if "\n" in text else ()
        ):
            heads = {
                kind
                for row in grid
                for v in row
                for kind, rule in [("이름", STRICT), *HEADS.items()]
                if len(v) < 15 and rule.search(re.sub(r"\s", "", v))
            }
            if len(grid) > 1 and (
                len(heads) > 1 or "비밀번호" in heads or any(name in v for row in grid for v in row for name in people)
            ):
                _find_table(book, names.only(where[0][n]) if where else names, grid, cells, people_too=False)
    _find_numbers(book, lines + mixed, tables)
    return names


def _find_introduced(book: Book, texts: list[str]) -> None:
    """'담임 계시온, 날짜는 오늘'과 '나는 옹들샘'처럼 콜론 없이 사람을 밝힌 자리. 토막글이 이어진 메모에서는 모델이 드문 성을 놓치므로 그 토막만 따로 읽혀 본다."""
    # 하나 더할 때마다 가려 보면 그때마다 규칙을 새로 만들어 큰 표에서 몇 분이 든다
    for label, word in [
        m
        for m in dict.fromkeys(m.groups() for text in texts for m in INTRODUCED.finditer(text))
        if book.mask(m[1]) == m[1]
    ]:
        if (
            not _common(word, NOT_NAMES | OURS)
            and f"\n{word}\n" not in _nouns()
            and ner.Names([label + word]).chances[len(label) :].min() >= SPACED_SURE
        ):
            book.add(word, "이름", "교사")


def _find_seated(book: Book, names: ner.Names) -> None:
    """'2-1 최동현', '20317 온새미로'처럼 학번이나 반 바로 뒤에 적은 이름. 모델은 비슷한 줄이 이어진 글에서 드문 성을 놓치므로 그 토막만 따로 읽혀 본다.
    같은 꼴의 줄이 여럿이고 그 자리의 절반 넘게 이미 아는 사람이면 이름 같기만 해도 받고, 아니면 학번 뒤에서 아주 뚜렷할 때만 받는다."""
    shapes, seats, asked = {}, {}, {}
    for source, group in names.groups.items():
        block = 0  # 빈 줄 아래는 다른 목록이다. 당번표 아래에 적은 '1-1 소리샘'까지 사람의 자리로 보지 않는다
        for line in (line for _, text in group for line in text.split("\n")):
            block += not line.strip()
            for m in SEATED.finditer(line):
                before = re.split("[,;/|·]", line[max(0, m.start() - 40) : m.start()])[-1]
                shape = (
                    source,
                    block,
                    re.sub(r"\d+", "0", re.sub("[가-힣A-Za-z]+", "가", before) + m[1]),
                    re.match(r"\s*([-–:=(→]?)", line[m.end() :])[1],
                )
                word = m[2] if m[2] in book._real or m[2].startswith(DOUBLE) else TAIL.sub("", m[2])
                shapes.setdefault(shape, {})[m[1], word] = m[0], line[max(0, m.start() - 40) : m.end() + 40]
                seats.setdefault(word, set()).add(m[1])
    for spots in shapes.values():
        people = sum(book._real.get(word, {}).get("kind") in PERSON for _, word in spots)
        listed = people > 1 and people * 2 > len(spots)
        for (seat, word), (short, line) in spots.items():
            # 여러 번호에 되풀이된 '20317 안냄', '1-2 배식'은 사람이 아니다. '고장남' 같은 명사형과 '티볼' 같은 두
            # 글자는 이름처럼 읽히기 쉬워, 이름이 올 자리에서도 아주 뚜렷할 때만 받는다
            loose = len(word) < 3 or (ord(word[-1]) - ord("가")) % 28 == 16
            if (
                (listed or seat.isdigit() and not loose)
                and word not in book._real
                and len(seats[word]) == 1
                and not _common(word, NOT_NAMES | OURS)
                and f"\n{word}\n" not in _nouns()
            ):
                asked.update(
                    {
                        (word, text): SURE if listed and not loose else TYPED_SURE
                        for text in ((short, line) if listed else (short,))
                    }
                )
    alone = ner.Names([text for _, text in asked], range(len(asked)))  # 하나씩 따로, 한꺼번에 읽는다
    for ((word, text), enough), ((at, _),) in zip(asked.items(), alone.groups.values()):
        at += re.search(rf"\d반?번? {{1,2}}{word}", text).end() - len(word)
        if (sure := alone.chances[at : at + len(word)].min()) >= enough:
            book.add(word, "이름", unsure=len(word) < 3 or sure < SPACED_SURE)


def joined(book: Book, names: ner.Names, words: set[str]) -> dict[str, list[list[str]]]:
    """'김솔세특', '3반김솔'처럼 다른 말에 붙은 두 글자 이름과 성을 뗀 이름의 [앞말, 뒷말]들.
    '이상기후'나 '하늘색'도 같은 꼴이라 글자로는 가르지 못한다. 모델이 그 자리를 이름 같다고 본 것만 준다."""
    out, text, rule, asked, lines = {}, names.text, book._mask(), set(), {}
    spots = {at for word in words for at in names.word_starts.get(word[:2], ())} | {
        m.end() for m in re.finditer(r"\d[반번](?=[가-힣]{2})", text)
    }
    for at in sorted(spot for spot in spots if spot < names.read):
        for word in {text[at : at + 2], text[at : at + 3]} & words:
            head = text[at - 2 : at] if re.match("[가-힣]", text[max(0, at - 1) : at]) else ""
            rest = re.match("[가-힣]*", text[at + len(word) :])[0]
            tail = "" if WHOLE[1].match(text, at + len(word)) else rest
            # 더 긴 다른 이름이나 교사가 풀어 둔 말의 앞 토막은 아니다
            if (
                not head
                and not tail
                or (head, word, tail) in asked
                or rule
                and rule.match(text, at)
                or any((word + rest).startswith(k) for k in book.keep)
            ):
                continue
            asked.add((head, word, tail))
            start = text.rfind("\n", 0, at) + 1
            sure = names.chances[at : at + len(word)].min() >= SURE
            if not sure:  # 비슷한 줄이 이어진 자료에서는 묻히기도 해서 그 줄만 따로 읽혀 본다
                if start not in lines:
                    lines[start] = ner.Names([text[start:].split("\n", 1)[0]]).chances
                sure = lines[start][at - start :][: len(word)].min() >= SURE
            if sure:
                out.setdefault(word, []).append([head, tail])
    return out


def _find_variants(book, texts):
    for text in texts:
        # 상장의 '김 민 준'과 동명이인을 나눈 '김민준A'는 글자 그대로 되돌아오게 따로 적는다.
        for m in (m for rule in (*SPACED, NUMBERED) for m in rule.finditer(text)):
            if (
                (person := book._real.get(re.sub("[^가-힣]", "", m[1])))
                and person["kind"] in PERSON
                and not (person.get("given") and re.match("[가-힣]", text[max(0, m.start() - 1) : m.start()]))
            ):
                book.add(m[1], "이름", person["kind"])


def _questions(book: Book, names: ner.Names, titles: set[str] = frozenset()) -> list[dict]:
    text, asked = _asked(book, names, titles)
    return [{"word": word, "context": text[max(0, at - 24) : at + len(word) + 24]} for word, at, _ in asked]


def _asked(book: Book, names: ner.Names, titles: set[str]) -> tuple[str, list[tuple[str, int, float]]]:
    """(가린 자리를 •로 바꾼 글, [(물을 말, 자리, 이름 같은 정도)]). 찾을 때 읽은 글에서 가리지 않은 자리만 보고, 같은 말은 한 번만 묻는다. 파일 이름(titles) 속의 말은 낱말 끝까지 묻는다. "명렬"이 아니라 "명렬표"가 이름이 아니라고 답해야 "김민"이 "김민준"까지 풀지 않는다."""
    spans = book.spans(names.text)
    left = list(names.text)
    for a, b in spans:
        left[a:b] = "•" * (b - a)
    text = "".join(left)
    found = {}
    for a, b in names.found(0.05, spans):
        word = text[a:b]
        if names.text[names.text.rfind("\n", 0, a) + 1 : (names.text + "\n").find("\n", b)] in titles:
            word += re.match("[가-힣]*", text[b:])[0]
        if not _common(word):
            found.setdefault(word, a)
    for word in book._real:
        if not re.search(r"\d", word) and (at := text.find(word)) >= 0:
            found.setdefault(word, at)
    missed = _missed(names, text, found)
    return text, [
        (word, at, 1.0 if word in missed else names.chance(word))
        for word, at in (found | missed).items()
        if (word in missed or 2 <= len(word) <= 40) and word not in book.keep and word not in book.short
    ]


def doubts(book: Book, title: str, lines: list[str], grids: list[list[list]]) -> tuple[list[dict], set[str]]:
    """가린 사본 하나에 남은, 이름일 수 있는 말과 그 줄, 그리고 사본에 든 표시. 줄은 사본에 적힌 그대로(가린 글)다.
    이름 옆의 말까지 읽어야 가릴 수 있어 되돌린 글을 읽는다. 여기서 새로 찾은 짝은 이름표에 적지 않고 물을 말로만 준다."""
    marks = {
        m[0] for m in SHOWN.finditer("\n".join([title, *lines, *(str(v) for g in grids for row in g for v in row)]))
    }
    back = lambda v: book.unmask(v) if isinstance(v, str) else v
    texts = [title.replace("_", " "), *lines]
    names = find(deepcopy(book), [*map(back, texts)], [[[*map(back, row)] for row in grid] for grid in grids])
    out, rows = [], "\n".join(texts).count("\n") + 1  # 표의 칸은 글 뒤에 이어 적혀 몇째 줄인지 모른다
    for word, at, chance in _asked(book, names, frozenset())[1]:
        line = names.text[names.text.rfind("\n", 0, at) + 1 : (names.text + "\n").find("\n", at)]
        row = names.text.count("\n", 0, at)
        out.append({"word": word, "line": book.mask(line), "chance": chance, "at": row if row < rows else None})
    return out, marks & book._fake.keys()


def _missed(names: ner.Names, text: str, asked) -> dict[str, int]:
    """이름 열의 이름이 절반 넘게 가려졌거나(text의 •) 물을 말이면, 남은 말과 그 자리. 모델은 '가람', '별'처럼 낱말과 같은 이름을 칸만 보고 가르지 못한다."""
    columns, open_ = [], {}
    for at, value, grid, c in names.cells:
        key, end = (id(grid), c), at + len(value)
        title = re.sub(r"\s|\(.*?\)|[*※:：]+$", "", value)
        if NAME_COLUMN.search(title) and not THING.search(title) and "•" not in text[at:end]:  # '김서연 학생'은 값이다
            open_[key] = []
            columns.append(open_[key])
        elif key in open_:
            for word in map(str.strip, re.split(r"[,，、/·\n]", re.sub(r"\(.*?\)", "", value))):
                if word and word not in NOT_NAMES:
                    open_[key].append((word, names.text.find(word, at)))
    out = {}
    for column in columns:
        left = [(word, at) for word, at in column if "•" not in text[at : at + len(word)]]
        known = [word for word, at in column if word in asked or (word, at) not in left]
        if len({*known}) > 1 and len(known) * 2 > len(column):
            out |= {word: at for word, at in left if re.fullmatch("[가-힣]{1,5}", word)}
    return out


def _historic(book: Book, pairs: list[dict], names: ner.Names, known: list[Book]) -> list[dict]:
    """이번에 가린 이름 가운데 역사 인물로 보이는 것. 확인 창에서 교사가 골라 풀 수 있게 모아 보일 뿐이고 가림은 그대로다. 한 곳이라도 이름 칸이나 학번 옆처럼 학교 사람으로 적힌 이름과, 명단이나 다른 대화(known)가 아는 이름은 뺀다."""
    text, out = names.text, []
    plain = lambda word: re.sub(r"\s", "", word)
    school = {plain(real) for real in names.listed.union(*(other._real for other in known))}
    people = [
        p
        for p in pairs
        if p["kind"] in PERSON
        and p["kind"] not in ("교사", "보호자")  # 이름을 찾을 때 이미 학교 사람으로 보았다
        and not p.get("explicit")
        and (word := plain(p["real"])) not in school
        and f"\n{word}\n" in _figures()
    ]
    # 함께 가린 학번이나 전화. 이름을 풀면 그 번호를 찾은 까닭도 사라진다
    numbers = [span for span in (book.spans(text) if people else ()) if re.search(r"\d", text[slice(*span)])]
    starts, ends = {a for a, _ in numbers}, {b for _, b in numbers}
    line = lambda at: text.rfind("\n", 0, at) + 1

    def schooled(a, b):
        before, after = text[max(line(a), a - 12) : a], text[b : b + 12].split("\n")[0]
        return (
            SCHOOLED[0].search(before)
            or SCHOOLED[1].match(text, b)
            or a - len(re.search(r"[\s|,:：(]*$", before)[0]) in ends
            or b + len(re.match(r"[\s|,:：(]*", after)[0]) in starts
        )

    for pair in people:
        real = pair["real"]
        spots = [m.span() for m in re.finditer(re.escape(real), text)]
        # 이름을 풀면 성을 뗀 이름도 풀리므로 그 자리까지 본다
        short = real[_surname(real) :]
        called = re.finditer(rf"(?<![가-힣]){re.escape(short)}", text) if len(short) > 1 else ()
        if not spots or any(schooled(a, b) for a, b in [*spots, *(m.span() for m in called)]):
            continue
        # 같은 이름의 학생이 뒤에 나올 수도 있어 처음과 마지막 자리를 보인다
        shown = dict.fromkeys(
            text[max(line(a), a - 24) : b + 24].split("\n")[0].strip() for a, b in (spots[0], spots[-1])
        )
        out.append({"fake": pair["fake"], "count": len(spots), "contexts": [*shown]})
    return out


def _split(known: list[Book], keep: list[str], contents: list[tuple[str, str, tuple]]) -> list[dict]:
    """한 문단이나 칸 안에서 줄이나 문단이 갈려 가리지 못한 "203/17", "강솔/빛". 이 일이나 명단에서 이미 아는 값만 이어 읽어 본다.
    가리지 않고 파일 옆에 알리기만 한다. 여러 줄에 걸친 값을 통째로 바꾸면 되돌릴 때 글자 모양과 줄이 상한다.
    contents는 (파일 이름, 내용의 지문, 읽은 것)이다. key는 교사가 괜찮다고 한 것을 적어 둘 말로, 같은 말도 다른 파일이나 다른 글 속의 것은 따로 알린다."""
    texts = dict.fromkeys(
        (name, mark, t)
        for name, mark, (lines, grids) in contents
        for t in (*lines, *(v for grid in grids for row in grid for v in row))
        if isinstance(t, str) and "\n" in t
    )
    rules = [(book, rule) for book in (known if texts else ()) if (rule := book._mask())]
    out = {}
    for name, mark, text in texts:
        lines, found = [line.strip() for line in text.split("\n")], {}
        for n, size in ((n, size) for size in (2, 3, 4, 5) for n in range(len(lines) - size + 1)):
            part = [lines[n][-40:], *lines[n + 1 : n + size - 1], lines[n + size - 1][:40]]  # 갈린 자리의 둘레만 본다
            near = [*lines[max(0, n - 1) : n], *lines[n + size : n + size + 1]]
            if (
                not all(part)
                or max(map(len, part)) > 40
                or all(line.isdigit() for line in part)
                and any(line.isdigit() for line in near)
            ):
                continue  # 수를 줄마다 하나씩 적은 칸에서는 어디까지가 한 값인지 알 수 없다
            whole, cuts = "".join(part), [*accumulate(map(len, part[:-1]))]
            for book, rule in rules:
                for m in rule.finditer(whole):
                    if not (m.start() < cuts[0] and cuts[-1] < m.end()) or m[0] in keep:
                        continue
                    if re.match("[가-힣]", m[0]) and (
                        re.search("[가-힣]$", whole[: m.start()]) or not re.match(AFTER, whole[m.end() :])
                    ):
                        continue  # '학생이/서연이는'의 '이/서연'처럼 다른 낱말의 끝과 이어 읽지 않는다
                    edges = [m.start(), *cuts, m.end()]
                    span = (n, len(lines[n]) - len(part[0]) + m.start()), (n + size - 1, m.end() - cuts[-1])
                    found[span] = (
                        " / ".join(whole[a:b] for a, b in zip(edges, edges[1:])),
                        f"{name} · {whole[max(0, m.start() - 12) : m.end() + 12]}",
                    )
        for (start, end), (word, context) in found.items():
            if not any(a <= start and end <= b and (a, b) != (start, end) for a, b in found):  # "강/솔/빛" 속의 "강/솔"
                out[f"{word} · {context} · {mark}"] = {"word": word, "context": context, "split": True}
    return [{"key": key, **question} for key, question in out.items()]


# 구분 글자 없이 적은 주민번호. 앞 여섯 자리가 생년월일이다
_BORN = r"\d\d(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])[ \t]*[1-8]\d{6}"
# 기계가 지은 번호, 받는 사람이 없는 메일 주소, 계산한 값의 긴 소수(생일로 읽히는 열세 자리는 "1.주민번호"일 수 있어
# 남긴다)
NOBODY = re.compile(
    r"\b[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12}\b|\bno-?reply@[\w.-]+\w|(?<=\d\.)(?!"
    + _BORN
    + r"(?!\d))\d{12,}(?![\d-])",
    re.I,
)


def _born(digits: str) -> bool:
    """구분 글자 없이 적은 수가 주민번호인지. 우리나라 바코드(880으로 시작하는 열세 자리)도 88년생처럼 읽히므로, 끝자리가 바코드의 검사 숫자에만 맞고 주민번호의 것에는 맞지 않으면 뺀다."""
    if not re.fullmatch(_BORN, digits):
        return False
    d = [int(c) for c in digits if c.isdigit()]
    barcode = digits.startswith("880") and not sum(n * (1 + i % 2 * 2) for i, n in enumerate(d)) % 10
    return not barcode or (11 - sum(n * (i % 8 + 2) for i, n in enumerate(d[:12])) % 11) % 10 == d[12]


def _things(tables: list[list[list]]) -> set[str]:
    """'등록번호 | 책 이름' 표의 책 번호처럼 머리글 줄이 물건의 번호라고 말하는 열의 값. 사람 이름 열이 있는 표는 그 사람의 번호일 수 있어 뺀다."""
    plain = lambda v: re.sub(r"\s|\(.*?\)", "", str(v if v is not None else ""))
    return {
        str(row[c]).strip()
        for grid in tables
        if not any(STRICT.match(plain(v)) for row in grid for v in row)
        for r, line in enumerate(grid)
        for c, title in enumerate(line)
        if re.fullmatch("(?:도서|책|자료|물품|비품|자산|관리|등록)+번호", plain(title))
        and any(re.match("도서|책(?:이름|제목|명|$)|물품|비품|자산", plain(v)) for v in line)
        for row in grid[r + 1 :]
        if c < len(row) and row[c] not in (None, "")
    }


def _places(tables: list[list[list]]) -> list[str]:
    """'은모래시', '참나래군'처럼 시, 군, 구로 끝나는 말만 줄마다 적은 열의 지명. '가온군'은 부르는 말일 수 있어 한 가지로만 끝나는 열은 보지 않는다."""
    out = set()
    for grid in tables:
        for column in zip_longest(*grid):
            cells = [str(v).split() for v in column[1:] if v is not None and str(v).strip()]
            ends = {words[-1][-1] for words in cells if re.fullmatch("[가-힣]{2,}[시군구]", words[-1])}
            if (
                len(cells) > 3
                and len(ends) > 1
                and all(re.fullmatch("[가-힣]{2,}[시군구도]", word) for words in cells for word in words)
            ):
                out |= {word for words in cells for word in words}
    return sorted(out, key=lambda word: (-len(word), word))


def _find_passwords(book: Book, text: str) -> None:
    """이름표 뒤에 적은 비밀번호. 따옴표로 쌌으면 그 안의 글이고, 아니면 빈칸, 쉼표, 따옴표, 태그 앞까지다."""

    def read(at):
        if (close := QUOTED.get(text[at : at + 1])) and (end := text.find(close, at + 1)) > 0:
            if "\n" not in text[at:end]:
                return text[at + 1 : end], end + 1
        word = re.compile(r"(?:(?!</?[a-z])[^\s,\"“”])*", re.I).match(text, at)[0]
        return word.rstrip(".;'`’)]}>|/"), at + len(word)

    at = 0
    while m := PASSWORD_LABEL.search(text, at):
        at = m.end()
        values = [read(at)]
        # '아이디/비번: nuri / 1234'
        if m[1] and (slash := re.compile(r"[ \t]*/[ \t]*").match(text, values[0][1] - (text[values[0][1] - 1] == "/"))):
            values.append(read(slash.end()))
        for value, end in values:
            at = end
            # 코드의 'password: string'은 값이 아니다. 영어 이름표 뒤에서는 숫자나 부호가 든 것만 값으로 본다
            if not SECRET.match(value) or m["en"] and not re.search(r"[\d!@#$%^&*]", value):
                continue
            book.add(value, "비밀번호")
            # '1234입니다'는 붙은 말까지 가리고, 다른 곳에 홀로 적힌 1234도 가린다
            if SECRET.match(alone := re.sub(r"[가-힣]+$", "", value)):
                book.add(alone, "비밀번호")


def _find_shapes(
    book: Book, text: str, bare: bool = True, things: set[str] = frozenset(), joints: set[tuple] = frozenset()
) -> None:
    """전화번호, 메일, 생일처럼 꼴만 보고 아는 것. bare가 거짓이면 아무 말 없이 적힌 다섯 자리 수나 A-01-02 같은 코드를 학번으로 보지 않는다. things는 그렇게 적힌 수 가운데 물건의 번호이고, joints는 함께 읽은 표에서 이웃한 두 칸의 (앞 칸의 끝, 뒤 칸의 처음)이다."""
    text = NOBODY.sub("\n", text)
    _find_passwords(book, text)
    rest = list(
        text
    )  # 전화번호와 계좌번호를 지운 글. 주소는 여기서 찾는다. '한빛로 010-1234-5678'의 010을 건물 번호로 읽으면 끝자리가 남는다
    for s in detect_pii(text.replace("\xa0", " ")):  # 웹 문서에서 온 글은 번호를 &nbsp;로 띄우기도 한다
        value = text[s["start"] : s["end"]]
        # '457200 1143000'은 도형의 좌표다
        if s["type"] == "rrn" and re.fullmatch(r"[0-9 \t\xa0]+", value) and not _born(value.replace("\xa0", " ")):
            continue
        if s["type"] != "name" and (s["type"] == "email" or not BLANK.search(value)):
            book.add(value[1:] if value[0] == "(" and ")" not in value else value, PII.get(s["type"], s["type"]))
            if s["type"] not in ("email", "address"):
                rest[s["start"] : s["end"]] = "\0" * len(value)
    for kind, pattern in (*PATTERNS, *(BARE if bare else [])):
        for m in pattern.finditer("".join(rest) if kind == "주소" else text):
            if "lot" in pattern.groupindex and (
                m["gu"][-1] != "군"
                and f"\n{m['gu']}\n" in _nouns()
                or m["dong"]
                and not m["area"]
                and len(m["lot"]) < 3
            ):
                # '탐구 활동 178'의 탐구는 낱말이고, '주제탐구 활동 2-1'은 앞에 시나 도가 없는데 번지가 짧아 지번인지
                # 모른다
                continue
            value = m.groupdict().get("v") or m[0]
            if kind in ("전화", "주민번호", "계좌"):
                rest[m.start() : m.end()] = "\0" * len(value)
            if things and value in things and pattern in (rule for _, rule in BARE):
                continue
            # csv나 탭으로 적은 표에서 옆 칸의 상세주소까지 한 주소로 읽었으면 칸마다 따로 가린다. 한 값으로 가리면
            # 되돌릴 때 두 칸이 한 칸이 된다.
            # 쉼표로 이어 적은 학번
            parts = (
                [v.strip() for v in re.split(r"[,\t]", value)]
                if kind == "주소"
                else value.split(",")
                if kind == "학번"
                else re.split(_NEXT, value)
                if kind in ("계좌", "번호")
                else [value]
            )
            for one in (
                parts if kind != "주소" or any((a[-6:], b[:2]) in joints for a, b in zip(parts, parts[1:])) else [value]
            ):
                book.add(one, kind)
    for m in BIRTH.finditer(text):
        book.add(m["v"], "생년월일")


def _find_numbers(book: Book, lines: list[str], tables: list[list[list]] = ()) -> None:
    fake = r"(?:\[" + PEOPLE + r"\d+\]|" + OLD + ")"
    beside, always = {}, {}  # 번호와 구실마다 그 번호 곁에 적힌 사람들, 번호가 적힌 곳마다 앞이나 뒤에 늘 있는 사람
    found, read = [], []  # 다 찾은 뒤에 한꺼번에 더한다. 줄마다 더하면 이름표의 규칙을 그때마다 새로 만든다
    # '왕이 된 해'나 '연도' 열의 1674는 해다. 도구가 읽어 준 글에는 표가 따로 없어 글에 적힌 표도 본다. 같은 수가 다른
    # 줄에서 이름 곁에 있으면 학번이라 그 줄에서만 뺀다
    parts, years = lambda line: tuple(v for v in map(str.strip, re.split(r"[|\t,]", line)) if v), {}
    for grid in [*tables, *_written_tables("\n".join(lines), commas=True)]:
        for c, column in enumerate(zip_longest(*grid)):
            cells = [str(v).strip() for v in column if re.search(r"[가-힣\d]", str(v))]  # 머리글 아래의 '---'는 뺀다
            values = [v for v in cells if re.fullmatch(r"\d{4,12}", v)]
            title = next((v for v, below in zip(cells, cells[1:]) if below == values[0]), "") if values else ""
            if re.search(r"(?:(?<![가-힣])해|연도|년도)$", re.sub(r"\(.*?\)", "", title).strip()) and all(
                1000 <= int(v) <= 2100 for v in values
            ):
                for row in grid:
                    if c < len(row) and (year := str(row[c]).strip()) in values:
                        years.setdefault(parts("|".join(str(v) for v in row if v is not None)), set()).add(year)
    dated = lambda line: (
        re.sub(rf"(?<!\d)(?:{'|'.join(years[key])})(?!\d)", "해", line) if (key := parts(line)) in years else line
    )
    # '담임 최민재(2301~2328)'은 맡은 반의 학번이다
    alive = lambda m: m[0] if not 40 <= int(m[2]) - int(m[1]) <= 120 else "()"
    born = lambda text: re.sub(MONTHDAY, lambda m: m[0][:-4], text)
    # 가린 글을 옮겨 적고 번호를 덧붙였으면 이름과 번호 사이의 [조각1]에 든 '학생'을 읽는다. 이름을 찾을 때는 펴지 않는다
    piece = lambda p, m: p["real"] + (m[2] or "") if p["kind"] == "조각" else m[0]
    if book._rest:
        lines = [book._swap(text, piece) for text in lines]
    for text in lines:  # 이름과 나란히 적은 네 자리에서 여섯 자리 번호는 학번으로 본다
        # 에이전트가 파일을 읽어 줄 때 붙이는 줄 번호 "00002| "는 뺀다
        masked = re.sub(r"^0\d{4}(?=\| )", "", born(book.mask(text)), flags=re.M)
        read.append(masked)
        if years:
            masked = re.sub(r"^0\d{4}(?=\| )", "", born(book.mask("\n".join(map(dated, text.split("\n"))))), flags=re.M)
        # '김정호(1804~1866)'는 태어나고 죽은 해다
        masked = re.sub(r"\(\s?(1\d{3}|20\d\d)\s?[-~∼–]\s?(\d{4})\s?\)", alive, masked)
        number = r"(?<![\d.-])(?<!\d,)((?!(?:19|20)\d{2}(?!\d))\d{4,12})(?![\d,.-]*\d|\s*(?:원|명|개|년))"
        for m in re.finditer(
            fake
            + r"이?(?:\s?(?:학생|[군양](?![가-힣])))?(?:[\s|/:(,—·-]{1,6}|_?(?="  # '정이 2217'의 '이'는 이름에 붙은 말이다
            + SEAT4
            + r"(?![\d가-힣])))"
            + number
            + "|"
            + number
            + r"(?:[\s|/:),—·-]{1,6}|(?<=(?<!\d)"
            + SEAT4
            + ")_?)"
            + fake,
            masked,
        ):
            found.append((m[1] or m[2], "학번"))
            who = re.search(fake, m[0])[0].replace("이름", "")
            beside.setdefault((m[1] or m[2], re.sub(r"\d", "", who)), set()).add(who)
            at, end = m.span(1 if m[1] else 2)
            sides = (
                re.search(f"({fake})이?[^가-힣\\[\\]]{{1,6}}\\Z", masked[max(0, at - 40) : at]),
                re.match(f"[^가-힣\\[\\]]{{1,6}}({fake})", masked[end : end + 40]),
            )
            near = {who} | {side[1].replace("이름", "") for side in sides if side}
            always[m[1] or m[2]] = always.get(m[1] or m[2], near) & near
        # '김민준 (20261013)', '최유나(회계정보과, 3106)'
        for m in re.finditer(
            fake + r"이?\s?\((?:[가-힣\d ]{2,14}[,·/]\s?)?(?!(?:19|20)\d{2}\))(\d{4,6}|20\d{6})\)", masked
        ):
            found.append((m[1], "학번"))
        # '임도현(2009. 8. 9.)'. '개정(2024. 3. 1.)'은 생일이 아니다
        for m in re.finditer(fake + r"[가-힣\s]{0,12}\(\s?((?:19|20)" + _DAY + r")(?=\.?\s?\))", masked):
            found.append((m[1], "생년월일"))
    # '김하늘 2009.3.4', '김하늘(여, 09.3.4)', 줄 머리의 '2009.3.4 김하늘'. 요즘 날짜는 상담일이나 전입일이고, 학교에
    # 다닐 만큼 오래된 날짜는 생일로 본다. 백 년이 넘은 것은 역사다.
    # 이름과 날짜 사이에는 부호와 성별, 학번 같은 신상만 올 수 있다. '김하늘 상담일 2019.5.2'처럼 다른 말이 끼면 그 말의
    # 날짜다.
    person, gap = fake + rf"이?(?:{CALLED.pattern}님?){{0,2}}", r"[^\w\n.]{1,8}"
    after = re.compile(
        person
        + gap
        + r"(?:(?:[남여]|\[(?:학번(?:자리)?|번호|전화)\d+\]|\d학년(?: ?\d{1,2}반)?)"
        + gap
        + "){0,2}"
        + _NEAR_DAY
    )
    before = re.compile(
        r"^(?:[^\w\n]{0,4}\d{1,3}[^\w\n]{1,4})?[^\w\n]{0,4}"
        + _NEAR_DAY
        + r"일?\.?"
        + gap
        + person
        + r"(?! ?(?![남여](?![가-힣]))[가-힣])",
        re.M,
    )
    # '임용일'처럼 머리글이 날짜라고 말하는 칸의 날짜는 그 일의 날짜다. '비고'나 '인적사항'은 무슨 날짜인지 말하지
    # 않는다. 생년월일 칸은 _find_table이 본다.
    columns = [
        [str(v).strip() for v in column if v not in (None, "")] for grid in tables for column in zip_longest(*grid)
    ]
    titled = {
        v.strip(" .일")
        for column in columns
        if column and re.search(r"(?:일|일자|일시|날짜|기간|시기)(?:\(.*\))?$", re.sub(r"\s", "", column[0]))
        for v in column[1:]
    }
    # '10.12.13' 곁에 '2, 9'나 '1.2.5', '1.2.5.6'이 있고 셋을 이은 것이 모두 작은 수부터인 열은 급식 알레르기처럼
    # 번호(1~19)를 이어 적은 것이다. 생일이 여럿이면 '12.05.11'처럼 차례가 섞이고, '3'이나 '4.14'는 '비고'에도 적는다
    rising = lambda v: len(n := re.findall(r"\d+", v)) != 3 or int(n[0]) < int(n[1]) < int(n[2])
    for column in columns:
        values = [v for v in column[1:] if re.search(r"\d", v)]
        if all(re.fullmatch(r"[01]?\d(?:\s?[-.,]\s?[01]?\d)*\.?", v) and rising(v) for v in values) and any(
            re.fullmatch(r".*,.*|[1-9]\D+\d+\D+\d+\.?|(?:\d+\D+){3,}\d+\.?", v) for v in values
        ):
            titled.update(values)
    this = date.today().year
    for masked in (
        *read,
        *(book.mask(" | ".join(str(v) for v in row if v not in (None, ""))) for grid in tables for row in grid),
    ):
        for m in (*after.finditer(masked), *before.finditer(masked)):
            year = int(m["y"] or m["s"])
            year += 0 if year > 99 else 2000 if year <= this % 100 else 1900
            if this - 100 <= year <= this - 6 and m["v"] not in titled:
                found.append((m["v"], "생년월일"))
    # '인구수' 열의 46020과 191260처럼 자릿수가 섞이고 학년, 반, 번호로 읽히지 않는 것이 절반을 넘는 열의 수는 양이다.
    # 학년(1~6)이나 입학 연도(2x)로 시작하는 수만 있으면 전입생이 섞인 학번일 수 있어 그대로 둔다. 옆 칸의 말을 이름으로
    # 잘못 보면 학번이 되던 것이다
    amounts = set()
    for column in columns:
        values = [v for v in column if re.fullmatch(r"\d{4,12}", v)]
        title = (
            next((v for v, below in zip(column, column[1:]) if below == values[0]), "")
            if len({len(v) for v in values}) > 1
            else ""
        )
        if (
            re.search("[가-힣A-Za-z]", title)
            and not HEADS["학번"].search(re.sub(r"\s", "", title))
            and not NUMBERS.fullmatch(re.sub(r"\s|\(.*?\)", "", title))
            and sum(not re.fullmatch(f"{SEAT.pattern}|{SEAT4}", v) for v in values) * 2 > len(values)
            and any(v[0] in "789" for v in values)
        ):
            amounts.update(values)
    # 학번은 한 사람의 것이다. 여러 사람 곁에 똑같이 적힌 5000은 걷은 돈 같은 수다. '이서연,2315,김민준'처럼 줄마다 같은
    # 사람이 곁에 있으면 그 사람의 학번이다
    shared = {value for (value, _), people in beside.items() if len(people) > 2 and not always[value]}
    for value, kind in found:
        if kind != "학번" or value not in shared and value not in amounts:
            book.add(value, kind)


def more(book: Book, texts: list[str], tables: list[list[list]]) -> str:
    """학교 안 AI가 있으면 이미 가린 글에서 남은 이름과 연락처를 더 찾는다. 찾은 것은 보태기만 한다."""
    rows = [" | ".join(str(v).strip() for v in row if v not in (None, "")) for grid in tables for row in grid]
    lines = [line for text in texts + rows for line in book.mask(text).split("\n")]
    state, found = local.find(lines, lambda piece: book.mask(piece) == piece)
    if not found:
        return state
    for value, kind, near in sorted(found, key=lambda f: -len(f[0])):
        # '미기재'의 '기재'처럼 다른 낱말 속에 있는 말도 이름이 아니다
        if (
            value in NOT_NAMES
            or FAKES.search(value)
            or _common(value)
            or value in near
            and not re.search(r"(?:^|[^가-힣]|" + "|".join(TITLES) + ")" + re.escape(value), near)
        ):
            continue
        at = near.find(value)
        if value[-1].isascii() and kind == "이름":  # 'Mira1'은 통째로 가려야 되돌릴 수 있다
            value += re.match(r"[A-Za-z\d]*", near[at + len(value) :])[0]
        book.add(
            value, kind, _whose(near[max(0, at - 10) : at], near[at + len(value) :][:10]) if kind == "이름" else "학생"
        )
    book.link_given()
    return state


def _whose(before: str, after: str) -> str:
    """글 속 이름의 구실. '박도윤 어머니'의 박도윤은 학생이고 '어머니 박영희'와 '박영희(어머니)'의 박영희는 보호자다."""
    if re.match(r"\s?(?:" + FAMILY + "|부모|엄마|아빠|학생)", after):
        return "학생"
    if re.search(r"학생\s?[:：]?\s?$", before):
        return "학생"
    if re.search(r"(?:" + FAMILY + r")(?:님)?\s?(?:성명|이름|성함)?\s?[:：(]?\s?$", before) or re.match(
        r"\s?[(/]\s?(?:" + FAMILY + "|모|부)(?![가-힣])", after
    ):
        return "보호자"
    # 직함은 이름에 바로 붙거나 '국어', '3학년' 같은 한 마디만 사이에 둔 것을 본다. "담임이 김민준 상담함"의 담임도,
    # 다른 이름(◎)에 붙은 직함도 이 사람의 것이 아니다
    own = re.match(
        rf"(?:[^\S\n]+[가-힣\d-]+)?[^\S\n]*[가-힣]*(?:{TEACHER})|[^\S\n]*\([^()\n]*(?:{TEACHER})님?[),]", after
    ) or re.search(rf"(?<!◎)(?<!◎ )(?:{TEACHER})님?[^\S\n]*(?:성명|이름|성함)?[^\S\n]*[:：(]?[^\S\n]*\Z", before)
    return "교사" if own else "학생"


def _role(around: str) -> str:
    return "교사" if re.search(TEACHER, around) else "보호자" if re.search(FAMILY, around) else "학생"


def split_names(grid: list[list]) -> dict[tuple[int, int], tuple[str, str]]:
    """'성'과 '이름' 칸이 나뉜 표에서 (줄, 이름 칸)마다 성과 이름. 아래가 거의 온전한 이름이면 '성'은 성별을 줄인 말이라 잇지 않는다."""
    out, columns = {}, []
    cell = lambda line, c: re.sub(r"\s", "", str(line[c] or "")) if c < len(line) else ""
    for r, row in enumerate(grid):
        # '한글 성 | 한글 이름', '성(姓) | 명(名)'처럼 앞의 꾸밈이 같은 것끼리 짝이다. '학생'은 붙이기도 빼기도 한다
        last, given = {}, {}
        for c in range(len(row)):
            title = re.sub(r"\(.*?\)", "", cell(row, c))
            for found, rule in ((last, "성씨?"), (given, "성명|이름|명")):
                if m := re.fullmatch(f"(.*?)(?:{rule})", title):
                    found.setdefault(m[1].replace("학생", ""), []).append(c)
        pairs = [
            pair for key in last if len(last[key]) == len(given.get(key, ())) for pair in zip(last[key], given[key])
        ]
        named = [
            c
            for c in range(len(row))
            if re.fullmatch("(?:학생)?(?:이름|성명)|학생명", re.sub(r"\(.*?\)", "", cell(row, c)))
        ]
        if not pairs:  # '성명' 한 칸을 두 열에 걸쳐 합치고 아래에 성과 이름을 나눠 적었다
            pairs = [
                (c, c + 1)
                for c in named
                if c + 1 < len(row)
                and cell(row, c + 1) in ("", cell(row, c))
                and sum(
                    1 if (v in DOUBLE or len(v) == 1 and v in SURNAMES) and cell(line, c + 1) else -1
                    for line in grid[r + 1 :]
                    if (v := cell(line, c))
                )
                > 0
            ]
        if pairs or named:
            whole = lambda c: (
                sum(1 if len(v) > 2 and _looks_name(v) else -1 for line in grid[r + 1 :] if (v := cell(line, c))) > 0
            )
            sexes = lambda c: {cell(line, c) for line in grid[r + 1 :]} <= {"남", "여", ""}
            columns, above = [(a, b) for a, b in pairs if not whole(b) and not sexes(a)], {}
            # 이름 칸에도 성까지 적은 표. '정|정원' 한 사람만 보고는 모른다
            both = {
                b: sum(
                    1 if v.startswith(o) and _looks_name(v) else -1
                    for line in grid[r + 1 :]
                    if (o := cell(line, a)) and (v := cell(line, b))
                )
                > 0
                for a, b in columns
            }
            continue
        for a, b in columns:
            name = cell(row, b)
            # 빈칸은 같은 성을 합친 칸이다. 석 자부터는 성 없이 적은 외국 이름일 수 있다
            own = above[b] = cell(row, a) or (above.get(b, "") if len(name) < 3 else "")
            if (
                name
                and not (both[b] and name.startswith(own) and _looks_name(name))
                and (len(own) == 1 or own in DOUBLE)
                and re.fullmatch("[가-힣]{2,5}", own + name)
            ):
                out[r, b] = own, name
    return out


def _find_table(
    book: Book, names: ner.Names, grid: list[list], written: list[list], source: str = "", people_too: bool = True
) -> None:
    """written은 줄이 갈린 말을 잇지 않은, 적힌 그대로의 표다. 번호와 주소는 그대로 외워야 글에서 찾는다. source는 그 표가 든 파일의 이름이다. people_too가 아니면 말에 붙인 표라, 이름 열은 읽지 않고 주소 열은 주소로 읽히는 칸이 있을 때만 읽는다. 머리글이 '이름'뿐인 '교사 명단'의 사람은 교사다."""
    # '교사 추천 명단'이나 '담임 상담 명단'의 사람은 학생일 수 있다
    staff = re.search(
        r"(?:교사|교원|교직원|강사)[ _]?(?:명단|명부|명렬표?|연락처|연락망|조직도?|현황)", source
    ) and not re.search(r"학생|학부모", source)
    role = lambda title: (
        "교사" if staff and _role(title) == "학생" and not re.search("학생|자녀", title) else _role(title)
    )

    titles = (re.sub(r"\s|\(.*?\)|^한글", "", str(v)) for row in grid for v in row)
    people = any(STRICT.match(v) or v.endswith("성명") for v in titles)  # 과목이나 부서의 영문명과 가른다
    roman = lambda title: people and ROMAN.match(title)

    # '모바일(010-0000-0000)', '생년월일(예: 2010-01-01)', '성명(한자)', '이름*'처럼 적는 법을 보인 것은 뺀다.
    # '참석(아니오/예) 연락처'의 '예)'는 보기가 아니다
    clean = lambda value: re.sub(
        r"\((?:[^가-힣()]*|[^()]*[\d○][^()]*|예시?[:：)][^()]*|한자|한글)\)|(?<![/,·])\(?예시?[:：)].*|[*※:：]+$",
        "",
        re.sub(r"\s", "", str(value or "")[:200]),
    )
    wordy = lambda key, most=14: not key or len(key) > most or re.search(r"\d{3}|@", key)

    def head(value):
        return titled(str(value or ""))

    @lru_cache(maxsize=None)  # 칸마다 여러 번 묻는다
    def titled(value):
        key, end = clean(value), ""
        if wordy(re.sub(r"\s", "", value)):
            # '집 주소를 적어 주세요(동, 호수까지)'처럼 적는 법까지 붙여 길어진 머리글은 그것을 떼고 끝말을 본다.
            # '개인정보 수집 항목(성명, 주소)'의 괄호 안은 그 열의 이름이 아니다
            key, end = (
                re.sub(r"(?:\d자리)?[을를][가-힣]+세요$", "", re.sub(r"\(.*?\)", "", key).rstrip(".*:")),
                "(?:월일|번호|주소)?$",
            )
        if wordy(key, 20 if end else 14):
            return None
        if roman(key) or _person_head(key):
            return "이름"
        return next(
            (kind for kind, pattern in HEADS.items() if re.search(f"(?:{pattern.pattern}){end}", key, pattern.flags)),
            None,
        )

    def fits(kind, text):
        """그 종류의 값으로 읽히는 글인지. 달과 날만 적은 생일은 그대로 보낸다. 가리면 교실 생일표를 만들 수 없다."""
        if kind == "생년월일" and (day := DATED.search(text)) and day[1]:
            return True
        if kind == "비밀번호":
            return bool(SECRET.match(text))
        return (
            bool(re.search(r"@|^[\w.+-]{3,}(?![\w가-힣])", text, re.A))
            if kind == "전자우편"
            else bool(PLACED.search(text))
            if kind == "주소"
            else len(re.findall(r"\d", text)) >= {"학번": 4, "생년월일": 5, "주민번호": 6, "계좌": 9}.get(kind, 7)
        )

    def aside(kind, right, r, c):
        """연락처나 주소를 옆 칸에 적는 양식인지. 옆이 그 값으로 읽히고 아래 칸은 대부분 그 값이 아니면 그렇다. '휴대전화(010-0000-0000)', '동아리1' 같은 머리글도 번호나 주소로 읽히므로 아래 칸을 꼭 함께 본다.
        주소는 '봉사활동', '통학 거리' 같은 머리글도 '동'과 '리'로 끝나, 옆에 숫자가 없으면 왼쪽도 비었을 때만 그렇게 본다."""
        value = right and "{{" not in right
        if (
            kind in ("이름", "학번")
            or right
            and head(right)
            or value
            and not fits(kind, right)
            or kind != "주소"
            and not value
        ):
            return False
        if kind == "주소" and not re.search(r"\d", right or "") and c and str(grid[r][c - 1] or "").strip():
            return False
        words = [w for line in grid[r + 1 :] if c < len(line) and (w := str(line[c] or "").strip())]
        alike = sum(fits(kind, w) or kind == "주소" and right is not None and bool(re.search(r"\d", w)) for w in words)
        # 아래가 한 줄뿐이면 열인지 알 수 없어, 옆이 번호나 주소만 적은 온전한 값일 때 양식으로 본다
        shown = clean(right)
        whole = fits(kind, shown) and (
            "@" in shown
            if kind == "전자우편"
            else len(PLACED.findall(right)) > 1
            if kind == "주소"
            else not re.search("[가-힣A-Za-z]{2}", shown)
        )
        return alike * 2 < len(words) or alike < 2 and whole

    def take(kind, title, at, label=False, data=False):
        if kind == "이름" and not people_too:
            return
        # label: 값이 아니라 다른 칸의 이름표일 수 있는 자리. '성명 | (빈칸)' 아래의 '기간' 같은 말이라 모델이
        # 이름이라고 할 때만 받는다.
        value = (grid if kind == "이름" else written)[at[0]][at[1]]
        text = str(value if value is not None else "").strip()
        if (
            not text
            or min(map(len, text.split(PIECE))) > 80
            or "{{" in text
            or head(text)
            and not data
            or set(text.replace("없음", " 없음").split()) <= NOT_NAMES
        ):
            return
        own = STRICT.match(clean(title))
        strict = own and not label
        if kind == "이름":
            # 모델은 'DO HAYUN'을 이름으로 보지 못한다
            if roman(re.sub(r"\s", "", title)) and re.fullmatch(r"[A-Za-z][A-Za-z ,.'-]{1,39}", text):
                book.add(text, "이름", role(title))
                return
            # '김  솔', '도  하  윤'처럼 줄을 맞추려고 벌려 적은 한 사람은 자르지 않는다
            spread = re.fullmatch(
                rf"[가-힣](?:{_GAP}+[가-힣]){{1,3}}|(?:[가-힣]|{'|'.join(DOUBLE)}){_GAP}+[가-힣]{{1,2}}", text
            ) and _looks_name(re.sub(r"\s", "", text))
            for word in [text] if spread else re.split(rf"[,，、/·\n()]|\s{{2,}}|\s[_…]+|_{{3,}}|{KIN}", text):
                word = re.sub(r"\s*(?:학생|선생님|교사|담임|님|군|양)$", "", word.strip())
                if BLANK.search(word):  # 이미 가린 '강○서'
                    continue
                if (own or re.search("한자|漢字", title)) and re.fullmatch(rf"[{HAN}](?:\s*[{HAN}]){{1,5}}", word):
                    book.add(word, "이름", role(title))
                    continue
                joined = (
                    re.sub(r"\s", "", word)
                    if spread or re.fullmatch(r"[가-힣](?:\s[가-힣]){1,3}|[가-힣]\s[가-힣]{2}", word)
                    else word
                )
                if joined != word and _looks_name(joined):
                    book.add(word, "이름", role(title))
                if (
                    _looks_name(joined)
                    and (strict or names.chance(word) >= (SURE if label and len(joined) == 2 else MAYBE))
                    or joined not in NOT_NAMES
                    and (
                        strict
                        and re.fullmatch(r"[가-힣]{2,12}", joined)
                        or own
                        and re.fullmatch(r"[A-Za-z][A-Za-z .'-]{1,39}", joined)
                    )
                ):
                    if strict and at not in apart and _looks_name(joined):
                        # 이름 칸에 홀로 적힌 '이솔'은 바꾸지 않기로 한 '김이솔'이 아니라 다른 사람이다
                        book.short.discard(joined)
                    book.add(joined, "이름", role(title))
        elif kind == "비밀번호":
            if isinstance(value, Formula):
                return
            for piece in filter(lambda v: fits(kind, v), map(str.strip, text.split(PIECE))):
                book.add(piece, kind, number=isinstance(value, (int, float)))
        elif re.search(r"\d", text) or kind in ("주소", "전자우편"):
            if PIECE in text:
                # 주소 옆에 '지도'라고 단 링크는 주소가 아니다
                if pieces := [
                    v
                    for v in map(str.strip, text.split(PIECE))
                    if len(v) <= 80 and (fits(kind, v) or kind == "주소" and (len(v) > 3 or re.search(r"\d", v)))
                ]:
                    for piece in pieces:
                        book.add(piece, kind)
                    return
                if max(map(len, text.split(PIECE))) > 80:  # 가릴 조각이 없으면 긴 메모를 통째로 값으로 보지 않는다
                    return
            if kind == "학번" and not re.fullmatch(r"(?:[A-Za-z]+-?)?\d(?:[ ./-]?\d){2,11}", text):
                return
            # 일부를 별표로 가린 '010-****-1234'는 그대로 두고, 남은 것으로 생일이나 주소를 알 수 있는
            # '100305-3******'은 가린다
            if (rest := BLANK.sub("", text)) != text and (
                kind not in ("주민번호", "생년월일", "주소") or not re.search(r"\d", rest)
            ):
                return
            # '전화 응답 수' 같은 열의 값
            if (rest != text or kind in ("전화", "생년월일", "전자우편", "계좌")) and not fits(kind, rest):
                return
            book.add(text, kind, number=isinstance(value, (int, float)))

    shape = lambda row: [
        0
        if v is None or str(v).strip() == ""
        else 1
        if isinstance(v, (int, float)) or re.fullmatch(r"[\d.,]+", str(v).strip())
        else 2
        for v in row
    ]
    # 열마다, 그 줄부터 끝까지 이름으로 보이는 칸이 다른 칸보다 얼마나 많은지. 머리글 같은 말이 줄마다 나오는 열에서
    # 그때마다 끝까지 세지 않는다
    under = {}

    def few(r, c):
        """r째 줄부터 아래로 이름으로 보이는 칸이 절반이 안 되는지."""
        if c not in under:
            words = [str(row[c] or "").strip() if c < len(row) else "" for row in reversed(grid)]
            under[c] = [
                *accumulate(((1 if names.chance(word) >= SURE else -1) if word else 0 for word in words), initial=0)
            ][::-1]
        return under[c][r] < 0

    filled = lambda row: [v for value in row if (v := str(value if value is not None else "").strip())]
    apart = split_names(grid)
    # 위의 같은 머리글에서 이미 아래까지 본 자리와, 그 아래에 값이 있었는지. 줄마다 '전화상담'인 열을 그때마다 끝까지
    # 보지 않는다
    again = {}
    listed = set()  # 명단의 이름 열에서 값으로 읽은 칸. '주소담' 같은 이름을 머리글로 보지 않는다.
    for r, row in enumerate(grid):
        for c, cell in enumerate(row):
            kind = head(cell)
            if not kind or (r, c) in listed:
                continue
            # '환불 계좌 신청 현황'처럼 머리글 줄 위에 홀로 적힌 말은 표의 제목이다. '주소' 아래에는 '도로명 | 상세'로
            # 나눠 적기도 한다
            if kind not in ("이름", "주소") and not filled(row[:c] + row[c + 1 :]):
                below = next(filter(filled, grid[r + 1 :]), [])
                if (
                    len(filled(below)) > 2
                    and c < len(below)
                    and filled(below[: c + 1]) == filled([below[c]])
                    and not re.search(r"\d", "".join(filled(below)))
                ):
                    # '보호자 연락처' 아래를 '아버지 | 어머니'로 나눈 두 층 머리글이면 아래에 그 값이 있다. 요즘 날짜는
                    # 신청일이나 접수일이다
                    recent = lambda v: (
                        (m := re.match(r"(?:20)?(\d\d)\D", v)) and -6 < int(m[1]) - date.today().year % 100 < 3
                    )
                    if not any(
                        fits(kind, v) and not recent(v)
                        for line in grid[r + 1 :]
                        if c < len(line) and (v := str(line[c] or "").strip())
                    ):
                        continue
            right = str(row[c + 1] or "").strip() if c + 1 < len(row) else None
            # 옆에 적는 양식이면 아래 칸은 다른 이름표다. '{{이름}}'은 값이 아니라 값이 들어갈 자리라 빈칸과 같다.
            # 아래가 대부분 이름이면 명단이다.
            form = right is not None and (not right or "{{" in right or names.chance(right) >= SURE) and few(r + 1, c)
            # 아래 칸들에서 찾은 값. 아래가 값이 들어갈 자리여도 옆 칸은 머리글이다
            column = (
                again.get((r, c)) or r + 1 < len(grid) and c < len(grid[r + 1]) and "{{" in str(grid[r + 1][c] or "")
            )
            below = [str(line[c]) for line in grid[r + 1 :] if c < len(line)]
            skip = (
                (r, c) in again
                or aside(kind, right, r, c)
                or kind == "주소"
                and not people_too
                and not any(fits(kind, v) for v in below)
            )
            same, last = [], r
            for at, below in enumerate(() if skip else grid[r + 1 :], r + 1):
                # 명단의 이름 열 아래에 머리글처럼 보이는 말('주소담')이 있을 때, 그 줄이 옆 줄과 같은 꼴(어느 칸이
                # 숫자이고 글인지)이면 그 줄의 이름이다.
                # 꼴이 다르면 명단이 끝나고 '현주소' 같은 다른 이름표가 시작된 것이다.
                near = grid[at - 1] if at - 1 > r else grid[at + 1] if at + 1 < len(grid) else []
                named = (
                    c < len(below)
                    and kind == "이름"
                    and not form
                    and head(below[c]) not in (None, "이름")
                    and _looks_name(str(below[c]).strip())
                    and shape(below) == shape(near)
                )
                if c >= len(below):
                    break
                # '연락처 없음', '전화국길 12', '위와 같은 주소(형과 함께 삽니다)'처럼 머리글 같은 말이 든 값과 되풀이된
                # 머리글은 지나간다. 다른 종류의 말은 그 줄이 옆 줄과 같은 꼴이고 머리글 줄이 아닐 때만 그렇다
                other = None if named or kind == "이름" else head(below[c])
                if other and (
                    other == kind
                    or at > r + 1
                    and shape(below) == shape(near)
                    and sum(bool(head(v)) for v in below) < 2
                ):
                    if below[c] != cell and (fits(kind, str(below[c])) or other == kind and wordy(clean(below[c]))):
                        take(kind, str(cell), (at, c), form, True)
                        column = True
                    if other == kind:
                        same.append(at)
                    continue
                if head(below[c]) and not named:
                    break
                listed.add((at, c)) if named else None
                take(kind, str(cell), (at, c), form, named)
                if named and c + 1 < len(below) and len(str(below[c + 1] or "").strip()) >= 6:
                    # 그래도 '현주소 | 주소'일 수 있으니, 점수 같은 짧은 값이 아니면 옆 칸은 그 이름표의 값으로도 본다
                    take(head(below[c]), str(below[c]), (at, c + 1))
                if str(below[c] or "").strip() in book._real:
                    column, last = True, at
            again.update(((at, c), at < last) for at in same)
            if kind == "전화" and r + 1 < len(grid):
                # '보호자 연락처' 아래를 '학생 | 보호자'나 '부 | 모'로 나눈 두 줄 머리글이면 합친 칸 아래의 열이 모두
                # 전화다
                # 나누지 않은 '번호', '이름' 칸은 아래가 비어 있다. 빈 연락처 칸 아래에서 새로 시작한 표의 금액이나
                # 날짜와 가른다
                text = lambda line, n: str(line[n] if n < len(line) and line[n] is not None else "").strip()
                wide = max(len(row), len(grid[r + 1]))
                end = next((n for n in range(c + 1, wide) if text(row, n)), wide)
                heads = [v for n in range(c, end) if (v := text(grid[r + 1], n))]
                if (
                    len(heads) > 1
                    and not any(re.search(r"\d{3}", v) for v in heads)
                    and any(text(row, n) and not text(grid[r + 1], n) for n in range(wide))
                ):
                    for at in range(r + 2, len(grid)):
                        if (
                            not filled(grid[at])
                            and at + 1 < len(grid)
                            and not re.search(r"\d", "".join(filled(grid[at + 1])))
                        ):
                            break  # 빈 줄 뒤에 다른 표의 머리글이 온다
                        for n in range(c, min(end, len(grid[at]))):
                            if fits(kind, str(grid[at][n] or "")):
                                take(kind, str(cell), (at, n), data=True)
            if c + 1 < len(row) and not head(row[c + 1]):
                side = str(row[c + 1] or "").strip()
                # '이름 | 사물함'처럼 아래에 값이 있는 열의 옆 머리글은 값이 아니다. 번호와 이름 같은 말은 그래도
                # 가리되, '내선'처럼 사전에 있는 말은 뺀다.
                if side and (
                    not column
                    or kind not in ("이름", "주소", "전자우편")
                    or re.search(r"[\dA-Za-z@]", re.sub(r"\(.*?\)", "", side))
                    or kind == "이름"
                    and names.chance(side) >= SURE
                    and f"\n{side}\n" not in _nouns()
                ):
                    # 아래 줄이 비었거나, 마지막 줄의 '총 점수'처럼 띄어 쓴 말이면 머리글일 수 있다
                    take(kind, str(cell), (r, c + 1), not any(grid[r + 1]) if r + 1 < len(grid) else " " in side)


# 사전에 있는 보통 명사와 점수 열에 낀 말은 모델이 이만큼 확신해야 이름으로 받는다. 높이면 '가온'처럼 낱말과 같은 이름을
# 더 놓친다
NOUN_SURE = 0.9
COLUMN = 0.03  # 표의 열만 이어 읽었을 때도 이만큼은 이름 같아야 한다. 높이면 메모 칸의 외국 이름을 놓친다
# 모델이 본 확률. 이름 칸이나 호칭 앞처럼 이름이 올 자리에서는 MAYBE만 넘어도 받고, 그냥 글에서는 SURE를, '한 일'처럼
# 띄어 쓴 말은 SPACED_SURE를, 교사가 친 말은 TYPED_SURE를 넘어야 받는다
MAYBE, SURE, SPACED_SURE, TYPED_SURE = 0.005, 0.4, 0.8, 0.9
HANJA_SURE = 0.5  # 낱말이 올 자리에 놓은 한자가 이름인지
# '學 | 배울 학'처럼 한자 한 글자 뒤에 적은 뜻과 음
HUN = re.compile("(?<![一-鿿])(?![男女])[一-鿿][^가-힣一-鿿\n]{1,6}((?:[가-힣]+ ){1,2}[가-힣])(?![가-힣])")
# 같은 줄에서만 본다. 다음 줄은 다른 글이라 "이어서"와 그 아래 "교사: …"가 호칭으로 이어지지 않는다
CALLED = re.compile(rf"[ \u00a0]?(?:쌤|학생|[군양](?![가-힣])|{TEACHER}|{FAMILY})")
# 바로 앞뒤에 반, 학생, 보호자처럼 학교 사람임을 보이는 말이 있는 자리
SCHOOLED = (
    re.compile(rf"(?:\d\s?학년|\d\s?반|\d\s?번|\d-\d{{1,2}}|{'|'.join(_LABELS)})\s?[:：]?[\s|,(]{{0,3}}$"),
    re.compile(rf"{CALLED.pattern}|\s?\(\d\s?(?:학년|반|-)"),
)
# 바로 앞이 '토의를', '표로', '정리해'처럼 하는 일에 붙는 말. '피해 박재범.'과 '진로 박재범.'은 아니다
DOES = re.compile(r"[가-힣](?:[을를게]|(?<!진)로|(?<![피가올])해) $")
TAIL = re.compile(r"(?<=^[가-힣]{3})(?:이랑|에게|한테|은|는|이|가|을|를|과|와|의|랑|도|아|야)$")


SEAT = re.compile(r"[1-3](?:0[1-9]|1\d|2[0-5])(?:0[1-9]|[1-4]\d)")  # 20315처럼 학년, 반, 번호를 이은 학번
# 2315처럼 반이 한 자리인 학번. '2315도하윤'처럼 이름에 붙여 적은 것은 이 꼴만 본다
SEAT4 = r"[1-6][1-9](?:0[1-9]|[1-4]\d)"
NUMBERS = re.compile(r".*번호?|no\.?", re.I)  # 번호를 적는 열의 머리글


def _find_columns(book: Book, grid: list[list]) -> None:
    """절반 넘게 이름인 열은 나머지 칸도 이름으로 본다."""
    for c in range(max(map(len, grid), default=0)):
        cells = [str(row[c]).strip() for row in grid[1:] if c < len(row) and row[c]]
        # 이름 칸에 '선생님'이라고만 적기도 하고, 제목 줄이 있으면 둘째 줄이 머리글이다
        names = [
            v
            for v in cells
            if _looks_name(v)
            and len(v) > 2
            and not re.fullmatch(CALLED.pattern + "님?", v)
            and not any(re.fullmatch(f"(?:{p.pattern})(?:번호|주소)?", v, re.I) for p in HEADS.values())
            or v in book._real
        ]
        if len(names) >= 2 and len(names) * 2 > len(cells) and sum(v in book._real for v in names) * 2 >= len(names):
            for value in names:
                book.add(value, "이름", _role(str(grid[0][c]) if c < len(grid[0]) else ""))
            # 이름 곁에 사람마다 다른 학번 꼴 번호가 있는 열. 머리글이 "번호"면 이름이 적힌 줄의 반이 넘게, 머리글이
            # 없으면 바로 옆 열이 모두 그 꼴일 때만 본다. "정산액"의 10120은 돈이다
            for side in (c - 1, c + 1, c - 2, c + 2):
                filled = [
                    (str(row[c]).strip() if c < len(row) else "", str(row[side]).strip())
                    for row in grid
                    if 0 <= side < len(row) and row[side] not in (None, "")
                ]
                head = [
                    v
                    for _, v in filled[: next((n for n, (name, _) in enumerate(filled) if name in book._real), 0)]
                    if not SEAT.fullmatch(v)
                ]
                if not NUMBERS.fullmatch(re.sub(r"\s|\(.*?\)", "", head[-1])) if head else abs(side - c) > 1:
                    continue
                beside = [pair for pair in filled if not head or pair[0] in book._real]
                seats = [pair for pair in beside if SEAT.fullmatch(pair[1])]
                people = Counter(v for _, v in set(seats))
                # 한 사람에게만 적힌 번호. 한 칸을 잘못 적어 둘이 같아져도 나머지로 안다
                own = sum(people[v] == 1 for _, v in seats)
                if len(people) >= 2 and own * 2 > len(beside) and (head or own == len(beside)):
                    for v in (row[side] for row in grid if side < len(row) and SEAT.fullmatch(str(row[side]).strip())):
                        book.add(str(v).strip(), "학번", number=isinstance(v, (int, float)))


def _among_numbers(book: Book, names: ner.Names, word: str, sure: bool) -> bool:
    """점수나 응답을 적는 열에만 있는 말인지. '12 | 결시'나 '강솔 | 결시'처럼 열의 다른 칸은 거의 수이고, 그 줄에는 수와 이미 아는 사람뿐이다. '담임 | 마리아'처럼 이름표가 곁에 있으면 아니다.
    sure는 모델이 이름이라고 뚜렷이 본 말인지다. 수만 있는 줄에서는 모둠장 번호를 적는 열에 낀 이름과 가를 수 없어 그 말을 따르고, 줄에 아는 사람이 이미 있으면 그 사람의 '공결'로 본다."""
    number = re.compile(r"[\d.,]+").fullmatch

    def among(grid, c):
        rows = [
            [str(v if v is not None else "").strip() for v in row]
            for row in grid
            if c < len(row) and row[c] not in (None, "")
        ]
        mine, numbers = [row for row in rows if row[c] == word], sum(bool(number(row[c])) for row in rows[1:])
        return (
            mine[0] is not rows[0]
            and numbers > 2
            and numbers * 2 > len(rows) - len(mine)
            and all(
                any(book._real.get(v, {}).get("kind") in PERSON if sure else v for v in row[:c] + row[c + 1 :])
                and all(not v or v == word or number(v) or v in book._real for v in row)
                for row in mine
            )
        )

    places = {(id(grid), c): grid for _, v, grid, c in names.cells if v == word}
    return bool(places) and all(among(grid, c) for (_, c), grid in places.items())


def _hanja_name(book: Book, text: str, a: int, b: int) -> bool:
    """한자로 적은 말이 이름인지. 모델은 '誠實'이나 '一日一善'도 이름으로 보곤 한다.
    호칭이나 이름표가 붙었거나 '김민준(金民俊)'처럼 글자 수가 같은 한글 이름 곁이거나 성으로 시작하는 석 자(두 글자 성이면 넉 자까지)면 이름이다.
    나머지는 가나나 우리 한자에 없는 글자(张伟)가 있거나, 낱말이 올 자리에 놓아도 뚜렷이 이름 같은 것(田中太郎)만 받는다."""
    word, before, after = normalize("NFKC", text[a:b]), text[max(0, a - 10) : a], text[b : b + 10]
    if not re.fullmatch(f"[{HAN}]{{2,6}}", word):
        return False
    near = re.search(rf"([가-힣]{{{b - a}}})[ (（|,\t]{{1,3}}$", before) or re.match(
        rf"[ (（|,\t]{{1,3}}([가-힣]{{{b - a}}})(?![가-힣])", after
    )
    # 넉 자 '온고지신 溫故知新'은 성어다
    return bool(
        CALLED.match(after)
        or re.match("[ \u00a0]?(?:님|씨(?![가-힣]))", after)
        or LABELED.search(before)
        or near
        and b - a <= 3 + near[1].startswith(DOUBLE)
        and book._real.get(near[1], {}).get("kind") in PERSON
        or b - a == 3
        and word[0] in HANJA
        or b - a in (3, 4)
        and word.startswith(("南宮", "皇甫", "諸葛", "司空", "鮮于", "西門", "獨孤", "東方"))
        or re.search("[ぁ-ヿ]", word)
        or word.encode("cp949", "ignore").decode("cp949") != word
        or b - a < 5
        and ner.Names([f"오늘은 {word}을 배운다."]).chances[4 : 4 + len(word)].max() >= HANJA_SURE
    )


def _find_people(book: Book, names: ner.Names, whole: bool) -> None:
    """모델이 문맥을 보고 이름이라고 한 말을 더한다. whole이면 성까지 적은 이름만 본다."""
    rule = book._mask()
    known = [m.span() for m in rule.finditer(names.text)] if rule else []
    ends = {b for _, b in known}
    if names.places:
        # '이천시은 학생'처럼 호칭이 붙은 자리는 모델이 본 대로 둔다
        known += [
            m.span()
            for m in re.finditer(
                rf"(?<![가-힣])(?:{'|'.join(names.places)})(?![가-힣]{{0,2}}{CALLED.pattern})", names.text
            )
        ]
    # '父 김민준 씨'는 뜻과 음이 아니다
    known += [m.span(1) for m in HUN.finditer(names.text) if not _looks_name(m[1][:3])]
    called = [
        (a, b)
        for a, b in names.found(MAYBE, known)
        if _looks_name(names.text[a:b]) and CALLED.match(names.text[b : b + 10])
    ]
    spaced = names.found(SPACED_SURE, known)
    typed = names.typed()
    likely = [(a, b) for a, b in names.found(SURE, known) if " " not in names.text[a:b]]
    spotted = {names.text[a:b] for a, b in likely}
    # 같은 말이 줄마다 나오는 표에서 그때마다 글 전체를 훑지 않게, 말마다 답이 같은 것은 한 번만 본다
    asked = {}

    def once(key, look):
        if key not in asked:
            asked[key] = look()
        return asked[key]

    for a, b in called + spaced + likely:
        word, after = names.text[a:b], names.text[b : b + 10]
        # '김민준과 이서연'이면 뒤 사람은 다음 번에 찾는다
        if _looks_name(word[:3]) and not word.startswith(DOUBLE) and TAIL.search(word.split()[0]):
            word = word[:3]
        # 친 말에서는 호칭이 붙었거나 모델이 아주 뚜렷이 본 이름만 받는다. 놓친 이름은 교사가 알려 줄 수 있지만,
        # '이어서' 같은 말이 가명이 되면 일이 끊긴다
        called, sure = (
            CALLED.match(after),
            min((p for c, p in zip(word, names.chances[a:]) if c not in " \u00a0"), default=0),
        )
        # '박서은 지각'의 '은'과 '박민아 지각'의 '아'는 조사나 부르는 말과 글자가 같아 모델이 끝 글자만 조금 낮게 본다. 친
        # 말의 문턱은 앞의 두 글자로 잰다
        tied = (
            len(word) == 3
            and _looks_name(word)
            and word[2] in ("아" if _closed(word[1]) else "은을아이")
            and sure >= SPACED_SURE
            and f"\n{word}\n" not in _nouns()
        )
        # "(봉시네)인데 봉시내가 맞아"처럼 아는 이름과 한 글자만 다른 이름을 나란히 친 것은 틀린 이름을 바로잡는 말이다.
        # 맞는 이름은 자료 어디에도 없어 여기서 놓치면 그대로 나간다
        said = next((names.text[s:e] for s, e in typed if s <= a < e), "")
        if (
            said
            and not called
            and (min(names.chances[a : a + 2]) if tied else sure) < TYPED_SURE
            and not (
                len(word) > 2
                and _looks_name(word)
                and any(
                    p["kind"] in PERSON
                    and len(real) == len(word)
                    and sum(x != y for x, y in zip(real, word)) == 1
                    and real in said
                    for real, p in book._real.items()
                )
            )
        ):
            continue
        # '張志勳'의 '張志'처럼 토막만 이름으로 보기도 해서 이어진 한자를 통째로 본다
        if hanja := bool(re.search("[一-鿿\uf900-\ufaff]", word)):
            a, b = (
                a - len(re.search(f"[{HAN}]*$", names.text[max(0, a - 10) : a])[0]),
                a + len(re.match(f"[{HAN}]*", names.text[a:])[0]),
            )
            word, after = names.text[a:b], names.text[b : b + 10]
            if not _hanja_name(book, names.text, a, b):
                continue
        # '김민준이 선생님을'의 '이'는 아는 이름에 붙은 조사다. '도서관박 선생님'의 '박'은 성이다
        if a in ends and re.fullmatch("[이가은는을를도와과의만랑]", word):
            continue
        # 두 글자까지는 이름표가 바꿀 자리와 이미 아는 이름 바로 뒤에서만 받는다. '손소독제'의 '손소'처럼 다른 낱말 속의
        # 토막은 견줄 자리가 없어 아래에서 걸리지 않는다
        if (
            len(word) < 3
            and not called
            and not ((a in ends or WHOLE[0].match(names.text, a)) and WHOLE[1].match(names.text, a + len(word)))
        ):
            continue
        # 같은 자료의 온전한 낱말로 나온 자리에서 대부분 이름으로 보이지 않는 말. 한 번 받으면 그 말이 나온 모든 자리가
        # 가려진다
        # 호칭 앞이라 낮게 보고도 받은 말 가운데 조사로 끝나는 것('지원이 학생들에게')은, 호칭 없는 자리들에서 조금도
        # 이름 같지 않을 때만 뺀다. 드문 실명은 다른 자리에서 앞 글자라도 이름으로 보인다
        if (
            not hanja
            and not (called and (sure >= SURE or not re.search("[은는이가을를의]$", word)))
            and not once(
                ("이름", word, names.place[a], bool(called)),
                lambda: names.mostly(
                    word, a, SURE, rf"(?!{CALLED.pattern}){AFTER}" if called else AFTER, max if called else min
                ),
            )
        ):
            continue
        # 모델이 한 줄에서는 '해맑은글'을 통째로, 다른 줄에서는 '해맑은'까지만 이름으로 보기도 한다. 따로 받으면 교사가
        # 하나를 풀어도 다른 것이 남아, 홀로 적힌 적이 없는 토막은 온 낱말로 받는다
        token = word + re.match("[가-힣]*", names.text[a + len(word) :])[0]
        if (
            not called
            and sure < NOUN_SURE
            and not _looks_name(word)
            and token in spotted
            and not re.search(rf"(?<![가-힣]){word}{AFTER}", names.text)
        ):
            word = token
        # 칸에 다른 말과 함께 적힌 말('배수구 막힘')은 그 열을 죽 이어 읽어도 이름 같을 때만 받는다. 줄로 이은 칸들은
        # 문장이 아니라서 낱말을 이름으로 보기 쉽다
        _, cell, grid, c = (
            names.cells[bisect(names.cells, a, key=lambda cell: cell[0]) - 1]
            if names.cells and a >= names.cells[0][0]
            else (0, None, None, 0)
        )
        if (
            cell
            and (cell != word or " " in word)
            and not called
            and once(
                ("열", id(grid), c),
                lambda: ner.Names(
                    [", ".join(str(row[c]).strip() for row in grid if c < len(row) and row[c] not in (None, ""))]
                ),
            ).chance(word)
            < COLUMN
        ):
            continue
        noun = lambda: f"\n{word}\n" in _nouns()
        if (
            not called
            and (not _looks_name(word) or once(("명사", word), noun))
            and once(("수", word, sure >= NOUN_SURE), lambda: _among_numbers(book, names, word, sure >= NOUN_SURE))
        ):
            continue
        # 이미 놓은 파일의 이름에 그대로 적혀 나간 보통 명사('인계 메모.txt'). 뒤늦게 이름으로 받으면 파일 이름이 바뀌어
        # AI가 하던 파일을 찾지 못한다
        if (
            not called
            and any(re.search(WHOLE[0].pattern + word + WHOLE[1].pattern, name) for name in book.named)
            and once(("명사", word), noun)
        ):
            continue
        # '토의를 이끎.', '힘이 자람.'처럼 문장을 맺는 명사형(-ㅁ)은 하는 일이지 이름이 아니다. 이름도 ㅁ으로 끝나는
        # 것이 많아(김예림, 박재범) 앞말로 가른다.
        # '학급 대표로 김예림.'도 앞말이 같아, 사람이 올 자리가 아닌 '일정을' 뒤에 놓아도 이름 같으면 이름이다.
        # '발표자는 김예림.', '모둠장이 박재범.'은 이름이다. '이/가' 뒤에서는 성 없는 두 글자만 뺀다
        does, stop = DOES.search(before := names.text[max(0, a - 4) : a]), re.match(r"\.(?!\d)", after)
        # 받침 ㄻ, ㅁ
        if (
            stop
            and (does or len(word) < 3 and re.search("[이가] $", before))
            and "가" <= word[-1] <= "힣"
            and (ord(word[-1]) - ord("가")) % 28 in (10, 16)
            and not (
                does
                and (len(word) < 3 or _looks_name(word))
                and once(("하는 일", word), lambda: ner.Names([f"일정을 {word}"]).chance(word)) >= SURE
            )
        ):
            continue
        # 에이전트가 자기를 소개한 말. 명단이나 이름 칸에 적힌 같은 이름은 위에서 이미 책에 들어가 그대로 가린다
        if _common(word.removesuffix("다"), OURS):
            continue
        # '땅콩', '제곱근'처럼 사전에 있는 보통 명사는 호칭이 붙었거나 '이름: 겨울'처럼 이름표 뒤이거나 모델이 뚜렷이 볼
        # 때만 이름이다
        if (
            not called
            and sure < NOUN_SURE
            and not LABELED.search(names.text[max(0, a - 10) : a])
            and once(("명사", word), noun)
        ):
            continue
        # 영어 낱말 하나는 앱 이름일 때가 많다. 모델은 'Kahoot'과 'Canva'도 이름으로 뚜렷이 본다
        if word.isascii() and not re.fullmatch(r"[A-Z][a-z]+(?: [A-Z][a-z]+)+", word):
            continue
        # '탁봄이(병가)'처럼 '이' 뒤에 풀이할 말이 없으면 '이'는 조사가 아니라 이름의 끝이다. '이' 없이도 적은 이름이면
        # 그대로 둔다
        if (
            len(word) == 2
            and _looks_name(word)
            and re.match(r"이(?![가-힣]|[^\S\n])", after)
            and not re.search(rf"(?<![가-힣]){word}(?!이)", names.text)
        ):
            word += "이"
        # '김서은 지각, 김서아 조퇴'의 '은'과 '아'는 받침 없는 '서' 뒤라 조사일 수 없다. 이름의 끝이다. 떼면 두 학생이
        # '김서' 한 사람이 된다. '강우이도록'의 '이'는 '이다'일 수 있어 떼어 둔다
        if (
            len(word) == 2
            and _looks_name(word)
            and not _closed(word[1])
            and (end := re.match(rf"[은을아]{AFTER}", after))
        ):
            # '우수아 뜻이 뭐야?'의 '아'는 부르는 말일 수 있다. 끝 글자를 낮게 보면 사람만 올 자리에 놓고 다시 묻는다
            whole_name = word + end[0]
            if (
                said
                and end[0] == "아"
                and names.chances[a + 2] < SPACED_SURE
                and once(("담임", whole_name), lambda: ner.Names([f"담임은 {whole_name}이다."]).chance(whole_name))  # noqa: B023
                < TYPED_SURE
            ):
                continue
            word += end[0]
        # 한 글자 말이 다른 곳에서 숫자 뒤에 붙어 나오면 '47명'의 '명' 같은 단위다
        if (
            _common(word)
            and not (" " in word and CALLED.match(after))
            or len(word) < 2
            and (
                not CALLED.match(after) or once(("단위", word), lambda: re.search(r"\d" + re.escape(word), names.text))
            )
            or whole
            and not (len(word) > 2 and _looks_name(word))
        ):
            continue
        # '정이가'의 '정이'는 한 글자 이름을 부른 말이거나 '정이 많다'의 '정'이다. 통째로 받으면 그 말이 나온 모든 자리가
        # 가려져, 자리마다 보는 called에 맡긴다. '준이엄마'의 '준이엄'도 그렇다
        if (
            not called
            and re.match("[가-힣]이", word)
            and ((ord(word[0]) - 0xAC00) % 28 or word[0] == "이")
            and (spot := CALLED_SPOT.match(names.text, a))
            and (len(word) == 2 or spot["nick"] and re.match(CALLED_FAMILY, names.text[a + 2 : a + 6].lstrip()))
        ):
            continue
        # 호칭 없이 모델만 보고 받은 말 가운데 두 글자이거나 모델이 뚜렷이 보지 않은 것은 애매하다고 적어 둔다. 가리기는
        # 그대로 한다.
        # 옆 사람의 이름은 ◎로 둔다
        around = "".join(
            "◎" if p >= SURE and c.isalpha() else c
            for c, p in zip(names.text[max(0, a - 10) : b + 10], names.chances[max(0, a - 10) :])
        )
        role, given = _whose(around[: min(a, 10)], around[min(a, 10) + len(word) :][:10]), ""
        # '노 선생님'은 노씨 교사가 한 사람뿐이면 그 사람이다. 따로 가리면 AI가 다른 사람으로 안다
        if len(word) == 1 and (
            same := once(("성", word, role, len(book.pairs)), lambda: _family(book, word, role, names.text))
        ):
            given = re.sub(r"^\[(\D+)(\d+)\]$", r"[\1이름\2]", same["fake"])
        # '출제는 나 도재희'의 '나'는 말하는 사람이다. 다른 글자는 '강 나은비'처럼 성일 수 있다
        if re.fullmatch("[나저] [가-힣]{3}", word) and _looks_name(word[2:]):
            word = word[2:]
        book.add(
            word,
            "이름",
            role,
            given=given,
            unsure=not CALLED.match(after) and (len(word.replace(" ", "")) <= 2 or sure < SPACED_SURE),
        )
    for p in [
        p
        for p in book._real.values()
        if p.get("given")
        and not p.get("cell")
        and not p.get("called")
        and len(p["real"]) == 1
        and not _family(book, p["real"], p["kind"], names.text)
    ]:
        # 성이 같은 사람이 더 나왔거나 '노 학생'처럼 다른 사람도 그 성으로 불렀다. 이제부터 나오는 '노 선생님'은
        # 누구인지 모르므로 새로 가린다. 이미 보낸 표시는 그대로 되돌아온다
        del book._real[p["real"]]
        book.add(p["real"], "이름", p["kind"])


def _family(book: Book, surname: str, kind: str, text: str) -> dict | None:
    """'노 선생님'이 누구인지. 그 성을 가진 사람이 구실까지 맞는 한 사람뿐이고, 글에서 그 성으로 다른 구실의 사람을 부르지 않을 때만 안다."""
    same = [
        p
        for p in book.pairs
        if p["kind"] in PERSON
        and not p.get("given")
        and len(p["real"]) > 1
        and p["real"][0] == surname
        and _surname(p["real"]) == 1
    ]
    if len(same) != 1 or same[0]["kind"] != kind:
        return None
    calls = (m for m in re.finditer(rf"(?<![가-힣]){surname}(?={CALLED.pattern})", text))
    return (
        same[0]
        if all(_whose(text[max(0, m.start() - 10) : m.start()], text[m.end() : m.end() + 10]) == kind for m in calls)
        else None
    )


# ── 문서 형식마다 읽고 바꾸기 ────────────────────────────────────────────────

WORDED = re.compile(r"=\?[\w-]+\?[BQbq]\?[^?\s]*\?=(?:\s+=\?[\w-]+\?[BQbq]\?[^?\s]*\?=)*")
ENTITY = r"&#[xX][0-9a-fA-F]{2,4};|&#\d{2,5};|&nbsp;"


def _unescape(text: str) -> str:
    """글로 저장된 \\uXXXX와 &#50500; 한글. 문서 도구와 AI, 브라우저가 풀어 읽으므로 먼저 푼다.
    이름과 번호를 벌린 띄어쓰기와 붙임표, 숫자(김&nbsp;민준, 010&#45;1234)는 숫자, 한글, 번호의 부호 사이에 낀 것만 푼다. 코드에 적은 /&nbsp;/는 뜻이 달라진다."""

    def put(m):
        code = int(m[1] or m[2] or m[3], 10 if m[3] else 16)
        return chr(code) if 0xAC00 <= code <= 0xD7A3 or 0x1100 <= code <= 0x11FF else m[0]

    def between(m):
        made = unescape(m[0])
        return made if re.fullmatch(r"[\d\xa0-]+", made) else m[0]

    text = re.sub(r"\\u([0-9a-fA-F]{4})|&#[xX]([0-9a-fA-F]{4});|&#(\d{5});", put, text)
    return compose(
        re.sub(rf"(?<=[\d가-힣])(?:{ENTITY})+(?=[\d가-힣(-])|(?<=[).:-])(?:{ENTITY})+(?=[\d가-힣])", between, text)
    )


def compose(text: str) -> str:
    """눈에는 같아도 다르게 적힌 글을 한 꼴로 적는다. 이름표와 맞지 않으면 가려지지 않는다. 맥은 파일 이름의 한글을 자모로 풀어 적기도 한다."""
    text = re.sub(r"(?<=\d)\u00ad(?=\d)", "-", text)  # PDF와 한글은 붙임표를 '보이지 않는 붙임표'로 적기도 한다
    # 글자 사이의 보이지 않는 글자
    text = re.sub(r"(?<=[가-힣\d-])[\u00ad\u200b-\u200f\u2060\ufeff]+(?=[가-힣\d-])", "", text)
    return re.sub("[\u1100-\u11ff]+|[A-Za-z][\u0300-\u036f]+", lambda m: normalize("NFC", m[0]), text)


CHARSET = re.compile(
    r"""(<meta\b[^>]*?\bcharset\s*=\s*["']?|<\?xml\b[^>]*?\bencoding\s*=\s*["'])(?!utf-?8)[\w-]+""", re.I
)


def _worded(m) -> str:
    """메일의 제목과 보낸 사람은 본문이 그대로여도 '=?utf-8?B?…?='로 적힌다(RFC 2047)."""
    from email.errors import MessageError
    from email.header import decode_header, make_header

    try:
        return str(make_header(decode_header(m[0])))
    except (LookupError, ValueError, MessageError):
        return m[0]


def _decode(data: bytes, ext: str = "") -> str:
    # 달력과 연락처는 긴 줄을 75바이트마다 접어 적어(RFC 5545) 이름과 전화가 갈라진다. 이어 적어도 같은 내용이다
    if ext in (".ics", ".vcf"):
        data = re.sub(rb"\r?\n[ \t]", b"", data)
    for code in ("utf-16",) if data[:2] in (b"\xff\xfe", b"\xfe\xff") else ("utf-8-sig", "cp949"):
        try:
            text = data.decode(code)
            if ext == ".eml":
                text = WORDED.sub(_worded, text)
            return compose(_unescape(text))
        except UnicodeDecodeError:
            continue
    raise EditError("글자 형식을 알 수 없는 파일입니다.")


def _plain(data: bytes, ext: str = "") -> bool:
    """확장자로 알 수 없는 파일이 글인지. 앱(work.cjs의 textual)도 같은 잣대로 본다."""
    if b"\0" in data and data[:2] not in (b"\xff\xfe", b"\xfe\xff") or CODED.search(data):
        return False
    try:
        _decode(data, ext)
        return True
    except EditError:
        return False


EXT = re.compile(r"(.*[^.].*)(\.(?=[A-Za-z0-9]*[A-Za-z])[A-Za-z0-9]{1,8})", re.S)


def parted(name: str) -> tuple[str, str]:
    """이름과 진짜 확장자. "3.5 김민준 상담"이나 "가.김민준"에서 점 뒤의 글은 확장자가 아니라 이름이라 함께 가린다. 앱(intake.cjs의 parted)도 같다."""
    found = EXT.fullmatch(name)
    return (found[1], found[2]) if found else (name, "")


def readable(path: Path) -> bool:
    """가릴 수 있는 파일인지. 모르는 확장자는 내용이 글이면 글로 다룬다."""
    return path.suffix.lower() in READABLE or _plain(path.read_bytes(), path.suffix.lower())


class Real(float):
    """JSON의 소수. 적힌 글자를 그대로 지녀, float에 다 담기지 않는 긴 수도 가릴 값과 견줄 수 있다."""

    def __new__(cls, text):
        value = super().__new__(cls, text)
        value.text = text
        return value

    def __str__(self):
        return self.text


def _json(text: str):
    def whole(items):  # 같은 키를 두 번 적은 json은 값으로 읽으면 앞의 항목을 잃는다
        if len(made := dict(items)) != len(items):
            raise ValueError("같은 키가 두 번 있습니다.")
        return made

    return json.loads(text, parse_float=Real, object_pairs_hook=whole)


def _kind(ext: str, data: bytes) -> str:
    """무엇으로 읽고 가릴지. 문법이 틀렸거나, 같은 키가 두 번 있거나, 한 줄에 하나씩 적은 json은 글이다."""
    if ext == ".json":
        try:
            _json(_decode(data))
        except (ValueError, RecursionError):
            return ".txt"
    return ext


def _secrets(value):
    """JSON에서 키가 비밀번호인 값. 키와 값은 따로 읽히므로 머리글과 칸으로 적어 잇는다."""
    for k, v in value.items() if isinstance(value, dict) else enumerate(value) if isinstance(value, list) else ():
        if isinstance(v, (dict, list)):
            yield from _secrets(v)
        elif HEADS["비밀번호"].search(str(k)):
            yield [[k], [v]]


def _walk(value, change, number=None):
    """JSON의 키와 글·숫자 값을 바꾼다. 항목이 사라지는 변환은 거절한다."""
    if isinstance(value, dict):
        made = {change(k): _walk(v, change, number) for k, v in value.items()}
        if len(made) != len(value):
            raise EditError("JSON 키가 겹쳐 항목을 보존할 수 없습니다.")
        return made
    if isinstance(value, list):
        return [_walk(v, change, number) for v in value]
    if number and isinstance(value, str) and number(value, value) != value:
        return number(value, value)
    # 학번을 20315.0으로 적는 프로그램도 있다
    whole = int(value) if isinstance(value, float) and value.is_integer() else value
    if isinstance(whole, (int, float)) and not isinstance(whole, bool):
        new = change(str(whole))
        return value if new == str(whole) else new
    return change(value) if isinstance(value, str) else value


class Formula(str):
    """계산한 값이 저장되지 않은 수식."""


def filled(sheet, saved) -> dict[int, dict]:
    """시트에서 값이 있는 칸을 {줄: {열: 값}}으로. 수식은 저장된 계산값으로 본다."""
    found: dict[int, dict] = {}
    for (r, c), cell in sheet._cells.items():
        value = cell.value
        if cell.data_type == "f":
            value = own if (own := saved.cell(r, c).value) is not None else Formula(getattr(value, "text", value) or "")
        if value is not None:  # 학번을 20315.0으로 적는 프로그램도 있다
            found.setdefault(r, {})[c] = int(value) if isinstance(value, float) and value.is_integer() else day(value)
    return found


def day(value):
    """날짜 칸은 글로 본다. 시각이 없으면 날짜만. 생년월일 칸이 날짜 서식이어도 글처럼 찾아 가린다."""
    if not hasattr(value, "isoformat"):
        return value
    return (
        value.date().isoformat()
        if hasattr(value, "date") and not (value.hour or value.minute or value.second)
        else value.isoformat(sep=" ")
        if hasattr(value, "date")
        else value.isoformat()
    )


def sheets(data: bytes) -> tuple:
    """엑셀 문서와 시트마다의 표."""
    book = load_workbook(io.BytesIO(data))
    # 저장된 계산값은 수식이 있을 때만 쓴다(filled). 큰 표를 한 번 더 여는 데 몇 초가 든다
    counted = any(cell.data_type == "f" for sheet in book.worksheets for cell in sheet._cells.values())
    saved = load_workbook(io.BytesIO(data), data_only=True) if counted else book
    return book, [_grid(sheet, saved[sheet.title]) for sheet in book.worksheets]


def _grid(sheet, saved) -> list[list]:
    """시트의 값. 빈 줄과 이어진 빈 열은 줄여서, 먼 곳에 값이 하나 있어도 커지지 않게 한다."""
    found = filled(sheet, saved)
    columns_filled = {c for row in found.values() for c in row}
    columns = sorted(columns_filled | {c + 1 for c in columns_filled})
    # 첫 줄은 머리글로 보므로 비어 있었다는 것을 남긴다
    top = [[None] * len(columns)] if found and min(found) > 1 else []
    return top + [[found[r].get(c) for c in columns] for r in sorted(found)]


_READ_LIMIT = 64
_READ, _FINGERPRINTS, _READING = {}, {}, Lock()  # 지문 → 글과 표, 파일 상태 → 지문


def _windows_usn(stream):
    """Windows의 ctime은 생성 시각이다. NTFS 변경 번호가 확실할 때만 재사용한다."""
    import ctypes
    import msvcrt

    # 쓰는 쪽이 파일을 닫기 전에는 덮어써도 변경 번호가 같을 수 있다.
    kernel = ctypes.windll.kernel32
    reopen = kernel["ReOpenFile"]
    reopen.restype = ctypes.c_void_p
    handle = ctypes.c_void_p(msvcrt.get_osfhandle(stream.fileno()))
    reader = ctypes.c_void_p(reopen(handle, 0x80000000, 5, 0))  # 읽기, 다른 읽기와 삭제만 공유
    if reader.value == ctypes.c_void_p(-1).value:
        return None
    try:
        record = ctypes.create_string_buffer(4096)
        size = ctypes.c_ulong()
        read_file_usn_data = 0x000900EB  # FSCTL_READ_FILE_USN_DATA
        if not kernel.DeviceIoControl(
            reader, read_file_usn_data, None, 0, record, len(record), ctypes.byref(size), None
        ):
            return None
        if size.value < 32 or record[4:6] != b"\x02\x00":  # USN_RECORD_V2
            return None
        return int.from_bytes(record[24:32], "little")
    finally:
        kernel.CloseHandle(reader)


def _file_state(stream):
    # Linux에서 같은 틱에 다시 덮어쓰면 ctime도 같다. 다음 틱부터 기억한다.
    tick = time.clock_gettime_ns(5) if sys.platform == "linux" else None  # CLOCK_REALTIME_COARSE
    info = os.fstat(stream.fileno())
    changed = _windows_usn(stream) if os.name == "nt" else info.st_ctime_ns
    if not changed or not info.st_ino or (tick is not None and changed >= tick):
        return None
    return stream.name, info.st_dev, info.st_ino, info.st_size, info.st_mtime_ns, changed


UNPACKED = 200 << 20  # 문서 하나를 풀었을 때의 크기


def _fits(data: bytes) -> None:
    """작은 파일이 아주 크게 풀리는 문서는 열지 않는다. zipfile은 적힌 크기까지만 풀므로 적힌 크기를 더하면 된다. 안에 든 문서도 extract를 거친다."""
    if not zipfile.is_zipfile(io.BytesIO(data)):  # 앞에 다른 것이 붙어 있어도 zip으로 열린다
        return
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as file:
            size = sum(info.file_size for info in file.infolist())
    except zipfile.BadZipFile:  # 읽을 수 있는지는 형식마다 본다
        return
    if size > UNPACKED and size > len(data) * 20:  # 사진이 많은 문서는 커도 거의 눌리지 않는다
        raise EditError(f"풀면 {size >> 20}MB가 되는 문서라 읽지 않았습니다.")


def extract(path: Path, data: bytes | None = None) -> tuple[list[str], list[list[list]]]:
    """파일의 글과 표. 확인하고, 가리고, 남은 것이 없는지 보느라 같은 내용을 여러 번 읽으므로 방금 읽은 것은 기억해 둔다."""
    state = found = None
    if data is None:
        with path.open("rb") as stream:
            state = _file_state(stream)
            with _READING:
                found = _READ.get(_FINGERPRINTS.get(state))
            if found is None:
                data = stream.read()
                if state is not None and state != _file_state(stream):  # 읽는 도중 바뀌면 이 상태로 기억하지 않는다.
                    state = None
    if found is None:
        ext = path.suffix.lower()
        key = ext, sha256(data).digest()
        with _READING:
            found = _READ.get(key)
        if found is None:
            _fits(data)
            found = _extract(ext, path.name, data)
        with _READING:
            _READ[key] = found
            if state is not None:
                _FINGERPRINTS[state] = key
            for cache in (_READ, _FINGERPRINTS):
                if len(cache) > _READ_LIMIT:
                    del cache[next(iter(cache))]
    lines, grids = found
    whole = lambda value: compose(value) if type(value) is str else value
    return [*map(whole, lines)], [[[*map(whole, row)] for row in grid] for grid in grids]


def _html_table(text: str) -> list[list[str]]:
    """웹 문서와 합친 칸이 있는 PDF의 <table>. 합친 칸은 한글 문서처럼 첫 자리에만 값을 두고 나머지는 비운다. <br>은 글에서 찾아 바꿀 수 있게 둔다."""
    grid, lines, blank = {}, re.split(r"<tr\b", text, flags=re.I)[1:], r"(?:\s|&nbsp;|<br ?/?>)+"
    for r, line in enumerate(lines):
        c = 0
        for mark, value in re.findall(r"<t[dh]\b([^>]*)>(.*?)(?=<t[dh]\b|</t|\Z)", line, re.S | re.I):
            while (r, c) in grid:
                c += 1
            down, across = (
                int(size[1]) if (size := re.search(rf"\b{way}span\s*=\W*(\d+)", mark, re.I)) else 1
                for way in ("row", "col")
            )
            grid.update(
                dict.fromkeys(((r + y, c + x) for y in range(min(down, len(lines) - r)) for x in range(across)), "")
            )
            # '<p>한빛로 12</p><p>101동</p>'은 조각마다 원문에서 찾아 바꾼다. '<b>김</b>민준'이나 '한빛로 <b>12</b>'처럼
            # 한 말을 자른 조각은 이어 외워, 바꾸지 못하면 보내지 않는다
            pieces = [
                v
                for piece in re.split(r"(?:<(?!br\b)[^<>]*>)+", value, flags=re.I)
                if (v := re.sub(rf"^{blank}|{blank}$", "", piece))
            ]
            grid[r, c] = (
                re.sub(rf"^{blank}|{blank}$", "", re.sub(r"<(?!br\b)[^<>]*>", "", value))
                if any(re.fullmatch(r"\D|\d{1,4}|-.*|.*-", v) for v in pieces)
                else PIECE.join(pieces)
            )
    width = max((c for _, c in grid), default=-1) + 1
    return [[grid.get((r, c), "") for c in range(width)] for r in range(len(lines))]


INNER = re.compile(r"<table\b(?:(?!<table\b).)*?</table>", re.S | re.I)  # 안에 다른 표가 없는 표


def _written_tables(text: str, commas: bool = False, pasted: bool = False) -> list[list[list]]:
    """글에 |나 탭으로 적은 표와 <table>. commas면 쉼표로 적은 줄도 본다. pasted면 말에 붙인 글이라, 엑셀이 줄바꿈 든 칸을 따옴표로 싼 것과 '이름 | 주소'처럼 바깥 줄 없는 두 칸도 본다."""
    rows, tables, html = [], [], text

    # 안쪽 표부터 읽고, 그 자리에는 적힌 값만 남긴다. 웹 화면을 인쇄한 PDF는 칸마다 테두리가 따로 있어 칸 안의 표로
    # 읽힌다
    def one(m):
        tables.append(_html_table(m[0]))
        return "".join(
            f"<p>{piece}</p>" for row in tables[-1] for value in row for piece in value.split(PIECE) if piece
        )

    while "<table" in html.lower():
        html, found = INNER.subn(one, html)
        if not found:
            break
    if pasted:
        text = re.sub(
            r'(?:^|(?<=\t))"([^"\t]*\n[^"\t]*)"(?=\t|$)', lambda m: m[1].replace("\n", "\0"), text, flags=re.M
        )
    for line in [*text.splitlines(), ""]:
        cells = (
            [c.strip() for c in line.strip().strip("|").split("|")]
            if line.count("|") >= 2 - pasted
            else [c.replace("\0", "\n") for c in line.split("\t")]
            if "\t" in line
            else line.split(",")
            if commas and "," in line
            else None
        )
        if cells:
            rows.append(cells)
        elif rows:
            tables.append(rows)
            rows = []
    return tables


def _extract(ext: str, name: str, data: bytes) -> tuple[list[str], list[list[list]]]:
    ext = _kind(ext, data)
    data = gathered(ext, data)
    if ext not in OFFICE:
        if ext not in TEXT and not _plain(data, ext):
            raise EditError(f"아직 읽지 못하는 형식입니다: {name}")
        text = _decode(data, ext)
        if ext not in APART:
            text = torn.plain(text, LONG)
        if ext == ".json":
            found = []
            _walk(value := _json(text), lambda v: found.append(v) or v)
            return found, [*_secrets(value)]
        if ext == ".csv":
            return [text], [list(csv.reader(io.StringIO(text)))]
        # 엑셀은 쉼표가 든 칸을 따옴표로 싼다. 짝이 안 맞는 따옴표는 그냥 글이다
        if ext == ".tsv" and text.count('"') % 2 == 0:
            return text.splitlines(), [list(csv.reader(io.StringIO(text), delimiter="\t"))]
        return text.splitlines(), _written_tables(text)
    if ext == ".hwpx":
        document = HwpxDocument.open(io.BytesIO(data))
        tables = []
        for place in document.text.iter_paragraphs():
            for table in place.paragraph.tables:
                grid = [[""] * table.column_count for _ in range(table.row_count)]
                for g in table.iter_grid():
                    if (g.row, g.column) == tuple(g.anchor):
                        grid[g.row][g.column] = (g.cell.text or "").strip()
                tables.append(grid)
        return [own_text(node) for node in _nodes(document).values()] + _aside(data), tables
    if ext == ".xlsx":
        (book, grids), (more, inner) = sheets(xlsx.bare(data)), _inner(data)
        written = lambda row: tuple(str(v) for v in row if v not in (None, ""))
        # 피벗에는 시트에 있는 줄이 한 번 더 들어 있다. 시트에 없는 것만 본다
        known = {written(row) for grid in grids for row in grid}
        inner += [
            grid
            for old in _pivots(data)
            if len(grid := [old[0], *(row for row in old[1:] if written(row) not in known)]) > 1
        ]
        cells = [c for sheet in book.worksheets for c in sheet._cells.values()]
        words = [
            str(c.value) if isinstance(c.value, str) else c.value.text or ""
            for c in cells
            if isinstance(c.value, str) or hasattr(c.value, "text")
        ]
        there = set(words)  # 수식이 만든 글은 저장된 값에만 있다
        titles = [sheet.title.replace("〔", "[").replace("〕", "]") for sheet in book]
        return titles + [c.comment.text for c in cells if c.comment] + [
            text for text in xlsx.drawn(data) if text not in there
        ] + more + words + [
            v for grid in grids for row in grid for v in row if isinstance(v, str) and v not in there
        ], grids + inner
    if ext == ".pptx":
        deck, (more, inner) = Presentation(io.BytesIO(data)), _inner(data)
        tables = [
            [[cell.text for cell in row.cells] for row in shape.table.rows]
            for slide in deck.slides
            for shape in slides.shapes(slide.shapes)
            if getattr(shape, "has_table", False) and shape.has_table
        ]
        words = [slides._text(p) for slide in deck.slides for p in slides.paragraphs(slide)]
        there = set(words)
        return words + [text for text in xlsx.drawn(data) if text not in there] + more, tables + inner
    if ext == ".docx":
        (lines, tables), (more, inner) = docx.extract(data), _inner(data)
        return lines + more, tables + inner


MASTER, CHART = (re.compile(rule, re.I) for rule in (r"Contents/masterpage\d+\.xml", r"Chart/[^/]+\.xml"))


def _aside(data: bytes) -> list[str]:
    """한글 문서에서 문단으로 잡히지 않는 글: 바탕쪽, 그림 설명(원본 그림의 파일 이름이 든다), 누름틀의 이름과 안내, 메모를 쓴 사람."""
    found = []
    with zipfile.ZipFile(io.BytesIO(data)) as file:
        for name in file.namelist():
            if re.fullmatch(r"Contents/(?:section|masterpage)\d+\.xml", name, re.I):
                text = file.read(name).decode("utf-8")
                found += re.findall(r'<hp:(?:shapeComment|stringParam name="Direction")[^<>]*>([^<>]+)<', text)
                # 수로만 된 이름은 바꾸지 않는 속성이다(_zip_texts)
                found += [
                    field
                    for field in re.findall(r'<hp:fieldBegin [^<>]*\bname="([^"<>]+)"', text)
                    if not PLAIN.fullmatch(field)
                ]
                found += [
                    "작성자: " + who for who in re.findall(r'<hp:stringParam name="Author"[^<>]*>([^<>]+)<', text)
                ]
                if MASTER.fullmatch(name):
                    root = xlsx._xml(file.read(name))
                    # 문단 밖에 홀로 놓인 글도 있다
                    loose = (t for t in root.iter("{*}t") if not t.getparent().tag.endswith("}run"))
                    found += [escape(text) for text in (*map(own_text, paragraphs(root)), *map(_characters, loose))]
                found += re.findall(r'<hp:listItem\b[^<>]*?\b(?:displayText|value)="([^"<>]*\d{4}[^"<>]*)"', text)
                # 글맵시, 덧말, 입력틀, 책갈피처럼 문단 밖에 적힌 한글. 자리를 하나씩 적지 않고 글꼴만
                # 뺀다(cells.drawn처럼)
                found += [
                    a or b
                    for a, b in re.findall(
                        r'<hp:(?!t[ >])[^<>]*[^/<>]>([^<>]*[가-힣][^<>]*)<|(?<!font)(?<!fontName)(?<!fontStyle)="([^"<>]*[가-힣][^"<>]*)"',
                        text,
                    )
                ]
            elif CHART.fullmatch(name):
                found += map(escape, xlsx.spoken(xlsx._xml(file.read(name))))
            elif name == "Contents/header.xml":
                found += [
                    "작성자: " + who
                    for who in re.findall(
                        r'<hh:trackChangeAuthor [^<>]*\bname="([^"<>]+)"', file.read(name).decode("utf-8")
                    )
                ]
    return [unescape(text) for text in dict.fromkeys(found)]


AS_TEXT = "@"  # 엑셀의 글 서식
PREVIEW = re.compile(r"Preview/PrvImage\.\w+|docProps/thumbnail\.\w+", re.I)  # 한글, 오피스
EMBEDDED = re.compile(r"/embeddings/[^/]+\.(?:xlsx|pptx|docx)$", re.I)
# 오피스가 저장할 때마다 붙이는 인쇄기 설정. 문서의 내용이 아니다
PRINTER = re.compile(r"/printerSettings/[^/]+\.bin$", re.I)
XML_PART = re.compile(r"\.(?:xml|hpf|rels|opf|vml|rdf)$", re.I)
GONE = re.compile(r'<[^<>]*"/?(?:Preview/PrvImage|docProps/thumbnail)\.\w+"[^<>]*/>', re.I)  # 뺀 그림을 가리키는 줄
# 끝의 것은 워드가 문단마다 붙이는 번호
PLAIN = re.compile(r"[-+]?\d+(?:\.\d+)?(?:E[-+]?\d+)?|[A-Z$]{1,5}\d+(?::[A-Z$]{1,5}\d+)?|[0-9A-F]{8}")


def unread(path: Path) -> list[str]:
    """저장된 사본에서 글로 바꾸지 않은 조각만 센다. 안에 든 표와 발표 자료도 연다."""
    found = set()

    def inspect(source):
        with zipfile.ZipFile(source) as archive:
            for item in archive.infolist():
                name = item.filename.lower()
                if item.is_dir() or not item.file_size or name == "mimetype" or PRINTER.search(name):
                    continue
                if EMBEDDED.search(name):
                    inspect(io.BytesIO(archive.read(item)))
                elif not XML_PART.search(name) and not name.endswith(".txt"):
                    # _zip_texts가 글로 다루지 않은 것은 폴더나 개체 이름에 관계없이 알린다.
                    kind = mimetypes.guess_type(name)[0] or ""
                    found.add("image" if kind.startswith("image/") or kind == "application/x-msmetafile" else "object")

    if path.suffix.lower() in OFFICE:
        inspect(path)
    elif re.search(rb"data:image/[\w.+-]+;base64,", path.read_bytes()):  # 웹 문서에 글자로 적어 넣은 그림
        found.add("image")
    return sorted(found)


# 워드와 한글의 고르기 목록. 여기 적힌 수는 크기가 아니라 사람이 고를 글이다
CHOICE = re.compile(r"<(?:\w+:)?(?:listItem|listEntry|dropDownList|comboBox)\b[^<>]*>")


def _pivot(text: str, change, number) -> str:
    """피벗이 저장해 둔 자료의 수와 날짜. 가리면 글이 되고, 되돌리면 다시 수와 날짜가 된다.
    가릴 값이 든 가장 작은 값과 큰 값, 묶은 첫 값과 끝 값은 수로만 적을 수 있어 지우고, 엑셀이 열 때 다시 셈하게 한다."""

    def put(m):
        old = unescape(m[4])
        if (new := change(old)) == old:
            return m[0]
        kind = (
            "s"
            if FAKES.search(new)
            else "n"
            if number and isinstance(number(old, None), (int, float))
            else "d"
            if re.fullmatch(r"\d{4}-\d\d-\d\dT[\d:.]+", new)
            else m[2]
        )
        return f"<{m[1]}{kind}{m[3]}{escape(new)}{m[5]}"

    made = re.sub(r'<((?:\w+:)?)([nds])(\b[^<>]*?\bv=")([^"]*)("[^<>]*/>)', put, text)
    edge = re.compile(r' (?:min|max|start|end)(?:Value|Date|Num)="([^"]*)"')

    # 하나라도 가릴 값이면 그 열의 것을 모두 지운다. 묶은 끝 날짜는 가장 늦은 생일의 다음 날이라 해를 알려 준다
    def wipe(m):
        if all(change(v) == v for v in edge.findall(m[0])):
            return m[0]
        return re.sub(r'(<(?:\w+:)?s\b[^<>]*\bv="&[lg]t;)[^"]*', r"\1", edge.sub("", m[0]))

    bare = re.sub(r"<((?:\w+:)?cacheField)\b.*?</\1>", wipe, made, flags=re.S)
    return (
        made
        if bare == made
        else re.sub(
            r"(<(?:\w+:)?pivotCacheDefinition\b)",
            r'\1 refreshOnLoad="1"',
            re.sub(r' refreshOnLoad="[^"]*"', "", bare),
            count=1,
        )
    )


def _pivots(data: bytes) -> list[list[list]]:
    """피벗이 저장해 둔 자료를 표로. 원본 시트를 지운 뒤에도 여기에는 남아 있다."""
    grids, parts = [], xlsx._parts(data)
    value = lambda node: (
        None
        if node.tag.endswith("}m")
        else float(v)
        if node.tag.endswith("}n") and (v := node.get("v"))
        else (node.get("v") or "").replace("T00:00:00", "")
    )
    for name in parts:
        if not (m := re.fullmatch(r"xl/pivotCache/(pivotCacheDefinition\d*\.xml)", name)):
            continue
        fields = xlsx._xml(parts[name]).findall(f"{xlsx.MAIN}cacheFields/{xlsx.MAIN}cacheField")
        shared = [[value(node) for node in field.iterfind(f"{xlsx.MAIN}sharedItems/*")] for field in fields]
        heads = [field.get("name") for field in fields]
        linked = re.search(
            r"pivotCacheRecords\d*\.xml", parts.get(f"xl/pivotCache/_rels/{m[1]}.rels", b"").decode("utf-8")
        )
        records = linked and parts.get(f"xl/pivotCache/{linked[0]}")
        rows = (
            [
                [
                    shared[c][int(node.get("v"))] if node.tag.endswith("}x") else value(node)
                    for c, node in enumerate(row)
                ]
                for row in xlsx._xml(records)
            ]
            if records
            else [*map(list, zip_longest(*shared))]
        )
        grids.append(
            [heads, *([int(v) if isinstance(v, float) and v.is_integer() else v for v in row] for row in rows)]
        )
    return grids


def _zip_texts(data: bytes, change, parts: dict[str, bytes] = {}, final=False, seal="", number=None) -> bytes:
    """문단으로 잡히지 않는 글(미리보기 글, 바탕쪽, 작성자 정보)까지 바꾼다.
    첫 쪽을 찍어 둔 미리보기 그림은 글을 바꾸어도 원래 글이 그대로 보이므로 뺀다. 한글의 미리보기 글은 본문에서 지운 옛 글이 남아 있기도 해서 비운다.
    둘 다 문서를 여는 데는 쓰이지 않고, 한글과 오피스가 저장할 때 다시 만든다. parts는 이미 바꾼 본문이다."""
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as source, zipfile.ZipFile(out, "w") as target:
        blank = {} if final else xlsx.emptied(source)  # AI에게 줄 사본에서만
        for info in source.infolist():
            part = blank.get(info.filename) or parts.get(info.filename) or source.read(info)
            if PREVIEW.fullmatch(info.filename):
                continue
            if EMBEDDED.search(info.filename):  # 차트는 안에 엑셀 파일을 품고 있다
                part = (
                    convert(Path(info.filename), change, number, data=part, final=final, literal=bool(seal))
                    if change
                    else _zip_texts(part, None)
                )
            elif info.filename.startswith("docProps/") and info.filename.endswith(".xml"):
                root = xlsx._xml(part)
                root.clear()
                part = xlsx._bytes(root)
            elif XML_PART.search(info.filename):
                text = part.decode("utf-8")
                # 엑셀 칸의 <v>20315</v>는 글의 차례 번호일 수 있다. 크기나 칸 자리를 적은 속성도 학번과 같은 수일 수
                # 있다.
                kept = (
                    (lambda m: m[0].startswith("<v>") and PLAIN.fullmatch(m[2]))
                    if info.filename.startswith("xl/worksheets/")
                    else (lambda m: PLAIN.fullmatch(m[2]) and not re.match(r"<(?:\w+:)?(?:t|delText|v)\b", m[1]))
                    if info.filename.startswith("word/")
                    else (lambda m: False)
                )  # 워드는 그림의 자리와 크기를 글로 적는다
                new = text
                if change:
                    if info.filename.startswith("xl/pivotCache/"):
                        new = _pivot(new, change, number)
                    new = CHOICE.sub(
                        lambda m: re.sub(
                            r'(\b(?:displayText|value|lastValue|selectedValue|val)=")([^"]*)',
                            lambda v: v[1] + escape(change(unescape(v[2]))),
                            m[0],
                        ),
                        new,
                    )
                    # 학번이 수인 칸과 견주거나 그 칸에서 찾는 "[학번1]"은 따옴표를 떼고 수로 되돌린다.
                    # LEFT(A2,5)="[학번1]"처럼 글과 견주는 것과 이어 붙이는 글은 그대로 둔다
                    if number and info.filename.startswith("xl/worksheets/"):
                        area = r"\$?[A-Z]{1,3}(?:\$?\d+)?"
                        plain = lambda m: m[1] + str(v) if isinstance(v := number(m[2], None), (int, float)) else m[0]
                        beside = re.compile(
                            rf"""((?:^|[(,*+])\s*(?:(?:'[^'"]+'|[\w.]+)!)?{area}(?::{area})?\s*(?:=|<>)\s*|[A-Z]\(\s*(?="[^"]*"\s*,))"({FAKE})\""""
                        )
                        new = re.sub(
                            r"(<f(?:ormula)?\b[^<>]*>)([^<>]+)(?=<)",
                            lambda m: (
                                m[1] + escape(made, quote=False)
                                if (made := beside.sub(plain, old := unescape(m[2]))) != old
                                else m[0]
                            ),
                            new,
                        )
                    # 인쇄용 머리글은 "&10담임 최민재"처럼 크기와 글이 붙어 있어 글만 떼어 바꾼다.
                    new = re.sub(
                        r"(<(?:\w+:)?(?:odd|even|first)(?:Header|Footer)>)([^<>]+)(?=<)",
                        lambda m: (
                            m[1]
                            + escape(
                                "".join(
                                    piece if n % 2 else change(piece)
                                    for n, piece in enumerate(xlsx.CODES.split(unescape(m[2])))
                                ),
                                quote=False,
                            )
                        ),
                        new,
                    )
                    new = re.sub(
                        r"(<[^<>]*>)([^<>]+)(?=<)",
                        lambda m: (
                            m[1] + escape(change(unescape(m[2])), quote=False)
                            if not kept(m) and change(unescape(m[2])) != unescape(m[2])
                            else m[0]
                        ),
                        new,
                    )
                    new = re.sub(
                        r'="([^"<>]*(?:[가-힣@]|\d{4}|%[0-9A-Fa-f]{2})[^"<>]*)"',
                        lambda m: (
                            '="' + escape(change(unescape(m[1]))) + '"'
                            if not PLAIN.fullmatch(m[1]) and change(unescape(m[1])) != unescape(m[1])
                            else m[0]
                        ),
                        new,
                    )
                new = re.sub(r"(<(?:\w+:)?author>)[^<]*(<)", r"\1\2", new) if info.filename.startswith("xl/") else new
                new = re.sub(r'(<(?:\w+:)?person [^>]*displayName=")[^"]*', r"\1", new)
                new = GONE.sub("", new)
                new = re.sub(r"(<opf:meta\b[^>]*>)[^<]*(</opf:meta>)", r"\1\2", new)
                new = re.sub(r"(<opf:title>)[^<]*(<)", r"\1\2", new)
                if seal:
                    new = new.replace(seal, "[")
                part = new.encode("utf-8") if new != text else part
            elif info.filename == "Preview/PrvText.txt":
                part = b""
            elif change and info.filename.lower().endswith(".txt"):
                part = change(_decode(part)).encode("utf-8")
            target.writestr(info, part)
    return out.getvalue()


def _inner(data: bytes) -> tuple[list[str], list[list[list]]]:
    """차트처럼 문서 안에 든 엑셀과 파워포인트의 글과 표."""
    lines, grids = [], []
    with zipfile.ZipFile(io.BytesIO(data)) as file:
        for name in file.namelist():
            if EMBEDDED.search(name):
                more, tables = extract(Path(name), file.read(name))
                lines, grids = lines + more, grids + tables
    return lines, grids


def _hidden(data: bytes, words: list[bytes]) -> bool:
    """글로 바꿀 수 없는 내용물(안에 넣은 한글이나 워드 파일 따위)에 이름이 남았는지."""
    short, sizes, heads = set(), {}, {}
    for word in words:
        if len(word) < 2:
            short.add(word)
        else:
            sizes.setdefault(len(word), set()).add(word)
            heads.setdefault(word[:1], set()).add(word[1])
    # 둘째 바이트는 확인만 한다. 다음 값이 그 자리에서 시작할 수 있다.
    start = re.compile(
        b"|".join(re.escape(first) + b"(?=[" + re.escape(bytes(seconds)) + b"])" for first, seconds in heads.items())
    )

    def scan(part):
        _fits(part)
        try:
            with zipfile.ZipFile(io.BytesIO(part)) as file:
                return any(
                    scan(file.read(name))
                    for name in file.namelist()
                    if not re.search(r"\.(?:png|jpe?g|gif|bmp|emf|wmf)$", name, re.I)
                )
        except zipfile.BadZipFile:
            if any(word in part for word in short):
                return True
            return bool(sizes) and any(
                part[m.start() : m.start() + n] in values for m in start.finditer(part) for n, values in sizes.items()
            )

    return scan(data)


_CODE, _WEB, _CELL = (
    (lambda v: re.sub(r"([\\'\"])", r"\\\1", v)),
    (lambda v: re.sub(r"&amp;(#?\w+;)", r"&\1", re.sub("&lt;(br ?/?)&gt;", r"<\1>", escape(v)))),
    (lambda v: v.replace('"', '""')),
)
QUOTES = {
    **dict.fromkeys(CODE | {".r"}, [_CODE]),
    **dict.fromkeys(WEB, [_WEB, _CODE]),
    **dict.fromkeys((".csv", ".tsv"), [_CELL]),
    # 글 파일마다 값을 문법에 맞게 적는 법
    ".ics": [lambda v: re.sub(r"([\\;,])", r"\\\1", v)],
    ".sql": [lambda v: v.replace("'", "''")],
}
SCRIPT = re.compile(r"(<script\b.*?</script>)", re.I | re.S)


def _written(book: Book, ext: str) -> list[tuple[str, str]]:
    """되돌릴 때 문법에 맞춰 달리 적은 값과 그 가명. 교사에게 준 판을 다시 가릴 때 이 꼴도 찾는다."""
    return [
        (shown, p["fake"])
        for quote in QUOTES.get(ext, [])
        for p in sorted(book._real.values(), key=lambda p: -len(p["real"]))
        if (shown := quote(p["real"])) != p["real"]
    ]


# 칸마다 본다. 쉼표로 이은 옆 칸의 이름을 주소의 끝으로 읽지 않게
CELLS = {".csv": re.compile('"(?:[^"]|"")*"|[^,\r\n]+'), ".tsv": re.compile('"(?:[^"]|"")*"|[^\t\r\n]+')}


def _cell(text: str) -> str:
    """csv 칸에 적힌 값."""
    return text[1:-1].replace('""', '"') if len(text) > 1 and text[0] == text[-1] == '"' else text


def _placing(book: Book, path: Path):
    """AI에게 줄 사본을 만들 때 쓰는 바꾸기."""
    written = _written(book, path.suffix.lower())

    def place(text):
        for shown, fake in written:
            text = text.replace(shown, fake)
        return book.place(text, CELLS.get(path.suffix.lower()))

    return place


def _filling(book: Book, path: Path):
    """AI가 만든 파일에 원래 값을 채우는 바꾸기. 값에 든 따옴표나 쉼표가 코드와 표를 깨지 않게 한다."""
    ext = path.suffix.lower()
    fill = _restorer(book, links=CODE_LINKS if ext in WEB | CODE else FILE_LINKS)
    if ext in WEB:
        return lambda text: "".join(fill(part, _CODE if n % 2 else _WEB) for n, part in enumerate(SCRIPT.split(text)))
    # 미리보기가 답 글처럼 누를 수 있게 그린다. '|'로 붙은 주소를 한 링크로 여는 프로그램도 있어 문서의 규칙도 함께 쓴다
    if ext in (".md", ".markdown"):
        return _rendered(book, fill, SHOWN_LINKS)
    if ext not in (".csv", ".tsv"):
        return lambda text: fill(text, *QUOTES.get(ext, []))
    risky = re.compile('[",\r\n]' if ext == ".csv" else '["\t\r\n]')

    def cell(m):
        inside = m[0][:1] == m[0][-1:] == '"' and len(m[0]) > 1
        value = _cell(m[0])
        new = fill(value)
        return m[0] if new == value else f'"{_CELL(new)}"' if inside or risky.search(new) else new

    def rows(text):
        if not FILE_LINKS.search(text) and not any(risky.search(p["real"]) and p["fake"] in text for p in book.pairs):
            return fill(text)
        return CELLS[ext].sub(cell, text)

    return rows


class _Slot:
    """글이 적힌 자리(요소의 text나 tail)를 글 조각처럼 다룬다."""

    def __init__(self, node, name):
        self.node, self.name = node, name

    text = property(
        lambda self: getattr(self.node, self.name), lambda self, value: setattr(self.node, self.name, value)
    )


def _slots(node) -> list[list]:
    """한글 문단의 글 조각을 줄바꿈과 탭에서 나눈 줄마다."""
    lines = [[]]
    for item in (item for run in node if run.tag.endswith("}run") for item in run):
        if beside(item):
            lines.append([])
        elif item.tag.endswith("}t"):
            lines[-1].append(_Slot(item, "text"))
            for child in item:
                if _MARKS.get(child.tag.rsplit("}", 1)[-1]) in ("\n", "\t"):
                    lines.append([])
                lines[-1].append(_Slot(child, "tail"))
    return lines


def _aside_parts(data: bytes, change) -> dict[str, bytes]:
    """한글 문서의 바탕쪽과 차트를 문단으로 이어 보며 바꾼 조각. python-hwpx의 본문에는 없는 자리다."""
    made = {}
    with zipfile.ZipFile(io.BytesIO(data)) as file:
        for name in file.namelist():
            if CHART.fullmatch(name):
                made[name] = xlsx.reworded(file.read(name), change)
            elif MASTER.fullmatch(name):
                root, touched = xlsx._xml(file.read(name)), False
                for node in paragraphs(root):
                    if xlsx.rewrite(_slots(node), change):
                        touched = True
                        for lines in [child for child in node if child.tag.endswith("}linesegarray")]:
                            node.remove(lines)
                if touched:
                    made[name] = xlsx._bytes(root)
    return made


# 쉼표와 탭으로 칸을 나누거나 줄마다 뜻이 다른 글은 줄을 넘겨 잇지 않는다
APART = {".csv", ".tsv", ".json", *WEB, *CODE}
GATHER = re.compile(
    r"word/(?!styles|fontTable|numbering|webSettings|theme/).+\.xml|(?:ppt|xl)/(?!theme).+\.xml|Contents/(?:section|masterpage)\d+\.xml|Chart/[^/]+\.xml",
    re.I,
)


def gathered(ext: str, data: bytes, strict: bool = False) -> bytes:
    """줄바꿈이나 탭에 갈린 번호를 앞줄에 모은 문서. 없으면 받은 그대로다. strict면 변경 추적 때문에 온전히 가릴 수 없는 번호가 있는 문서를 거절한다."""
    if ext not in OFFICE or not zipfile.is_zipfile(io.BytesIO(data)):
        return data
    made = {}
    with zipfile.ZipFile(io.BytesIO(data)) as file:
        for name in file.namelist():
            if not GATHER.fullmatch(name):
                continue
            part = file.read(name)
            if (
                name.startswith("xl/worksheets/") and b"inlineStr" not in part
            ):  # 글은 거의 다른 조각에 있고, 시트는 크다
                continue
            root, touched = xlsx._xml(part), False
            for node in root.iter("{*}p", "{*}si", "{*}is", "{*}text"):
                if strict and torn.tracked(node, LONG, joined=ext == ".hwpx"):
                    raise EditError(
                        "변경 내용 추적을 켜고 고친 곳에 가리지 못하는 번호가 있습니다. 한글이나 워드의 검토에서 변경 내용을 모두 적용한 뒤 넣어 주세요."
                    )
                if torn.gather(node, LONG):
                    touched = True
                    for lines in node.findall("{*}linesegarray"):  # 옛 글의 줄 배치 기록
                        node.remove(lines)
            if touched:
                made[name] = xlsx._bytes(root)
        if not made:
            return data
        out = io.BytesIO()
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as target:
            for info in file.infolist():
                target.writestr(info, made.get(info.filename) or file.read(info))
    return out.getvalue()


def convert(
    source: Path, change, number=None, data: bytes | None = None, final: bool = False, literal: bool = False
) -> bytes:
    """모양을 지키며 글만 change로 바꾼 파일 내용을 만든다. final은 교사가 받을 문서인지다.
    그때만 한글에서 열리는지까지 살피며 저장한다. 긴 문서에서 십몇 초가 드는 일이라, AI에게 줄 사본은 바꾼 본문만 갈아 끼운다."""
    data = source.read_bytes() if data is None else data
    ext, plain = _kind(source.suffix.lower(), data), change
    data = gathered(ext, data, strict=not final)

    # 같은 칸을 견주고 바꾸고 나머지 글에서 또 보느라 여러 번 부른다. 주소는 바꿀 때마다 되돌릴 자리를 적으므로
    # (Book._address) 부른 차례대로 다시 바꾼다
    once = lru_cache(maxsize=None)(plain)

    def change(text):  # 맥에서 온 문서에는 자모로 풀린 이름이 있다. 모아서 견주고, 바꿀 것이 없으면 적힌 대로 둔다
        whole = compose(text)
        made = (plain if "%" in whole else once)(whole)
        return text if made == whole else made

    if ext == ".json":
        value = _json(_decode(data))
        made = _walk(value, change, number)
        return data if final and made == value else json.dumps(made, ensure_ascii=False, indent=1).encode("utf-8")
    if ext not in OFFICE:
        text = _decode(data, ext)
        made = change(text if ext in APART else torn.plain(text, LONG))
        if final and made == text:
            return data
        if ext in WEB:  # utf-8로 쓰므로 머리에 적힌 euc-kr도 바꾼다. 두면 브라우저가 글자를 깨뜨린다
            made = CHARSET.sub(r"\1utf-8", made)
        return made.encode("utf-8")
    # 문단과 칸을 먼저 바꾼 뒤 XML의 나머지 글도 바꾼다. [표기1] 자체가 원문일 수
    # 있으므로 먼저 바꾼 대괄호는 두 번째 치환이 끝날 때까지 구분해 둔다.
    xml_change, seal = change, uuid4().hex if literal else ""
    if literal:

        def change(text):
            made = xml_change(text)
            return made.replace("[", seal) if made != text else text

    out = io.BytesIO()
    if ext == ".hwpx":
        document = HwpxDocument.open(io.BytesIO(data))
        known = None
        for node in _nodes(document).values():
            text = own_text(node)
            new = change(text)
            if new == text:
                continue
            known = _wrappers(document) if known is None else known
            if _piecewise(node, change, new):  # 서식이나 변경 추적으로 나뉜 이름이 옆 조각에 섞이지 않는다
                _wrapper(document, node, known).section.mark_dirty()
                continue
            try:
                _replace(_wrapper(document, node, known), new)
                if own_text(node) != new:
                    raise EditError("글이 다르게 들어갔습니다.")
            except EditError:
                _flatten(node, new)
                if own_text(node) != new:
                    raise EditError("문서의 글을 바꾸지 못해 멈췄습니다.")
        if not final:
            parts = {s.part_name: s.to_bytes() for s in document.sections} if known else {}
            return _zip_texts(data, xml_change, parts | _aside_parts(data, change), seal=seal)
        document.save(out)
        made = out.getvalue()
        return _zip_texts(made, xml_change, _aside_parts(made, change), final=final, seal=seal, number=number)
    elif ext == ".xlsx":
        data = xlsx.plain(data)  # AI가 짠 코드도 openpyxl로 연다
        # 시트 이름에는 대괄호를 쓸 수 없어 〔번호1〕로 적는다.
        titles = {
            t: new
            for t in load_workbook(io.BytesIO(data), read_only=True).sheetnames
            if (new := xml_change(t.replace("〔", "[").replace("〕", "]")).replace("[", "〔").replace("]", "〕")) != t
        }
        data = xlsx.rename(data, titles) if titles else data
        edits: dict[str, dict] = {}
        for sheet in load_workbook(io.BytesIO(xlsx.bare(data))):
            for cell in list(sheet._cells.values()) if hasattr(sheet, "_cells") else ():
                value, new = cell.value, None
                if isinstance(value, float) and value.is_integer():
                    value = int(value)
                if isinstance(value, (int, float)) and not isinstance(value, bool):
                    new = change(str(value))
                    # 글 서식을 입힌 수. 아래의 글과 헷갈리지 않게 한다
                    if cell.number_format == AS_TEXT and new != str(value):
                        new = xlsx.Constant(new, "s", "0")
                elif (
                    isinstance(value, str)
                    and not final
                    and not literal
                    and NUMBER.fullmatch(value)
                    and change(value) != value
                ):
                    # 글로 적힌 학번이다. 글 서식을 입혀 두면 되돌릴 때 수로 바꾸지 않는다
                    new = xlsx.Constant(change(value), "s", AS_TEXT)
                elif (
                    isinstance(value, str)
                    and number
                    and cell.number_format != AS_TEXT
                    and value[:1] != "="
                    and change(value) != value
                ):
                    new = number(value, value)
                    # 날짜 칸이던 것은 글이 아니라 날짜로 되돌린다
                    if is_date_format(cell.number_format) and re.fullmatch(r"\d{4}-\d\d-\d\d", shown := change(value)):
                        try:
                            new = to_excel(date.fromisoformat(shown), sheet.parent.epoch)
                        except ValueError:  # 2월 30일처럼 없는 날짜는 글로 둔다
                            pass
                elif hasattr(value, "isoformat") and change(day(value)) != day(value):
                    new = change(day(value))
                if new is not None and str(getattr(new, "value", new)) != str(value):
                    edits.setdefault(sheet.title, {})[cell.coordinate] = new
        out.write(xlsx.reword(xlsx.patch(data, edits, lambda value: change(value) != value, spill=True), change))
    elif ext == ".pptx":
        deck = Presentation(io.BytesIO(data))
        for slide in deck.slides:
            for paragraph in slides.paragraphs(slide):
                xlsx.rewrite(slides.lines(paragraph), change)
        deck.save(out)
        out = io.BytesIO(xlsx.reword(out.getvalue(), change))
    elif ext == ".docx":
        out.write(docx.change(data, change))
    return _zip_texts(out.getvalue(), xml_change, final=final, seal=seal, number=number)


def _piecewise(node, change, text: str) -> bool:
    """글 조각마다 바꾼 것이 문단을 통째로 바꾼 것과 같으면 그렇게 넣는다. 이름이 조각에 걸쳤으면 그대로 두고 False를 돌려준다."""
    slots = [
        slot
        for run in node
        if run.tag.endswith("}run")
        for t in run
        if t.tag.endswith("}t")
        for slot in ((t, "text"), *((child, "tail") for child in t))
    ]
    was = [getattr(*slot) for slot in slots]
    if sum(map(bool, was)) < 2:
        return False
    for slot, piece in zip(slots, was):
        setattr(*slot, change(piece) if piece else piece)
    if own_text(node) != text:
        for slot, piece in zip(slots, was):
            setattr(*slot, piece)
        return False
    for lines in [child for child in node if child.tag.endswith("}linesegarray")]:
        node.remove(lines)
    return True


def _flatten(node, text: str) -> None:
    """모양을 지킬 수 없는 문단. 첫 글 조각에 모두 넣는다."""
    pieces = [t for run in node if run.tag.endswith("}run") for t in run if t.tag.endswith("}t")]
    for piece in pieces:
        for child in list(piece):
            piece.remove(child)
        piece.text = ""
    if not pieces:
        raise EditError("가릴 수 없는 글이 있습니다.")
    # 새 글에 든 탭과 줄바꿈은 아래에서 다시 넣는다
    for mark in [child for run in node if run.tag.endswith("}run") for child in run if beside(child)]:
        mark.getparent().remove(mark)
    for lines in [child for child in node if child.tag.endswith("}linesegarray")]:  # 옛 글의 줄 배치 기록
        node.remove(lines)
    for part in re.split("([\n\t])", text):
        if part in ("\n", "\t"):
            pieces[0].append(pieces[0].makeelement(pieces[0].tag[:-1] + ("lineBreak" if part == "\n" else "tab"), {}))
        elif len(pieces[0]):
            pieces[0][-1].tail = part
        else:
            pieces[0].text = part


# ── 앱이 부르는 명령 ─────────────────────────────────────────────────────────


def _write(target: Path, data: bytes) -> None:
    target.parent.mkdir(parents=True, exist_ok=True)
    with open(target, "xb") as file:
        file.write(data)


def send(
    book_path: str,
    protect: bool,
    texts: dict[str, str],
    files: list[dict],
    placed: list[str] = (),
    hide: list[str] = (),
    known: list[str] = (),
    free: list[str] = (),
    since: int | None = None,
    roster: str = "",
    rescan: bool = False,
    hints: dict | None = None,
) -> dict:
    """도중에 막히면 이미 만든 사본을 치운다. known은 이 글이 거쳐 온 다른 대화의 이름표, free는 교사가 가리지 말라고 한 말이다.
    교사가 확인 창에서 본 이름표를 그대로 이어 쓸 때, since는 그 창을 열기 전에 이름표에 있던 짝의 수다.
    roster는 교사가 등록해 둔 학생 명단이다. rescan이면 명단이 바뀐 뒤 처음 보내는 것이라 먼저 놓아 둔 자료도 명단으로 다시 살핀다."""
    made: list[Path] = []
    try:
        return _send(
            book_path,
            protect,
            texts,
            files,
            made,
            placed,
            hide,
            [Book.other(path) for path in known],
            free,
            since,
            roster=roster,
            rescan=rescan,
            hints=hints,
        )
    except BaseException:
        for path in made:
            path.unlink(missing_ok=True)
        raise


def preview(
    book_path: str,
    protect: bool,
    texts: dict[str, str],
    files: list[dict],
    hide: list[str] = (),
    known: list[str] = (),
    free: list[str] = (),
    keep: str = "",
    roster: str = "",
    hints: dict | None = None,
) -> dict:
    """보내기 전에 교사에게 보일 것을 만든다. send와 같은 일을 임시 자리에서 하고 치우므로, 이름표와 AI 폴더는 그대로다.
    돌려주는 pairs는 이번에 새로 가릴 것(실제 값이 들어 있으니 화면에만 쓴다). keep에는 이때 만든 이름표를 남긴다.
    교사가 보내라고 하면 앱이 그 이름표를 그대로 이어 쓰므로, 보낼 때 달리 찾아 창과 어긋나는 일이 없다."""
    import shutil
    import tempfile

    with tempfile.TemporaryDirectory(dir=Path(book_path).parent, prefix=".점검-") as room:
        book = Path(room) / "이름표.json"
        if Path(book_path).exists():
            shutil.copyfile(book_path, book)
        staged = []
        for n, file in enumerate(files):
            (Path(room) / str(n)).mkdir()
            staged.append({**file, "folder": str(Path(room) / str(n))})
        out = _send(
            str(book),
            protect,
            texts,
            staged,
            [],
            [],
            hide,
            [Book.other(path) for path in known],
            free,
            ask_local=False,
            roster=roster,
            hints=hints,
        )
        if keep and book.exists():
            shutil.copyfile(book, keep)
        return out


def _left(book: Book, copy: Path, lines: list[str], grids: list[list[list]], called: bool = False) -> bool:
    """가린 사본에 이름표가 아는 값이 남았는지. 글, 표의 칸, 글로 바꿀 수 없는 내용물까지 본다."""
    real = [
        p["real"].encode(code)
        for p in book._real.values()
        if p["kind"] in PERSON and not p.get("given") and len(p["real"]) > 2 and re.fullmatch("[가-힣]+", p["real"])
        for code in ("utf-8", "utf-16-le", "cp949")
    ]
    data = copy.read_bytes()
    ext = _kind(copy.suffix.lower(), data)
    if ext not in OFFICE and ext != ".json":
        text = _decode(data, ext)
        if any(shown in text for shown, _ in _written(book, ext)):
            return True
        lines = [text]  # 가릴 때처럼 줄을 넘는 말도 함께 본다
    # 한 글자로 부른 이름은 줄마다 정해, 칸마다 바꾼 사본을 한 덩이로 읽으면 다르게 볼 수 있다. 그것으로 멈추지는 않는다
    # csv는 줄로 바꾸고 줄이 바뀌는 칸만 칸으로 바꾼다
    hide = lambda text, called=called: book.mask(text, called=called)
    return (
        any(hide(line) != line for line in lines)
        or any(
            hide(v, called and (ext not in CELLS or "\n" in v)) != v
            for grid in grids
            for row in grid
            for v in row
            if isinstance(v, str)
        )
        or any(map(book.holds, _numbers(copy, grids)))
        or _hidden(data, real)
    )


def remains(book: Book, copy: Path, lines: list[str], grids: list[list[list]]) -> bool:
    """사본에 가릴 것이 남았는지. 문단이 서식 조각으로 나뉜 문서는 조각마다 바꿔, 이어 읽으면 이름인 한 글자를 더 바꾸지 못하기도
    한다. 그런 문서는 다시 가려서 달라질 때만 남았다고 본다."""
    if not _left(book, copy, lines, grids, called=True):
        return False
    if copy.suffix.lower() not in OFFICE - {".xlsx"} or _left(book, copy, lines, grids):
        return True
    return extract(copy, convert(copy, _placing(book, copy))) != (lines, grids)


def _numbers(path: Path, grids: list[list[list]]):
    """숫자 칸과 JSON의 숫자 값. 87.5와 87.50처럼 적힌 글자가 다르면 따로 준다."""
    values = [v for grid in grids for row in grid for v in row]
    if path.suffix.lower() == ".json" and _kind(".json", data := path.read_bytes()) == ".json":

        def leaves(value):
            for v in value.values() if isinstance(value, dict) else value if isinstance(value, list) else ():
                yield from leaves(v)
            yield value

        values = leaves(_json(_decode(data)))
    found = (
        int(v) if isinstance(v, float) and v.is_integer() else v
        for v in values
        if isinstance(v, (int, float)) and not isinstance(v, bool)
    )
    return {str(v): v for v in found}.values()


def _numeric(book: Book, path: Path, grids: list[list[list]]) -> None:
    """가릴 수가 숫자 칸에 있으면 그 수 전체를 짝 하나로 둔다. 수의 일부만 바꾸면 되돌릴 때 숫자가 글이 된다."""
    called = set()  # 전화 머리글의 열과, 그 오른쪽으로 빈(합친) 머리 칸의 열에 적힌 수
    for grid in grids:
        columns = {
            n
            for row in grid
            for c, v in enumerate(row)
            if isinstance(v, str) and len(v) < 30 and HEADS["전화"].search(v)
            for n in range(c, next((n for n in range(c + 1, len(row)) if row[n] not in (None, "")), len(row)))
        }
        called |= {
            str(int(row[n]))
            for row in grid
            for n in columns
            if n < len(row) and isinstance(row[n], (int, float)) and row[n] == row[n] // 1
        }
    # 엑셀은 붙여 적은 주민번호를 수로 두고 앞의 0을 뺀다. 숫자 칸은 글이 아니라 _find_shapes가 보지 못한다
    for value in _numbers(path, grids):
        if len(real := str(value)) > 11 and _born(real.zfill(13)):
            book.add(real, "주민번호", number=True)
        elif PHONE.match(real) and real in called:
            book.add(real, "전화", number=True)
    # 짧은 수를 품은 긴 수는 뒤에 본다
    for value in filter(book.holds, sorted(_numbers(path, grids), key=lambda v: len(str(v)))):
        book.add(str(value), "번호")
        if pair := book._real.get(str(value)):
            pair["number"] = True


def _shown(lines: list[str], grids: list[list[list]]) -> str:
    """교사에게 보여 줄 보낸 내용. 숫자 칸은 글에 없으므로 그 줄을 덧붙인다."""
    rows = [
        " | ".join(str(v) for v in row if v not in (None, ""))
        for grid in grids
        for row in grid
        if any(isinstance(v, (int, float)) for v in row)
    ]
    return "\n".join(line for line in [*lines, *rows] if line.strip())


def _delicate(book: Book, lines: list[str]) -> bool:
    """누군가의 상담, 학교폭력, 건강 이야기인지. '진로진학상담부'나 규정의 '학교폭력'처럼 사람 없이 나온 말로는 알리지 않는다."""
    return any(
        SENSITIVE.search(line)
        and re.search(
            r"\[(?:학생|보호자|학번)(?:이름|자리)?\d+\]|\d반\s*\d{1,2}번",
            book.mask("\n".join(lines[max(0, n - 3) : n + 4])),
        )
        for n, line in enumerate(lines)
    )


def choices(book, hide, free, others, listed):
    # 교사가 가리지 말라고 한 말. 이미 가명으로 보낸 말, 다른 대화가 개인정보로 아는 말, 가리라고도 한 말은 풀지 않는다.
    hidden, kept = {re.sub(r"[ \u00a0]", "", word) for word in hide}, {*book.keep}
    # 이름을 보고 눌러 이 일에서 푼 것(가린 말)은 다른 대화가 자동으로 알아도 그대로 둔다. 메인 대화가 시킨 일은 메인이
    # 늘 그 이름을 안다
    opened = {p["real"] for p in book.pairs} & {*book.keep}
    known = lambda w: w not in opened and any(w in other._real or w in other._spots for other in others)
    refused = [
        w
        for w in dict.fromkeys(word.strip() for word in free)
        if w
        and (w in listed or w in book._real or w in book._spots or re.sub(r"[ \u00a0]", "", w) in hidden or known(w))
    ]
    # 가리라고 한 말이 이긴다
    book.keep = [
        w
        for w in dict.fromkeys([*book.keep, *(w for w in (word.strip() for word in free) if w and w not in refused)])
        if re.sub(r"[ \u00a0]", "", w) not in hidden
    ]
    # 이 말을 전한 대화가 개인정보로 아는 말은 여기서 풀어 두었어도 가린다
    book.keep = [w for w in book.keep if w not in listed and not known(w)]
    if opened - {*book.keep}:  # 푼 뒤에 다시 가리라고 했다. 쓰던 표시로 가린다
        book._make()
    if kept - {*book.keep}:  # 풀린 동안 읽은 글에서는 그 이름의 다른 꼴(지훈이, 지훈에게)을 찾지 않았다. 다시 살핀다
        book.read = []
    return refused


def _spaced(name: str) -> str:
    """파일 이름을 찾는 규칙. 밑줄과 빈칸은 같게 본다(mask_name)."""
    return "".join("[ _]" if c in " _" else re.escape(c) for c in name)


def mask_name(book: Book, name: str) -> str:
    """파일 이름을 가린다. 사본의 이름을 지을 때도, 보내기 전에 남은 것이 있는지 볼 때도 이것만 쓴다.

    찾을 때 읽은, 확장자를 뗀 이름으로 먼저 가리고 온 이름으로 한 번 더 본다. 말에 적힌 같은 이름은 놓은 사본을 따른다."""
    stem, ext = parted(name)
    named = book.named
    book.place_files([name])  # 이 이름의 끝을 앞서 놓은 짧은 이름으로 보지 않게 한다
    try:
        made = book.mask_file(book.addressed(book.mask_file(book.addressed(stem)) + ext))
    finally:
        book.named, book._files = named, None
    return made if made.endswith(ext) else made + ext


def _signed(texts, tables, words) -> set[str]:
    """words 가운데 이름표("성명: 한결") 뒤나 표의 이름 칸에 있는 말. 자료 이름의 "한결"은 이름이 아니라고 했어도 여기서는 사람이다."""
    words, plain = {*words}, lambda value: re.sub(r"\s|\(.*?\)|[*※:：]+$", "", str(value if value is not None else ""))
    head = lambda title: _person_head(title) or NAME_COLUMN.search(title) and not THING.search(title)
    found = {m[1] for text in texts for line in text.split("\n") for m in LABEL.finditer(line)} if words else set()
    for grid in tables if words else ():
        for r, row in enumerate(grid):
            for c, cell in enumerate(row):
                inside = words & {*map(plain, re.split(r"[,，、/·\n]", str(cell if cell is not None else "")))}
                if inside and (
                    c and head(plain(row[c - 1])) or any(c < len(above) and head(plain(above[c])) for above in grid[:r])
                ):
                    found |= inside
    return found & words


def _everywhere(path: Path) -> str:
    """글맵시, 수식, 덧말, 개체 이름처럼 extract가 읽지 않는 자리까지 문서의 XML에 적힌 한글. 명단의 이름과만 견준다. 크기나 자리와 가를 수 없는 수는 뺀다."""
    if path.suffix.lower() not in OFFICE:
        return ""
    with zipfile.ZipFile(path) as file:
        pieces = {
            piece
            for name in file.namelist()
            if XML_PART.search(name)
            for piece in re.split('[<>"]', file.read(name).decode("utf-8"))
        }
    found = {_decoded(unescape(piece)) for piece in pieces if re.search("[가-힣]|&#|%[C-F]", piece, re.I)}
    return re.sub(r"\d", " ", compose("\n".join(sorted(found))))


def _discover(
    book,
    texts,
    hints,
    files,
    contents,
    hide,
    free,
    others,
    roster,
    listed_words=(),
    placed=(),
    rescan=False,
    marked=False,
    relisted=False,
    titles=(),
):
    had = len(book.pairs)
    everything = [
        *texts,
        *(parted(f["name"])[0].replace("_", " ") for f in files),
        *(t for c in contents for t in c[0]),
    ]
    tables = [grid for c in contents for grid in c[1]]
    whole = "\n".join([*everything, *(str(v) for grid in tables for row in grid for v in row)])
    if "%" in whole:  # 주소에만 적힌 이름도 명단과 견준다
        whole += "\n" + "\n".join(_decoded(m[0]) for m in PERCENT.finditer(whole) if "%" in m[0])
    book.taken = re.sub(r"[ \u00a0]", "", whole)
    book.note(whole, not marked)
    titles = [word.strip() for word in titles if word not in free]
    signed = _signed(everything, tables, titles)
    refused = choices(book, hide, [*free, *(w for w in titles if w not in signed)], others, {*listed_words, *signed})
    # 교사가 직접 알려 준 말. 이름만 부른 말도 같은 사람으로 잇게 찾기 전에 넣고, 교사와 보호자인지는 적힌 자리에서 본다
    for word in hide:
        roles = [
            _whose(whole[max(0, m.start() - 10) : m.start()], whole[m.end() : m.end() + 10])
            for m in re.finditer(re.escape(word.strip()), whole)
        ]
        book.add(word, "이름", next((role for role in roles if role != "학생"), "학생"), explicit=True)
    for other in others:
        book.learn(other, whole, False)
    import roster as listed

    people, words = listed.load(roster)
    # 푼 사람을 이름만 부른 말. 다른 대화가 알아도 함께 푼다
    owned = lambda one, p: (
        p.get("given") and one._fake.get(p["fake"].replace("이름", "", 1), {}).get("real") in book.keep
    )
    hidden = {
        *(w for one in (book, *others) for w, p in one._real.items() if not owned(one, p)),
        *words,
        *listed_words,
        *(p["name"] for p in people),
    } - {*book.keep}
    hidden |= {w[_surname(w) :] for w in hidden}
    book.short = {
        w[_surname(w) :] for w in book.keep if re.fullmatch("[가-힣]{3,4}", w) and 0 < _surname(w) < len(w) - 1
    } - hidden
    # 찾기는 펼친 글에서 한다. 찾은 값만 이름표에 더하고, 바꿀 자리는 원문에서 다시 찾는다.
    if marked:

        def expand(value):
            return book._back(value, literal=True, asis=True) if isinstance(value, str) else value

        everything = list(map(expand, everything))
        tables = [[[expand(v) for v in row] for row in grid] for grid in tables]
    # 교사의 말과 제목, 파일은 따로 읽는다. 이미 살핀 글에서는 새 이름을 찾지 않는다.
    said = [text for text, hint in zip(everything, hints) if hint == "seen"]
    seen = not files and len(said) == len(texts)
    if seen:
        names = ner.Names([whole] if roster else [""])
    else:
        fresh = ["" if hint == "seen" else text for text, hint in zip(everything, hints)] + everything[len(texts) :]
        sources = [{"typed": "말", "title": "말: 제목"}.get(hint, "앱") for hint in hints]
        sources.extend(range(len(files)))
        sources.extend(n for n, c in enumerate(contents) for _ in c[0])
        names = find(book, fresh, tables, (sources, [n for n, c in enumerate(contents) for _ in c[1]]))
    known_by = names
    if said:
        # 명단을 넣거나 바꾼 뒤 처음 보낸다. 앞에서 놓친 명단의 이름이 지난 글에 남아 있어, 이번 한 번은 모델이 읽고
        # 찾는다
        if relisted:
            known_by = copy(names)
            known_by.recall(*said, look=True)
        names.recall(*said)
        book.link_given(names)
        for text in said:
            _find_shapes(book, text, False)  # 도구가 돌려준 단 너비 등을 학번으로 보지 않는다
    old, known = "", [book, *others]
    if roster:  # 등록해 둔 학생은 자동으로 찾지 못했어도 가린다
        if rescan:
            old = "\n".join(
                str(t)
                for path in map(Path, placed)
                for c in [extract(path)]
                for t in (parted(path.name)[0], *c[0], *(v for grid in c[1] for row in grid for v in row))
            )
        old = "\n".join([old, *(_everywhere(Path(f["path"])) for f in files)])
        known.append(listed.apply(book, known_by, roster, whole, tables, old))
    for other in others:  # 다른 대화가 아는 짧은 이름. 학교 안 AI에 묻기 전에 배워야 그 글에도 가려져 간다
        book.learn(other, whole, True)
    # 명단이나 다른 대화에서 뒤늦게 얻은 이름도 사본을 만들기 전에 같은 순서로 찾는다.
    if seen or len(book.pairs) > had:
        _find_variants(book, everything)
    short = {
        p["real"]: p for p in book._real.values() if p["kind"] in PERSON and (p.get("given") or len(p["real"]) == 2)
    }
    for word, near in joined(book, names, short.keys()).items():
        short[word]["joined"] = short[word].get("joined", []) + near
        book._found = None
    called.find(book, names, said, others, [p["name"] for p in people], titles=titles)
    _find_numbers(book, everything, tables)  # 이어받은 이름 옆의 학번도 학교 안 AI에 묻기 전에 가린다
    return everything, names, refused, known


def underline(book, text, hide, free, others, roster):
    """보낼 때와 같은 순서로 사본에서 바꾸며 원문의 UTF-16 경계를 따라간다."""
    had = len(book.pairs)
    _discover(book, [text], ["typed"], [], [], hide, free, others, roster)
    book.align([], had)
    edges, changes, spans = [0], [], []
    for char in text:
        edges.append(edges[-1] + (2 if ord(char) > 0xFFFF else 1))
    guarded = book.guard(text, changes)
    for start, end, size in reversed(changes):
        spans.append([edges[start], edges[end], None])
        edges[start:end] = [edges[start]] * size  # 새 표기 안쪽은 mask가 건너뛴다.
    book.mask_words(guarded, (edges, spans))
    return sorted(spans)


def _send(
    book_path: str,
    protect: bool,
    texts: dict[str, str],
    files: list[dict],
    made: list[Path],
    placed: list[str],
    hide: list[str],
    others: list[Book],
    free: list[str] = (),
    since: int | None = None,
    ask_local: bool = True,
    roster: str = "",
    rescan: bool = False,
    listed_words=(),
    marked: bool = False,
    hints: dict | None = None,
    titles: list[str] = (),
) -> dict:
    """AI에게 보낼 글과 파일 사본을 만든다. files는 {path, name, folder}, placed는 AI 폴더에 이미 있는 파일.
    marked면 내준 표기는 그대로 둔다."""
    # 교사가 보호를 끈 일은 찾지도 바꾸지도 않고 그대로 보낸다. 읽지 못하는 파일도 막지 않는다. 먼저 놓은 사본도
    # 건드리지 않는다
    if not protect:
        sent, parts = [], [text.split("\n") for text in texts.values()]
        for file in files:
            source, target, n = Path(file["path"]), Path(file["folder"]) / file["name"], 2
            while target.exists():  # AI가 고친 다른 문서가 이 이름을 쓰고 있다
                stem, ext = parted(file["name"])
                target, n = target.with_name(f"{stem} ({n}){ext}"), n + 1
            _write(target, data := source.read_bytes())
            made.append(target)
            try:
                content = extract(source)
                if source.suffix.lower() == ".xlsx" and (read := xlsx.plain(data)) is not data:
                    target.write_bytes(read)  # AI가 짠 코드도 openpyxl로 연다
            except Exception:
                sent.append({"name": target.name, "text": "(글로 읽지 못해 원본 그대로 놓은 파일입니다.)"})
                continue
            sent.append({"name": target.name, "text": _shown(*content)})
            if not file.get("form"):  # 학교 양식은 모든 일에 놓으므로 민감하다고 알리지 않는다
                parts += [
                    [file["name"], *content[0]],
                    [" | ".join(str(v) for v in row if v not in (None, "")) for grid in content[1] for row in grid],
                ]
        return {
            "texts": texts,
            "files": sent,
            "count": {},
            "sensitive": any(SENSITIVE.search(line) for part in parts for line in part),
            "local": "",
        }
    for file in files:
        if not readable(Path(file["path"])):
            raise EditError(
                f"아직 읽지 못하는 형식이라 보내지 않았습니다: {file['name']}. 한글 문서는 hwpx로 저장해 주세요."
            )
    # 붙여 넣은 웹쪽의 원본, 도구가 돌려준 설정 파일은 한글이 \\uXXXX로 적혀 있을 수 있다
    texts = {k: _unescape(v) for k, v in texts.items()}
    contents = [extract(Path(f["path"])) for f in files]
    # 학교 양식은 모든 일에 놓으므로, 학교폭력 양식이 있다고 일마다 민감하다고 알리지 않는다.
    parts = [text.split("\n") for text in texts.values()] + [
        part
        for f, c in zip(files, contents)
        if not f.get("form")
        for part in (
            [f["name"], *c[0]],
            [" | ".join(str(v) for v in row if v not in (None, "")) for grid in c[1] for row in grid],
        )
    ]
    book = Book(book_path)
    # 이미 있던 짝의 가명은 AI가 받았을 수 있어 바꾸지 않는다. since는 놓인 사본을 다시 가릴 범위만 정한다
    had = len(book.pairs)
    before = had if since is None else min(since, had)
    hints = hints or {}
    roles = [hints.get(k) for k in texts]
    # 에이전트는 말마다 지난 대화와 도구 설명을 통째로 다시 보낸다. 이 범위에서 이미 읽은 글은 다시 읽지 않는다.
    # 느려지기만 하는 것이 아니라, 옆의 글이 달라졌다고 지난 글의 낱말을 뒤늦게 이름으로 보면 이미 나간 말이 되어 대화가
    # 끊긴다.
    # marked면 표기를 펼쳐 읽으므로 같은 글자라도 다른 글이다.
    choices(book, hide, free, others, listed_words)  # 다시 가리는 말이 있으면 이미 살핀 글을 잊으므로 먼저 부른다
    marks, had_read = [_mark(("표기\n" if marked else "") + v) for v in texts.values()], set(book.read)
    known_roles = ["seen" if mark in had_read else role for mark, role in zip(marks, roles)]
    # 이 명단으로 지난 글까지 견주었다는 표시
    listing = roster and _mark("명단\n" + sha256(Path(roster).read_bytes()).hexdigest())
    relisted = (
        bool(listing)
        and listing not in had_read
        and "seen" in known_roles
        and (bool(files) or {*known_roles} != {"seen"})
    )
    everything, names, refused, books = _discover(
        book,
        texts.values(),
        known_roles,
        files,
        contents,
        hide,
        free,
        others,
        roster,
        listed_words,
        placed,
        rescan,
        marked,
        relisted,
        titles,
    )
    known = len(book.pairs)
    given = [c for f, c in zip(files, contents) if not f.get("form")]
    fresh = [v for v, hint in zip(texts.values(), known_roles) if hint != "seen"]
    book.read = list(
        dict.fromkeys(
            [*book.read, *(mark for mark, hint in zip(marks, known_roles) if hint != "seen"), *[listing] * relisted]
        )
    )[-20000:]
    local = (
        ""
        if not ask_local or not (fresh or given)
        else more(
            book,
            [
                *fresh,
                *(parted(f["name"])[0].replace("_", " ") for f in files if not f.get("form")),
                *(t for c in given for t in c[0]),
            ],
            [grid for c in given for grid in c[1]],
        )
    )
    if len(book.pairs) > known:
        _find_variants(book, everything)
        # 학교 안 AI가 더 찾은 이름 옆의 학번
        _find_numbers(book, everything, [grid for c in contents for grid in c[1]])
    for file, content in zip(files, contents):
        _numeric(book, Path(file["path"]), content[1])
    book.align(
        [" | ".join(str(v) for v in row if v not in (None, "")) for c in contents for grid in c[1] for row in grid], had
    )
    # 학생 없이 "학부모 상담주간 안내"라고만 쓴 말로는 알리지 않는다. 말에 딸려 온 이미 살핀 글(앞 대화 등)로는 말마다 다시 알리지 않는다. 모두
    # seen이면 도구가 읽어 준 글이고 지금 나가므로 알린다
    sensitive = any(
        _delicate(book, part)
        for part, hint in zip(parts, [*([] if set(roles) == {"seen"} else known_roles), *[""] * len(parts)])
        if hint != "seen"
    )
    # 원래 적힌 표기를 바꿔 둔 짝은 새로 안 개인정보가 아니다
    new = [p for p in book.pairs[before:] if not p.get("literal") and p["kind"] != "조각"]
    count: dict[str, int] = {}
    for p in (p for p in new if not p.get("given")):
        count[p["kind"]] = count.get(p["kind"], 0) + 1
    # 글 파일은 줄마다 다른 자료다
    questions = (
        [
            *_questions(book, names, {parted(f["name"])[0].replace("_", " ") for f in files}),
            *_split(
                books,
                book.keep,
                [
                    (f["name"], sha256(Path(f["path"]).read_bytes()).hexdigest()[:12], c)
                    for f, c in zip(files, contents)
                    if Path(f["path"]).suffix.lower() in (".hwpx", ".xlsx")
                ],
            ),
        ]
        if files and not ask_local
        else []
    )
    historic = (
        _historic(book, [p for p in new if not p.get("given")], names, books[1:]) if files and not ask_local else []
    )
    guard = (lambda text: text) if marked else book.guard
    # 사본의 이름을 모두 먼저 정한다. 먼저 놓는 자료에 적힌 뒤 자료의 이름도 같게 가려야 한다
    sent, targets, names = [], [], set()
    book.place_files(decided := [mask_name(book, guard(file["name"])) for file in files])
    for file, name in zip(files, decided):
        # '솔_사진.txt'와 '솔 사진.txt'는 말에서 같은 이름이라 한쪽에서 가린 자리는 함께 가린다
        stem, ext = parted(mask_name(book, name))
        name, n = stem + ext, 2
        while (file["folder"], name.lower()) in names or (Path(file["folder"]) / name).exists():
            name, n = f"{stem} ({n}){ext}", n + 1
        names.add((file["folder"], name.lower()))
        targets.append(Path(file["folder"]) / name)
    renamed = {path: mask_name(book, path.name) for path in map(Path, placed if new or rescan else ())}
    book.place_files([*(target.name for target in targets), *renamed.values()])
    for file, content, target in zip(files, contents, targets):
        source, name = Path(file["path"]), target.name
        if not marked and any(guard(line) != line for line in content[0]):
            source = Path(book_path).with_name(f".{os.getpid()}{parted(name)[1]}")
            source.write_bytes(convert(Path(file["path"]), book.guard, literal=True))
        try:
            _write(target, convert(source, _placing(book, target)))
        finally:
            if source != Path(file["path"]):
                source.unlink()
        made.append(target)
        lines, grids = extract(target)
        if _left(book, target, lines, grids, called=True):  # 글 조각마다 바꾸어 칸이나 줄로 모아야 보이는 이름
            target.write_bytes(convert(target, _placing(book, target)))
            lines, grids = extract(target)
        if _left(book, target, lines, grids):
            raise EditError(f"가리지 못한 내용이 남아 보내지 않았습니다: {file['name']}")
        sent.append({"name": name, "text": _shown(lines, grids)})
    moved = {}
    # 이번에 새로 알게 된 이름이 전에 놓은 사본에 있으면 마저 바꾼다
    for path, name in renamed.items():
        path.write_bytes(convert(path, _placing(book, path)))
        # 등록한 양식 폴더 안의 이름은 도구가 쓴다
        if name != path.name and path.parent.name in ("자료", "결과", "작업", "양식", "공통"):
            while path.with_name(name).exists():
                name = "새 " + name
            path.rename(path.with_name(name))
            moved[str(path)] = name
        else:
            moved[str(path)] = path.name
    # 도구와 담당이 돌려준 글에는 이미 보낸 가명이 섞여 있다. mask가 그 사이의 새 글만 바꾼다.
    if not marked:
        texts = {k: book.guard(v) for k, v in texts.items()}  # 원본 자료에 적힌 표시는 글자 그대로 보존한다
    texts = {k: book.addressed(v) for k, v in texts.items()}
    texts = {k: book.mask_words(v) if hints.get(k) == "typed" else book.mask(v, rest=True) for k, v in texts.items()}
    book.save()
    return {
        "added": [p["real"] for p in new],
        "pairs": [{"real": p["real"], "fake": p["fake"], "kind": p["kind"]} for p in new if not p.get("given")],
        "unsure": [p["fake"] for p in new if p.get("unsure") and not p.get("given")],
        "questions": questions,
        "historic": historic,
        "refused": refused,
        "moved": moved,
        "texts": texts,
        "files": sent,
        "count": count,
        "sensitive": sensitive,
        "local": local,
        "before": before,
    }


def _strings(value, change):
    """json 속 글과 숫자 값을 바꾼다. 키는 그대로 둔다."""
    if isinstance(value, dict):
        return {k: _strings(v, change) for k, v in value.items()}
    if isinstance(value, list):
        return [_strings(v, change) for v in value]
    return _walk(value, change)  # 숫자로 적힌 학번도 일반 가리기와 같이 처리한다.


def again(book_path: str, files: list[str]) -> list[str]:
    """가린 사본에서 뒤늦게 알게 된 값만 처음과 같은 방법으로 가린다. 기존 표기는 그대로 둔다."""
    book, changed = Book(book_path), []
    known = len(book.plain)
    for file in map(Path, files):
        lines, grids = extract(file)
        if _left(book, file, lines, grids, called=True):
            _numeric(book, file, grids)
            made = convert(file, _placing(book, file))
            same = made == file.read_bytes()
            file.write_bytes(made)
        elif file.suffix.lower() in OFFICE:
            # 도구가 사본을 다시 저장하며 썸네일이나 작성자를 붙였을 수 있다.
            data = file.read_bytes()
            cleaned = _zip_texts(data, None)
            if cleaned == data:
                continue
            file.write_bytes(cleaned)
            same = False
        else:
            continue
        if _left(book, file, *extract(file)):
            raise EditError(f"가리지 못한 내용이 남았습니다: {file.name}")
        if not same:
            changed.append(str(file))
    if changed or len(book.plain) > known:
        book.save()
    return changed


# 답 글 속의 주소. 여기 든 표시는 되돌리지 않는다. 실명이 든 주소를 누르면 그 이름이 바깥으로 나간다.
# 화면은 맨 주소(rich.mjs의 links)와 마크다운 주소(marked)를 따로 읽고 서로 겹치기도 하므로, 주소가 시작될 수 있는
# 자리마다 화면이 읽는 만큼을 모두 찾아 그 어디에도 들지 않은 곳만 되돌린다.
# 마크다운 주소에는 따옴표와 '|'도 들고 꺾쇠로 묶으면 빈칸도 든다. 괄호는 세 겹까지 짝을 맞추고 그보다 깊으면 빈칸까지
# 모두 주소로 본다.
# 문서에서는 원본에 있던 링크만 되돌린다(Book.link). 글 조각마다 보므로 주소와 표시가 서로 다른 서식 조각에 있으면
# 알아보지 못한다(한계).
# 한글 문서는 누를 때 쓰는 주소를 "https\://"처럼 적는다.
# 파이썬의 \s는 화면이 빈칸으로 보지 않는 글자까지 든다
_SPACE = r"\t-\r \xa0\u1680\u2000-\u200a\u2028\u2029\u202f\u205f\u3000"
_HTTP = r"\t*".join("http") + r"\t*(?:s\t*)?\\?:"
_INNER = r"\\.|[^\x00-\x20()\\]"
LINKS = [
    re.compile(rule, re.I)
    for rule in (
        rf"((?:https?\\?://|www\.|mailto\\?:)[^{_SPACE}<>\"'`|]+)",
        r"(?=(<https?:[^\x00-\x20<>]*))",
        rf"(?=\]\([{_SPACE}\ufeff>]*(<[\x00-\x20]*{_HTTP}(?:(?:\\.|[^\n<>\\])*|[^\n<>]*)>))",
        rf"(?=\]\([{_SPACE}\ufeff>]*({_HTTP}(?:{_INNER}|\((?:{_INNER}|\((?:{_INNER}|\((?:{_INNER})*\))*\))*\)|\([^\x00-\x20]*)*))",
    )
]
# 글 속의 링크. 실명이 든 링크를 누르면 그 이름이 바깥으로 나가므로, 여기 든 표시는 교사의 원본에 있던 링크와 똑같을
# 때만 되돌린다(Book.link).
# 글 조각마다 보므로 주소와 표시가 서로 다른 서식 조각에 있으면 알아보지 못한다(한계). 한글 문서는 누를 때 쓰는 주소를
# "https\://"처럼 적는다.
# 따옴표나 '|' 뒤에 붙은 다른 주소까지 한 링크로 본다. 끊으면 남의 주소 뒤에 원본의 링크를 붙여 이름을 빼내는 길이 된다.
_START = r"(?:[a-z][a-z0-9+.-]{1,20}\\?:/{1,2}|www\.|mailto\\?:)"
_ADDRESS = _START + r"[^\s<>\"|]+"
FILE_LINKS = re.compile(rf"({_ADDRESS}(?:\|+{_ADDRESS})*)", re.I)
# 코드와 웹 문서에서 작은따옴표로 연 주소는 그 따옴표에서 끝난다.
CODE_LINKS = re.compile(
    rf"((?<=')(?:{_START})[^\s<>\"|']+(?=')|(?<=`)(?:{_START})[^\s<>\"|`]+(?=`)|{_ADDRESS}(?:\|+{_ADDRESS})*)", re.I
)
SHOWN_LINKS = [*LINKS, FILE_LINKS]
INK = r"[\w./~%+=&#-]"
ENCODED = re.compile(r"%5B(?:%[0-9A-F]{2}|[^\W_])+%5D", re.I)
# 가릴 때 퍼센트를 풀어 볼 주소. 같은 폴더의 파일을 가리키는 "%EA%B9%80.docx"도 본다
PERCENT = re.compile(
    _START + rf"[^\s<>\"'`|]+|(?<!{INK})(?=[\w./~+=&#-]*(?:%[0-7][0-9A-F][\w./~+=&#-]*)*%[C-F][0-9A-F]%[89AB]){INK}+",
    re.I,
)


def _core(url: str) -> tuple[str, str]:
    """주소와, 글에서 그 뒤에 붙은 괄호나 마침표, 따옴표."""
    core = url.rstrip(").,'`")
    return core, url[len(core) :]


def _shown_links(text: str, rules=LINKS) -> list[str]:
    """화면이 주소로 읽는 곳에서 자른다. 홀수째가 주소다."""
    made, at = [""], 0
    for start, end in sorted(m.span(1) for rule in rules for m in rule.finditer(text)):
        if end > at:
            if start > at or at == 0:
                made[-1] += text[at:start]
                made += [text[start:end], ""]
            else:
                made[-2] += text[at:end]
            at = end
    made[-1] += text[at:]
    return made


def _restorer(book: Book, literal: bool = False, links: re.Pattern = FILE_LINKS):
    """AI가 쓴 글에 원래 값을 채우는 바꾸기. 링크는 원본에 있던 것만 되돌린다. quote는 값을 파일의 문법에 맞게 적는 법이다."""
    names = [re.escape(made) for made in sorted(book.coded, key=len, reverse=True) if not re.match(_START, made, re.I)]
    names = re.compile(rf"(?<!{INK})({'|'.join(names)})(?!{INK})") if names else None

    # 코드가 "[학생1].html"을 가리키는 링크를 퍼센트로 적었다. 파일 이름은 실명으로 돌아오므로 함께 돌린다
    def coded(m):
        pair = book._fake.get(unquote(m[0]))
        return quote(_hid(pair)) if pair and not pair.get("literal") else m[0]

    def link(piece):
        if (real := book.link(piece)) is None:
            book.stuck.add(_core(piece)[0])
            return piece
        return real

    def restore(text, quote=None, plain=None):
        if text in book.coded:
            return book.coded[text]
        lines = []
        for line in text.split("\n"):
            asis = _untouched(line, book.plain) if plain is None else plain  # AI가 손대지 않은 줄
            local = lambda piece: piece if asis else ENCODED.sub(coded, piece)  # noqa: B023, E731
            fill = lambda piece: book._back(book.quoted(local(piece), quote) if quote else local(piece), literal, asis)  # noqa: B023, E731
            lines.append(
                "".join(
                    link(piece)
                    if n % 2
                    else "".join(
                        book.coded[part] if k % 2 else fill(part)
                        for k, part in enumerate(names.split(piece) if names else [piece])
                    )
                    for n, piece in enumerate(links.split(line))
                )
            )
        return "\n".join(lines)

    return restore


def _rendered(book: Book, fill, rules=LINKS):
    """누를 수 있게 그려 보이는 글(답 글과 md)에 원래 값을 채우는 바꾸기. 화면이 주소로 읽는 곳은 원본의 링크만 되돌리고 나머지는 fill로 채운다."""

    def restore(text):
        if text in book.coded:
            return book.coded[text]
        made, at, end, closed = [], 0, -1, text + "\n"
        for n, piece in enumerate(_shown_links(text, rules)):
            if n % 2:
                bare = piece.strip("<>")  # 꺾쇠로 묶은 원본의 링크
                if (real := book.link(bare)) is None:
                    book.stuck.add(_core(bare)[0])
                made.append(piece if real is None else piece.replace(bare, real, 1))
                at += len(piece)
            else:
                parts = []
                for part in piece.split("\n"):  # 링크에서 잘린 조각도 줄 전체를 보고 AI가 손댔는지 안다
                    if at > end:
                        end = closed.index("\n", at)
                        plain = _untouched(text[text.rfind("\n", 0, at) + 1 : end], book.plain)
                    parts.append(fill(part, plain=plain))
                    at += len(part) + 1
                made.append("\n".join(parts))
                at -= 1
        return "".join(made)

    return restore


def receive(book_path: str, texts: dict[str, str], files: list[dict]) -> dict:
    """AI가 만든 글과 파일에 원래 값을 채운다. files는 {path, target}."""
    book, unknown = Book(book_path), set()
    numbers = numbered(book)
    for file in files:
        path = Path(file["path"])
        if readable(path):
            unknown.update(book.unknown("\n".join(extract(path)[0])))
            made = convert(path, _filling(book, path), lambda old, new: numbers.get(old, new), final=True)
            if any(p.get("literal") for p in book.pairs):  # 먼저 되돌리면 "학생A"가 다시 실명으로 바뀐다
                made = convert(path, book.unguard, data=made, final=True, literal=True)
            _write(Path(file["target"]), made)
        else:
            _write(Path(file["target"]), path.read_bytes())
    unknown.update(v for text in texts.values() for v in book.unknown(text))
    answer = _rendered(book, _restorer(book, True))
    texts = {k: answer(v) for k, v in texts.items()}
    # AI가 쓴 주소에 남긴 표시도 알린다. 서식 조각마다 보다가 원래 주소의 일부만 본 것은 뺀다.
    for url in book.stuck:
        if not any(url in known for known in book.coded):
            unknown.update(
                mark for mark in re.findall(FAKE, url) if (pair := book._fake.get(mark)) and not pair.get("literal")
            )
    if stray := {mark for mark in unknown if re.fullmatch(FAKE, mark) and mark not in book._fake} - {*book.stray}:
        kept = Book(book_path)
        kept.stray = sorted({*kept.stray, *stray})
        kept.save()
    return {"texts": texts, "unknown": sorted(unknown)}


TOKEN = re.compile(
    r"(?:학생|교사|보호자) ?(?!(?:AI|IT|PC|TV|ID|QR|SW|CT|PE)(?![A-Z]))[A-Z]{1,3}(?![A-Za-z0-9])|(?<![A-Za-z])(?!(?:AI|IT|PC|TV|ID|QR|SW|CT|PE)(?![A-Z]))[A-Z]{1,3} ?(?:학생|교사|보호자)|\[(?:"
    + "|".join(KINDS)
    + r")[1-9]\d{0,5}\]"
)


def form(path: str, target: str, known: list[str] = ()) -> dict:
    """학교 양식을 넣어 둔다. hwp는 hwpx로 바꾼다. 빈 양식이 아닐 수 있어 사람이나 연락처로 보이는 말을 알려 준다.
    known은 이 양식을 만든 일의 이름표다. 교사가 손으로 알려 준 말처럼 다시 찾지 못하는 것도 거기 있으면 함께 알린다."""
    source, made = Path(path), Path(target)
    if source.suffix.lower() == ".hwp":
        HwpxDocument.open(io.BytesIO(source.read_bytes())).save(str(made))
    else:
        _write(made, source.read_bytes())
    copy = made.with_name("가명-" + made.name)
    try:
        lines, tables = extract(made)
        book, others = Book(), [Book.other(other) for other in known]
        whole = "\n".join([parted(source.name)[0], *lines, *(str(v) for grid in tables for row in grid for v in row)])
        for other in others:
            book.learn(other, whole, False)
        names = find(book, [parted(source.name)[0].replace("_", " "), *lines], tables)
        for other in others:  # 이름만 부른 말은 온전한 이름을 다 찾은 뒤에 잇는다. _send와 같은 차례다
            book.learn(other, whole, True)
        called.find(book, names, others=others)
        _find_numbers(book, lines, tables)
        # 일할 때 이름을 바꾼 사본을 만들 수 있는 파일인지 미리 해 본다. 안 되는 양식은 모든 일을 막는다.
        try:
            _write(copy, convert(made, lambda text: book.mask(text, rest=True)))
            left = _left(book, copy, *extract(copy))  # 보낼 때와 같은 검사
        except Exception as error:
            raise EditError(
                "이름이나 번호를 바꾼 사본을 만들 수 없어 넣지 않았습니다. 시트 이름에 학번이나 연락처 같은 번호가 있으면 바꿔 주세요."
            ) from error
        if left:
            raise EditError("이름이나 연락처를 다 바꾸지 못해 넣지 않았습니다. 내용을 비운 양식을 넣어 주세요.")
    except BaseException:
        made.unlink(missing_ok=True)
        raise
    finally:
        copy.unlink(missing_ok=True)
    return {"found": [p["real"] for p in book.pairs if not p.get("given") and p["kind"] != "조각"]}


def check(texts: list[str], before: list[str] = (), roster: str = "") -> dict:
    """여러 일에 걸쳐 남을 글에 사람이나 가명이 들어 있는지 본다. bad는 걸린 글의 차례다.

    before는 이미 확인한 고치기 전 글이다. 거기에 있던 말은 새로 들어온 것이 아니므로 걸지 않는다.
    다만 등록한 학생 이름은 전에 있던 말이어도 건다. 명단을 넣기 전에 확인한 글을 그 명단으로 다시 볼 수 있다."""
    found, bad = set(), []
    texts, before = [_unescape(t) for t in texts], [_unescape(t) for t in before]
    for number, text in enumerate(texts):
        book = Book()
        names = find(book, [text], [])
        called.find(book, names)
        _find_numbers(book, [text])
        # 한 글자는 '솔직'에도 있어, 전에 있던 말인지는 뒤에 붙은 말까지 견준다
        said = {(p["real"], re.match("[가-힣]+", text[at:])[0]) for at, p in book.calls(text).items()}
        hits = {m[0] for m in TOKEN.finditer(text)}
        hits |= {p["real"] for p in book.pairs if not p.get("given") and "spot" not in p}
        if number < len(before):
            old = {*re.findall("[가-힣]+", before[number])}
            hidden = book._mask()
            for m in hidden.finditer(text) if hidden else ():  # '김쌤'의 '김'
                if len(m[0]) == 1 and m[0] in hits:
                    said.add((m[0], re.match("[가-힣]*", text[m.start() :])[0]))
            hits = {hit for hit in hits if len(hit) > 1 and hit not in before[number]}
            said = {(hit, word) for hit, word in said if word not in old}
        hits |= {hit for hit, _ in said}
        if roster:
            import roster as listed

            mine = Book()
            listed.apply(mine, names, roster, text)
            hits |= {p["real"] for p in mine.pairs if not p.get("given")}
            called.find(mine, names, listed=listed.names(roster), new=False)
            hits |= {p["real"] for p in mine.calls(text).values()}
        if hits:
            bad.append(number)
            found |= hits
    return {"found": sorted(found), "bad": bad}
