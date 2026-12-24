"""이름, 연락처, 학번을 PC 안에서 가명으로 바꾸고 되돌린다. 일 하나가 대응표 하나를 쓴다.

자동으로 찾는 것이라 놓칠 수 있다. 놓치는 비율은 measure_privacy.py로 잰다.
"""
from __future__ import annotations

import csv
import io
import json
import mimetypes
import os
import re
import sys
import time
import zipfile
from collections import Counter
from datetime import date
from decimal import Decimal
from hashlib import blake2b, sha256
from html import escape, unescape
from itertools import accumulate
from pathlib import Path
from threading import Lock
from unicodedata import normalize
from uuid import uuid4

from hwpx import HwpxDocument
from hwpx_automation.office.compliance.pii import detect_pii
from openpyxl import load_workbook
from openpyxl.styles.numbers import is_date_format
from openpyxl.utils.datetime import to_excel
from pptx import Presentation

import cells as xlsx
import local
import ner
from edit import EditError, _nodes, _replace, _wrapper, _wrappers
import slides
from spots import beside, own_text

TEXT = {".txt", ".md", ".csv", ".json"}
READABLE = TEXT | {".hwpx", ".xlsx", ".pptx"}

SURNAMES = "김이박최정강조윤장임한오서신권황안송류유전홍고문양손배백허남심노하곽성차주우구민진나지엄채원천방공현함변염여추도소석선설마길연위표명기반왕금옥육인맹제모탁국어은편용예봉경사부피"
OURS = {"아테나", "헤르메스"}
DOUBLE = ("남궁", "황보", "제갈", "사공", "선우", "서문", "독고", "동방")
NOT_NAMES = set("""한글 한컴 구글 유튜브 나이스 에듀파인 이지에듀 정보 안전 학년 학반 반장 부반장 학생 교사 담임 보호자 학부모 연락처 주소 성명 이름 번호 비고 관계 성별 남자 여자 소속
직위 직급 학교 서명 날짜 일시 장소 내용 구분 해당 없음 미상 확인 피해 가해 관련 목격 신고 본인 부모 모친 부친 조부 조모 보호 위원 위원장 간사 교감 교장 전담기구 사안 학폭 상담
기타 이상 이하 합계 인원 명단 전학 정학 출석 결석 지도 조치 도움 주의 공개 비공개 부분공개 인솔 담당 미정 추후 전체 공동 주무관 행정실 교무실 보건실 위클래스 성탄절 추석 설날 기안 기안문 세특 경기도
한국사 세계사 국어 영어 수학 과학 사회 도덕 음악 미술 체육 기술 가정 진로 유관순 이순신 세종대왕 남다름""".split())
TEACHER = r"선생|쌤|교사|담임|교감|교장|부장|주무관|강사|코치"
FAMILY = r"보호자|학부모|어머니|아버지|모친|부친|친권자"

STRICT = re.compile(r"^(?:성명|이름|학생명|학생성명|학생이름|교사명|교사성명|보호자명|보호자성명|보호자이름|학부모명|학부모성명|피해학생|가해학생|관련학생|목격학생|신고학생|대상학생|수상자|내담자|참가자명?)$")
LOOSE = re.compile(r"^(?:신고자|담임|담임교사|담당|담당자|담당교사|작성자|상담자|상담교사|지도교사|인솔교사|인솔자|보호자|학부모|학생)$")
HEADS = {
    "전화": re.compile(r"연락처|전화|휴대폰|핸드폰|모바일|연락망"),
    "전자우편": re.compile(r"이메일|전자우편|메일|e-?mail", re.I),
    "학번": re.compile(r"학번|학생번호|학교에서쓰는번호|대출번호|회원번호"),
    "주소": re.compile(r"주소|거주지|사는곳"),
    "생년월일": re.compile(r"생년월일|생일|(?<!저)출생|태어난날"),
    "주민번호": re.compile(r"주민등?록?번호"),
    "계좌": re.compile(r"계좌"),
}
NAME_HEAD = re.compile(r"(?:이름|성명)$|^(?:학생|수강생|참가자|신청자|부원|조원|팀원|예금주|대출자|수상자|보호자|학부모|담임|담당교사|지도교사|인솔교사)(?:이름|성명|명)?(?:\(.*\))?$")
PATTERNS = [
    ("전화", re.compile(r"(?<!\d)\(?0(?:2|[3-6]\d|70|50\d)\)?[-. )]\s?\d{3,4}[-. ]\d{4}(?!\d)")),
    ("주민번호", re.compile(r"(?<![\d-])\d{6}\s?-\s?\d{7}(?!\d)")),
    ("계좌", re.compile(r"(?<![\d-])(?!\d{3}-\d{4}-\d{4}(?![\d-]))(?=(?:\d-?){10,})(?:\d{3,6}-\d{2,6}-\d{3,8}(?:-\d{1,6})?|\d{3,6}-\d{2,6}-\d{2}-\d{3,8})(?![\d-])")),
    ("학번", re.compile(r"학번\s*[:：은는이]?\s*(?P<v>\d{4,12})(?!\d)")),
    ("주소", re.compile(r"(?:(?:[가-힣]{2,8}(?:특별시|광역시|특별자치시|특별자치도|도|시)|서울|부산|대구|인천|광주|대전|울산|세종|경기|강원|충북|충남|전북|전남|경북|경남|제주)\s+)?(?:[가-힣]{1,8}(?:시|군|구)\s+){1,2}(?:[가-힣]{1,8}(?:읍|면|동)\s+)?[가-힣\d]{1,10}(?:로|길)\s?\d+(?:번길\s?\d+)?(?:-\d+)?(?:\s?,?\s?[가-힣A-Za-z]{2,12}(?:(?:아파트|빌라|주택|오피스텔|맨션|타운|빌)|(?=\s?\d+(?:동|층|호))))?(?:\s?,?\s?\d+(?:동|층))?(?:\s?,?\s?\d+호)?")),
    ("번호", re.compile(r"(?<!\d)(?P<v>\d{1,2}반\s*\d{1,2}번)(?!째|\s*문)")),
    ("생년월일", re.compile(r"(?:생년월일|(?<!발)생일|출생\s?(?:날짜|일)?)(?:은|이)?\s*[:：]?\s*(?P<v>\d{2,4}[-./년]\s?\d{1,2}[-./월]\s?\d{1,2}일?|(?:19|20)?\d{6}(?!\d|-))")),
]
# 뒤에 "생"이 붙은 날짜. 이름 뒤 괄호에 든 날짜는 이름을 찾은 뒤에 본다(_find_numbers). 그냥 옛 날짜(법령, 고시, 역사)는 생일로 보지 않는다.
_DAY = r"(?:19|20)\d{2}\s?[-./년]\s?\d{1,2}\s?[-./월]\s?\d{1,2}(?!\d)일?"
# 이름 바로 뒤의 날짜. 연도가 두 자리면 '09.03.04'처럼 자리를 채워 적은 것만 본다('10/5/8'은 점수다). 뒤에 '임용', '전입' 같은 말이 오면 그 일의 날짜다.
_NEAR_DAY = r"(?P<v>(?P<y>(?:19|20)\d{2}) ?(?P<at>[-./년]) ?(?:0?[1-9]|1[0-2]) ?(?:(?!년)(?P=at)|월) ?(?:0?[1-9]|[12]\d|3[01])|(?P<s>\d{2})(?P<by>[-.])(?:0[1-9]|1[0-2])(?P=by)(?:0[1-9]|[12]\d|3[01]))(?!\d|[-./]\d|일?\.? ?(?![남여]|출생)[가-힣]{2})"
BIRTH = re.compile(rf"(?<!\d)(?P<v>{_DAY})(?=\s?\.?\s?생(?:으로|이|인|의|은|[^가-힣]|$))")
LABEL = re.compile(r"(?:교사|학생|담임|보호자|학부모|작성자?|상담자|담당자?|신고자|성명|이름|선생님|어머니|아버지)\s?[:：]\s?([가-힣]{2,4})(?=\s*(?:$|[,/(|·]|학생|교사|선생))")
# 학년 한 자리, 반 두 자리, 번호 두 자리. 금액이나 수량은 뺀다.
BARE = [("학번", re.compile(r"(?<![A-Za-z\d])[A-Z]\d?-\d{2}-\d{2,3}(?!\d)")), ("학번", re.compile(r"(?<![\d,.A-Za-z])(?:[A-Za-z]{1,6}-?)?[1-3](?:0[1-9]|1\d|2[0-5])(?:0[1-9]|[1-4]\d)(?![\d,.]\d|\d|[A-Za-z]|\s*(?:원|명|개|권|부|매|장|점|건|회|쪽|km|m|kg|g|년))"))]
PII = {"rrn": "주민번호", "phone": "전화", "email": "전자우편", "card": "카드", "account": "계좌", "address": "주소"}
PERSON = {"학생", "교사", "보호자", "이름"}
TITLES = ("담임", "교사", "학생", "보호자", "학부모", "어머니", "아버지", "교장", "교감", "부장", "강사")
BLANK = re.compile(r"^[\s_○◯〇OＯoㅇ*＊×xX.\-–—()·/]*$|[○◯〇＊]{1,}|\*{2,}|_{2,}")
JOSA = [("은", "는"), ("이", "가"), ("을", "를"), ("과", "와"), ("아", "야"), ("으로", "로"), ("이랑", "랑"), ("이나", "나"), ("이라고", "라고")]
AFTER = r"(?=(?:임(?![가-힣])|쌤|샘|선생님|학생|어머니|아버지|하고(?![가-힣])|입니다|이며|이고|이라|이?(?:는|가|를|와|랑|도|의|에게|한테|만|야|네|보다|처럼|까지|부터)|[은을과]|이|아|께|,|\.|·|\s|$|[^가-힣]))"
SENSITIVE = re.compile(r"학교폭력|학폭|가해\s?학생|피해\s?학생|상담|자해|자살|우울|ADHD|진단서|병명|투약|지병|정신과|건강기록|특수교육대상|가정폭력|이혼|사별|조손|한부모|가정\s?형편|아동학대|알레르기|알러지|천식|질환|복용|보건\s?기록|수급자|차상위|교육급여|장애(?:인|학생|등급|진단)|가출|임신", re.I)


def _surname(word: str) -> int:
    """성의 길이. 성으로 시작하지 않으면 0."""
    if len(word) >= 3 and word.startswith(DOUBLE):
        return 2
    return 1 if word[:1] and word[0] in SURNAMES else 0


def _looks_name(word: str) -> bool:
    return bool(re.fullmatch(r"[가-힣]{2,4}", word)) and 0 < _surname(word) < len(word) and word not in NOT_NAMES


def _common(word: str, among=None) -> bool:
    """'기안문을'과 '기안 전'처럼 조사가 붙거나 뒷말과 이어진 흔한 말도 이름이 아니다."""
    first = word.split()[0] if word.split() else word
    return bool({word, first, TAIL.sub("", first)} & (NOT_NAMES if among is None else among))


def _branches(parts: list[tuple[str, str]], depth: int = 1) -> str:
    """긴 것부터 놓은 (원래 값, 규칙)을 첫 글자가 같은 것끼리 묶는다. 묶지 않으면 글자마다 수천 개를 다 대 본다."""
    if len(parts) < 8 or depth > 1 and "가" <= parts[0][0][0] <= "힣":  # 한글 이름은 성과 이름 사이를 띄기도 해서 첫 글자로만 묶는다
        return "|".join(rule for _, rule in parts)
    groups: dict[str, list] = {}
    for part in parts:
        groups.setdefault(part[0][:depth], []).append(part)
    return "|".join(f"(?={re.escape(key)})(?:{_branches(group, depth + 1)})" for key, group in groups.items())


# 가명의 꼴. [학생1], [학생이름1], [학번1]. 서류가 사람을 부르는 "학생 A", "가해 관련 학생 B"와 겹치지 않게 대괄호와 숫자로만 준다.
KINDS = ["학생", "교사", "보호자", "학생이름", "교사이름", "보호자이름", *HEADS, "카드", "번호", "표기"]
PEOPLE = r"(?:학생|교사|보호자|이름)(?:이름)?"
FAKE = r"\[[^\W\d_]+[1-9][0-9]{0,5}\]"
# 예전 판이 준 학생A, A학생. 하던 일의 이름표에 적혀 있는 것만 글자 그대로 되돌린다.
OLD = r"(?:학생|교사|보호자|이름)[A-Z]+|[A-Z]+(?:학생|교사|보호자|이름)"
SHOWN = re.compile(f"({FAKE})")
# 뒤에 조사가 하나 더 붙은 "[학생1]와의", "[학생1]로는"도 본다.
JOSAS = "(으로|이라고|이랑|이나|라고|은|는|이|가|을|를|과|와|아|야|로|랑|나)?(?:(?![가-힣])|(?<=[과와로랑고])(?=[의은는도만](?![가-힣])))"
FAKES = re.compile(f"({FAKE}){JOSAS}|({FAKE})")
# "민준이가", "민준이한테는"처럼 이름에 붙여 부르는 '이'. 뒤의 말이 거기서 끝날 때만 그렇게 본다. "이의신청서", "이야기"는 다른 낱말이다.
SUFFIXED = "이(?=(?:가|는|를|와|랑|도|의|한테|에게|네|만|야)[의은는도만]?(?![가-힣]))"


NUMBER = re.compile(r"-?(?:0|[1-9]\d*)(?:\.\d+)?(?:[eE][-+]?\d+)?")


class Book:
    """원래 값과 가명의 짝. 교사 PC에만 둔다."""

    def __init__(self, path: str | None = None):
        self.path = Path(path) if path else None
        self.pairs: list[dict] = []
        self.keep: list[str] = []
        self.seen: list[str] = []
        self.plain: set[str] = set()
        self.commits = {}
        self.read: list[str] = []
        if self.path and self.path.exists():
            data = json.loads(self.path.read_text(encoding="utf-8"))
            self.commits = data.get("commits", {})
            self.pairs, self.keep, self.seen = data["pairs"], data.get("keep", []), data.get("seen", [])
            self.plain = set(data.get("plain", []))
            self.read = data.get("read", [])
        self.taken = ""
        self._make()

    def _make(self) -> None:
        self._real = {p["real"]: p for p in self.pairs if not p.get("literal")}
        self._fake = {p["fake"]: p for p in self.pairs}
        self._count = Counter(p["kind"] for p in self.pairs)
        self._found = self._amounts = None
        old = sorted((p["fake"] for p in self.pairs if re.fullmatch(OLD, p["fake"])), key=len, reverse=True)
        shape = FAKE + "".join(f"|{'(?<![A-Za-z])' * fake[0].isascii()}{re.escape(fake)}(?![A-Za-z])" for fake in old)
        self._fakes = re.compile(f"({shape}){JOSAS}|({shape})") if old else FAKES
        self._called = re.compile(f"({shape}){SUFFIXED}")

    def _mask(self):
        """원래 값을 찾는 규칙. 명단이 길면 만드는 데 오래 걸려서 이름표가 바뀐 뒤 처음 쓸 때만 만든다."""
        if self._found is None and self._real:
            parts = []
            for p in sorted(self._real.values(), key=lambda p: -len(p["real"])):
                real = re.escape(p["real"])
                if p["kind"] in PERSON:
                    if re.fullmatch(r"[가-힣]+", p["real"]):
                        n = _surname(p["real"])
                        if not p.get("given") and n and len(p["real"]) > 2:
                            real = p["real"][:n] + "[ \u00a0]?" + p["real"][n:]
                        if len(p["real"]) == 1:  # 성만 적은 말은 '노 선생님'처럼 부르는 자리에서만 본다. '노아람'이나 '노트북'의 앞 글자가 아니다
                            real = "(?<![가-힣])" + real + f"(?={CALLED.pattern})"
                        elif p.get("given") or len(p["real"]) == 2:  # 짧은 이름은 다른 낱말 속에 있을 수 있어 앞뒤를 본다
                            real = r"(?:(?<![가-힣])|" + "|".join(f"(?<={w})" for w in TITLES) + ")" + real + AFTER
                    else:
                        real = r"(?<![A-Za-z])" + real + r"(?![A-Za-z])"
                elif p["real"].isdigit() or NUMBER.fullmatch(p["real"]) or p["kind"] == "생년월일" and p["real"][-1].isdigit():
                    real = r"(?<!\d)" + real + r"(?!\d)"
                if p.get("explicit"):
                    word = re.escape(p["real"])
                    if len(p["real"]) == 1:  # 한 글자는 홀로 적힌 곳만. 어디서나 가리면 "이"가 든 글이 모두 깨진다
                        word = r"(?<!\w)" + word + r"(?!\w)"
                    elif "0" <= p["real"][0] <= "9" or "0" <= p["real"][-1] <= "9":  # 더 긴 수의 일부는 다른 수다
                        word = r"(?<!\d)" * p["real"][0].isdigit() + word + r"(?!\d)" * p["real"][-1].isdigit()
                    real = real + "|" + word if re.search("[가-힣]", real) else word  # 사람이 직접 지정한 말은 "민준보고서"처럼 붙어 있어도 가린다
                parts.append((p["real"], real))
            self._found = re.compile(_branches(parts))
        return self._found

    def holds(self, value) -> bool:
        """숫자 칸의 수가 가릴 값인지. 87.50과 87.5처럼 적는 법만 다른 같은 수도 본다."""
        if self._amounts is None:
            self._amounts = {Decimal(real) for real in self._real if NUMBER.fullmatch(real)}
        return self.mask(str(value)) != str(value) or Decimal(str(value)) in self._amounts

    def add(self, value: str, kind: str, role: str = "학생", number: bool = False, given: str = "", unsure: bool = False, explicit: bool = False) -> None:
        """unsure: 이름 칸이나 호칭 없이 모델만 보고 받은 말. 확인 창에서 교사가 먼저 보게 한다."""
        value = value.strip()
        if explicit and value in self._real:
            self._real[value]["explicit"] = True
            self._found = None
        if not value or value in self._real or value in self.keep or value in self._fake:
            return
        self._amounts = None
        if any((m[1] or m[3]) in self._fake for m in self._fakes.finditer(value)):
            return
        base = role if kind == "이름" else kind
        n = self._count[base]
        if given and (given in self._fake or self._used(given)):
            given = ""  # 문서에 원래 있던 표기와 겹치면 따로 새 가명을 준다
        while True:
            fake = given or f"[{base}{n + 1}]"
            if fake not in self._fake and (given or not self._used(fake) and not self._used(f"[{base}이름{n + 1}]")):
                break
            n += 1
        pair = {"kind": base, "fake": fake, "real": value} | ({"number": True} if number else {}) | ({"given": True} if given else {}) | ({"unsure": True} if unsure else {})
        if explicit:
            pair["explicit"] = True
        self.pairs.append(pair)
        self._real[value] = self._fake[fake] = pair
        self._count[base] += 1
        self._found = None
        if re.fullmatch(OLD, fake):
            self._make()

    def note(self, text: str) -> None:
        """자료에 원래 적혀 있던 "[학생1]" 같은 글자를 적어 둔다. 이 일에서는 그 글자를 누구의 가명으로도 주지 않는다.
        이번에 보내는 글만 보면, 먼저 놓인 양식의 "[학생1]"이 나중에 찾은 학생의 가명이 되어 결과에서 실명으로 바뀐다."""
        self.seen = sorted({*self.seen, *(word for word in re.findall(FAKE, text) if word not in self._fake)})

    def _used(self, fake: str) -> bool:
        """이번에 보내는 글이나 전에 본 자료에 글자 그대로 있는 표기인지."""
        return fake in self.taken or fake in self.seen

    def align(self, rows: list[str], before: int) -> None:
        """명단의 줄마다 이번에 찾은 학번에 그 학생의 차례를 준다. [학생3]의 학번은 되도록 [학번3]이 되어 헷갈리지 않는다."""
        fresh, pairs = {p["fake"]: p for p in self.pairs[before:] if p["kind"] == "학번"}, set()
        for row in rows if fresh else ():
            masked = self.mask(row)
            people, numbers = set(re.findall(r"\[학생(\d+)\]", masked)), set(re.findall(r"\[학번\d+\]", masked))
            if len(people) == len(numbers) == 1:
                pairs.add((numbers.pop(), f"[학번{people.pop()}]"))
        numbers, people = Counter(a for a, _ in pairs), Counter(b for _, b in pairs)  # 동명이인처럼 짝이 하나가 아니면 그대로 둔다
        want = {a: b for a, b in pairs if a in fresh and numbers[a] == people[b] == 1 and (b not in self._fake or b in fresh) and not self._used(b)}
        spare = [fake for fake in want if fake not in want.values()]  # 짝을 찾아 떠난 자리는 밀려난 학번이 쓴다
        for fake, pair in fresh.items():
            pair["fake"] = want.get(fake) or (spare.pop() if fake in want.values() else fake)
        self._make()

    def _swap(self, text: str, put) -> str:
        """글에서 이름표에 있는 가명만 put(짝, 찾은 곳)으로 바꾼다."""
        out, at = [], 0
        while m := self._fakes.search(text, at):
            pair, end = self._fake.get(m[1] or m[3]), m.end()
            if not pair:
                end = m.start() + 1
            out += [text[at:m.start()], put(pair, m) if pair else text[m.start():end]]
            at = end
        return "".join(out) + text[at:]

    def guard(self, text: str, changes=None) -> str:
        """새 문서에 원래 적혀 있던 "[학생1]"이 이미 다른 학생의 가명이면 [표기1]로 바꿔 둔다. 그대로 두면 되돌릴 때 실명이 들어간다."""
        def put(pair, match):
            word = match[1] or match[3]
            own = next((p for p in self.pairs if p.get("literal") and p["real"] == word), None)
            if not own:
                n = 1 + sum(p["kind"] == "표기" for p in self.pairs)
                while self._used(f"[표기{n}]") or any(p["fake"] == f"[표기{n}]" for p in self.pairs):  # 자료에 원래 그렇게 적힌 표시와 이미 준 번호는 건너뛴다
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

    def link_given(self, names=None) -> None:
        """김민준이 있으면 '민준이'처럼 이름만 부른 곳도 같은 사람으로 잇는다. 이름이 겹치면 잇지 않고 따로 가린다.
        names를 주면 '하늘', '바다'처럼 낱말과 같은 이름은 그 글에서 사람을 부르는 꼴로 나오거나 모델이 이름 같다고 본 자리가 있을 때만 잇는다."""
        owners: dict[str, list[dict]] = {}
        for p in self.pairs:
            if p["kind"] in PERSON and not p.get("given") and " " in p["real"] and len(p["real"].split()[0]) >= 2 and _surname(p["real"].split()[0]) != len(p["real"].split()[0]):
                owners.setdefault(p["real"].split()[0], []).append(p)
            n = _surname(p["real"])
            if p["kind"] in PERSON and not p.get("given") and re.fullmatch(r"[가-힣]{3,4}", p["real"]) and n:
                owners.setdefault(p["real"][n:], []).append(p)
        for given, people in owners.items():
            if given and len(given) >= 2 and given not in self._real and given not in NOT_NAMES and (names is None or _person_somewhere(names, given)):
                # 같은 사람임을 AI가 알게 번호를 맞춘다. [학생1]의 이름만 부른 곳은 [학생이름1]이다.
                fake = re.sub(r"^\[(\D+)(\d+)\]$", r"[\1이름\2]", re.sub(r"^(\D+?)([A-Z]+)$", r"\2\1", people[0]["fake"])) if len(people) == 1 else ""
                self.add(given, "이름", people[0]["kind"] if people[0]["kind"] in ("학생", "교사", "보호자") else "학생", given=fake)

    def learn(self, other: "Book", text: str, given: bool) -> None:
        """다른 대화의 이름표가 이미 아는 값이 이 글에 있으면 여기서도 가린다. 명단의 학번처럼 글만 보아서는 다시 찾지 못하는 것이 있다."""
        rule = other._mask()
        for m in rule.finditer(text) if rule else ():
            p = other._real.get(m[0]) or other._real[re.sub("[ \u00a0]", "", m[0])]
            if bool(p.get("given")) == given:
                self.add(p["real"], "이름" if p["kind"] in PERSON else p["kind"], p["kind"], number=bool(p.get("number")), explicit=bool(p.get("explicit")))

    def spans(self, text: str) -> list[tuple[int, int]]:
        """mask가 바꾸는 자리. measure_privacy.py가 쓴다."""
        rule = self._mask()
        return [m.span() for m in rule.finditer(text)] if rule else []

    def mask(self, text: str, trace=None) -> str:
        rule = self._mask()
        if not rule:
            return text
        start = 0

        def put(m):
            pair = self._real.get(m[0]) or self._real[re.sub("[ \u00a0]", "", m[0])]
            if trace:
                edges, spans = trace
                spans.append([edges[start + m.start()], edges[start + m.end()], pair["real"]])
            return pair["fake"]

        out, rest = [], ""  # 이미 넣은 표시는 다시 보지 않는다. 안 그러면 [학번41]의 41이 또 바뀐다. '[가동1]'처럼 표시를 닮은 글은 그냥 글이다.
        for part in SHOWN.split(text):
            if part in self._fake or part in self.seen and part[1:-1].rstrip("0123456789") in KINDS and not rule.search(part[1:-1]):  # 원래 적힌 [학번20315]의 20315가 가릴 값이면 가린다
                out += [rule.sub(put, rest), part]
                start += len(rest) + len(part)
                rest = ""
            else:
                rest += part
        made = "".join(out) + rule.sub(put, rest)
        # 옆 글자가 표시로 바뀌면 그 옆의 짧은 말이 이제야 이름 꼴이 된다('하늘이 선생님'의 '이'). 다시 보아도 그대로일 때까지 가려야 살피는 쪽과 답이 같다. 붙은 말까지 가려도 되돌리면 원래 글이다
        return made if made == text or trace else self.mask(made)

    def mask_words(self, text: str, trace=None) -> str:
        """교사의 말을 바꾼다. '민준이 보호자'의 '이'는 이름에 붙은 말이라 뗀다. 남기면 AI가 '민준이가'로 읽는다."""
        for p in self.pairs:
            if p.get("given") and re.fullmatch(r"[가-힣]+", p["real"]) and (ord(p["real"][-1]) - 0xAC00) % 28:
                rule = re.compile(r"(?<![가-힣])" + p["real"] + r"이(?=가|는|를|랑|도|와|한테|에게|의|네|만|\s(?:" + FAMILY + r"|부모|엄마|아빠|담임|학생))")
                if trace:
                    for m in reversed(list(rule.finditer(text))):
                        del trace[0][m.end() - 1]  # ‘이’의 끝을 이름의 새 끝으로 쓴다.
                text = rule.sub(p["real"], text)
        return self.mask(text, trace)

    def unguard(self, text: str) -> str:
        return self._swap(text, lambda p, m: p["real"] + (m[2] or "") if p.get("literal") else m[0])

    def place(self, text: str) -> str:
        """AI 폴더에 놓을 사본의 글을 바꾼다. 되돌릴 때 조사를 맞추면 원래 글과 달라질 줄을 적어 두어, AI가 손대지 않으면 원래 글 그대로 돌아오게 한다."""
        made = self.mask(text)
        if made != text:
            for old, new in zip(text.split("\n"), made.split("\n")):
                if new != old and self.unmask(new) != (was := self.unmask(old)) == self._back(new, True, True):
                    self.plain.add(_mark(new))
        return made

    def unmask(self, text: str, literal: bool = True) -> str:
        """이름에 맞춰 조사도 고친다. 놓은 그대로인 줄(plain)의 조사는 원래 글의 것이라 고치지 않는다."""
        if not self.plain:
            return self._back(text, literal, False)
        return "\n".join(self._back(line, literal, _mark(line) in self.plain) for line in text.split("\n"))

    def _back(self, text: str, literal: bool, asis: bool) -> str:
        if asis:
            return self._swap(text, lambda pair, m: m[0] if pair.get("literal") and not literal else pair["real"] + (m[2] or ""))

        def back(pair, m):
            if pair.get("literal") and not literal:
                return m[0]
            real, josa = pair["real"], m[2] or ""
            if len(real) == 1 and (owner := self._fake.get(pair["fake"].replace("이름", ""))) and (josa or not CALLED.match(m.string[m.end():])):
                real = owner["real"]  # 호칭 없이 성만 남으면 "노가 알림"이 된다
            if josa and pair["kind"] in PERSON and "가" <= real[-1] <= "힣":
                end = (ord(real[-1]) - 0xAC00) % 28
                for closed, opened in JOSA:
                    if josa in (closed, opened):
                        if re.match(rf"\((?:{closed}|{opened})\)|/(?:{closed}|{opened})(?![가-힣])", m.string[m.end():m.end() + 9]):  # "은(는)", "을/를"은 고를 것이 없다
                            break
                        josa = closed if end and not (closed == "으로" and end == 8) else opened
                        break
            return real + josa
        # AI가 "[학생이름1]이가"로 쓴 것. 받침 없는 이름이면 '이'를 빼야 "지우이가"가 아니라 "지우가"가 된다.
        open_ended = lambda fake: (p := self._fake.get(fake)) and p["kind"] in PERSON and "가" <= p["real"][-1] <= "힣" and not (ord(p["real"][-1]) - 0xAC00) % 28
        text = self._called.sub(lambda m: m[1] if open_ended(m[1]) else m[0], text)
        return self._swap(text, back)

    def unknown(self, text: str) -> list[str]:
        """대응표에 없는 가명. AI가 지어낸 것이다. 자료에 원래 적혀 있던 표기는 뺀다."""
        return sorted(m for m in set(re.findall(FAKE, text)) if m not in self._fake and m not in self.seen
                      and re.fullmatch(r"\[(?:" + PEOPLE + r"|전화|학번|번호|전자우편|주소|생년월일|주민번호|계좌|카드|표기)[1-9]\d{0,5}\]", m))

    def save(self) -> None:
        if self.path:
            temporary = self.path.with_suffix(".tmp")
            temporary.write_text(json.dumps({"주의": "실명이 든 파일입니다. 다른 사람이나 AI에게 보내지 마세요.", "pairs": self.pairs, "keep": self.keep, "seen": self.seen, "plain": sorted(self.plain), "commits": self.commits, "read": self.read}, ensure_ascii=False, indent=1), encoding="utf-8")
            os.replace(temporary, self.path)


def _mark(line: str) -> str:
    return blake2b(line.encode("utf-8", "surrogatepass"), digest_size=8).hexdigest()


def _person_somewhere(names, word: str) -> bool:
    """성을 뗀 이름이 이 글 어딘가에서 사람을 부르는 꼴로 나오거나, 모델이 이름 같다고 본 자리가 있는지."""
    import roster
    return roster._called(word, names.text, getattr(names, "word_starts", None)) or roster._likely(names, word) >= roster.LIKELY


# ── 찾기 ─────────────────────────────────────────────────────────────────────

SPACED = [re.compile("(?<![가-힣])(?=([가-힣](?:[ \u00a0]{1,3}[가-힣]){%d})" % n + AFTER + ")") for n in (2, 3)]
NUMBERED = re.compile("(?=([가-힣]{2,4}[A-Z]{1,3})(?![A-Za-z]))")
ENGLISH = re.compile(r"(?<![A-Za-z])([A-Z][a-z]{2,}(?: [A-Z][a-z]+){0,2}) ?(학생|군|양|선생님|어머니|아버지|보호자|학부모)(?![가-힣]*(?:용|계정|증))")


def find(book: Book, texts: list[str], tables: list[list[list]], where: tuple[list, list] | None = None) -> ner.Names:
    """where는 글마다, 표마다 어느 자료에서 왔는지다. 주면 모델이 자료를 하나씩 따로 읽어, 같은 자료는 무엇과 함께 보내든 같게 읽는다."""
    known = len(book.pairs)
    # 이름 칸과 이름표는 규칙으로, 그냥 글 속의 이름은 모델이 문맥을 보고 찾는다. 표의 칸은 줄로 이어 옆 칸과 함께 본다.
    # 표의 줄은 칸을 이은 것만 모델에 보인다. 표를 그대로 적은 원래 줄을 따로 또 보이면 앞뒤 문맥 없이 읽혀 아무 말이나 이름으로 보기 쉽다.
    rows = {tuple(str(v).strip() for v in row if v not in (None, "") and str(v).strip()) for grid in tables for row in grid}
    split = lambda t: tuple(c.strip() for c in (t.strip().strip("|").split("|") if t.count("|") >= 2 else t.split("\t")) if c.strip())
    cells = {line.strip() for grid in tables for row in grid for v in row if isinstance(v, str) for line in v.split("\n")}  # 한글과 파워포인트는 칸의 글도 글로 따로 준다
    alone = ["" if t.strip() in cells or (t.count("|") >= 2 or "\t" in t) and split(t) in rows else t for t in texts]  # 표에서 읽은 줄과 칸이 같을 때만 뺀다. 교사가 탭을 넣어 쓴 말은 그대로 읽는다
    names = ner.Names([*alone, *(" | ".join(str(v) for v in row if v not in (None, "")) for grid in tables for row in grid)],
                      where and [*where[0], *(source for source, grid in zip(where[1], tables) for _ in grid)])
    for n, grid in enumerate(tables):  # 표의 꼴(명단인지 옆에 적는 양식인지)은 그 자료에서 읽힌 대로만 정한다
        _find_table(book, names.only(where[1][n]) if where else names, grid)
    for text in texts:
        _find_shapes(book, text)
        for m in LABEL.finditer(text):
            # '인솔교사: 차량·모둠 확인'처럼 하는 일을 적기도 하므로 교사와 담당 뒤의 두 글자 말은 모델에 묻는다
            if m[1] not in NOT_NAMES and _surname(m[1]) and (len(m[1]) > 2 or not m[0].startswith(("교사", "담당")) or names.chance(m[1]) >= MAYBE):
                book.add(m[1], "이름", _whose(text[max(0, m.start(1) - 10):m.start(1)], text[m.end(1):][:10]))
        for m in ENGLISH.finditer(text):
            book.add(m[1], "이름", _role(m[2]))
    lines = texts
    texts = texts + [str(v) for grid in tables for row in grid for v in row if isinstance(v, str)]
    # 온전한 이름을 먼저 모두 찾고, 이름만 부른 곳을 같은 사람으로 이은 다음, 남은 두 글자 이름을 찾는다.
    _find_people(book, names, whole=True)
    for grid in tables:
        _find_columns(book, grid)
    # '서연이가'를 성이 서씨인 '서연이'로 본 것은 버린다. 이서연과 다른 사람이 되어 버린다.
    people = {p["real"][_surname(p["real"]):] for p in book.pairs if p["kind"] in PERSON and len(p["real"]) >= 3 and not p["real"].endswith("이")}
    book.pairs = [p for i, p in enumerate(book.pairs) if i < known or p["kind"] not in PERSON or not (len(p["real"]) == 3 and p["real"][2] == "이" and p["real"][:2] in people)]
    book._make()
    book.link_given(names)
    _find_variants(book, texts)
    _find_people(book, names, whole=False)
    book.link_given(names)
    _find_numbers(book, lines)
    return names


def _find_variants(book, texts):
    for text in texts:
        # 상장의 '김 민 준'과 동명이인을 나눈 '김민준A'는 글자 그대로 되돌아오게 따로 적는다.
        for m in (m for rule in (*SPACED, NUMBERED) for m in rule.finditer(text)):
            if (person := book._real.get(re.sub("[ \u00a0A-Z]", "", m[1]))) and person["kind"] in PERSON and not (person.get("given") and re.search("[가-힣]$", text[:m.start()][-1:])):
                book.add(m[1], "이름", person["kind"])


def _questions(book: Book, names: ner.Names) -> list[dict]:
    """찾을 때 읽은 글에서 가리지 않은 자리만 보고, 같은 말은 한 번만 묻는다."""
    spans = book.spans(names.text)
    left = list(names.text)
    for a, b in spans:
        left[a:b] = "•" * (b - a)
    text = "".join(left)
    found = {}
    for a, b in names.found(0.05, spans):
        word = text[a:b]
        if not _common(word):
            found.setdefault(word, a)
    for word in book._real:
        if not re.search(r"\d", word) and (at := text.find(word)) >= 0:
            found.setdefault(word, at)
    return [{"word": word, "context": text[max(0, at - 24):at + len(word) + 24]}
            for word, at in found.items() if 2 <= len(word) <= 40 and word not in book.keep]


def _split(known: list[Book], keep: list[str], contents: list[tuple[str, str, tuple]]) -> list[dict]:
    """한 문단이나 칸 안에서 줄이나 문단이 갈려 가리지 못한 "203/17", "강솔/빛". 이 일이나 명단에서 이미 아는 값만 이어 읽어 본다.
    가리지 않고 파일 옆에 알리기만 한다. 여러 줄에 걸친 값을 통째로 바꾸면 되돌릴 때 글자 모양과 줄이 상한다.
    contents는 (파일 이름, 내용의 지문, 읽은 것)이다. key는 교사가 괜찮다고 한 것을 적어 둘 말로, 같은 말도 다른 파일이나 다른 글 속의 것은 따로 알린다."""
    texts = dict.fromkeys((name, mark, t) for name, mark, (lines, grids) in contents for t in (*lines, *(v for grid in grids for row in grid for v in row)) if isinstance(t, str) and "\n" in t)
    rules = [(book, rule) for book in (known if texts else ()) if (rule := book._mask())]
    out = {}
    for name, mark, text in texts:
        lines, found = [line.strip() for line in text.split("\n")], {}
        for n, size in ((n, size) for size in (2, 3, 4, 5) for n in range(len(lines) - size + 1)):
            part = [lines[n][-40:], *lines[n + 1:n + size - 1], lines[n + size - 1][:40]]  # 갈린 자리의 둘레만 본다
            near = [*lines[max(0, n - 1):n], *lines[n + size:n + size + 1]]
            if not all(part) or max(map(len, part)) > 40 or all(line.isdigit() for line in part) and any(line.isdigit() for line in near):
                continue  # 수를 줄마다 하나씩 적은 칸에서는 어디까지가 한 값인지 알 수 없다
            whole, cuts = "".join(part), [*accumulate(map(len, part[:-1]))]
            for book, rule in rules:
                for m in rule.finditer(whole):
                    if not (m.start() < cuts[0] and cuts[-1] < m.end()) or m[0] in keep:
                        continue
                    if re.match("[가-힣]", m[0]) and (re.search("[가-힣]$", whole[:m.start()]) or not re.match(AFTER, whole[m.end():])):
                        continue  # '학생이/서연이는'의 '이/서연'처럼 다른 낱말의 끝과 이어 읽지 않는다
                    edges = [m.start(), *cuts, m.end()]
                    span = (n, len(lines[n]) - len(part[0]) + m.start()), (n + size - 1, m.end() - cuts[-1])
                    found[span] = " / ".join(whole[a:b] for a, b in zip(edges, edges[1:])), f"{name} · {whole[max(0, m.start() - 12):m.end() + 12]}"
        for (start, end), (word, context) in found.items():
            if not any(a <= start and end <= b and (a, b) != (start, end) for a, b in found):  # "강/솔/빛" 속의 "강/솔"
                out[f"{word} · {context} · {mark}"] = {"word": word, "context": context, "split": True}
    return [{"key": key, **question} for key, question in out.items()]


NOBODY = re.compile(r"\b[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12}\b|\bno-?reply@[\w.-]+\w", re.I)  # 기계가 지은 번호와 받는 사람이 없는 메일 주소


def _find_shapes(book: Book, text: str, bare: bool = True) -> None:
    """전화번호, 메일, 생일처럼 꼴만 보고 아는 것. bare가 거짓이면 아무 말 없이 적힌 다섯 자리 수나 A-01-02 같은 코드를 학번으로 보지 않는다."""
    text = NOBODY.sub("\n", text)
    for s in detect_pii(text):
        if s["type"] != "name" and not BLANK.search(s["value"]):
            value = s["value"]
            book.add(value[1:] if value[0] == "(" and ")" not in value else value, PII.get(s["type"], s["type"]))
    for kind, pattern in (*PATTERNS, *(BARE if bare else [])):
        for m in pattern.finditer(text):
            book.add(m.groupdict().get("v") or m[0], kind)
    for m in BIRTH.finditer(text):
        book.add(m["v"], "생년월일")


def _find_numbers(book: Book, lines: list[str]) -> None:
    found = []  # 다 찾은 뒤에 한꺼번에 더한다. 줄마다 더하면 이름표의 규칙을 그때마다 새로 만든다
    for text in lines:  # 이름과 나란히 적은 네 자리에서 여섯 자리 번호는 학번으로 본다
        masked = re.sub(r"^0\d{4}(?=\| )", "", book.mask(text), flags=re.M)  # 에이전트가 파일을 읽어 줄 때 붙이는 줄 번호 "00002| "는 뺀다
        fake = r"(?:\[" + PEOPLE + r"\d+\]|" + OLD + ")"
        number = r"(?<![\d.-])(?<!\d,)((?!(?:19|20)\d{2}(?!\d))\d{4,12})(?![\d,.-]*\d|\s*(?:원|명|개|년))"
        for m in re.finditer(fake + r"(?:\s?(?:학생|[군양](?![가-힣])))?[\s|/:(,—·-]{1,6}" + number + "|" + number + r"[\s|/:),—·-]{1,6}" + fake, masked):
            found.append((m[1] or m[2], "학번"))
        # '김민준 (20261013)', '최유나(회계정보과, 3106)'
        for m in re.finditer(fake + r"\s?\((?:[가-힣\d ]{2,14}[,·/]\s?)?(?!(?:19|20)\d{2}\))(\d{4,6}|20\d{6})\)", masked):
            found.append((m[1], "학번"))
        for m in re.finditer(fake + r"[가-힣\s]{0,12}\(\s?(" + _DAY + r")(?=\.?\s?\))", masked):  # '임도현(2009. 8. 9.)'. '개정(2024. 3. 1.)'은 생일이 아니다
            found.append((m[1], "생년월일"))
        # '김하늘 2009.3.4', '김하늘 (09.03.04) 남'. 요즘 날짜는 상담일이나 전입일이고, 학교에 다닐 만큼 오래된 날짜는 생일로 본다.
        for m in re.finditer(fake + r"(?:\s?(?:학생|[군양](?![가-힣])))?[ \t|/:(,·]{1,4}" + _NEAR_DAY, masked):
            year = int(m["y"] or m["s"])
            if (year if year > 99 else year + (2000 if year <= date.today().year % 100 else 1900)) <= date.today().year - 6:
                found.append((m["v"], "생년월일"))
    for value, kind in found:
        book.add(value, kind)


def more(book: Book, texts: list[str], tables: list[list[list]]) -> str:
    """학교 안 AI가 있으면 이미 가린 글에서 남은 이름과 연락처를 더 찾는다. 찾은 것은 보태기만 한다."""
    rows = [" | ".join(str(v).strip() for v in row if v not in (None, "")) for grid in tables for row in grid]
    lines = [line for text in texts + rows for line in book.mask(text).split("\n")]
    state, found = local.find(lines, lambda piece: book.mask(piece) == piece)
    if not found:
        return state
    for value, kind, near in sorted(found, key=lambda f: -len(f[0])):
        if value in NOT_NAMES or FAKES.search(value) or _common(value) or value in near and not re.search(r"(?:^|[^가-힣]|" + "|".join(TITLES) + ")" + re.escape(value), near):  # '미기재'의 '기재'처럼 다른 낱말 속에 있는 말도 이름이 아니다
            continue
        at = near.find(value)
        if value[-1].isascii() and kind == "이름":  # 'Mira1'은 통째로 가려야 되돌릴 수 있다
            value += re.match(r"[A-Za-z\d]*", near[at + len(value):])[0]
        book.add(value, kind, _whose(near[max(0, at - 10):at], near[at + len(value):][:10]) if kind == "이름" else "학생")
    book.link_given()
    return state


def _whose(before: str, after: str) -> str:
    """글 속 이름의 구실. '박도윤 어머니'의 박도윤은 학생이고 '어머니 박영희'와 '박영희(어머니)'의 박영희는 보호자다."""
    if re.match(r"\s?(?:" + FAMILY + "|부모|엄마|아빠|학생)", after):
        return "학생"
    if re.search(r"학생\s?[:：]?\s?$", before):
        return "학생"
    if re.search(r"(?:" + FAMILY + r")(?:님)?\s?(?:성명|이름|성함)?\s?[:：(]?\s?$", before) or re.match(r"\s?[(/]\s?(?:" + FAMILY + "|모|부)(?![가-힣])", after):
        return "보호자"
    near = re.split(r"[,.\n|/]", after)[0] + " " + re.split(r"[,.\n|/]", before)[-1]
    return "교사" if re.search(TEACHER, near) else "학생"


def _role(around: str) -> str:
    return "교사" if re.search(TEACHER, around) else "보호자" if re.search(FAMILY, around) else "학생"


def _find_table(book: Book, names: ner.Names, grid: list[list]) -> None:
    def head(value):
        key = re.sub(r"\s|\([\d\s-]*\)", "", str(value or ""))  # '모바일(010-0000-0000)'처럼 적는 법을 보인 것은 뺀다
        if not key or len(key) > 14 or re.search(r"\d{3}|@", key):
            return None
        if STRICT.match(key) or LOOSE.match(key) or NAME_HEAD.search(key) and not re.search(r"학교|기관|단체|행사|책|도서|과목|강좌|동아리", key):
            return "이름"
        return next((kind for kind, pattern in HEADS.items() if pattern.search(key)), None)

    def take(kind, title, value, label=False, data=False):
        # label: 값이 아니라 다른 칸의 이름표일 수 있는 자리. '성명 | (빈칸)' 아래의 '기간' 같은 말이라 모델이 이름이라고 할 때만 받는다.
        text = str(value if value is not None else "").strip()
        if not text or len(text) > 80 or "{{" in text or BLANK.search(text) or head(text) and not data:
            return
        own = STRICT.match(re.sub(r"\s", "", title))
        strict = own and not label
        if kind == "이름":
            for word in re.split(r"[,，、/·\n()]|\s{2,}", text):
                word = re.sub(r"\s*(?:학생|선생님|교사|담임|님|군|양)$", "", word.strip())
                joined = word.replace(" ", "") if re.fullmatch(r"[가-힣](?:\s[가-힣]){1,3}|[가-힣]\s[가-힣]{2}", word) else word
                if joined != word and _looks_name(joined):
                    book.add(word, "이름", _role(title))
                if _looks_name(joined) and (strict or names.chance(word) >= (SURE if label and len(joined) == 2 else MAYBE)) or joined not in NOT_NAMES and (strict and re.fullmatch(r"[가-힣]{2,12}", joined) or own and re.fullmatch(r"[A-Za-z][A-Za-z .'-]{1,39}", joined)):
                    book.add(joined, "이름", _role(title))
        elif re.search(r"\d", text) or kind in ("주소", "전자우편"):
            if kind == "학번" and not re.fullmatch(r"(?:[A-Za-z]+-?)?\d(?:[ ./-]?\d){2,11}", text):
                return
            if kind in ("전화", "생년월일") and len(re.findall(r"\d", text)) < (7 if kind == "전화" else 5):  # '전화 응답 수' 같은 열의 값
                return
            book.add(text, kind, number=isinstance(value, (int, float)))

    shape = lambda row: [0 if v is None or str(v).strip() == "" else 1 if isinstance(v, (int, float)) or re.fullmatch(r"[\d.,]+", str(v).strip()) else 2 for v in row]
    listed = set()  # 명단의 이름 열에서 값으로 읽은 칸. '주소담' 같은 이름을 머리글로 보지 않는다.
    for r, row in enumerate(grid):
        for c, cell in enumerate(row):
            kind = head(cell)
            if not kind or (r, c) in listed:
                continue
            right = str(row[c + 1] or "").strip() if c + 1 < len(row) else None
            under = [names.chance(str(below[c]).strip()) >= SURE for below in grid[r + 1:] if c < len(below) and str(below[c] or "").strip()]
            # 옆에 적는 양식이면 아래 칸은 다른 이름표다. 아래가 대부분 이름이면 명단이다.
            form = right is not None and (not right or names.chance(right) >= SURE) and sum(under) * 2 < len(under)
            column = 0  # 아래 칸들에서 찾은 값
            for at, below in enumerate(grid[r + 1:], r + 1):
                # 명단의 이름 열 아래에 머리글처럼 보이는 말('주소담')이 있을 때, 그 줄이 옆 줄과 같은 꼴(어느 칸이 숫자이고 글인지)이면 그 줄의 이름이다.
                # 꼴이 다르면 명단이 끝나고 '현주소' 같은 다른 이름표가 시작된 것이다.
                near = grid[at - 1] if at - 1 > r else grid[at + 1] if at + 1 < len(grid) else []
                named = c < len(below) and kind == "이름" and not form and head(below[c]) not in (None, "이름") and _looks_name(str(below[c]).strip()) and shape(below) == shape(near)
                if c >= len(below) or head(below[c]) and not named:
                    break
                listed.add((at, c)) if named else None
                take(kind, str(cell), below[c], form, named)
                if named and c + 1 < len(below) and len(str(below[c + 1] or "").strip()) >= 6:
                    take(head(below[c]), str(below[c]), below[c + 1])  # 그래도 '현주소 | 주소'일 수 있으니, 점수 같은 짧은 값이 아니면 옆 칸은 그 이름표의 값으로도 본다
                column += str(below[c] or "").strip() in book._real
            if c + 1 < len(row) and not head(row[c + 1]):
                side = str(row[c + 1] or "").strip()
                # '이름 | 사물함'처럼 아래에 값이 있는 열의 옆 머리글은 값이 아니다. 번호와 이름 같은 말은 그래도 가린다.
                if side and (not column or kind not in ("이름", "주소", "전자우편") or re.search(r"[\dA-Za-z@]", side) or kind == "이름" and names.chance(side) >= MAYBE):
                    take(kind, str(cell), row[c + 1], r + 1 < len(grid) and not any(grid[r + 1]))  # 아래 줄이 비었으면 머리글 줄일 수 있다


MAYBE, SURE, SPACED_SURE, TYPED_SURE = 0.005, 0.3, 0.8, 0.95  # 모델이 본 확률. 이름 칸이나 호칭 앞처럼 이름이 올 자리에서는 MAYBE만 넘어도 받고, 그냥 글에서는 SURE를, '한 일'처럼 띄어 쓴 말은 SPACED_SURE를, 교사가 친 말은 TYPED_SURE를 넘어야 받는다
CALLED = re.compile(rf"[ \u00a0]?(?:쌤|학생|[군양](?![가-힣])|{TEACHER}|{FAMILY})")  # 같은 줄에서만 본다. 다음 줄은 다른 글이라 "이어서"와 그 아래 "교사: …"가 호칭으로 이어지지 않는다
DOES = re.compile(r"[가-힣](?:[을를게]|(?<!진)로|(?<![피가올])해) $")  # 바로 앞이 '토의를', '표로', '정리해'처럼 하는 일에 붙는 말. '피해 박재범.'과 '진로 박재범.'은 아니다
TAIL = re.compile(r"(?<=^[가-힣]{3})(?:이랑|에게|한테|은|는|이|가|을|를|과|와|의|랑|도|아|야)$")


def _find_columns(book: Book, grid: list[list]) -> None:
    """절반 넘게 이름인 열은 나머지 칸도 이름으로 본다."""
    for c in range(max(map(len, grid), default=0)):
        cells = [str(row[c]).strip() for row in grid[1:] if c < len(row) and row[c]]
        names = [v for v in cells if _looks_name(v) and len(v) > 2 or v in book._real]
        if len(names) >= 2 and len(names) * 2 > len(cells) and sum(v in book._real for v in names) * 2 >= len(names):
            for value in names:
                book.add(value, "이름", _role(str(grid[0][c]) if c < len(grid[0]) else ""))
            # 머리글 없이 이름 옆에 서로 다른 학번 꼴 번호만 있는 열
            for side in (c - 1, c + 1):
                beside = [row[side] for row in grid if 0 <= side < len(row) and row[side] not in (None, "")]
                if len(beside) >= 2 and len({str(v) for v in beside}) == len(beside) and all(re.fullmatch(r"[1-3](?:0[1-9]|1\d|2[0-5])(?:0[1-9]|[1-4]\d)", str(v)) for v in beside):
                    for v in beside:
                        book.add(str(v), "학번", number=isinstance(v, (int, float)))


def _find_people(book: Book, names: ner.Names, whole: bool) -> None:
    """모델이 문맥을 보고 이름이라고 한 말을 더한다. whole이면 성까지 적은 이름만 본다."""
    rule = book._mask()
    known = [m.span() for m in rule.finditer(names.text)] if rule else []
    called = [(a, b) for a, b in names.found(MAYBE, known) if _looks_name(names.text[a:b]) and CALLED.match(names.text[b:b + 10])]
    spaced = names.found(SPACED_SURE, known)
    typed = [(at, at + len(text)) for source, group in names.groups.items() if str(source).startswith("말") for at, text in group]  # 교사가 입력창에 친 말
    typed += [(group[0][0], group[0][0] + len(group[0][1])) for source, group in names.groups.items() if isinstance(source, int)]  # 파일 이름도 교사가 친 짧은 말이다. '빈 원안지'가 이름이 되면 양식을 부르지 못한다
    for a, b in called + spaced + [(a, b) for a, b in names.found(SURE, known) if " " not in names.text[a:b]]:
        word, after = names.text[a:b], names.text[b:b + 10]
        if _looks_name(word[:3]) and not word.startswith(DOUBLE) and TAIL.search(word.split()[0]):  # '김민준과 이서연'이면 뒤 사람은 다음 번에 찾는다
            word = word[:3]
        # 친 말에서는 호칭이 붙었거나 모델이 아주 뚜렷이 본 이름만 받는다. 놓친 이름은 교사가 알려 줄 수 있지만, '이어서' 같은 말이 가명이 되면 일이 끊긴다
        if any(s <= a < e for s, e in typed) and not CALLED.match(after) and min(p for c, p in zip(word, names.chances[a:]) if c not in " \u00a0") < TYPED_SURE:
            continue
        # 같은 자료의 온전한 낱말로 나온 자리에서 대부분 이름으로 보이지 않는 말. 한 번 받으면 그 말이 나온 모든 자리가 가려진다
        if not CALLED.match(after) and not names.mostly(word, a, SURE, AFTER):
            continue
        # '토의를 이끎.', '힘이 자람.'처럼 문장을 맺는 명사형(-ㅁ)은 하는 일이지 이름이 아니다. 이름도 ㅁ으로 끝나는 것이 많아(김예림, 박재범) 앞말로 가른다.
        # '발표자는 김예림.', '모둠장이 박재범.'은 이름이다. '이/가' 뒤에서는 성 없는 두 글자만 뺀다
        if re.match(r"\.(?!\d)", after) and (DOES.search(before := names.text[max(0, a - 4):a]) or len(word) < 3 and re.search("[이가] $", before)) and "가" <= word[-1] <= "힣" and (ord(word[-1]) - ord("가")) % 28 in (10, 16):  # 받침 ㄻ, ㅁ
            continue
        if _common(word, OURS):  # 에이전트가 자기를 소개한 말. 명단이나 이름 칸에 적힌 같은 이름은 위에서 이미 책에 들어가 그대로 가린다
            continue
        if word.isascii() and not re.fullmatch(r"[A-Z][a-z]+(?: [A-Z][a-z]+)+", word):  # 영어 낱말 하나는 앱 이름일 때가 많다
            continue
        # 한 글자 말이 다른 곳에서 숫자 뒤에 붙어 나오면 '47명'의 '명' 같은 단위다
        if _common(word) and not (" " in word and CALLED.match(after)) or len(word) < 2 and (not CALLED.match(after) or re.search(r"\d" + re.escape(word), names.text)) or whole and not (len(word) > 2 and _looks_name(word)):
            continue
        # 호칭 없이 모델만 보고 받은 말 가운데 두 글자이거나 모델이 뚜렷이 보지 않은 것은 애매하다고 적어 둔다. 가리기는 그대로 한다
        sure = min((p for c, p in zip(word, names.chances[a:]) if c not in " \u00a0"), default=0)
        role, given = _whose(names.text[max(0, a - 10):a], after), ""
        if len(word) == 1 and (same := _family(book, word, role, names.text)):  # '노 선생님'은 노씨 교사가 한 사람뿐이면 그 사람이다. 따로 가리면 AI가 다른 사람으로 안다
            given = re.sub(r"^\[(\D+)(\d+)\]$", r"[\1이름\2]", same["fake"])
        book.add(word, "이름", role, given=given, unsure=not CALLED.match(after) and (len(word.replace(" ", "")) <= 2 or sure < SPACED_SURE))
    for p in [p for p in book._real.values() if p.get("given") and len(p["real"]) == 1 and not _family(book, p["real"], p["kind"], names.text)]:
        del book._real[p["real"]]  # 성이 같은 사람이 더 나왔거나 '노 학생'처럼 다른 사람도 그 성으로 불렀다. 이제부터 나오는 '노 선생님'은 누구인지 모르므로 새로 가린다. 이미 보낸 표시는 그대로 되돌아온다
        book.add(p["real"], "이름", p["kind"])


def _family(book: Book, surname: str, kind: str, text: str) -> dict | None:
    """'노 선생님'이 누구인지. 그 성을 가진 사람이 구실까지 맞는 한 사람뿐이고, 글에서 그 성으로 다른 구실의 사람을 부르지 않을 때만 안다."""
    same = [p for p in book.pairs if p["kind"] in PERSON and not p.get("given") and len(p["real"]) > 1 and p["real"][0] == surname and _surname(p["real"]) == 1]
    if len(same) != 1 or same[0]["kind"] != kind:
        return None
    calls = (m for m in re.finditer(rf"(?<![가-힣]){surname}(?={CALLED.pattern})", text))
    return same[0] if all(_whose(text[max(0, m.start() - 10):m.start()], text[m.end():m.end() + 10]) == kind for m in calls) else None


# ── 문서 형식마다 읽고 바꾸기 ────────────────────────────────────────────────

def _unescape(text: str) -> str:
    """글로 저장된 \\uXXXX 한글. 문서 도구와 AI가 풀어 읽으므로 먼저 푼다."""
    return re.sub(r"\\u([0-9a-fA-F]{4})", lambda m: chr(int(m[1], 16)) if 0xAC00 <= int(m[1], 16) <= 0xD7A3 else m[0], text)


def compose(text: str) -> str:
    """맥은 파일 이름의 한글을 자모로 풀어 적기도 한다. 눈에는 같아도 다른 글자라 이름표와 맞지 않으므로 모아 적는다."""
    return re.sub("[\u1100-\u11ff]+", lambda m: normalize("NFC", m[0]), text)


def _decode(data: bytes) -> str:
    for code in ("utf-8-sig", "cp949"):
        try:
            return compose(_unescape(data.decode(code)))
        except UnicodeDecodeError:
            continue
    raise EditError("글자 형식을 알 수 없는 파일입니다.")


class Real(float):
    """JSON의 소수. 적힌 글자를 그대로 지녀, float에 다 담기지 않는 긴 수도 가릴 값과 견줄 수 있다."""

    def __new__(cls, text):
        value = super().__new__(cls, text)
        value.text = text
        return value

    def __str__(self):
        return self.text


def _json(text: str):
    try:
        return json.loads(text, parse_float=Real)
    except ValueError:
        raise EditError("json 파일을 읽지 못했습니다.") from None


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
    whole = int(value) if isinstance(value, float) and value.is_integer() else value  # 학번을 20315.0으로 적는 프로그램도 있다
    if isinstance(whole, (int, float)) and not isinstance(whole, bool):
        new = change(str(whole))
        return value if new == str(whole) else new
    return change(value) if isinstance(value, str) else value


def filled(sheet, saved) -> dict[int, dict]:
    """시트에서 값이 있는 칸을 {줄: {열: 값}}으로. 수식은 저장된 계산값으로 본다."""
    found: dict[int, dict] = {}
    for (r, c), cell in sheet._cells.items():
        value = cell.value
        if cell.data_type == "f":
            value = own if (own := saved.cell(r, c).value) is not None else str(getattr(value, "text", value) or "")
        if value is not None:  # 학번을 20315.0으로 적는 프로그램도 있다
            found.setdefault(r, {})[c] = int(value) if isinstance(value, float) and value.is_integer() else day(value)
    return found


def day(value):
    """날짜 칸은 글로 본다. 시각이 없으면 날짜만. 생년월일 칸이 날짜 서식이어도 글처럼 찾아 가린다."""
    if not hasattr(value, "isoformat"):
        return value
    return value.date().isoformat() if hasattr(value, "date") and not (value.hour or value.minute or value.second) else value.isoformat(sep=" ") if hasattr(value, "date") else value.isoformat()


def _grid(sheet, saved) -> list[list]:
    """시트의 값. 빈 줄과 이어진 빈 열은 줄여서, 먼 곳에 값이 하나 있어도 커지지 않게 한다."""
    found = filled(sheet, saved)
    columns_filled = {c for row in found.values() for c in row}
    columns = sorted(columns_filled | {c + 1 for c in columns_filled})
    top = [[None] * len(columns)] if found and min(found) > 1 else []  # 첫 줄은 머리글로 보므로 비어 있었다는 것을 남긴다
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
        if not kernel.DeviceIoControl(reader, read_file_usn_data, None, 0, record, len(record), ctypes.byref(size), None):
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
            found = _extract(ext, path.name, data)
        with _READING:
            _READ[key] = found
            if state is not None:
                _FINGERPRINTS[state] = key
            for cache in (_READ, _FINGERPRINTS):
                if len(cache) > _READ_LIMIT:
                    del cache[next(iter(cache))]
    lines, grids = found
    return [*lines], [[[*row] for row in grid] for grid in grids]


def _extract(ext: str, name: str, data: bytes) -> tuple[list[str], list[list[list]]]:
    if ext in TEXT:
        text = _decode(data)
        if ext == ".json":
            found = []
            _walk(_json(text), lambda v: found.append(v) or v)
            return found, []
        if ext == ".csv":
            return [text], [list(csv.reader(io.StringIO(text)))]
        rows, tables = [], []
        for line in [*text.splitlines(), ""]:
            cells = [c.strip() for c in line.strip().strip("|").split("|")] if line.count("|") >= 2 else line.split("\t") if "\t" in line else None
            if cells:
                rows.append(cells)
            elif rows:
                tables.append(rows); rows = []
        return text.splitlines(), tables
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
        book, saved = load_workbook(io.BytesIO(data)), load_workbook(io.BytesIO(data), data_only=True)
        more, inner = _inner(data)
        grids = [_grid(sheet, saved[sheet.title]) for sheet in book.worksheets]
        cells = [c for sheet in book.worksheets for c in sheet._cells.values()]
        words = [str(c.value) if isinstance(c.value, str) else c.value.text or "" for c in cells if isinstance(c.value, str) or hasattr(c.value, "text")]
        there = set(words)  # 수식이 만든 글은 저장된 값에만 있다
        titles = [sheet.title.replace("〔", "[").replace("〕", "]") for sheet in book]
        return titles + [c.comment.text for c in cells if c.comment] + [text for text in xlsx.drawn(data) if text not in there] + more + words + [v for grid in grids for row in grid for v in row if isinstance(v, str) and v not in there], grids + inner
    if ext == ".pptx":
        deck, (more, inner) = Presentation(io.BytesIO(data)), _inner(data)
        tables = [[[cell.text for cell in row.cells] for row in shape.table.rows] for slide in deck.slides for shape in slides.shapes(slide.shapes) if getattr(shape, "has_table", False) and shape.has_table]
        words = ["".join(r.text for r in p.runs) for slide in deck.slides for p in slides.paragraphs(slide)]
        there = set(words)
        return words + [text for text in xlsx.drawn(data) if text not in there] + more, tables + inner
    raise EditError(f"아직 읽지 못하는 형식입니다: {name}")


def _aside(data: bytes) -> list[str]:
    """한글 문서에서 문단으로 잡히지 않는 글: 바탕쪽, 그림 설명(원본 그림의 파일 이름이 든다), 누름틀의 이름과 안내, 메모를 쓴 사람."""
    found = []
    with zipfile.ZipFile(io.BytesIO(data)) as file:
        for name in file.namelist():
            if re.fullmatch(r"Contents/(?:section|masterpage)\d+\.xml", name, re.I):
                text = file.read(name).decode("utf-8")
                found += re.findall(r'<hp:(?:shapeComment|stringParam name="Direction")[^<>]*>([^<>]+)<', text)
                found += [field for field in re.findall(r'<hp:fieldBegin [^<>]*\bname="([^"<>]+)"', text) if not PLAIN.fullmatch(field)]  # 수로만 된 이름은 바꾸지 않는 속성이다(_zip_texts)
                found += ["작성자: " + who for who in re.findall(r'<hp:stringParam name="Author"[^<>]*>([^<>]+)<', text)]
                found += re.findall(r"<hp:t(?: [^<>]*)?>([^<>]+)<", text) if "masterpage" in name.lower() else []
                found += re.findall(r'<hp:[^<>]*\b(?:caption|displayText)="([^"<>]+)"', text)  # 단추와 고르기 목록
            elif re.fullmatch(r"Chart/[^/]+\.xml", name, re.I):
                found += re.findall(r"<(?:a:t|c:v)>([^<>]+)<", file.read(name).decode("utf-8"))
            elif name == "Contents/header.xml":
                found += ["작성자: " + who for who in re.findall(r'<hh:trackChangeAuthor [^<>]*\bname="([^"<>]+)"', file.read(name).decode("utf-8"))]
    return [unescape(text) for text in found]


PREVIEW = re.compile(r"Preview/PrvImage\.\w+|docProps/thumbnail\.\w+", re.I)  # 한글, 오피스
EMBEDDED = re.compile(r"/embeddings/[^/]+\.(?:xlsx|pptx)$", re.I)
PRINTER = re.compile(r"/printerSettings/[^/]+\.bin$", re.I)  # 오피스가 저장할 때마다 붙이는 인쇄기 설정. 문서의 내용이 아니다
XML_PART = re.compile(r"\.(?:xml|hpf|rels|opf|vml|rdf)$", re.I)
GONE = re.compile(r'<[^<>]*"/?(?:Preview/PrvImage|docProps/thumbnail)\.\w+"[^<>]*/>', re.I)  # 뺀 그림을 가리키는 줄
PLAIN = re.compile(r"[-+]?\d+(?:\.\d+)?(?:E[-+]?\d+)?|[A-Z$]{1,5}\d+(?::[A-Z$]{1,5}\d+)?")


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

    if path.suffix.lower() not in TEXT:
        inspect(path)
    return sorted(found)


def _zip_texts(data: bytes, change, parts: dict[str, bytes] = {}, final=False, seal="", number=None) -> bytes:
    """문단으로 잡히지 않는 글(미리보기 글, 바탕쪽, 작성자 정보)까지 바꾼다.
    첫 쪽을 찍어 둔 미리보기 그림은 글을 바꾸어도 원래 글이 그대로 보이므로 뺀다. 한글의 미리보기 글은 본문에서 지운 옛 글이 남아 있기도 해서 비운다.
    둘 다 문서를 여는 데는 쓰이지 않고, 한글과 오피스가 저장할 때 다시 만든다. parts는 이미 바꾼 본문이다."""
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as source, zipfile.ZipFile(out, "w") as target:
        for info in source.infolist():
            part = parts.get(info.filename) or source.read(info)
            if PREVIEW.fullmatch(info.filename):
                continue
            if EMBEDDED.search(info.filename):  # 차트는 안에 엑셀 파일을 품고 있다
                part = convert(Path(info.filename), change, number, data=part, final=final, literal=bool(seal)) if change else _zip_texts(part, None)
            elif info.filename.startswith("docProps/") and info.filename.endswith(".xml"):
                root = xlsx._xml(part)
                root.clear()
                part = xlsx._bytes(root)
            elif XML_PART.search(info.filename):
                text = part.decode("utf-8")
                # 엑셀 칸의 <v>20315</v>는 글의 차례 번호일 수 있다. 크기나 칸 자리를 적은 속성도 학번과 같은 수일 수 있다.
                kept = (lambda m: m[0].startswith("<v>") and PLAIN.fullmatch(m[2])) if info.filename.startswith("xl/worksheets/") else (lambda m: False)
                new = text
                if change:
                    # 인쇄용 머리글은 "&10담임 최민재"처럼 크기와 글이 붙어 있어 글만 떼어 바꾼다.
                    new = re.sub(r"(<(?:\w+:)?(?:odd|even|first)(?:Header|Footer)>)([^<>]+)(?=<)", lambda m: m[1] + escape("".join(piece if n % 2 else change(piece) for n, piece in enumerate(xlsx.CODES.split(unescape(m[2])))), quote=False), new)
                    new = re.sub(r"(<[^<>]*>)([^<>]+)(?=<)", lambda m: m[1] + escape(change(unescape(m[2])), quote=False) if not kept(m) and change(unescape(m[2])) != unescape(m[2]) else m[0], new)
                    new = re.sub(r'="([^"<>]*(?:[가-힣@]|\d{4})[^"<>]*)"', lambda m: '="' + escape(change(unescape(m[1]))) + '"' if not PLAIN.fullmatch(m[1]) and change(unescape(m[1])) != unescape(m[1]) else m[0], new)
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
    start = re.compile(b"|".join(re.escape(first) + b"(?=[" + re.escape(bytes(seconds)) + b"])" for first, seconds in heads.items()))

    def scan(part):
        try:
            with zipfile.ZipFile(io.BytesIO(part)) as file:
                return any(scan(file.read(name)) for name in file.namelist() if not re.search(r"\.(?:png|jpe?g|gif|bmp|emf|wmf)$", name, re.I))
        except zipfile.BadZipFile:
            if any(word in part for word in short):
                return True
            return bool(sizes) and any(part[m.start():m.start() + n] in values for m in start.finditer(part) for n, values in sizes.items())

    return scan(data)


def convert(source: Path, change, number=None, data: bytes | None = None, final: bool = False, literal: bool = False) -> bytes:
    """모양을 지키며 글만 change로 바꾼 파일 내용을 만든다. final은 교사가 받을 문서인지다.
    그때만 한글에서 열리는지까지 살피며 저장한다. 긴 문서에서 십몇 초가 드는 일이라, AI에게 줄 사본은 바꾼 본문만 갈아 끼운다."""
    ext, data = source.suffix.lower(), source.read_bytes() if data is None else data
    if ext == ".json":
        return json.dumps(_walk(_json(_decode(data)), change, number), ensure_ascii=False, indent=1).encode("utf-8")
    if ext in TEXT:
        return change(_decode(data)).encode("utf-8")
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
            try:
                _replace(_wrapper(document, node, known), new)
                if own_text(node) != new:
                    raise EditError("글이 다르게 들어갔습니다.")
            except EditError:
                _flatten(node, new)
                if own_text(node) != new:
                    raise EditError("문서의 글을 바꾸지 못해 멈췄습니다.")
        if not final:
            return _zip_texts(data, xml_change, {s.part_name: s.to_bytes() for s in document.sections} if known else {}, seal=seal)
        document.save(out)
    elif ext == ".xlsx":
        # 시트 이름에는 대괄호를 쓸 수 없어 〔번호1〕로 적는다.
        titles = {t: new for t in load_workbook(io.BytesIO(data), read_only=True).sheetnames if (new := xml_change(t.replace("〔", "[").replace("〕", "]")).replace("[", "〔").replace("]", "〕")) != t}
        data = xlsx.rename(data, titles) if titles else data
        edits: dict[str, dict] = {}
        for sheet in load_workbook(io.BytesIO(data)):
            for cell in list(sheet._cells.values()) if hasattr(sheet, "_cells") else ():
                value, new = cell.value, None
                if isinstance(value, float) and value.is_integer():
                    value = int(value)
                if isinstance(value, (int, float)) and not isinstance(value, bool):
                    new = change(str(value))
                elif isinstance(value, str) and number and value[:1] != "=" and change(value) != value:
                    new = number(value, value)
                    if is_date_format(cell.number_format) and re.fullmatch(r"\d{4}-\d\d-\d\d", shown := change(value)):  # 날짜 칸이던 것은 글이 아니라 날짜로 되돌린다
                        try:
                            new = to_excel(date.fromisoformat(shown), sheet.parent.epoch)
                        except ValueError:  # 2월 30일처럼 없는 날짜는 글로 둔다
                            pass
                elif hasattr(value, "isoformat") and change(day(value)) != day(value):
                    new = change(day(value))
                if new is not None and str(new) != str(value):
                    edits.setdefault(sheet.title, {})[cell.coordinate] = new
        out.write(xlsx.reword(xlsx.patch(data, edits, lambda value: change(value) != value), change))
    elif ext == ".pptx":
        deck = Presentation(io.BytesIO(data))
        for slide in deck.slides:
            for paragraph in slides.paragraphs(slide):
                runs, text = paragraph.runs, "".join(r.text for r in paragraph.runs)
                new, pieces = change(text), [change(r.text) for r in paragraph.runs]
                if new == text:
                    continue
                if "".join(pieces) != new:  # 이름이 조각 둘에 걸쳤거나, 문단으로 볼 때와 조사가 다르다
                    pieces = xlsx.share([r.text for r in runs], new)
                for run, piece in zip(runs, pieces):
                    if run.text != piece:
                        run.text = piece
        deck.save(out)
        out = io.BytesIO(xlsx.reword(out.getvalue(), change))
    else:
        raise EditError(f"아직 읽지 못하는 형식입니다: {source.name}")
    return _zip_texts(out.getvalue(), xml_change, final=final, seal=seal, number=number)


def _flatten(node, text: str) -> None:
    """모양을 지킬 수 없는 문단. 첫 글 조각에 모두 넣는다."""
    pieces = [t for run in node if run.tag.endswith("}run") for t in run if t.tag.endswith("}t")]
    for piece in pieces:
        for child in list(piece):
            piece.remove(child)
        piece.text = ""
    if not pieces:
        raise EditError("가릴 수 없는 글이 있습니다.")
    for mark in [child for run in node if run.tag.endswith("}run") for child in run if beside(child)]:  # 새 글에 든 탭과 줄바꿈은 아래에서 다시 넣는다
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


def send(book_path: str, protect: bool, texts: dict[str, str], files: list[dict], placed: list[str] = (), hide: list[str] = (), known: list[str] = (), free: list[str] = (), since: int | None = None, roster: str = "", rescan: bool = False, hints: dict | None = None) -> dict:
    """도중에 막히면 이미 만든 사본을 치운다. known은 이 글이 거쳐 온 다른 대화의 이름표, free는 교사가 가리지 말라고 한 말이다.
    교사가 확인 창에서 본 이름표를 그대로 이어 쓸 때, since는 그 창을 열기 전에 이름표에 있던 짝의 수다.
    roster는 교사가 등록해 둔 학생 명단이다. rescan이면 명단이 바뀐 뒤 처음 보내는 것이라 먼저 놓아 둔 자료도 명단으로 다시 살핀다."""
    made: list[Path] = []
    try:
        return _send(book_path, protect, texts, files, made, placed, hide, [Book(path) for path in known], free, since, roster=roster, rescan=rescan, hints=hints)
    except BaseException:
        for path in made:
            path.unlink(missing_ok=True)
        raise


def preview(book_path: str, protect: bool, texts: dict[str, str], files: list[dict], hide: list[str] = (), known: list[str] = (), free: list[str] = (), keep: str = "", roster: str = "", hints: dict | None = None) -> dict:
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
        out = _send(str(book), protect, texts, staged, [], [], hide, [Book(path) for path in known], free, ask_local=False, roster=roster, hints=hints)
        if keep and book.exists():
            shutil.copyfile(book, keep)
        return out


def _left(book: Book, copy: Path, lines: list[str], grids: list[list[list]]) -> bool:
    """가린 사본에 이름표가 아는 값이 남았는지. 글, 표의 칸, 글로 바꿀 수 없는 내용물까지 본다."""
    real = [p["real"].encode(code) for p in book.pairs if p["kind"] in PERSON and not p.get("given") and len(p["real"]) > 2 and re.fullmatch("[가-힣]+", p["real"]) for code in ("utf-8", "utf-16-le", "cp949")]
    return any(book.mask(line) != line for line in lines) or any(book.mask(v) != v for grid in grids for row in grid for v in row if isinstance(v, str)) or any(map(book.holds, _numbers(copy, grids))) or _hidden(copy.read_bytes(), real)


def _numbers(path: Path, grids: list[list[list]]):
    """숫자 칸과 JSON의 숫자 값. 87.5와 87.50처럼 적힌 글자가 다르면 따로 준다."""
    values = [v for grid in grids for row in grid for v in row]
    if path.suffix.lower() == ".json":
        def leaves(value):
            for v in value.values() if isinstance(value, dict) else value if isinstance(value, list) else ():
                yield from leaves(v)
            yield value
        values = leaves(_json(_decode(path.read_bytes())))
    found = (int(v) if isinstance(v, float) and v.is_integer() else v for v in values if isinstance(v, (int, float)) and not isinstance(v, bool))
    return {str(v): v for v in found}.values()


def _numeric(book: Book, path: Path, grids: list[list[list]]) -> None:
    """가릴 수가 숫자 칸에 있으면 그 수 전체를 짝 하나로 둔다. 수의 일부만 바꾸면 되돌릴 때 숫자가 글이 된다."""
    for value in filter(book.holds, sorted(_numbers(path, grids), key=lambda v: len(str(v)))):  # 짧은 수를 품은 긴 수는 뒤에 본다
        book.add(str(value), "번호")
        if pair := book._real.get(str(value)):
            pair["number"] = True


def _shown(lines: list[str], grids: list[list[list]]) -> str:
    """교사에게 보여 줄 보낸 내용. 숫자 칸은 글에 없으므로 그 줄을 덧붙인다."""
    rows = [" | ".join(str(v) for v in row if v not in (None, "")) for grid in grids for row in grid if any(isinstance(v, (int, float)) for v in row)]
    return "\n".join(line for line in [*lines, *rows] if line.strip())


def _delicate(book: Book, lines: list[str]) -> bool:
    """누군가의 상담, 학교폭력, 건강 이야기인지. '진로진학상담부'나 규정의 '학교폭력'처럼 사람 없이 나온 말로는 알리지 않는다."""
    return any(SENSITIVE.search(line) and re.search(r"\[(?:학생|보호자|학번)(?:이름)?\d+\]", book.mask("\n".join(lines[max(0, n - 3):n + 4]))) for n, line in enumerate(lines))


def choices(book, hide, free, others, listed):
    # 교사가 가리지 말라고 한 말. 이미 가명으로 보낸 말, 다른 대화가 개인정보로 아는 말, 가리라고도 한 말은 풀지 않는다.
    hidden = {re.sub(r"[ \u00a0]", "", word) for word in hide}
    refused = [w for w in dict.fromkeys(word.strip() for word in free) if w and (w in listed or w in book._real or re.sub(r"[ \u00a0]", "", w) in hidden or any(w in other._real for other in others))]
    book.keep = [w for w in dict.fromkeys([*book.keep, *(w for w in (word.strip() for word in free) if w and w not in refused)]) if re.sub(r"[ \u00a0]", "", w) not in hidden]  # 가리라고 한 말이 이긴다
    book.keep = [w for w in book.keep if w not in listed and not any(w in other._real for other in others)]  # 이 말을 전한 대화가 개인정보로 아는 말은 여기서 풀어 두었어도 가린다
    return refused


def _discover(book, texts, hints, files, contents, hide, free, others, roster, listed_words=(), placed=(), rescan=False, marked=False):
    had = len(book.pairs)
    everything = [*texts, *(Path(f["name"]).stem.replace("_", " ") for f in files), *(t for c in contents for t in c[0])]
    tables = [grid for c in contents for grid in c[1]]
    whole = "\n".join([*everything, *(str(v) for grid in tables for row in grid for v in row)])
    book.taken = re.sub(r"[ \u00a0]", "", whole)
    book.note(whole)
    refused = choices(book, hide, free, others, listed_words)
    for word in hide:  # 교사가 직접 알려 준 말
        book.add(word, "이름", explicit=True)
    for other in others:
        book.learn(other, whole, False)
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
        fresh = ["" if hint == "seen" else text for text, hint in zip(everything, hints)] + everything[len(texts):]
        sources = [{"typed": "말", "title": "말: 제목"}.get(hint, "앱") for hint in hints]
        sources.extend(range(len(files)))
        sources.extend(n for n, c in enumerate(contents) for _ in c[0])
        names = find(book, fresh, tables, (sources, [n for n, c in enumerate(contents) for _ in c[1]]))
    if said:
        names.recall("\n".join(said))
        book.link_given(names)
        for text in said:
            _find_shapes(book, text, False)  # 도구가 돌려준 단 너비 등을 학번으로 보지 않는다
    old, known = "", [book, *others]
    if roster:  # 등록해 둔 학생은 자동으로 찾지 못했어도 가린다
        import roster as listed
        if rescan:
            old = "\n".join(str(t) for path in map(Path, placed) for c in [extract(path)] for t in (path.stem, *c[0], *(v for grid in c[1] for row in grid for v in row)))
        known.append(listed.apply(book, names, roster, whole, tables, old))
    for other in others:  # 다른 대화가 아는 짧은 이름. 학교 안 AI에 묻기 전에 배워야 그 글에도 가려져 간다
        book.learn(other, whole, True)
    # 명단이나 다른 대화에서 뒤늦게 얻은 이름도 사본을 만들기 전에 같은 순서로 찾는다.
    if seen or len(book.pairs) > had:
        _find_variants(book, everything)
    _find_numbers(book, everything)  # 이어받은 이름 옆의 학번도 학교 안 AI에 묻기 전에 가린다
    return everything, names, refused, known


def underline(book, text, hide, free, others, roster):
    """보낼 때와 같은 순서로 사본에서 바꾸며 원문의 UTF-16 경계를 따라간다."""
    _discover(book, [text], ["typed"], [], [], hide, free, others, roster)
    book.align([], len(book.pairs))
    edges, changes, spans = [0], [], []
    for char in text:
        edges.append(edges[-1] + (2 if ord(char) > 0xffff else 1))
    guarded = book.guard(text, changes)
    for start, end, size in reversed(changes):
        spans.append([edges[start], edges[end], None])
        edges[start:end] = [edges[start]] * size  # 새 표기 안쪽은 mask가 건너뛴다.
    book.mask_words(guarded, (edges, spans))
    return sorted(spans)


def _send(book_path: str, protect: bool, texts: dict[str, str], files: list[dict], made: list[Path], placed: list[str], hide: list[str], others: list[Book], free: list[str] = (), since: int | None = None, ask_local: bool = True, roster: str = "", rescan: bool = False, listed_words=(), marked: bool = False, hints: dict | None = None) -> dict:
    """AI에게 보낼 글과 파일 사본을 만든다. files는 {path, name, folder}, placed는 AI 폴더에 이미 있는 파일.
    marked면 내준 표기는 그대로 둔다."""
    if not protect:  # 교사가 보호를 끈 일은 찾지도 바꾸지도 않고 그대로 보낸다. 읽지 못하는 파일도 막지 않는다. 먼저 놓은 사본도 건드리지 않는다
        sent, parts = [], [text.split("\n") for text in texts.values()]
        for file in files:
            source, target = Path(file["path"]), Path(file["folder"]) / file["name"]
            _write(target, source.read_bytes())
            made.append(target)
            try:
                content = extract(source)
            except Exception:
                sent.append({"name": file["name"], "text": "(글로 읽지 못해 원본 그대로 놓은 파일입니다.)"})
                continue
            sent.append({"name": file["name"], "text": _shown(*content)})
            if not file.get("form"):  # 학교 양식은 모든 일에 놓으므로 민감하다고 알리지 않는다
                parts += [[file["name"], *content[0]], [" | ".join(str(v) for v in row if v not in (None, "")) for grid in content[1] for row in grid]]
        return {"texts": texts, "files": sent, "count": {}, "sensitive": any(SENSITIVE.search(line) for part in parts for line in part), "local": ""}
    for file in files:
        if Path(file["path"]).suffix.lower() not in READABLE:
            raise EditError(f"아직 읽지 못하는 형식이라 보내지 않았습니다: {file['name']}. 한글 문서는 hwpx로 저장해 주세요.")
    if marked:  # 도구가 설정 파일 등을 글로 돌려줄 때 한글이 이스케이프되어 있을 수 있다.
        texts = {k: _unescape(v) for k, v in texts.items()}
    contents = [extract(Path(f["path"])) for f in files]
    # 학교 양식은 모든 일에 놓으므로, 학교폭력 양식이 있다고 일마다 민감하다고 알리지 않는다.
    parts = [text.split("\n") for text in texts.values()] + [part for f, c in zip(files, contents) if not f.get("form") for part in ([f["name"], *c[0]], [" | ".join(str(v) for v in row if v not in (None, "")) for grid in c[1] for row in grid])]
    book = Book(book_path)
    had = len(book.pairs)  # 이미 있던 짝의 가명은 AI가 받았을 수 있어 바꾸지 않는다. since는 놓인 사본을 다시 가릴 범위만 정한다
    before = had if since is None else min(since, had)
    hints = hints or {}
    roles = [hints.get(k) for k in texts]
    # 에이전트는 말마다 지난 대화와 도구 설명을 통째로 다시 보낸다. 이 범위에서 이미 읽은 글은 다시 읽지 않는다.
    # 느려지기만 하는 것이 아니라, 옆의 글이 달라졌다고 지난 글의 낱말을 뒤늦게 이름으로 보면 이미 나간 말이 되어 대화가 끊긴다.
    # marked면 표기를 펼쳐 읽으므로 같은 글자라도 다른 글이다.
    marks, had_read = [_mark(("표기\n" if marked else "") + v) for v in texts.values()], set(book.read)
    known_roles = ["seen" if mark in had_read else role for mark, role in zip(marks, roles)]
    everything, names, refused, books = _discover(book, texts.values(), known_roles, files, contents, hide, free, others, roster, listed_words, placed, rescan, marked)
    known = len(book.pairs)
    given = [c for f, c in zip(files, contents) if not f.get("form")]
    fresh = [v for v, hint in zip(texts.values(), known_roles) if hint != "seen"]
    book.read = list(dict.fromkeys([*book.read, *(mark for mark, hint in zip(marks, known_roles) if hint != "seen")]))[-20000:]
    local = "" if not ask_local or not (fresh or given) else more(book, [*fresh, *(Path(f["name"]).stem.replace("_", " ") for f in files if not f.get("form")), *(t for c in given for t in c[0])], [grid for c in given for grid in c[1]])
    if len(book.pairs) > known:
        _find_variants(book, everything)
        _find_numbers(book, everything)  # 학교 안 AI가 더 찾은 이름 옆의 학번
    for file, content in zip(files, contents):
        _numeric(book, Path(file["path"]), content[1])
    book.align([" | ".join(str(v) for v in row if v not in (None, "")) for c in contents for grid in c[1] for row in grid], had)
    sensitive = any(SENSITIVE.search(t) for t, hint in zip(texts.values(), roles) if hint == "typed") or any(_delicate(book, part) for part in parts)  # 교사가 직접 쓴 말은 이름이 없어도 본다
    new = [p for p in book.pairs[before:] if not p.get("literal")]  # 원래 적힌 표기를 바꿔 둔 짝은 새로 안 개인정보가 아니다
    count: dict[str, int] = {}
    for p in (p for p in new if not p.get("given")):
        count[p["kind"]] = count.get(p["kind"], 0) + 1
    questions = [*_questions(book, names), *_split(books, book.keep, [(f["name"], sha256(Path(f["path"]).read_bytes()).hexdigest()[:12], c) for f, c in zip(files, contents) if Path(f["path"]).suffix.lower() in (".hwpx", ".xlsx")])] if files and not ask_local else []  # 글 파일은 줄마다 다른 자료다
    guard = (lambda text: text) if marked else book.guard
    sent, names = [], set()
    for file, content in zip(files, contents):
        stem, ext = os.path.splitext(file["name"])
        stem = book.mask(guard(stem).replace("_", "\u0001 ")).replace("\u0001 ", "_")
        name, n = stem + ext, 2
        while (file["folder"], name.lower()) in names or (Path(file["folder"]) / name).exists():
            name, n = f"{stem} ({n}){ext}", n + 1
        names.add((file["folder"], name.lower()))
        target = Path(file["folder"]) / name
        source = Path(file["path"])
        if not marked and any(guard(line) != line for line in content[0]):
            source = Path(book_path).with_name(f".{os.getpid()}{ext}")
            source.write_bytes(convert(Path(file["path"]), book.guard, literal=True))
        try:
            _write(target, convert(source, book.place))
        finally:
            if source != Path(file["path"]):
                source.unlink()
        made.append(target)
        lines, grids = extract(target)
        if _left(book, target, lines, grids):
            raise EditError(f"가리지 못한 내용이 남아 보내지 않았습니다: {file['name']}")
        sent.append({"name": name, "text": _shown(lines, grids)})
    moved = {}
    for path in map(Path, placed if new or rescan else ()):  # 이번에 새로 알게 된 이름이 전에 놓은 사본에 있으면 마저 바꾼다
        path.write_bytes(convert(path, book.place))
        name = book.mask(path.stem.replace("_", "\u0001 ")).replace("\u0001 ", "_") + path.suffix
        if name != path.name and path.parent.name in ("자료", "결과", "작업", "양식", "공통"):  # 등록한 양식 폴더 안의 이름은 도구가 쓴다
            while path.with_name(name).exists():
                name = "새 " + name
            path.rename(path.with_name(name))
            moved[str(path)] = name
        else:
            moved[str(path)] = path.name
    # 도구와 담당이 돌려준 글에는 이미 보낸 가명이 섞여 있다. mask가 그 사이의 새 글만 바꾼다.
    if not marked:
        texts = {k: book.guard(v) for k, v in texts.items()}  # 원본 자료에 적힌 표시는 글자 그대로 보존한다
    book.save()
    return {"added": [p["real"] for p in new], "pairs": [{"real": p["real"], "fake": p["fake"], "kind": p["kind"]} for p in new if not p.get("given")], "unsure": [p["fake"] for p in new if p.get("unsure") and not p.get("given")], "questions": questions,
            "refused": refused, "moved": moved, "texts": {k: book.mask_words(v) if hints.get(k) == "typed" else book.mask(v) for k, v in texts.items()}, "files": sent, "count": count, "sensitive": sensitive, "local": local, "before": before}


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
        if file.suffix.lower() == ".json":
            try:
                json.loads(_decode(file.read_bytes()))
            except ValueError:  # 도구가 쓰다 만 설정은 글로 보고 가린다
                text = _decode(file.read_bytes())
                if (new := book.mask(text)) != text:
                    file.write_text(new, encoding="utf-8")
                    changed.append(str(file))
                continue
        lines, grids = extract(file)
        if _left(book, file, lines, grids):
            _numeric(book, file, grids)
            file.write_bytes(convert(file, book.place))
        elif file.suffix.lower() not in TEXT:
            # 도구가 사본을 다시 저장하며 썸네일이나 작성자를 붙였을 수 있다.
            data = file.read_bytes()
            cleaned = _zip_texts(data, None)
            if cleaned == data:
                continue
            file.write_bytes(cleaned)
        else:
            continue
        if _left(book, file, *extract(file)):
            raise EditError(f"가리지 못한 내용이 남았습니다: {file.name}")
        changed.append(str(file))
    if changed or len(book.plain) > known:
        book.save()
    return changed


# 답 글 속의 주소. 여기 든 표시는 되돌리지 않는다. 실명이 든 주소를 누르면 그 이름이 바깥으로 나간다(화면의 links와 같이 '|'에서 끊고, 그보다 넓게 잡는다).
# 문서도 같게 하되, 글 조각마다 보므로 주소와 표시가 서로 다른 서식 조각에 있으면 알아보지 못한다(한계).
LINKS = re.compile(r"((?:https?://|www\.|mailto:)[^\s<>\"'`|]+)", re.I)


def _outside_links(text: str, change) -> str:
    return "".join(piece if n % 2 else change(piece) for n, piece in enumerate(LINKS.split(text) if LINKS.search(text) else [text]))


def receive(book_path: str, texts: dict[str, str], files: list[dict]) -> dict:
    """AI가 만든 글과 파일에 원래 값을 채운다. files는 {path, target}."""
    book, unknown = Book(book_path), set()
    numbers = {p["fake"]: json.loads(p["real"]) for p in book.pairs if p.get("number") and NUMBER.fullmatch(p["real"])}
    for file in files:
        path = Path(file["path"])
        if path.suffix.lower() in READABLE:
            unknown.update(book.unknown("\n".join(extract(path)[0])))
            made = convert(path, lambda text: _outside_links(text, lambda piece: book.unmask(piece, False)), lambda old, new: numbers.get(old, new), final=True)
            if any(p.get("literal") for p in book.pairs):  # 먼저 되돌리면 "학생A"가 다시 실명으로 바뀐다
                made = convert(path, book.unguard, data=made, final=True, literal=True)
            _write(Path(file["target"]), made)
        else:
            _write(Path(file["target"]), path.read_bytes())
    unknown.update(v for text in texts.values() for v in book.unknown(text))
    return {"texts": {k: _outside_links(v, book.unmask) for k, v in texts.items()}, "unknown": sorted(unknown)}


TOKEN = re.compile(r"(?:학생|교사|보호자) ?(?!(?:AI|IT|PC|TV|ID|QR|SW|CT|PE)(?![A-Z]))[A-Z]{1,3}(?![A-Za-z0-9])|(?<![A-Za-z])(?!(?:AI|IT|PC|TV|ID|QR|SW|CT|PE)(?![A-Z]))[A-Z]{1,3} ?(?:학생|교사|보호자)|\[(?:" + "|".join(KINDS) + r")[1-9]\d{0,5}\]")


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
        book, others = Book(), [Book(other) for other in known]
        whole = "\n".join([source.stem, *lines, *(str(v) for grid in tables for row in grid for v in row)])
        for other in others:
            book.learn(other, whole, False)
        find(book, [source.stem.replace("_", " "), *lines], tables)
        for other in others:  # 이름만 부른 말은 온전한 이름을 다 찾은 뒤에 잇는다. _send와 같은 차례다
            book.learn(other, whole, True)
        # 일할 때 이름을 바꾼 사본을 만들 수 있는 파일인지 미리 해 본다. 안 되는 양식은 모든 일을 막는다.
        try:
            _write(copy, convert(made, book.mask))
            left = _left(book, copy, *extract(copy))  # 보낼 때와 같은 검사
        except Exception as error:
            raise EditError("이름이나 번호를 바꾼 사본을 만들 수 없어 넣지 않았습니다. 시트 이름에 학번이나 연락처 같은 번호가 있으면 바꿔 주세요.") from error
        if left:
            raise EditError("이름이나 연락처를 다 바꾸지 못해 넣지 않았습니다. 내용을 비운 양식을 넣어 주세요.")
    except BaseException:
        made.unlink(missing_ok=True)
        raise
    finally:
        copy.unlink(missing_ok=True)
    return {"found": [p["real"] for p in book.pairs if not p.get("given")]}


def check(texts: list[str], before: list[str] = (), roster: str = "") -> dict:
    """여러 일에 걸쳐 남을 글에 사람이나 가명이 들어 있는지 본다. bad는 걸린 글의 차례다.

    before는 이미 확인한 고치기 전 글이다. 거기에 있던 말은 새로 들어온 것이 아니므로 걸지 않는다.
    다만 등록한 학생 이름은 전에 있던 말이어도 건다. 명단을 넣기 전에 확인한 글을 그 명단으로 다시 볼 수 있다."""
    found, bad = set(), []
    texts, before = [_unescape(t) for t in texts], [_unescape(t) for t in before]
    for number, text in enumerate(texts):
        book = Book()
        names = find(book, [text], [])
        hits = {m[0] for m in TOKEN.finditer(text)} | {p["real"] for p in book.pairs if not p.get("given")}
        if number < len(before):
            hits = {hit for hit in hits if hit not in before[number]}
        if roster:
            import roster as listed
            mine = Book()
            listed.apply(mine, names, roster, text)
            hits |= {p["real"] for p in mine.pairs if not p.get("given")}
        if hits:
            bad.append(number)
            found |= hits
    return {"found": sorted(found), "bad": bad}
