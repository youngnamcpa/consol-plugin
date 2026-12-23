# -*- coding: utf-8 -*-
"""원천 스캔 공통: 금액·날짜·계정명·거래처명·사업자번호 정규화(표준 라이브러리만).

금액은 원화 정수(int), 소수가 있으면 Decimal 로 둔다. float 를 쓰지 않는다.
변환에 실패한 값은 0 으로 삼키지 않고 ok=False 를 돌려 호출하는 쪽이 건수를 센다.
"""
import datetime as dt
import hashlib
import re
import unicodedata
from decimal import Decimal, InvalidOperation

_NUM_CLEAN = re.compile(r'[,\s₩￦$€¥£원]|KRW|USD|EUR|CNY|JPY', re.I)
_DASH = ('-', '‐', '–', '—', '－')


def to_num(v):
    """셀 값을 금액으로. 반환 (값, ok). 빈 칸·하이픈은 (0, True). 괄호·△·콤마·통화기호 처리."""
    if v is None or isinstance(v, bool):
        return 0, True
    if isinstance(v, int):
        return v, True
    if isinstance(v, float):
        if v != v:            # NaN
            return 0, False
        d = Decimal(repr(v)).quantize(Decimal('0.000001'))
        return _tidy(d), True
    if isinstance(v, Decimal):
        return _tidy(v), True
    if isinstance(v, (dt.date, dt.datetime)):
        return 0, False
    s = unicodedata.normalize('NFKC', str(v)).strip()
    if not s or s in _DASH:
        return 0, True
    neg = False
    if s.startswith('(') and s.endswith(')'):
        neg, s = True, s[1:-1]
    for mark in ('△', '▲', '▵'):
        if s.startswith(mark):
            neg, s = True, s[len(mark):]
    s = _NUM_CLEAN.sub('', s)
    if s.endswith('-'):                 # 끝 음수 표기(1,000-)
        neg, s = True, s[:-1]
    if s.startswith('-'):
        neg, s = (not neg) if neg else True, s[1:]
    if not s:
        return 0, False
    try:
        d = Decimal(s)
    except InvalidOperation:
        return 0, False
    return _tidy(-d if neg else d), True


def _tidy(d):
    if d == d.to_integral_value():
        return int(d)
    return d.normalize()


def is_number_cell(v):
    if isinstance(v, bool) or v is None:
        return False
    if isinstance(v, (int, float, Decimal)):
        return True
    s = str(v).strip()
    if not s or not re.search(r'\d', s):
        return False
    return to_num(s)[1] and not re.search(r'[가-힣A-Za-z]{2,}', s)


_D_ISO = re.compile(r'^(\d{4})\s*[-./년]\s*(\d{1,2})\s*[-./월]\s*(\d{1,2})\s*일?')
_D_8 = re.compile(r'^(\d{4})(\d{2})(\d{2})$')
_D_MD = re.compile(r'^(\d{1,2})\s*[-./월]\s*(\d{1,2})\s*일?$')


def parse_date(v, year_hint=None):
    """날짜 셀을 date 로. 실패하면 None. 엑셀 일련번호(1950~2100년 범위)도 받는다."""
    if v is None or v == '':
        return None
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        iv = int(v)
        if 19000101 <= iv <= 21001231:
            return parse_date(str(iv))
        if 18264 <= iv <= 73415:
            return dt.date(1899, 12, 30) + dt.timedelta(days=iv)
        return None
    s = unicodedata.normalize('NFKC', str(v)).strip()
    m = _D_ISO.match(s)
    try:
        if m:
            return dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        m = _D_8.match(s)
        if m:
            return dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        m = _D_MD.match(s)
        if m and year_hint:
            return dt.date(int(year_hint), int(m.group(1)), int(m.group(2)))
    except ValueError:
        return None
    return None


def norm_head(v):
    """머리글 정규화: 공백·괄호·밑줄·점·하이픈 제거, 소문자."""
    s = unicodedata.normalize('NFKC', str(v or ''))
    return re.sub(r'[\s_\-\.·()\[\]{}<>:/]', '', s).lower()


def code_str(v):
    """코드·전표번호를 원문 문자열로(앞자리 0 유지, 끝의 .0 제거)."""
    if v is None:
        return ''
    if isinstance(v, float) and v == int(v):
        return str(int(v))
    s = str(v).strip()
    if re.fullmatch(r'\d+\.0', s):
        s = s[:-2]
    return s


_ACCT_CODE_NAME = re.compile(r'^\s*[\[(]?\s*(\d{3,7}(?:\.\d{1,4})*)\s*[\])]?\s*[-.:]?\s*(\S.*)$')
_COST_PREFIX = re.compile(r'^(제|판|도|분|공|용)\)\s*')


def split_account(v):
    """계정 셀을 (코드, 원문 이름, 원가 구분 접두) 로. `[10800] 외상매출금`, `10800 외상매출금`, `제)원재료비`."""
    s = unicodedata.normalize('NFKC', str(v or '')).strip()
    if not s:
        return '', '', ''
    code = ''
    m = _ACCT_CODE_NAME.match(s)
    if m and not re.fullmatch(r'\d+', s):
        code, s = m.group(1), m.group(2).strip()
    pre = ''
    m = _COST_PREFIX.match(s)
    if m:
        pre, s = m.group(1), s[m.end():]
    return code, s, pre


def norm_account(v):
    """계정명 정규화: 앞 번호(Ⅰ. 1) 가.) 제거, 글자 사이 공백 제거, 전각 반각."""
    s = unicodedata.normalize('NFKC', str(v or '')).strip()
    s = re.sub(r'^([ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+|\d{1,2}|[가나다라마바사])[\.\)]\s*', '', s)
    s = re.sub(r'\s+', '', s)
    return s


def brn_of(v):
    """사업자번호 칸 값을 (종류, 값). 종류 brn(10자리), personal(13자리, 값은 해시), other, ''."""
    s = re.sub(r'\D', '', unicodedata.normalize('NFKC', str(v or '')))
    if not s:
        return '', ''
    if len(s) == 10:
        return 'brn', s
    if len(s) == 13:
        return 'personal', 'H' + hashlib.sha256(s.encode()).hexdigest()[:12]
    return 'other', s


def brn_mask(b):
    """화면 표시용 사업자번호: 앞 5자리만."""
    if not b:
        return ''
    if b.startswith('H'):
        return '개인번호(가림)'
    if len(b) == 10:
        return f'{b[:3]}-{b[3:5]}-*****'
    return '*' * len(b)


LEGAL = ['주식회사', '유한회사', '유한책임회사', '합자회사', '합명회사', '사단법인', '재단법인', '농업회사법인', '영농조합법인',
         '株式会社', '股份有限公司', '有限责任公司', '有限公司', '股份公司', '股份']
LEGAL_ABBR = re.compile(r'[(（]\s*(주|유|사|재|株|有)\s*[)）]|㈜|㈔|㈕|\b주\)')
LEGAL_EN = re.compile(r'\b(co\.?\s*,?\s*ltd\.?|company\s+limited|corporation|corp\.?|inc\.?|incorporated|llc|l\.l\.c\.|ltd\.?|limited|'
                      r'gmbh|pte\.?|plc|s\.?a\.?|b\.?v\.?|ag|co\.?)\b', re.I)
_PAREN = re.compile(r'[(（\[【][^)）\]】]*[)）\]】]')
_OLD = re.compile(r'[(（]\s*(?:구|舊|前|옛)\s*[.:)]?\s*([^)）]+)[)）]')


def old_names(name):
    """`(구.옛이름)` 부기에서 옛 이름을 꺼낸다."""
    return [m.group(1).strip() for m in _OLD.finditer(unicodedata.normalize('NFKC', str(name or '')))]


def norm_party(name):
    """거래처명 정규화(법인 형태어·괄호 부기·끝 숫자(계좌번호) 제거, 전각 반각, 공백·문장부호 제거, 소문자)."""
    s = unicodedata.normalize('NFKC', str(name or ''))
    s = LEGAL_ABBR.sub(' ', s)
    s = s.replace('㈜', ' ')
    s = _PAREN.sub(' ', s)
    for w in LEGAL:
        s = s.replace(w, ' ')
    s = LEGAL_EN.sub(' ', s)
    s = re.sub(r'[\d\-]{5,}\s*$', ' ', s)          # 끝 계좌번호
    s = re.sub(r'[\s\W_]+', '', s)
    return s.lower()


def col_letter(i):
    """0부터 열 번호를 엑셀 열 문자로."""
    s, i = '', i + 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def sha_file(path):
    h = hashlib.sha256()
    with open(path, 'rb') as fh:
        for b in iter(lambda: fh.read(1 << 20), b''):
            h.update(b)
    return h.hexdigest()


# ---------------------------------------------------------------- 사용자 문구(확인용 엑셀·여쭐 내용·명령 출력)
GATE_KR = {'PASS': '맞음', 'FAIL': '차이 있음', 'INFO': '참고'}
GATE_NAME = {'L00': '단위 환산', 'L01': '전표별 차대', 'L02': '합계 줄', 'L03': '원장 잔액 재계산', 'L04': '분개장 집계와 잔액 자료',
             'L05': '거래처 합과 시산표', 'L06': '행 수', 'L07': '시산표 차대', 'L08': '금액·날짜 변환', 'L09': '기간 밖 일자'}


def josa(word, a, b):
    """받침 있으면 a, 없으면 b (예: 과/와, 을/를, 이/가, 은/는). '로/으로' 는 josa(w, '으로', '로')(ㄹ 받침은 '로')."""
    w = str(word or '').strip()
    base = re.sub(r'\([^()]*\)$', '', w).strip() or w      # '알파소재(P)' 는 '알파소재' 로 받침을 본다
    ch = base[-1] if base else ''
    if '가' <= ch <= '힣':
        jong = (ord(ch) - 0xAC00) % 28
        if a == '으로' and jong == 8:
            return w + b
        return w + (a if jong else b)
    if ch.isdigit():
        return w + (a if ch in '0136780' else b)
    return w + a


def co_label(code, name=None):
    """문구용 회사 표시: 회사명(코드). 이름을 모르면 코드."""
    code = '' if code is None else str(code)
    name = str(name or '').strip()
    if name and name != code:
        return f'{name}({code})' if code else name
    return code


def won(v):
    """금액 문구: 천단위 콤마와 원."""
    try:
        return f'{int(round(float(v))):,}원'
    except (TypeError, ValueError):
        return str(v)


def gate_kr(g):
    """검증 한 건을 사용자 문구로(코드 대신 이름, PASS/FAIL 대신 맞음/차이 있음)."""
    name = GATE_NAME.get(g.get('코드')) or g.get('내용') or ''
    return f"{name} {GATE_KR.get(g.get('결과'), g.get('결과') or '')}".strip()


_GATE_WORD = re.compile(r'\b(PASS|FAIL|INFO)\b')
_GATE_CODE = re.compile(r'(?<![A-Za-z0-9])L(\d{2})(?!\d)\s*')


def for_user(obj):
    """명령 출력용: 파일 경로는 파일 이름만, 검증 코드·영문 판정은 우리말로."""
    import os
    if isinstance(obj, dict):
        if '코드' in obj and '결과' in obj and str(obj.get('결과')) in GATE_KR:
            d = {k: v for k, v in obj.items() if k not in ('코드',)}
            d['내용'] = GATE_NAME.get(obj['코드']) or obj.get('내용')
            d['결과'] = GATE_KR[obj['결과']]
            return {k: for_user(v) for k, v in d.items()}
        return {k: for_user(v) for k, v in obj.items() if k != '코드' or not _GATE_CODE.fullmatch(str(v))}
    if isinstance(obj, (list, tuple)):
        return [for_user(v) for v in obj]
    if isinstance(obj, str):
        s = obj
        if (os.sep in s or (os.altsep and os.altsep in s)) and (os.path.isabs(s) or re.search(r'\.(json|xlsx|csv)$', s)):
            return os.path.basename(s)
        s = _GATE_CODE.sub(lambda m: (GATE_NAME.get('L' + m.group(1), '') + ' ') if ('L' + m.group(1)) in GATE_NAME else m.group(0), s)
        return _GATE_WORD.sub(lambda m: GATE_KR[m.group(1)], s).strip()
    if isinstance(obj, (dt.date, dt.datetime)):
        return obj.isoformat()[:10]
    return obj


def emit(rep):
    """명령 출력(JSON, 사용자 문구로 다듬음)."""
    import json
    print(json.dumps(for_user(rep), ensure_ascii=False, indent=1, default=str))
