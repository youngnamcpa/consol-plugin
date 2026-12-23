# -*- coding: utf-8 -*-
"""연결재무제표 에이전트 공통: 상수, 부호 규약, 반올림, 날짜.

부호 규약 (엔진 내부)
  - 모든 금액은 차변 + / 대변 - 의 부호 금액(signed)으로 다룬다.
  - 입력 잔액은 정상잔액(양수)이므로 SIGN[유형] 을 곱해 부호 금액으로 바꾼다.
  - 분개 한 줄 = (계정, 부호 금액). 차변 = max(금액, 0), 대변 = max(-금액, 0).
"""
import datetime as dt
from decimal import Decimal, ROUND_HALF_UP

VERSION = 'v1.0'

TYPES = ('자산', '부채', '자본-기타', '자본-이익잉여금', '자본-OCI누계', '수익', '비용')
SIGN = {'자산': 1, '비용': 1, '부채': -1, '자본-기타': -1, '자본-이익잉여금': -1, '자본-OCI누계': -1, '수익': -1}
EQUITY = ('자본-기타', '자본-이익잉여금', '자본-OCI누계')
PL = ('수익', '비용')
ROMAN = ['Ⅰ', 'Ⅱ', 'Ⅲ', 'Ⅳ', 'Ⅴ', 'Ⅵ', 'Ⅶ', 'Ⅷ', 'Ⅸ', 'Ⅹ', 'XI', 'XII', 'XIII', 'XIV', 'XV', 'XVI']


def roman(i):
    """블록 번호(0부터). 1~10 은 종전 기호 Ⅰ~Ⅹ, 11 이상은 로마 숫자 문자열(상한 없음)."""
    n = int(i) + 1
    if n <= 10:
        return ROMAN[n - 1]
    out = ''
    for v, sym in ((1000, 'M'), (900, 'CM'), (500, 'D'), (400, 'CD'), (100, 'C'), (90, 'XC'), (50, 'L'), (40, 'XL'),
                   (10, 'X'), (9, 'IX'), (5, 'V'), (4, 'IV'), (1, 'I')):
        while n >= v:
            out += sym
            n -= v
    return out

# 설정 시트 항목 (항목, 기본값)
SETTINGS = [
    ('연결실체명', '연결실체'), ('지배기업 회사코드', None), ('표시통화', 'KRW'), ('회계연도 시작월', 1),
    ('잔액 기준(마감전/마감후)', '마감전'),
    ('기준일1', None), ('기준일2', None), ('기준일3', None), ('기준일4', None), ('기준일5', None), ('기준일6', None),
    ('이익잉여금 계정', '미처분이익잉여금'), ('비지배지분 계정', '비지배지분'), ('해외사업환산손익 계정', '해외사업환산손익'),
    ('영업권 계정', '영업권'), ('염가매수차익 계정', '염가매수차익'), ('이연법인세자산 계정', '이연법인세자산'),
    ('이연법인세부채 계정', '이연법인세부채'), ('법인세비용 계정', '법인세비용'), ('종속기업처분손익 계정', '종속기업처분손익'),
    ('현금 공시계정', '현금및현금성자산'),
    ('CF항목 배당금수취', '배당금의 수취'), ('CF항목 배당금지급', '배당금의 지급'), ('CF항목 배당금수익 조정', '배당금수익'),
    ('CF항목 종속기업 취득', '종속기업 취득으로 인한 순현금흐름'), ('CF항목 종속기업 처분', '종속기업 처분으로 인한 순현금흐름'),
    ('월할 기준일(이 날 이후 끝나면 그 달 포함)', 15), ('허용오차(원)', 1),
    ('적용기준(K-IFRS/일반기업회계기준, 공란 = K-IFRS)', None),
]
KMAX = 6

TECH_DISPOSAL = '처분 종속기업 순자산(재구성)'
# 03_PPA 추가 시트(선택). 시트가 없거나 비면 종전 결과 그대로
PPA_REAL_HEAD = ['회사코드', '항목(PPA 시트 항목명)', '실현일(외부 처분·판매일)', '실현 비율(취득일 공정가치 차액 대비, 0 초과 1 이하)',
                 '실현 손익 계정(처분손익 또는 매출원가)', '비고']
GW_IMP_HEAD = ['회사코드', '기준일 번호', '영업권 손상차손(기능통화, 회계연도 시작부터 그 기준일까지 누계, 양수)', '손상차손 계정(공란 = 영업권손상차손)', '비고']
GW_IMP_ACCT = '영업권손상차손'
IC_DIFF_BS = '내부거래 불일치(채권채무, 검토)'
IC_DIFF_PL = '내부거래 불일치(손익, 검토)'


def r0(x):
    """원 단위 사사오입(ROUND_HALF_UP). 엑셀 ROUND 와 같은 규칙."""
    return int(Decimal(repr(float(x))).quantize(Decimal('1'), rounding=ROUND_HALF_UP))


def to_date(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if isinstance(v, str) and v.strip():
        try:
            return dt.date.fromisoformat(v.strip()[:10])
        except ValueError:
            return None
    return None


def s_(v):
    return '' if v is None else str(v).strip()


def n_(v):
    if isinstance(v, bool):
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    if isinstance(v, str) and v.strip():
        try:
            return float(v.replace(',', '').strip())
        except ValueError:
            return 0.0
    return 0.0


def fy_start(d, start_month=1):
    y = d.year if d.month >= start_month else d.year - 1
    return dt.date(y, start_month, 1)


def fy_end(d, start_month=1):
    s = fy_start(d, start_month)
    nxt = dt.date(s.year + 1, s.month, 1)
    return nxt - dt.timedelta(days=1)


def fy_label(d, start_month=1):
    """회계연도 표기: 종료일이 속한 연도. 예 FY2025"""
    return f'FY{fy_end(d, start_month).year}'


def is_fy_end(d, start_month=1):
    return d == fy_end(d, start_month)


def months_between(start, end, half_day=15):
    """start 부터 end 까지 상각 개월 수. 시작월은 start.day <= half_day 면 포함, 종료월은 end.day >= half_day 면 포함."""
    if end < start:
        return 0
    m = (end.year * 12 + end.month) - (start.year * 12 + start.month) - 1
    m += 1 if start.day <= half_day else 0
    m += 1 if end.day >= half_day else 0
    return max(m, 0)
