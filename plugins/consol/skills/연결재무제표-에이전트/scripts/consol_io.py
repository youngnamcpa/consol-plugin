# -*- coding: utf-8 -*-
"""입력 폴더 규약: 빈 템플릿 생성과 읽기.

폴더 구성 (파일명 앞 두 자리로 찾는다. 뒤 이름은 자유)
  00_연결구조.xlsx    설정 / 회사 / 취득시 자본 / 공시계정(선택)
  01_회사별.xlsx      잔액 / CF            (또는 01_회사별/ 폴더 안에 회사별 파일 <회사코드>_*.xlsx, 시트 잔액·CF)
  02_내부거래.xlsx    채권채무 / 수익비용 / 미실현_재고 / 미실현_유형자산 / 배당 / CF내부거래   (없으면 내부거래 없음)
  03_PPA.xlsx         PPA                   (없으면 공정가치 차액 없음)
  04_전기연결/        연결이월_*.json (전기 실행 산출) 또는 *.xlsx 의 개시자본 시트   (첫 기준일 이전 취득분이 있으면 필요)
  05_환율.xlsx        환율                  (해외종속기업이 없으면 없어도 됨)
  06_수기조정.xlsx    수기조정              (선택)
  07_지분변동.xlsx    지분변동              (선택, 00_연결구조 지분변동 시트와 같은 양식. 지배력 유지 지분변동 이벤트)
"""
import glob
import json
import os

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as CL

import consol_common
from consol_common import SETTINGS, KMAX, s_
import consol_acq
import consol_assoc
import consol_eqm
import consol_ict
import consol_events
import consol_fx
import consol_policy
import consol_pref
import consol_structure

FONT = '나눔바른고딕'
HDR = PatternFill('solid', fgColor='FF000000')
KEY = PatternFill('solid', fgColor='FFFFF2CC')
THIN = Side(style='thin', color='FFBFBFBF')
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
NUM = '#,##0;[Red](#,##0);-'

POLICY_HEAD = ['정책 필드', '묶음', '설명', 'K-IFRS 기본값', '일반기업회계기준 기본값', '덮어쓰기 값(공란 = 기본값)', '허용값', '엔진 반영', '미반영 내용']
SCHEMA = {
    '00': ('연결구조', {
        '회사': ['회사코드', '회사명', '구분(지배/종속/관계기업/공동기업)', '기능통화', '법인세율', '지배기업 지분율', '투자주식 계정(지배 장부)',
               '취득일', '취득대가(표시통화)', '취득일 환율', '처분일', '처분대가(표시통화)', '처분일 환율', '처분일 현금(기능통화)',
               '투자 일시적차이 이연법인세 인식(Y/N)', '투자 세무기준액(표시통화, 공란 = 취득대가)', '투자 일시적차이 세율(공란 = 지배기업 세율)', '비고',
               '처분 후 잔여 지분율(공란 = 0. 잔여지분 처리는 지분변동 시트 지배력상실 행)', '영업권 내용연수(년, 일반기업회계기준 필수, 20 이하)',
               '투자주식 장부 기준(원가/지분법, 공란 = 원가)',
               '기초 이익잉여금 차이 처리(종속기업 기초 이익잉여금이 전기 연결 이월값과 다를 때 자본/당기손익, 공란 = 자본)',
               '지배력 판단 근거(지분율 50% 이하 종속기업: 계약, 의결권 위임, 사실상 지배력 등. 공란 = REVIEW)',
               '지배기업 장부 종속기업투자 손상차손(환입) 계정(지배기업 잔액의 그 종속기업 전용 손익 계정. 연결에서 되돌림, 공란 = 없음)',
               '지배기업 장부 손상차손누계액 계정(투자주식 차감 계정, 공란 = 투자주식 계정에서 직접 차감)',
               '투자 일시적차이 이연법인세 기초 잔액(전기말 연결, 부채 +, 자산 -. 이월 자료가 없을 때)',
               '기초 잔액 중 기타포괄손익으로 인식한 금액(부채 +, 자산 -)'],
        '취득시 자본': ['회사코드', '계정과목', '취득일 금액(기능통화, 정상잔액)', '비고',
                    '첫 기간 기초 금액(기능통화, 정상잔액, 전기말 마감후. 첫 기간 전 취득이고 이월 자료가 없을 때)'],
        '공시계정': ['공시계정', '표시구분', '표시순서', 'OCI 재분류(재분류/비재분류)', '표시구분(일반기업회계기준, 공란 = 자동)'],
        '정책': POLICY_HEAD,
        '지분법': consol_eqm.HEAD,
        consol_common.PEQ_SHEET: consol_common.PEQ_HEAD,
        '지분변동': consol_events.HEAD,
        consol_structure.SHEET: consol_structure.HEAD,
        consol_assoc.SHEET: consol_assoc.HEAD,
        consol_pref.SHEET: consol_pref.HEAD,
        consol_pref.PSHEET: consol_pref.PHEAD,
        consol_acq.SHEET: consol_acq.HEAD,
        consol_acq.CSHEET: consol_acq.CHEAD,
    }),
    '01': ('회사별', {
        '잔액': ['회사코드', '계정과목', '공시계정', '계정유형'] + [f'기준일{k + 1}' for k in range(KMAX)],
        'CF': ['회사코드', '기준일 번호', '활동(기초현금/영업/투자/재무/환율변동효과)', '구분', '항목', '금액(기능통화)', '연결태그(당기순이익/종속취득대가/종속처분대가/지분거래/이자수취/이자지급/배당수취/배당지급, 공란 = 일반)', '대상회사'],
    }),
    '02': ('내부거래', {
        '채권채무': ['기준일 번호', '채권회사', '채권 계정', '채권 금액(표시통화)', '채무회사', '채무 계정', '채무 금액(표시통화)', '적요'] + consol_common.IC_FX_HEAD,
        '수익비용': ['기준일 번호', '수익회사', '수익 계정', '수익 금액(표시통화)', '비용회사', '비용 계정', '비용 금액(표시통화)', '적요'] + consol_common.IC_FX_HEAD,
        '미실현_재고': ['기준일 번호', '판매회사', '매입회사', '기말 내부매입 재고(표시통화)', '매출총이익률', '재고 계정', '매출원가 계정',
                    '기초 미실현이익(선택, 첫 기준일만)', '적요',
                    '중복 평가충당금(매입회사 장부 재고평가충당금 중 미실현이익 해당분, 기말, 양수, 공란 = 0)',
                    '기초 중복 평가충당금(선택, 첫 기준일만, 기초 미실현이익을 적을 때)'],
        '미실현_유형자산': ['거래번호', '거래일', '판매회사', '매입회사', '매각대금(표시통화)', '판매회사 장부금액(표시통화)',
                      '매입회사 내용연수(월, 0 또는 공란 = 비상각 자산)', '자산 계정', '감가상각누계액 계정(비상각은 공란 가능)',
                      '감가상각비 계정(비상각은 공란 가능)', '처분이익 계정', '적요', '외부 처분일(연결실체 밖으로 팔린 날, 공란 = 보유)',
                      '상각 개시일(매입회사, 공란 = 거래일)', '연결 잔여 내용연수(월, 판매회사 장부금액을 연결에서 상각할 개월, 공란 = 매입회사 내용연수)',
                      '자본화 부대비용(매입회사가 자산에 넣은 이전·설치·운반비 중 연결에서 비용, 표시통화)', '부대비용 연결 비용 계정',
                      '부대비용 자본화일(공란 = 상각 개시일)',
                      '대체일(비상각 자산이 상각 자산으로 바뀐 날, 예: 건설중 완공, 공란 = 대체 없음)', '대체 후 내용연수(월, 대체일부터)',
                      '대체 후 자산 계정(공란 = 자산 계정)'],
        '배당': ['기준일 번호', '지급회사', '수취회사(회사코드/외부)', '지급 총액(표시통화)', '지배기업 수취액(표시통화)', '배당금수익 계정', '적요',
               '배당 구분(보통주/우선주/취득전, 공란 = 보통주)',
               '배당일(지분변동 이벤트가 있는 연도에 입력, 공란 = 이벤트 뒤 배당으로 가정)'],
        'CF내부거래': ['기준일 번호', '회사코드', '활동(영업/투자/재무/환율변동효과)', 'CF 항목', '제거액(표시통화, 그 회사 CF 부호)', '적요'],
        **consol_ict.SHEETS,
        consol_common.IC_EXP_SHEET: consol_common.IC_EXP_HEAD,
    }),
    '03': ('PPA', {
        'PPA': ['회사코드', '항목', '계정과목', '공정가치 차액(기능통화, 순자산 증가 +)', '상각(상각/비상각)', '내용연수(월)',
                '상각누계액 계정', '상각비 계정', '세율(공란 = 회사 세율)'],
        'PPA실현': consol_common.PPA_REAL_HEAD,
        '영업권손상': consol_common.GW_IMP_HEAD,
        consol_common.TAX_SHEET: consol_common.TAX_HEAD,
        consol_acq.MSHEET: consol_acq.MHEAD,
    }),
    '05': ('환율', {
        '환율': ['통화', '기준일 번호', '기말환율', '기간 평균환율', '회사코드(취득연도 평균 별도 시)'],
        consol_fx.HSHEET: consol_fx.HHEAD,
    }),
    '06': ('수기조정', {
        '수기조정': ['기준일 번호', '회사코드(블록, 공란 = 공통)', '시점태그', '적요', '계정과목', '계정유형(새 계정만)', '차변', '대변', '보조메모',
                  '비지배 배분(Y/N, 공란 = N. Y = 종속기업 장부 손익 조정이라 그 종속기업 조정 순이익에 넣어 비지배지분에 배분)'],
    }),
}
NUMCOLS = {
    '회사': (9, 12, 14, 16, 26, 27), '취득시 자본': (3, 5), consol_common.PEQ_SHEET: (5,), '잔액': tuple(range(5, 5 + KMAX)), 'CF': (6,),
    '채권채무': (4, 7, 10, 11), '수익비용': (4, 7, 10, 11), '미실현_재고': (4, 8, 10, 11), '미실현_유형자산': (5, 6, 16), '배당': (4, 5),
    'CF내부거래': (5,), 'PPA': (4,), '영업권손상': (3,), '수기조정': (7, 8), '개시자본': (3,), '지분법': tuple(range(3, 11)), '지분변동': (6, 8, 11, 28, 32, 33, 34, 35),
    consol_structure.SHEET: consol_structure.NUMCOLS,
    consol_assoc.SHEET: consol_assoc.NUMCOLS,
    consol_pref.SHEET: consol_pref.NUMCOLS, consol_pref.PSHEET: consol_pref.PNUMCOLS,
    consol_acq.SHEET: consol_acq.NUMCOLS, consol_acq.CSHEET: consol_acq.CNUMCOLS, consol_acq.MSHEET: consol_acq.MNUMCOLS,
    **consol_ict.NUMCOLS,
    consol_common.IC_EXP_SHEET: (5,),
}
DATECOLS = {consol_acq.MSHEET: consol_acq.MDATECOLS, '회사': (8, 11), '미실현_유형자산': (2, 13, 14, 18, 19), 'PPA실현': (3,), '지분변동': (2,), '배당': (9,), consol_structure.SHEET: consol_structure.DATECOLS, **consol_ict.DATECOLS}
# 머리행 허용값(드롭다운과 메모). (시트, 열 번호) : 값 목록
ALLOWED = {
    ('회사', 3): ['지배', '종속', '관계기업', '공동기업'],
    ('회사', 15): ['Y', 'N'],
    ('회사', 21): ['원가', '지분법'],
    ('회사', 22): ['자본', '당기손익'],
    ('수기조정', 10): ['Y', 'N'],
    ('잔액', 4): list(consol_common.TYPES),
    ('CF', 3): ['기초현금', '영업', '투자', '재무', '환율변동효과'],
    (consol_common.PEQ_SHEET, 2): ['준비금 전입', '이익소각', '기타포괄손익 대체', '기타'],
    ('CF', 7): ['당기순이익', '종속취득대가', '종속처분대가', consol_events.CF_TAG, '이자수취', '이자지급', '배당수취', '배당지급'],
    ('지분변동', 3): [k for k in consol_events.TYPES],
    ('지분변동', 7): ['Y', 'N'],
    ('배당', 8): ['보통주', '우선주', '취득전'],
    ('PPA', 5): ['상각', '비상각'],
    ('CF내부거래', 3): ['영업', '투자', '재무', '환율변동효과'],
    (consol_common.IC_EXP_SHEET, 2): ['채권채무', '수익비용'],
    (consol_common.IC_EXP_SHEET, 6): list(consol_common.IC_EXP_CAUSES),
    ('공시계정', 4): ['재분류', '비재분류'],
}
# 작성 예시(작성예시 시트에 둔다. 엔진은 읽지 않는다). 시트 : (설명, 예시 행 목록)
EXAMPLES = {
    '00': {
        '회사': ('지배기업 P, 국내 종속 S1(80%), 해외 종속 S2(60%, USD). 지분율은 지배기업 직접 보유분. 소유관계 시트에 행이 있는 종속기업은 여기 지분율을 읽지 않음(엔진이 유효지분율로 채움)',
                [['P', '지배기업', '지배', 'KRW', 0.22, None, None],
                 ['S1', '종속기업1', '종속', 'KRW', 0.22, 0.8, '종속기업투자주식', '2024-07-01', 1000000000],
                 ['S2', '종속기업2', '종속', 'USD', 0.21, 0.6, '종속기업투자주식', '2024-03-31', 1500000000, 1350]]),
        '취득시 자본': ('취득일 종속기업 자본 계정(기능통화, 정상잔액 양수)',
                    [['S1', '자본금', 500000000], ['S1', '미처분이익잉여금', 300000000]]),
        '지분변동': ('같은 처분손익 계정을 두 건이 쓰면 끝 칸(지배기업 장부 처분손익 금액)에 건별 금액을 적는다',
                 [['S1', '2025-06-30', '추가취득', 0.8, 0.9, 120000000, 'Y'],
                  ['S2', '2025-09-30', '일부처분', 0.6, 0.5, 300000000, 'Y', None, None, None, None, '종속기업처분손익']]),
        consol_structure.SHEET: ('간접 보유가 있는 종속기업은 그 종속기업의 모든 보유분(지배기업 직접 보유 포함)을 행으로 적는다. 예: S3 을 P 가 20%, S1 이 50% 보유',
                                 [['P', 'S3', 0.2, '2024-12-31', None, '원가', '종속기업투자주식'],
                                  ['S1', 'S3', 0.5, '2024-12-31', None, '원가', '종속기업투자주식']]),
    },
    '01': {
        '잔액': ('PPA 공정가치 차액 계정(예 무형자산, 상각누계액)과 역할 계정은 그 종속기업 잔액에 0 이라도 한 줄 둔다. 공시계정 칸이 공시 줄 이름',
               [['P', '현금', '현금및현금성자산', '자산', 500000000],
                ['S1', '무형자산-고객관계', '무형자산', '자산', 0],
                ['S1', '종속기업처분손익', '종속기업처분손익', '수익', 0]]),
        'CF': ('기준일 번호 1 이 첫 기준일. 기초현금은 그 기간 개시 현금. 종속기업 취득대가 지급 행은 연결태그 종속취득대가와 대상회사',
               [['P', 1, '기초현금', None, '기초현금', 400000000],
                ['P', 1, '영업', '조정', '당기순이익', 120000000, '당기순이익'],
                ['P', 1, '투자', None, '종속기업투자의 취득', -1000000000, '종속취득대가', 'S1'],
                ['P', 1, '투자', None, '종속기업 지분 추가취득', -120000000, consol_events.CF_TAG]]),
    },
    '02': {
        '배당': ('지분변동이 있는 연도는 배당일을 적는다(이벤트 전후 지분율로 나눔)',
               [[1, 'S1', 'P', 50000000, 40000000, '배당금수익', '중간배당', '보통주', '2025-04-30']]),
    },
    '05': {
        '환율': ('기준일 번호는 1 부터. 첫 기간 기초환율 칸은 없다. 04_전기연결 이월 JSON 의 전기말 마감환율을 쓰고, 이월이 없으면 첫 기간 평균환율로 재구성(가정 행)',
               [['USD', 1, 1350, 1320], ['USD', 2, 1400, 1380]]),
    },
}


def _allowed_dv(ws, name, ncol, rows):
    """허용값이 있는 열에 드롭다운과 머리행 메모를 단다."""
    from openpyxl.comments import Comment
    from openpyxl.worksheet.datavalidation import DataValidation
    for j in range(1, ncol + 1):
        vals = ALLOWED.get((name, j))
        if not vals:
            continue
        txt = ','.join(vals)
        if len(txt) <= 250:
            dv = DataValidation(type='list', formula1=f'"{txt}"', allow_blank=True, showErrorMessage=False)
            dv.add(f'{CL(j)}2:{CL(j)}{rows + 1}')
            ws.add_data_validation(dv)
        ws[f'{CL(j)}1'].comment = Comment('허용값: ' + ', '.join(vals), '')


def _example_sheet(wb, pre, sheets):
    """작성예시 시트: 시트별 설명 한 줄, 머리행, 예시 행. 엔진은 이 시트를 읽지 않는다."""
    ex = EXAMPLES.get(pre)
    if not ex:
        return
    ws = wb.create_sheet('작성예시')
    ws.sheet_view.showGridLines = False
    r = 1
    _cell(ws, 'A1', '작성예시(엔진은 읽지 않음. 실제 입력은 각 시트 2행부터)', hdr=True)
    r = 3
    width = 1
    for name, (desc, rows) in ex.items():
        head = sheets[name]
        _cell(ws, f'A{r}', f'[{name}] {desc}')
        r += 1
        for j, h in enumerate(head, 1):
            _cell(ws, f'{CL(j)}{r}', h, hdr=True)
        width = max(width, len(head))
        for row in rows:
            r += 1
            for j, v in enumerate(row, 1):
                if isinstance(v, str) and len(v) == 10 and v[4] == '-' and v[7] == '-':
                    import datetime
                    v = datetime.date(int(v[:4]), int(v[5:7]), int(v[8:]))
                _cell(ws, f'{CL(j)}{r}', v, num=isinstance(v, (int, float)) and j in NUMCOLS.get(name, ()),
                      date=j in DATECOLS.get(name, ()))
                if isinstance(v, float) and v < 1:
                    ws[f'{CL(j)}{r}'].number_format = '0.00'
                elif isinstance(v, int) and j not in NUMCOLS.get(name, ()):
                    ws[f'{CL(j)}{r}'].number_format = '0'
        r += 2
    for j in range(1, width + 1):
        ws.column_dimensions[CL(j)].width = 18


OPEN_EQ_HEAD = ['기준일 번호(그 기간의 개시)', '공시계정(자본) 또는 비지배지분', '금액(정상잔액)']


def _cell(ws, ref, v=None, hdr=False, key=False, num=False, date=False):
    c = ws[ref]
    if v is not None:
        c.value = v
    c.font = Font(name=FONT, size=11, bold=hdr, color='FFFFFFFF' if hdr else None)
    if hdr:
        c.fill = HDR
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    elif key:
        c.fill = KEY
    if num:
        c.number_format = NUM
    if date:
        c.number_format = 'yyyy-mm-dd'
    c.border = BOX


def _sheet(wb, name, head, rows=40):
    ws = wb.create_sheet(name)
    ws.sheet_view.showGridLines = False
    for j, h in enumerate(head, 1):
        _cell(ws, f'{CL(j)}1', h, hdr=True)
        ws.column_dimensions[CL(j)].width = 18
    for r in range(2, rows + 2):
        for j in range(1, len(head) + 1):
            _cell(ws, f'{CL(j)}{r}', key=True, num=j in NUMCOLS.get(name, ()), date=j in DATECOLS.get(name, ()))
    _allowed_dv(ws, name, len(head), rows)
    ws.freeze_panes = 'A2'
    return ws


def _policy_sheet(wb, head):
    """정책 시트: 필드 목록과 기준별 기본값을 미리 채우고 덮어쓰기 칸만 노랑으로 둔다."""
    ws = wb.create_sheet('정책')
    ws.sheet_view.showGridLines = False
    for j, h in enumerate(head, 1):
        _cell(ws, f'{CL(j)}1', h, hdr=True)
    I, G = consol_policy.STD_IFRS, consol_policy.STD_GAAP
    rows = [(n, f['group'], f['desc'], f['defaults'][I], f['defaults'][G], None,
             f"K-IFRS {', '.join(map(str, f['allowed'][I]))} / 일반 {', '.join(map(str, f['allowed'][G]))}",
             consol_policy.STATUS_NAME[f['status']], f['gap']) for n, f in consol_policy.FIELDS.items()]
    rows.append((consol_policy.PARAM_GW_LIFE, '상계', '영업권 내용연수(년). 전 종속기업 공통값. 회사 시트 칸이 우선', '-', '입력 필수(기본값 없음)',
                 None, '0 초과 20 이하', '정액 상각(미입력 종속기업은 상각 안 함, REVIEW)', ''))
    rows.append((consol_policy.PARAM_EQTX_NAME, '지분변동', '지배력 유지 지분거래 차액 계정명(K-IFRS). 공시계정도 같은 이름', '지분거래차액',
                 '연결자본잉여금, 부족분 연결자본조정(고정)', None, '계정명', '구현(지분변동 이벤트)', ''))
    rows.append((consol_policy.PARAM_GW_PRORATE, '상계', '영업권 상각 기간 기준. 월할 = 취득일부터 월 단위, 연할 = 취득 회계연도 시작일부터', '-',
                 consol_policy.GW_PRORATE_VALUES[0], None, ', '.join(consol_policy.GW_PRORATE_VALUES), '구현', ''))
    rows.append((consol_policy.PARAM_MUTUAL, '구조', '종속기업 보유 지배기업 주식의 당기순이익 귀속. treasury = 자기주식법, simultaneous = 전통적 연립방정식(REVIEW)',
                 consol_policy.MUTUAL_VALUES[0], consol_policy.MUTUAL_VALUES[0], None, ', '.join(consol_policy.MUTUAL_VALUES), '구현(소유관계 시트)', ''))
    rows.append((consol_policy.PARAM_NCI_DENOM, '상계', '보통주 비지배 비례 몫 분모. gross = 식별가능 순자산 전액, net = 비적격 요소(우선주·기타) 측정액 차감(REVIEW)',
                 'gross', 'net', None, ', '.join(consol_policy.NCI_DENOM_VALUES), '구현(우선주 시트)', ''))
    for i, row in enumerate(rows, 2):
        for j, v in enumerate(row, 1):
            _cell(ws, f'{CL(j)}{i}', v, key=(j == 6))
    for c, wd in zip('ABCDEFGHI', (32, 10, 36, 20, 24, 22, 44, 26, 50)):
        ws.column_dimensions[c].width = wd
    ws.freeze_panes = 'B2'


def make_template(folder):
    """빈 입력 폴더를 만든다 (키인 칸 노랑)."""
    os.makedirs(folder, exist_ok=True)
    for pre, (title, sheets) in SCHEMA.items():
        wb = openpyxl.Workbook()
        wb.remove(wb.active)
        if pre == '00':
            ws = wb.create_sheet('설정')
            ws.sheet_view.showGridLines = False
            _cell(ws, 'A1', '항목', hdr=True)
            _cell(ws, 'B1', '값', hdr=True)
            for i, (k, v) in enumerate(SETTINGS, 2):
                _cell(ws, f'A{i}', k)
                _cell(ws, f'B{i}', v, key=True, date=k.startswith('기준일'))
            ws.column_dimensions['A'].width = 42
            ws.column_dimensions['B'].width = 30
        for name, head in sheets.items():
            if name == '정책':
                _policy_sheet(wb, head)
                continue
            _sheet(wb, name, head, rows=200 if name in ('잔액',) else 40)
        _example_sheet(wb, pre, sheets)
        wb.save(os.path.join(folder, f'{pre}_{title}.xlsx'))
    os.makedirs(os.path.join(folder, '04_전기연결'), exist_ok=True)
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    _sheet(wb, '개시자본', OPEN_EQ_HEAD)
    _sheet(wb, consol_common.CONF_SHEET, consol_common.CONF_HEAD)
    wb.save(os.path.join(folder, '04_전기연결', '개시자본.xlsx'))
    return folder


def _find(folder, pre):
    hits = sorted(glob.glob(os.path.join(folder, f'{pre}_*.xlsx')))
    hits = [h for h in hits if not os.path.basename(h).startswith('~$')]
    return hits[0] if hits else None


def _rows(ws, ncol):
    out = []
    for row in ws.iter_rows(min_row=2, max_col=ncol, values_only=True):
        row = list(row) + [None] * (ncol - len(row))
        if any(v not in (None, '') for v in row):
            out.append(row)
    return out


def read_folder(folder):
    """폴더를 읽어 원시 입력 dict 를 돌려준다. 필수 파일 누락은 errors 에 쌓는다."""
    raw = {'folder': os.path.abspath(folder), 'files': {}, 'errors': [], 'settings': dict(SETTINGS),
           'carry': [], 'open_equity': [], 'confirmed': []}
    for pre, (title, sheets) in SCHEMA.items():
        path = _find(folder, pre)
        raw['files'][pre] = path
        for name in sheets:
            raw[name] = []
        if pre == '01' and path is None and os.path.isdir(os.path.join(folder, '01_회사별')):
            # 회사별 파일 폴더: 파일마다 회사코드 열이 없을 수 있으므로 파일명 앞부분을 회사코드로 쓴다
            sub = os.path.join(folder, '01_회사별')
            raw['files'][pre] = sub
            for f in sorted(glob.glob(os.path.join(sub, '*.xlsx'))):
                if os.path.basename(f).startswith('~$'):
                    continue
                code = os.path.basename(f).split('_')[0]
                wb = openpyxl.load_workbook(f, data_only=True)
                for name, head in sheets.items():
                    if name not in wb.sheetnames:
                        continue
                    for row in _rows(wb[name], len(head)):
                        if s_(row[0]) == '':
                            row[0] = code
                        raw[name].append(row)
            continue
        if path is None:
            if pre in ('00', '01'):
                raw['errors'].append(f'필수 입력 파일 없음: {pre}_{title}.xlsx')
            continue
        wb = openpyxl.load_workbook(path, data_only=True)
        if pre == '00' and '설정' in wb.sheetnames:
            ws = wb['설정']
            for r in range(1, ws.max_row + 1):
                k, v = ws.cell(r, 1).value, ws.cell(r, 2).value
                if k and v not in (None, '') and s_(k) in raw['settings']:
                    raw['settings'][s_(k)] = v
        for name, head in sheets.items():
            raw[name] = _rows(wb[name], len(head)) if name in wb.sheetnames else []
    # 07_지분변동(선택): 00_연결구조 지분변동 시트 대신 별도 파일로 둘 때
    p7 = _find(folder, '07')
    raw['files']['07'] = p7
    if p7:
        wb = openpyxl.load_workbook(p7, data_only=True)
        if consol_events.SHEET in wb.sheetnames:
            raw[consol_events.SHEET] = raw.get(consol_events.SHEET, []) + _rows(wb[consol_events.SHEET], len(consol_events.HEAD))
    # 04_전기연결
    d4 = os.path.join(folder, '04_전기연결')
    raw['files']['04'] = d4 if os.path.isdir(d4) else None
    if os.path.isdir(d4):
        for f in sorted(glob.glob(os.path.join(d4, '연결이월_*.json'))):
            with open(f, encoding='utf-8') as fh:
                raw['carry'].append(json.load(fh))
        for f in sorted(glob.glob(os.path.join(d4, '*.xlsx'))):
            if os.path.basename(f).startswith('~$'):
                continue
            wb = openpyxl.load_workbook(f, data_only=True)
            if '개시자본' in wb.sheetnames:
                raw['open_equity'] += _rows(wb['개시자본'], 3)
            if consol_common.CONF_SHEET in wb.sheetnames:
                raw['confirmed'] += _rows(wb[consol_common.CONF_SHEET], len(consol_common.CONF_HEAD))
    return raw
