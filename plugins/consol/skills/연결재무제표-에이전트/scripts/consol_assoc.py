# -*- coding: utf-8 -*-
"""관계기업·공동기업 지분법(연결 단계 한 줄 연결, 작업 단위 U20).

관계기업·공동기업은 연결실체가 아니다. 회사 열로 합산하지 않고 보유회사(지배기업 또는 종속기업)의 투자주식 한 줄과
지분법손익 한 줄로 반영한다. 보유회사 장부가 원가이면 연결조정분개(분개 종류 지분법)로 지분법 금액까지 조정하고,
보유회사 장부가 지분법이면 분개 없이 장부 금액과 엔진 재계산을 대사한다(차이 REVIEW).

입력 (기존 규약 시트를 그대로 쓰고 관계기업 시트를 더한다)
  00_연결구조 회사 시트   구분 = 관계기업 또는 공동기업. 기능통화, 법인세율(공정가치 차액 세율 기본값), 보유회사 지분율, 투자주식 계정(보유회사 장부),
                          취득일, 취득원가(표시통화), 취득일 환율, 처분일·처분대가·처분일 환율·처분 후 잔여 지분율(처분이 있을 때),
                          투자 일시적차이 이연법인세 인식(Y/N), 세무기준액, 세율, 투자차액 내용연수(년, 일반기업회계기준 필수),
                          보유회사 장부 기준(원가/지분법)
  00_연결구조 소유관계 시트  보유회사와 관계기업 행(종속기업이 보유하면 필수). 관계기업이 보유한 관계기업은 미실현 제거만(지분율 곱)
  00_연결구조 취득시 자본   피투자자 취득일 순자산(기능통화, 계정별)
  00_연결구조 관계기업 시트  기준일별 피투자자 정보(HEAD). 공란이면 잔액 시트의 피투자자 계정에서 읽는다
  00_연결구조 지분변동 시트  관계기업 행은 일부처분만(영향력 유지 또는 상실). 그 밖 유형은 범위 밖(V01)
  01_회사별 잔액            피투자자 잔액(선택). 순자산 = 자본 계정 합(+ 마감전이면 당기순이익), 당기순이익, 기타포괄손익 누계(공시계정 재분류 여부)
  02_내부거래 미실현_재고·미실현_유형자산  판매회사·매입회사 중 하나가 관계기업이면 보유회사 지분율만큼 제거(상향·하향 같음)
  02_내부거래 배당         지급회사 = 관계기업, 수취회사 = 보유회사, 지배기업 수취액 칸 = 보유회사 수취액, 배당금수익 계정(원가 장부)
  03_PPA                   회사코드 = 관계기업. 공정가치 차액(기능통화, 세율 칸으로 세후), 상각 여부와 내용연수(월)

계산 (기능통화 fc, 표시통화 원 단위. 보유 지분율 p)
  영업권 상당액(투자차액) G0 = 취득원가 / 취득일 환율 - p x (NA0 + Σ 공정가치 차액 x (1 - 세율)). 음수면 염가매수차익(취득 기간 지분법손익)
  지분법손익 = p x NI x 평균환율 - p x 공정가치 차액 세후 소멸분 - 투자차액 상각(일반기업회계기준) - (기말 미실현 지분 - 기초 미실현 지분)
  지분법 기타포괄손익 = p x 기타포괄손익 누계 변동(재분류 대상, 재분류 제외 구분) + 해외 관계기업 환산차이
  투자주식 = 기초 + 지분법손익 + 지분법 기타포괄손익 - 수취 배당 - 손상 + 환입 ± 환산차이 - 처분
  지분법 중지: 투자주식이 0 이 되면 장기투자지분(관계기업 시트 장기투자지분1, 2 순서)에 손실을 배분하고 남는 손실은 미인식 손실로
    이월. 이후 이익은 미인식 손실 상계, 장기투자지분 환원(배분 역순), 투자주식 순서(K-IFRS 제1028호 문단 38, 39,
    일반기업회계기준 제8장 문단 8.24, 8.25, 8.26)
  배당이 투자주식을 넘으면 초과액은 지분법손익(이익)으로 두고 REVIEW(KC-EQM-017)
  손상: 입력값. K-IFRS 는 투자 전체 단일 자산, 환입은 손상 누계 한도(제1028호 문단 40, 42).
    일반기업회계기준은 미상각 투자차액 우선 차감, 투자차액 해당분 환입 불가(제8장 문단 8.29, 8.30)
  해외 관계기업: 순자산 지분, 공정가치 차액, 투자차액을 기능통화로 두고 마감환율 환산, 차이는 지분법 기타포괄손익(재분류 대상)
  처분: 영향력 유지 일부 처분은 처분 직전 장부금액 x 처분비율 제거, 기타포괄손익 처분비율만큼 재분류(재분류 제외분은 이익잉여금 대체).
    영향력 상실은 K-IFRS 잔여지분 공정가치 재측정과 기타포괄손익 전액 직접 처분 기준(제1028호 문단 22),
    일반기업회계기준은 상실 시점 장부금액 x 잔여비율을 취득원가로 승계하고 처분 지분 몫만 처분손익(제8장 문단 8.31, 8.33)
연결 반영(분개 종류 지분법, 블록 = 관계기업 코드, 기준일마다 상태에서 새로 만들고 이월 JSON assoc 에 상태를 남긴다)
  원가 장부: 개시 투자주식(지분법 - 장부), 이익잉여금, 지분법자본변동 누계. 당기 지분법손익(비현금 CF 손익조정), 배당금수익 취소,
    지분법 기타포괄손익, 손상, 처분손익 조정(대차 차액). 보유회사가 종속기업이면 그 몫의 비지배지분 배분(1 - 유효지분율)
  지분법 장부: 분개 없음. 장부금액 - 엔진 지분법 금액 차이 REVIEW
검증 V22: 투자주식 롤포워드(흐름)와 순자산 분석(잔액) = 지분율 x 순자산 + 공정가치 차액 잔액 + 투자차액 잔액 - 미실현 지분
  - 손상 누계 + 미인식 손실 + 장기투자지분 배분액 을 결과의 원시 값으로 독립 재계산(verify_consol.v22)
"""
import datetime as dt

import consol_policy
from consol_common import (EQUITY, PL, SIGN, TYPES, months_between, r0, s_, n_, to_date)

ONE = dt.timedelta(days=1)
KIND = '지분법'
ROLES = {'관계기업': '관계기업', '공동기업': '공동기업', '관계': '관계기업', '공동': '공동기업'}
SHEET = '관계기업'
HEAD = ['회사코드(관계기업·공동기업)', '기준일 번호', '순자산(기능통화, 기말, 공란 = 잔액 시트)',
        '당기순이익(기능통화, 회계연도 누계, 당기 취득은 취득 후, 처분 기간은 처분일까지, 공란 = 잔액 시트)',
        '기타포괄손익 누계 재분류 대상(기능통화, 공란 = 잔액 시트)', '기타포괄손익 누계 재분류 제외(기능통화, 공란 = 잔액 시트)',
        '보유회사 수취 배당(표시통화, 공란 = 배당 시트)', '손상차손(당기, 표시통화, 입력값)', '손상차손환입(당기, 표시통화)',
        '장기투자지분1 계정(손실 먼저 배분, 보유회사 장부)', '장기투자지분1 잔액(보유회사 장부, 손실 배분 전)',
        '장기투자지분2 계정', '장기투자지분2 잔액', '처분 후 잔여지분 분류(관계기업/공동기업/FVOCI/FVPL, 공란 = 영향력 유지)',
        '잔여지분 공정가치(영향력 상실일, 표시통화, K-IFRS 필수)', '잔여지분 계정(공란 = 분류별 기본)',
        '보유회사 장부 지분법 장부금액(지분법 장부 대사, 공란 = 보유회사 잔액)', '지분법손익 계정(공란 = 기본)',
        '지분법자본변동 계정(공란 = 기본)', '처분손익 계정(공란 = 기본)', '처분일까지 손익 비율(영향력 유지 일부처분, 공란 = 일할)', '비고',
        '타인 보유 우선주 몫 당기순이익(기능통화, 회계연도 누계. 누적적은 결의 무관 약정 배당)',
        '순자산 중 타인 보유 우선주 몫(기능통화, 기말, 공란 = 취득일 몫 + 조정액 누계)', '취득일 순자산 중 타인 보유 우선주 몫(기능통화)',
        '보유회사 배당금수익 계정(수취 배당 칸을 쓸 때, 원가 장부. 공란 = 배당 시트 계정)']
NUMCOLS = (3, 4, 5, 6, 7, 8, 9, 11, 13, 15, 17, 21, 23, 24, 25)
RET_CLS = {'관계기업': '관계기업', '공동기업': '공동기업', 'FVOCI': 'FVOCI', 'FVPL': 'FVPL', '매도가능증권': 'FVOCI', '단기매매증권': 'FVPL',
           '기타포괄손익-공정가치': 'FVOCI', '당기손익-공정가치': 'FVPL'}
EPS = 1e-9


# 영향력 유지 지분율 변동(U20 확장, KC-EQM-002·KC-EQM-020). 지분율 감소는 간주 처분, 증가는 추가 지분 투자차액
DIL_TYPES = ('추가취득', '유상증자', '유상감자')


def _blank(v):
    return v is None or s_(v) == ''


def _role(v):
    t = s_(v).replace(' ', '')
    for k, x in ROLES.items():
        if t.startswith(k):
            return x
    return None


# ------------------------------------------------------------------ 입력 분리 (consol_model.build 맨 앞)
def split(raw):
    """관계기업·공동기업 행을 연결실체 입력에서 떼어 낸다. 관계기업이 없으면 raw 를 그대로 돌려준다(결과 불변).

    반환 (raw2, ar). ar 은 떼어 낸 원시 행(parse 가 읽는다)."""
    codes = {s_(r[0]) for r in raw.get('회사', []) if s_(r[0]) and _role(r[2])}
    sheet = [r for r in raw.get(SHEET, []) if s_(r[0])]
    if not codes and not sheet:
        return raw, None
    raw2 = dict(raw)
    ar = dict(co=[], bal=[], acq=[], ppa=[], ppa_real=[], div=[], uinv=[], uppe=[], ev=[], own=[], drop=[], info=sheet, codes=codes)

    def take(name, pred, key):
        keep = []
        for r in raw.get(name, []):
            (ar[key] if pred(r) else keep).append(r)
        raw2[name] = keep
    take('회사', lambda r: s_(r[0]) in codes, 'co')
    take('잔액', lambda r: s_(r[0]) in codes, 'bal')
    take('취득시 자본', lambda r: s_(r[0]) in codes, 'acq')
    take('PPA', lambda r: s_(r[0]) in codes, 'ppa')
    take('PPA실현', lambda r: s_(r[0]) in codes, 'ppa_real')
    take('배당', lambda r: s_(r[1]) in codes, 'div')
    take('미실현_재고', lambda r: s_(r[1]) in codes or s_(r[2]) in codes, 'uinv')
    take('미실현_유형자산', lambda r: s_(r[2]) in codes or s_(r[3]) in codes, 'uppe')
    take('지분변동', lambda r: s_(r[0]) in codes, 'ev')
    take('소유관계', lambda r: s_(r[1]) in codes or s_(r[0]) in codes, 'own')
    for name, ci in (('채권채무', (1, 4)), ('수익비용', (1, 4)), ('CF', (0,)), ('CF내부거래', (1,))):
        keep = []
        for r in raw.get(name, []):
            if any(s_(r[i]) in codes for i in ci):
                ar['drop'].append((name, r))
            else:
                keep.append(r)
        raw2[name] = keep
    raw2[SHEET] = []
    return raw2, ar


# ------------------------------------------------------------------ 입력 해석 (정책이 정해진 뒤)
def active(m):
    return bool(getattr(m, 'assoc', None))


def parse(m, ar):
    """관계기업 모델 m.assoc 을 만든다. 결함은 m.errors."""
    m.assoc = {}
    m.asc_rows = {}
    if ar is None:
        return
    pol = m.policy
    E = m.errors
    for name, r in ar['drop']:
        m.assumptions.append(('관계기업', name, f'관계기업이 들어간 {name} 행은 연결실체 내부거래가 아니므로 제거하지 않음(입력 제외)', '-'))
    # 회사
    for r in ar['co']:
        r = list(r) + [None] * (21 - len(r))
        a = s_(r[0])
        if a in m.co:
            E.append(f'회사 {a}: 관계기업 회사코드가 연결실체 회사코드와 같음')
            continue
        x = dict(code=a, name=s_(r[1]) or a, kind=_role(r[2]), ccy=s_(r[3]) or m.pres, tax=n_(r[4]), share=(None if _blank(r[5]) else n_(r[5])),
                 inv_acct=s_(r[6]), acq=to_date(r[7]), cost=n_(r[8]), acq_rate=(None if _blank(r[9]) else n_(r[9])), disp=to_date(r[10]),
                 proceeds=n_(r[11]), disp_rate=(None if _blank(r[12]) else n_(r[12])), ob=s_(r[14]).upper().startswith('Y'),
                 ob_base=(None if _blank(r[15]) else n_(r[15])), ob_rate=(None if _blank(r[16]) else n_(r[16])), memo=s_(r[17]),
                 retained=(None if _blank(r[18]) else n_(r[18])), life=(None if _blank(r[19]) else n_(r[19])), basis=s_(r[20]).replace(' ', ''),
                 holder=m.parent, hold_assoc=None, ppa=[], bal=[dict() for _ in range(m.K)], bal_rows=False, acq_eq={}, events=[],
                 from_ret=False)
        x['foreign'] = x['ccy'] != m.pres
        x['basis'] = 'equity' if x['basis'].startswith('지분법') else 'cost'
        if x['acq'] is None:
            E.append(f'회사 {a}: 관계기업 취득일 없음')
            x['acq'] = m.dates[0] if m.dates else dt.date.min
        if not x['inv_acct']:
            x['inv_acct'] = consol_policy.assoc_accounts(pol)['inv']
            m.assumptions.append(('투자주식 계정', a, '관계기업 투자주식 계정 미입력', x['inv_acct']))
        if x['life'] is not None and not (0 < x['life'] <= consol_policy.GW_LIFE_MAX_YEARS):
            E.append(f'회사 {a}: 투자차액 내용연수 {x["life"]} 는 0 초과 {consol_policy.GW_LIFE_MAX_YEARS}년 이하')
        m.assoc[a] = x
    # 회사 시트에 없는 관계기업 시트 코드: 지배력 상실 잔여지분(전기 종속기업)이면 다음 연도 이월 시작 금액으로 지분법을 이어 간다
    for r in ar['info']:
        a = s_(r[0])
        if a in m.assoc or a in ar['codes']:
            continue
        if a in m.co and a != m.parent and m.co[a]['disp']:
            if a not in m.assoc:
                c = m.co[a]
                m.assoc[a] = dict(code=a, name=c['name'], kind=None, ccy=c['ccy'], foreign=c['foreign'], tax=c['tax'], share=None,
                                  inv_acct='', acq=c['disp'], cost=0.0, acq_rate=None, disp=None, proceeds=0.0, disp_rate=None, ob=False,
                                  ob_base=None, ob_rate=None, memo='', retained=None, life=None, basis='cost', holder=m.parent,
                                  hold_assoc=None, ppa=[], bal=m.bal[a], bal_rows=bool(m.bal_rows[a]), acq_eq={}, events=[], from_ret=True)
        else:
            E.append(f'관계기업 시트: 회사코드 {a} 가 관계기업·공동기업이 아님(회사 시트 구분 확인)')
    # 소유관계: 보유회사
    hold = {}
    for r in ar['own']:
        r = list(r) + [None] * 15
        h, j = s_(r[0]), s_(r[1])
        if j not in m.assoc:
            E.append(f'소유관계 {h} 보유 {j}: 관계기업이 보유한 회사가 관계기업이 아님(범위 밖)')
            continue
        if j in hold:
            E.append(f'소유관계 {j}: 관계기업 보유회사가 둘 이상(연결실체 여러 회사 공동 보유는 범위 밖)')
            continue
        hold[j] = (h, n_(r[2]), to_date(r[3]), s_(r[6]), None if _blank(r[7]) else n_(r[7]))
    for j, (h, aa, t, acct, cost) in hold.items():
        x = m.assoc[j]
        if not (0 < aa <= 1):
            E.append(f'소유관계 {h} 보유 {j}: 보유 지분율은 0 초과 1 이하')
            continue
        if h in m.assoc:
            x['hold_assoc'] = (h, aa)          # 관계기업이 보유: 미실현 제거만(지분율 곱)
            continue
        if h not in m.co:
            E.append(f'소유관계 {h} 보유 {j}: 회사 시트에 없는 보유회사')
            continue
        x['holder'] = h
        if x['share'] in (None, 0):
            x['share'] = aa
        elif abs(x['share'] - aa) > EPS:
            E.append(f'소유관계 {h} 보유 {j}: 지분율 {aa:.4%} 가 회사 시트 지분율 {x["share"]:.4%} 와 다름')
        if t and x['acq'] and t != x['acq']:
            E.append(f'소유관계 {h} 보유 {j}: 취득일이 회사 시트 취득일과 다름')
        if acct and acct != x['inv_acct']:
            x['inv_acct'] = acct
        if cost is not None and not x['cost']:
            x['cost'] = cost
    for a, x in m.assoc.items():
        if x['from_ret'] or x['hold_assoc']:
            continue
        if x['share'] is None or not (0 < x['share'] <= 1):
            E.append(f'회사 {a}: 관계기업 보유 지분율이 0 초과 1 이하가 아님')
            x['share'] = 0.0
        h = x['holder']
        if h != m.parent and m.co[h]['foreign']:
            E.append(f'관계기업 {a}: 해외 종속기업이 보유한 관계기업은 범위 밖')
        if x['foreign'] and x['acq_rate'] is None:
            v = _rate(m, x, 0, 'close')
            x['acq_rate'] = v
            m.assumptions.append(('환율', a, '관계기업 취득일 환율 미입력, 첫 기준일 기말환율 가정', v))
        x['acq_rate'] = x['acq_rate'] or 1.0
        for s in m.subs:
            if a != s and m.co[s]['inv_acct'] == x['inv_acct']:
                E.append(f'관계기업 {a}: 투자주식 계정 {x["inv_acct"]} 이 종속기업 {s} 투자주식 계정과 같음(계정을 나눌 것)')
        if x['cost'] < 0:
            E.append(f'회사 {a}: 관계기업 취득대가(원가) {x["cost"]:,.0f} 음수(취득대가는 0 이상, 부호 확인)')
        # 보유 중인 기준일에 보유회사 장부 투자주식 계정 잔액이 0 이면 지분법 조정이 장부 없는 투자주식을 만든다(계정·잔액 입력 확인)
        for k, d in enumerate(m.dates):
            if h not in m.bal or x['acq'] > d or (x['disp'] and x['disp'] <= d and not x.get('retained')):
                continue
            if not (m.bal[h][k].get(x['inv_acct'], 0) or 0):
                E.append(f'관계기업 {a}: 보유회사 {h} 장부 투자주식 계정 {x["inv_acct"]} 기준일{k + 1} 잔액 0(보유 중인 관계기업 투자주식이 장부에 없음. '
                         '계정명·잔액 입력 확인)')
                break
    # 잔액(피투자자 장부), 취득시 자본, PPA
    m.asc_acc = {}
    for r in ar['bal']:
        a, acct, disc, t = s_(r[0]), s_(r[1]), s_(r[2]), s_(r[3])
        if a not in m.assoc or not acct:
            continue
        if t not in TYPES:
            E.append(f'잔액: 관계기업 {a} 계정 {acct} 계정유형 "{t}" 이 규약 밖')
            continue
        m.asc_acc[(a, acct)] = dict(type=t, disc=disc or acct)
        m.assoc[a]['bal_rows'] = True
        for k in range(m.K):
            v = n_(r[4 + k]) if len(r) > 4 + k else 0
            if v:
                b = m.assoc[a]['bal'][k]
                b[acct] = b.get(acct, 0) + SIGN[t] * v
    for r in ar['acq']:
        a, acct = s_(r[0]), s_(r[1])
        if a in m.assoc and acct:
            t = (m.asc_acc.get((a, acct)) or {}).get('type', '자본-기타')
            m.assoc[a]['acq_eq'][acct] = m.assoc[a]['acq_eq'].get(acct, 0) + SIGN[t] * n_(r[2])
    for r in ar['ppa']:
        a = s_(r[0])
        if a not in m.assoc:
            continue
        amort = s_(r[4]).startswith('상각') and not s_(r[4]).startswith('상각 안')
        life = int(n_(r[5]))
        if amort and life <= 0:
            E.append(f'PPA: 관계기업 {a} {s_(r[1])} 내용연수 없음')
        m.assoc[a]['ppa'].append(dict(item=s_(r[1]) or s_(r[2]), fvd=n_(r[3]), amort=amort and life > 0, life=life,
                                      tax=n_(r[8]) if not _blank(r[8]) else m.assoc[a]['tax'], start=None, m0=0))
    _ppa_real(m, ar.get('ppa_real') or [])
    # 관계기업 시트
    for r in ar['info']:
        r = list(r) + [None] * (len(HEAD) - len(r))
        a = s_(r[0])
        if a not in m.assoc:
            continue
        k = int(n_(r[1])) - 1
        if not (0 <= k < m.K):
            E.append(f'관계기업 시트 {a}: 기준일 번호 {s_(r[1])} 가 설정 기준일 밖')
            continue
        if (a, k) in m.asc_rows:
            E.append(f'관계기업 시트 {a}: 기준일{k + 1} 행 중복')
            continue
        num = lambda j: None if _blank(r[j]) else n_(r[j])
        cls_raw = s_(r[13]).replace(' ', '')
        cls = RET_CLS.get(cls_raw.upper() if cls_raw.isascii() else cls_raw) if cls_raw else None
        if cls_raw and cls is None:
            E.append(f'관계기업 시트 {a} 기준일{k + 1}: 잔여지분 분류 "{cls_raw}" 는 관계기업/공동기업/FVOCI/FVPL')
        m.asc_rows[(a, k)] = dict(na=num(2), ni=num(3), R=num(4), N=num(5), div=num(6), imp=n_(r[7]), rev=n_(r[8]),
                                  lti=[(s_(r[9]), n_(r[10])), (s_(r[11]), n_(r[12]))], cls=cls, fv=num(14), ret_acct=s_(r[15]),
                                  book=num(16), acct_inc=s_(r[17]), acct_oci=s_(r[18]), acct_gain=s_(r[19]), w=num(20), memo=s_(r[21]),
                                  acct_div=s_(r[25]) if len(r) > 25 else '')
        if not (_blank(r[22]) and _blank(r[23]) and _blank(r[24])):
            # 피투자자가 발행한 타인 보유 우선주(K-IFRS 제1028호 문단 37, 일반기업회계기준 제8장 문단 실8.16, 실8.17): 보통주 지분만 지분법
            m.asc_rows[(a, k)].update(pref_ni=n_(r[22]), pref_q=num(23), pref_q0=num(24))
            m.assoc[a]['pref'] = True
        if (n_(r[7]) < 0) or (n_(r[8]) < 0):
            E.append(f'관계기업 시트 {a} 기준일{k + 1}: 손상차손·환입은 0 이상')
    # 지분변동(관계기업은 일부처분만)
    for i, r in enumerate(ar['ev'], 2):
        a = s_(r[0])
        x = m.assoc.get(a)
        typ = s_(r[2]).replace(' ', '')
        d = to_date(r[1])
        if x is None:
            continue
        dil = next((t for t in DIL_TYPES if typ.startswith(t)), None)
        if (not typ.startswith('일부처분') and dil is None) or d is None:
            E.append(f'지분변동 관계기업 {a}: 유형 "{s_(r[2])}" 는 범위 밖(관계기업은 일부처분, 추가취득, 유상증자, 유상감자)')
            continue
        p0, p1 = n_(r[3]), n_(r[4])
        if dil is None and not (0 < p1 < p0 <= 1):
            E.append(f'지분변동 관계기업 {a}: 일부처분은 0 < 지분율(후) < 지분율(전)')
            continue
        if dil == '추가취득' and not (0 < p0 < p1 <= 1):
            E.append(f'지분변동 관계기업 {a}: 추가취득은 0 < 지분율(전) < 지분율(후) <= 1')
            continue
        if dil in ('유상증자', '유상감자') and not (0 < p0 <= 1 and 0 < p1 <= 1):
            E.append(f'지분변동 관계기업 {a}: {dil} 지분율 전·후는 0 초과 1 이하(영향력 상실 희석은 범위 밖)')
            continue
        dna = abs(n_(r[7])) if dil in ('유상증자', '유상감자') else 0.0
        if dil == '추가취득' and not _blank(r[7]) and n_(r[7]):
            E.append(f'지분변동 관계기업 {a}: 추가취득은 피투자자 순자산 변동액 공란(증자·감자는 유형 유상증자·유상감자)')
            continue
        if dil in ('유상증자', '유상감자') and _blank(r[7]):
            E.append(f'지분변동 관계기업 {a}: {dil} 은 피투자자 순자산 변동액(절대값) 필수')
            continue
        x['events'].append(dict(date=d, p0=p0, p1=p1, C=abs(n_(r[5])), cash=not s_(r[6]).upper().startswith('N'),
                                w=(None if _blank(r[9]) else n_(r[9])), gain=s_(r[11]), src='지분변동',
                                typ=dil, dna=(-dna if dil == '유상감자' else dna)))
    for a, x in m.assoc.items():
        if x['disp'] and not x['from_ret']:
            p0 = x['share'] if not x['events'] else x['events'][-1]['p1']
            p1 = x['retained'] or 0.0
            if not (0 <= p1 < p0):
                E.append(f'회사 {a}: 처분 후 잔여 지분율은 0 이상 처분 전 지분율 미만')
                continue
            x['events'].append(dict(date=x['disp'], p0=p0, p1=p1, C=x['proceeds'], cash=True, w=None, gain='', src='회사'))
        x['events'].sort(key=lambda e: e['date'])
        p = x['share']
        for e in x['events']:
            if p is not None and abs(e['p0'] - p) > EPS:
                E.append(f'관계기업 {a} {e["date"].isoformat()} 처분: 지분율(전) {e["p0"]:.4%} 가 직전 지분율 {p:.4%} 와 다름')
            p = e['p1']
            if e['date'] < x['acq']:
                E.append(f'관계기업 {a}: 처분일이 취득일 전')
    # 배당, 미실현
    m.asc_div = [[] for _ in range(m.K)]
    for r in ar['div']:
        k = int(n_(r[0])) - 1
        if 0 <= k < m.K:
            m.asc_div[k].append(dict(payer=s_(r[1]), recv=s_(r[2]), total=n_(r[3]), recv_amt=n_(r[4]), acct=s_(r[5])))
    m.asc_uinv = [[] for _ in range(m.K)]
    for r in ar['uinv']:
        k = int(n_(r[0])) - 1
        if 0 <= k < m.K:
            m.asc_uinv[k].append(dict(seller=s_(r[1]), buyer=s_(r[2]), inv=n_(r[3]), margin=n_(r[4]),
                                      open=(None if _blank(r[7]) else n_(r[7]))))
    m.asc_uppe = []
    for r in ar['uppe']:
        r = list(r) + [None] * 13
        lv = n_(r[6]) if s_(r[6]) != '' else 0
        m.asc_uppe.append(dict(no=s_(r[0]), date=to_date(r[1]), seller=s_(r[2]), buyer=s_(r[3]), price=n_(r[4]), bv=n_(r[5]),
                               life=int(lv), ext=to_date(r[12]) if s_(r[12]) != '' else None))
    # 연결 계정
    acc = consol_policy.assoc_accounts(pol)
    for a, x in m.assoc.items():
        m.ensure(x['inv_acct'] or acc['inv'], '자산', x['inv_acct'] or acc['inv'])
    m.ensure(acc['inc'], '수익', acc['inc'], role='지분법손익')
    m.ensure(acc['oci_r'], '자본-OCI누계', acc['oci_r'])
    m.ensure(acc['oci_n'], '자본-OCI누계', acc['oci_n'])
    for d, rec in ((m.acc[acc['oci_r']]['disc'], True), (m.acc[acc['oci_n']]['disc'], False)):
        if d not in m.disc_cls:
            m.disc_cls[d] = dict(cls='', order=2000, recycle=rec, recycle_set=rec)
    m.asc_accts = acc
    for (a, k), row in m.asc_rows.items():
        for j, (la, lb) in enumerate(row['lti']):
            if lb and la and la not in m.acc:
                E.append(f'관계기업 시트 {a} 기준일{k + 1}: 장기투자지분{j + 1} 계정 {la} 이 보유회사 잔액 계정에 없음')
        for key in ('acct_inc', 'acct_gain'):
            if row[key] and row[key] not in m.acc:
                m.ensure(row[key], '수익', row[key], role='지분법손익' if key == 'acct_inc' else '처분손익')
        if row['acct_oci'] and row['acct_oci'] not in m.acc:
            m.ensure(row['acct_oci'], '자본-OCI누계', row['acct_oci'])
        if row.get('acct_div') and row['acct_div'] not in m.acc:
            E.append(f'관계기업 시트 {a} 기준일{k + 1}: 보유회사 배당금수익 계정 {row["acct_div"]} 이 잔액 계정에 없음')
    for x in m.assoc.values():
        for e in x['events']:
            if e['gain'] and e['gain'] not in m.acc:
                m.ensure(e['gain'], '수익', e['gain'], role='처분손익')
    for k in range(m.K):
        for e in m.asc_div[k]:
            if e['acct'] and e['acct'] not in m.acc:
                m.ensure(e['acct'], '수익', e['acct'])


def _rate(m, x, k, kind):
    if not x['foreign']:
        return 1.0
    from consol_model import _rate_lookup
    v = _rate_lookup(m.rates, x['ccy'], k, kind, x['code'])
    if v:
        return v
    prev = [_rate_lookup(m.rates, x['ccy'], j, kind, x['code']) for j in range(m.K)]
    prev = [p for p in prev if p]
    v = prev[-1] if prev else 1.0
    m.assumptions.append(('환율', f'{x["ccy"]} 기준일{k + 1}', f'관계기업 {x["code"]} {"기말" if kind == "close" else "평균"}환율 미입력', v))
    return v


# ------------------------------------------------------------------ 피투자자 수치
def _acct_type(m, x, acct):
    t = (m.asc_acc.get((x['code'], acct)) or {}).get('type')
    if t is None and acct in m.acc:
        t = m.acc[acct]['type']
    return t


def _recycle(m, x, acct):
    d = (m.asc_acc.get((x['code'], acct)) or {}).get('disc') or (m.acc.get(acct) or {}).get('disc') or acct
    return (m.disc_cls.get(d) or {}).get('recycle', True)


def figures(m, x, k):
    """피투자자 기준일 k 수치(기능통화): 순자산, 당기순이익, OCI 누계(재분류 대상 R, 제외 N). 관계기업 시트가 우선."""
    row = m.asc_rows.get((x['code'], k)) or {}
    b = x['bal'][k]
    has_bal = x['bal_rows']
    if not row and not has_bal:
        m.errors.append(f'관계기업 {x["code"]} 기준일{k + 1}: 관계기업 시트 행도 피투자자 잔액도 없음')
    types = {a: _acct_type(m, x, a) for a in b}
    ni_b = -sum(v for a, v in b.items() if types[a] in PL)
    R_b = -sum(v for a, v in b.items() if types[a] == '자본-OCI누계' and _recycle(m, x, a))
    N_b = -sum(v for a, v in b.items() if types[a] == '자본-OCI누계' and not _recycle(m, x, a))
    eq_b = -sum(v for a, v in b.items() if types[a] in EQUITY)
    na_b = eq_b + (0 if m.post_closing else ni_b)
    g = lambda key, alt: alt if row.get(key) is None else row[key]
    out = dict(na=g('na', na_b), ni=g('ni', ni_b), R=g('R', R_b), N=g('N', N_b))
    if x.get('pref'):
        # 타인 보유 우선주: 순이익에서 우선주 몫, 순자산에서 우선주주지분을 빼 보통주주지분으로 지분법(U19)
        q, adj = pref_claim(m, x, k)
        out['ni'] -= adj
        out['na'] -= q
        out['pref_ni'], out['pref_q'] = adj, q
    return out


def pref_q0(m, x):
    return next((r['pref_q0'] for (a, k), r in sorted(m.asc_rows.items()) if a == x['code'] and r.get('pref_q0') is not None), 0.0)


def pref_claim(m, x, k):
    """기준일 k 의 타인 보유 우선주 몫(순자산)과 당기순이익 몫. 몫이 공란이면 취득일 몫 + 이번 실행의 회계연도말 조정액 누계 + 당기 조정액."""
    row = m.asc_rows.get((x['code'], k)) or {}
    adj = row.get('pref_ni', 0.0) or 0.0
    if row.get('pref_q') is not None:
        return row['pref_q'], adj
    q = pref_q0(m, x) + adj
    for j in range(k):
        if m.fy_start[j] < m.fy_start[k] and m.dates[j] == max(d for i, d in enumerate(m.dates) if m.fy_start[i] == m.fy_start[j]):
            q += (m.asc_rows.get((x['code'], j)) or {}).get('pref_ni', 0.0) or 0.0
    if (x['code'], k) not in getattr(m, 'asc_pref_rev', set()):
        m.asc_pref_rev = getattr(m, 'asc_pref_rev', set()) | {(x['code'], k)}
        m.assumptions.append(('관계기업', f'{x["code"]} 기준일{k + 1}', '타인 보유 우선주 몫 공란: 취득일 몫 + 우선주 몫 순이익 누계(지급 배당 없음 가정)', q))
    return q, adj


def _acq_figs(m, x):
    """취득일 순자산과 OCI 누계(기능통화). 취득시 자본이 없으면 첫 기준일 순자산 - 당기순이익(가정)."""
    if x['acq_eq']:
        R = -sum(v for a, v in x['acq_eq'].items() if _acct_type(m, x, a) == '자본-OCI누계' and _recycle(m, x, a))
        N = -sum(v for a, v in x['acq_eq'].items() if _acct_type(m, x, a) == '자본-OCI누계' and not _recycle(m, x, a))
        return -sum(x['acq_eq'].values()) - (pref_q0(m, x) if x.get('pref') else 0.0), R, N
    k0 = next((k for k, d in enumerate(m.dates) if d >= x['acq']), 0)
    f = figures(m, x, k0)
    na0 = f['na'] - (f['ni'] if x['acq'] >= m.fy_start[k0] else 0)
    m.assumptions.append(('관계기업', x['code'], '취득일 순자산 미입력, 첫 기준일 순자산 - 당기순이익으로 가정', na0))
    m.requests.append((f'{x["code"]} 관계기업 취득일 순자산(계정별)', '00_연결구조 취득시 자본 누락'))
    return na0, f['R'], f['N']


def _ppa_real(m, rows):
    """03_PPA PPA실현 시트의 관계기업 행: 관계기업이 비상각 공정가치 차액 자산(토지 등)을 외부에 처분·판매한 날과 비율(취득일 차액 대비).
    항목에 real = [(실현일 ISO, 비율)] 을 단다. 실현분은 _fv_rem 에서 빠져 지분법손익(공정가치 차액 소멸분)으로 간다(제1028호 문단 32).
    손익 계정 칸은 쓰지 않는다(한 줄 연결). 행이 없으면 결과 불변."""
    for r in rows:
        r = list(r) + [None] * 6
        a, name = s_(r[0]), s_(r[1])
        x = m.assoc.get(a)
        if x is None:
            continue
        its = [it for it in x['ppa'] if it['item'] == name]
        if len(its) != 1:
            m.errors.append(f'PPA실현: 관계기업 {a} 항목 {name} 이 PPA 시트에 없거나 같은 이름이 여럿')
            continue
        it = its[0]
        d = to_date(r[2])
        q = n_(r[3]) if s_(r[3]) != '' else 1.0
        bad = []
        if it['amort']:
            bad.append('상각 항목은 처분·판매 실현 입력 대상이 아님')
        if d is None or (x['acq'] and d <= x['acq']):
            bad.append('실현일이 없거나 취득일 이전')
        if not 0 < q <= 1:
            bad.append(f'실현 비율 {q} 은 0 초과 1 이하')
        if bad:
            m.errors.append(f'PPA실현: 관계기업 {a} {name} ' + ', '.join(bad))
            continue
        it.setdefault('real', []).append((d.isoformat(), q))
    for a, x in m.assoc.items():
        for it in x['ppa']:
            if it.get('real'):
                it['real'].sort()
                if sum(q for _, q in it['real']) > 1 + EPS:
                    m.errors.append(f'PPA실현: 관계기업 {a} {it["item"]} 실현 비율 누계가 1 초과')


def _real_frac(it, d):
    """비상각 항목의 날짜 d 까지 실현 비율 누계(PPA실현 시트 관계기업 행)."""
    return sum(q for t, q in (it.get('real') or ()) if t <= d.isoformat())


def _fv_rem(x, d):
    """공정가치 차액 세후 잔액(기능통화, 지분율 곱하기 전) at 날짜 d. 상각 항목은 취득일부터 월할. 비상각 항목은 처분 실현분 제외."""
    tot = 0.0
    for it in x['ppa']:
        start = it['start'] or x['acq']
        if it['amort']:
            mon = min(months_between(start, d, x['half']), it['life'] - it['m0']) if d >= start else 0
            frac = 1 - (it['m0'] + max(mon, 0)) / it['life']
        else:
            frac = 1.0 - _real_frac(it, d)
        tot += it['fvd'] * (1 - it['tax']) * frac
    return tot


def _months(m, a, b):
    return months_between(a, b, m.half) if b >= a else 0


# ------------------------------------------------------------------ 미실현
def _u_parts(P, x, p, d, k, opening=False):
    """기준일 d(기준일 번호 k 의 행)에서 관계기업 x 관련 미실현이익 지분(원, 차감 +). 하향·상향 같은 지분율(제1028호 문단 28, 제8장 문단 8.20).
    관계기업 x 가 보유한 관계기업 y 와 연결실체 간 거래는 p x 보유비율(KC-EQM-014 와 다른 간접 보유 지분율 곱).
    상향(관계기업 판매)은 관계기업 세후 순이익에 든 몫을 제거하므로 판매 관계기업 세율로 세후(x (1 - 세율)). 하향은 총액 제거,
    세효과는 투자 일시적차이(회사 시트 Y, 보유회사 세율, 제1012호 문단 44)에서만. 상각 자산도 외부 처분일에 남은 미실현 전액 실현."""
    m = P.m
    group = set(m.co)
    mine = {x['code']: 1.0}
    for y in m.assoc.values():
        if y['hold_assoc'] and y['hold_assoc'][0] == x['code']:
            mine[y['code']] = y['hold_assoc'][1]
    inv = 0
    rows = m.asc_uinv[k] if k is not None else []
    for e in rows:
        pair = (e['seller'], e['buyer'])
        j = next((c for c in pair if c in mine), None)
        o = pair[1] if pair[0] == j else pair[0]
        if j is None:
            continue
        if o not in group:
            continue
        at = _after_tax(m, e['seller'])
        if opening:
            if e['open'] is None:
                continue
            inv += p * mine[j] * e['open'] * at
        else:
            inv += p * mine[j] * e['inv'] * e['margin'] * at
    ppe = 0
    for e in m.asc_uppe:
        pair = (e['seller'], e['buyer'])
        j = next((c for c in pair if c in mine), None)
        if j is None or e['date'] is None or e['date'] > d:
            continue
        o = pair[1] if pair[0] == j else pair[0]
        if o not in group:
            continue
        G = r0(e['price'] - e['bv'])
        if e['ext'] is not None and e['ext'] <= d:
            real = G                # 매입회사 외부 처분: 남은 미실현 전액 실현(상각·비상각 공통, 종속기업 경로와 같음)
        elif e['life'] > 0:
            cum = min(_months(m, e['date'], d), e['life'])
            real = r0(G * cum / e['life'])
        else:
            real = 0
        ppe += p * mine[j] * (G - real) * _after_tax(m, e['seller'])
    return r0(inv), r0(ppe)


def _after_tax(m, seller):
    """상향(판매회사가 관계기업)이면 1 - 판매 관계기업 세율, 하향이면 1."""
    y = m.assoc.get(seller)
    return 1.0 - (y.get('tax') or 0.0) if y else 1.0


def _cross_review(P):
    m = P.m
    for e in m.asc_uinv[P.k] + [u for u in m.asc_uppe if u['date'] and P.F <= u['date'] <= P.d]:
        if e['seller'] in m.assoc and e['buyer'] in m.assoc:
            P.checks.append((f'관계기업 상호간 거래 {e["seller"]} 판매 {e["buyer"]} 매입 미실현: 제거 여부 회계정책 선택(KC-EQM-014), 제거하지 않음',
                             0, 'REVIEW'))


# ------------------------------------------------------------------ 기간
def period(P):
    """기준일 P.k 의 관계기업 지분법. consol_entries.period 가 종속회사 블록 전에 부른다."""
    m = P.m
    P.asc = {}
    P.asc_adj = {}
    P.asc_nci = {}
    if not active(m):
        return
    _cross_review(P)
    st = ((P.st or {}).get('assoc') or {})
    for a, x in m.assoc.items():
        x['half'] = m.half
        if x['hold_assoc']:
            continue
        S = st.get(a)
        if x['from_ret']:
            if m.co[a]['disp'] >= P.F:
                continue            # 지배력 상실 회계연도까지는 종속기업(U08). 다음 회계연도부터 지분법
            if S is None and not _init_retained(P, x):
                continue
        if S and S.get('lost'):
            _lost_lines(P, x, S)
            continue
        if x['acq'] > P.d:
            continue
        if S is None and x['disp'] and x['disp'] < P.F:
            continue
        _one(P, x, S)
    done = [a for a in P.asc if not P.asc[a]['lost']]
    if len(done) > 1 and consol_policy.assoc_gross_presentation(m.policy):
        net = [(a, P.asc[a]['pl']) for a in done]
        P.checks.append(('관계기업 둘 이상: 지분법이익 ' + f'{sum(v for _, v in net if v > 0):,.0f}' + ', 지분법손실 '
                         + f'{-sum(v for _, v in net if v < 0):,.0f}' + ' 을 상계하지 않고 각각 표시(일반기업회계기준 제8장 문단 8.36). '
                         '엔진 계정은 지분법손익 한 줄, 공시계정 분리 검토', 0, 'REVIEW'))


def _init_retained(P, x):
    """지배력 상실(U08) 잔여지분이 관계기업·공동기업이면 이월 시작 금액으로 지분법을 시작한다."""
    m = P.m
    ret = (((P.st or {}).get('subs') or {}).get(x['code']) or {}).get('retained')
    if not ret or ret.get('cls') not in ('관계기업', '공동기업') or 'na_fc' not in ret:
        if not x.get('_ret_warned'):
            m.errors.append(f'관계기업 시트 {x["code"]}: 전기 종속기업 행은 지배력 상실 잔여지분(관계기업·공동기업)의 이월 시작 금액이 있어야 함'
                            '(04_전기연결 이월 JSON retained)')
            x['_ret_warned'] = True
        return False
    x.update(kind=ret['cls'], share=ret['r'], inv_acct=ret['acct'], acq=to_date(ret['date']), cost=ret['start'], acq_rate=ret.get('rate') or 1.0,
             book_const=ret['start'], basis='cost')
    x['acq_eq'] = {}
    x['na0'] = ret['na_fc']
    x['ppa'] = [dict(item=f['item'], fvd=f['fvd'], amort=f['amort'], life=f['life'], tax=f['tax'], start=to_date(ret['date']), m0=f['m0'])
                for f in ret.get('fvd') or []]
    m.ensure(x['inv_acct'], '자산', x['inv_acct'])
    if not x.get('_ret_noted'):
        P.checks.append((f'{x["code"]} 지배력 상실 잔여지분 {ret["cls"]} {ret["r"]:.2%}: 이월 시작 금액 {ret["start"]:,.0f} 으로 지분법 시작. '
                         '공정가치 차액은 상실일 연결상 잔액(원 PPA 잔여분)을 이어 쓰고 나머지는 투자차액으로 봄(K-IFRS 는 상실일 공정가치 배분 재검토)',
                         ret['start'], 'REVIEW'))
        x['_ret_noted'] = True
    return True


def _acct(P, x, key):
    row = P.m.asc_rows.get((x['code'], P.k)) or {}
    acc = P.m.asc_accts
    if key == 'inc':
        return row.get('acct_inc') or acc['inc']
    if key == 'oci_r':
        return row.get('acct_oci') or acc['oci_r']
    if key == 'oci_n':
        return acc['oci_n']
    return acc[key]


def _book(P, x, p_now, default):
    """보유회사 장부 투자주식(원가 장부): 그 계정을 이 관계기업만 쓰면 보유회사 잔액, 아니면 원가 x 지분율 비."""
    m = P.m
    if x.get('book_const') is not None:
        return x['book_const'], '이월 시작 금액'
    h = x['holder']
    shared = [y for y in m.assoc.values() if y is not x and y['holder'] == h and y['inv_acct'] == x['inv_acct']]
    if not shared and x['inv_acct'] in m.bal_rows.get(h, ()):
        return r0(m.bal[h][P.k].get(x['inv_acct'], 0)), '보유회사 잔액'
    return default, '원가 x 지분율'


def _one(P, x, S):
    m = P.m
    pol = m.policy
    a = x['code']
    k, d, F = P.k, P.d, P.F
    h = x['holder']
    if h != m.parent and h not in P.scope:
        P.checks.append((f'관계기업 {a}: 보유회사 {h} 가 기준일{k + 1} 연결 범위 밖, 지분법 계산 생략', 0, 'REVIEW'))
        return
    row = m.asc_rows.get((a, k)) or {}
    ra, rc = _rate(m, x, k, 'avg'), _rate(m, x, k, 'close')
    fig = figures(m, x, k)
    acc = m.asc_accts
    gw_on = consol_policy.assoc_goodwill_amortize(pol)
    life_m = int(round(x['life'] * 12)) if (x['life'] and gw_on) else None
    notes = []
    evs = [e for e in x['events'] if F <= e['date'] <= d]
    if len(evs) > 1:
        m.errors.append(f'관계기업 {a}: 한 기준일 기간에 처분이 둘 이상(범위 밖)')
        evs = evs[:1]
    ev = evs[0] if evs else None
    # ---- 기초
    if 'na0' not in x:
        x['na0'], x['R0'], x['N0'] = _acq_figs(m, x)
    x.setdefault('R0', 0.0)
    x.setdefault('N0', 0.0)
    fvnet0 = _fv_rem(x, x['acq'])
    p_acq = x['share']
    g0 = x['cost'] / x['acq_rate'] - p_acq * (x['na0'] + fvnet0)
    bargain_fc = -g0 if g0 < 0 else 0.0
    g0 = max(g0, 0.0)
    new = x['acq'] >= F
    if S:
        s = dict(S)
        src = '이월'
    elif x.get('from_ret'):
        # 지배력 상실 잔여지분 첫해: 이월 시작 금액이 기초 투자주식이고 지배력상실 이월 분개가 보유회사 장부를 그 금액으로 바꿔 둔다
        s = dict(p=p_acq, inv=r0(x['cost']), book=r0(x['cost']), R=0, N=0, cta=0, ob=0, obq=0, lti=[0, 0], lunrec=0, imp_gw=0, imp_ot=0,
                 g_am=0.0, g_imp=0.0, g_m=0, na=x['na0'], Rf=0.0, Nf=0.0, u_inv=0, u_ppe=0, cost=x['cost'])
        src = '이월 시작'
    elif new:
        s = dict(p=p_acq, inv=r0(x['cost']), book=None, R=0, N=0, cta=0, ob=0, obq=0, lti=[0, 0], lunrec=0, imp_gw=0, imp_ot=0,
                 g_am=0.0, g_imp=0.0, g_m=0, na=x['na0'], Rf=x['R0'], Nf=x['N0'], u_inv=0, u_ppe=0, cost=x['cost'])
        src = '취득'
    else:
        s = _reconstruct(P, x, fig, ra, g0, life_m, notes)
        src = '재구성'
    p0 = s['p']
    inv0 = s['inv']
    open_date = (x['acq'] if new else F - ONE)
    start = x['acq'] if new else F
    # ---- 미실현(기초·기말)
    if S:
        u_o = (s['u_inv'], s['u_ppe'])
    elif new:
        u_o = (0, 0)
    else:
        u_o = (s['u_inv'], s['u_ppe'])
    # ---- 처분 일정
    lost = False
    w = 0.0
    p1 = p0
    dil = ev.get('typ') if ev else None
    if ev:
        p1 = ev['p1']
        cls = row.get('cls') or (('관계기업' if x['kind'] != '공동기업' else '공동기업') if p1 > 0 else None)
        lost = p1 <= 0 or cls not in ('관계기업', '공동기업')
        if dil and (lost or x['foreign'] or (p1 > p0 and x['ppa'])):
            m.errors.append(f'관계기업 {a} {dil}: 영향력 상실, 해외 관계기업, 공정가치 차액이 있는 지분율 증가는 범위 밖')
            dil, ev, evs, lost, p1 = None, None, [], False, p0
        if lost:
            w = 1.0
        elif ev['w'] is not None or row.get('w') is not None:
            w = ev['w'] if ev['w'] is not None else row['w']
        else:
            w = max(0, (ev['date'] - start).days) / ((d - start).days + 1)
        if ev:
            ev['cls'] = cls
    sc_dec = (p1 / p0) if (ev and not lost and p1 < p0) else 1.0
    # ---- 흐름 금액(지분율 q 기준, 기간 비율 f)
    end = ev['date'] if (ev and lost) else d
    fv_o, fv_c = _fv_rem(x, open_date), _fv_rem(x, end)
    left = [it['item'] for it in x['ppa'] if not it['amort'] and it['fvd'] and _real_frac(it, end) < 1 - EPS]
    if left:
        P.checks.append((f'관계기업 {a} 비상각 공정가치 차액({", ".join(left)})을 남겨 둠. 관계기업이 그 자산을 외부에 처분·판매했다면 '
                         '03_PPA PPA실현 시트에 관계기업 코드로 실현일과 비율을 넣어 주십시오(지분법손익 반영)', len(left), 'REVIEW'))
    mon = _months(m, start, end)
    am_fc = 0.0
    if life_m and g0 > 0:
        rem_m = life_m - s['g_m']
        mon = max(0, min(mon, rem_m))
        base = g0 - s['g_am'] - s['g_imp']
        am_fc = base * mon / rem_m if rem_m > 0 else 0.0
    elif gw_on and g0 > 0 and not x['life']:
        P.checks.append((f'관계기업 {a}: 투자차액 {g0 * x["acq_rate"]:,.0f} 내용연수 미입력(일반기업회계기준 필수, 20년 이하). 상각하지 않고 계산',
                         0, 'REVIEW'))
        mon = 0

    tr_o = [dict(t) for t in (s.get('tr') or [])]
    am_tr = 0.0
    if life_m and not (ev and lost):
        for t_ in tr_o:
            td = dt.date.fromisoformat(t_['date'])
            cum = t_['g'] * min(_months(m, td, end), life_m) / life_m
            am_tr += cum - t_['am']
            t_['am'] = cum

    def flows(q, f, gscale):
        ni = r0(q * fig['ni'] * f * ra)
        fvi = -r0(q * (fv_o - fv_c) * f * ra)
        gw = -r0(am_fc * f * gscale * ra)
        orr = r0(q * (fig['R'] - s['Rf']) * f * ra)
        onn = r0(q * (fig['N'] - s['Nf']) * f * ra)
        return ni, fvi, gw, orr, onn
    bargain = r0(bargain_fc * x['acq_rate']) if new else 0
    inv = inv0
    lti_bal = [n_(b) for _, b in (row.get('lti') or [('', 0), ('', 0)])]
    lti_acct = [la for la, _ in (row.get('lti') or [('', 0), ('', 0)])]
    lti = list(s['lti'])
    lunrec = s['lunrec']
    pl_rec, oci_r_rec, oci_n_rec = 0, 0, 0
    acc_l = dict(dlti=0)
    parts = dict(ni=0, fv=0, gw=0, u=0, bargain=bargain, excess_div=0)

    def absorb(tpl, toci_r, toci_n):
        """지분법 중지·재개(제1028호 문단 38, 39 / 제8장 문단 8.24~8.26). 반환 (인식 손익, 인식 OCI R, N)."""
        nonlocal inv, lunrec
        T = tpl + toci_r + toci_n
        if lunrec <= 0 and inv + T >= 0:
            inv += T
            return tpl, toci_r, toci_n
        if T >= 0:
            r1 = min(T, lunrec)
            lunrec -= r1
            rem = T - r1
            for j in (1, 0):
                r2 = min(rem, lti[j])
                lti[j] -= r2
                acc_l['dlti'] -= r2
                rem -= r2
            inv += rem
            rec = T - r1
        else:
            L = -T
            a1 = min(L, max(inv, 0))
            inv -= a1
            L -= a1
            for j in (0, 1):
                cap = max(0, lti_bal[j] - lti[j]) if lti_acct[j] else 0
                a2 = min(L, cap)
                lti[j] += a2
                acc_l['dlti'] += a2
                L -= a2
            lunrec += L
            rec = T + L
        if toci_r or toci_n:
            notes.append(('REVIEW', f'관계기업 {a}: 지분법 중지 중 기타포괄손익 지분 {toci_r + toci_n:,.0f} 은 전액 인식으로 두고 미인식 손실은 손익에서 조정'))
        return rec - toci_r - toci_n, toci_r, toci_n
    # 처분 전 구간
    disp = None
    gscale = 1.0
    if ev:
        ni, fvi, gw, orr, onn = flows(p0, w, 1.0)
        parts.update(ni=ni, fv=fvi, gw=gw)
        x1, y1, z1 = absorb(ni + fvi + gw + bargain, orr, onn)
        pl_rec += x1
        oci_r_rec += y1
        oci_n_rec += z1
        if lost:
            div = _div(P, x, row)
            imp, rev = row.get('imp', 0), row.get('rev', 0)
            inv -= div
            u_c = (0, 0)
            ui = -((u_c[0] + u_c[1]) - (u_o[0] + u_o[1]))
            parts['u'] = ui
            x2, _, _ = absorb(ui, 0, 0)
            pl_rec += x2
            inv -= imp
            inv += rev
        else:
            div, imp, rev = 0, 0, 0
        if dil:
            na_b = s['na'] + w * (fig['na'] - s['na'] - ev['dna'])
            disp = _dilute(P, x, s, ev, inv, oci_r_rec, oci_n_rec, p0, na_b, notes)
        else:
            disp = _dispose(P, x, s, ev, inv, oci_r_rec, oci_n_rec, lost, p0, notes)
        inv = disp['inv_after']
        gscale = sc_dec
        lunrec = r0(lunrec * sc_dec) if not lost else 0
        if dil and sc_dec != 1.0:
            for t_ in tr_o:
                t_['g'] *= sc_dec
                t_['am'] *= sc_dec
        if dil and disp['dg'] > 0:
            tr_o.append(dict(date=ev['date'].isoformat(), g=disp['dg'], am=0.0))
            if life_m:
                cum = disp['dg'] * min(_months(m, ev['date'], d), life_m) / life_m
                am_tr += cum
                tr_o[-1]['am'] = cum
        if lost:
            lti = [0, 0]
    if not (ev and lost):
        q = p1
        f = (1 - w) if ev else 1.0
        ni, fvi, gw, orr, onn = flows(q, f, gscale)
        parts['ni'] += ni
        parts['fv'] += fvi
        parts['gw'] += gw
        gw_tr = -r0(am_tr * ra)
        parts['gw'] += gw_tr
        x1, y1, z1 = absorb(ni + fvi + gw + gw_tr + (0 if ev else bargain), orr, onn)
        pl_rec += x1
        oci_r_rec += y1
        oci_n_rec += z1
        u_c = _u_parts(P, x, p1, d, k)
        uo = (u_o[0] + u_o[1]) * (sc_dec if ev else 1.0)
        ui = -((u_c[0] + u_c[1]) - r0(uo))
        parts['u'] = ui
        x2, _, _ = absorb(ui, 0, 0)
        pl_rec += x2
        div = _div(P, x, row)
        inv -= div
        if inv < 0:
            # 장부금액을 넘는 배당(KC-EQM-017 견해1): 초과액 이익, 투자주식 0
            parts['excess_div'] = -inv
            pl_rec += -inv
            lunrec += -inv          # 순자산 감소분은 미인식 손실로 쌓아 이후 이익과 먼저 상계
            notes.append(('REVIEW', f'관계기업 {a}: 수취 배당이 투자주식 장부금액을 {-inv:,.0f} 초과, 초과액을 이익으로 인식하고 같은 금액을 '
                          '미인식 손실에 더함(지급의무 없음 가정, KC-EQM-017)'))
            inv = 0
        imp, rev = row.get('imp', 0), row.get('rev', 0)
    # ---- 손상·환입
    g_rem_fc = ((g0 - s['g_am'] - am_fc - s['g_imp']) * sc_dec + sum(t_['g'] - t_['am'] for t_ in tr_o)) if not (ev and lost) else 0.0
    imp_gw, imp_ot = s['imp_gw'], s['imp_ot']
    g_imp = s['g_imp']
    if ev and not lost and sc_dec != 1.0:
        imp_gw, imp_ot, g_imp = r0(imp_gw * sc_dec), r0(imp_ot * sc_dec), g_imp * sc_dec
    if not (ev and lost):
        if imp:
            inv -= r0(imp)
            if consol_policy.assoc_impairment_goodwill_first(pol):
                gk = r0(max(g_rem_fc, 0) * (rc if x['foreign'] else 1))
                ag = min(r0(imp), gk)
                imp_gw += ag
                imp_ot += r0(imp) - ag
                g_imp += ag / (rc if x['foreign'] else 1)
                g_rem_fc -= ag / (rc if x['foreign'] else 1)
            else:
                imp_ot += r0(imp)
        if rev:
            if rev > imp_ot + max(m.tol, 0.5):
                m.errors.append(f'관계기업 {a} 기준일{k + 1}: 손상차손환입 {rev:,.0f} 이 환입 가능 손상 누계 {imp_ot:,.0f} 초과'
                                + ('(투자차액 해당 손상은 환입 불가)' if imp_gw else ''))
                rev = imp_ot
            inv += r0(rev)
            imp_ot -= r0(rev)
    if imp and (s['R'] or s['N']) and consol_policy.assoc_impairment_goodwill_first(pol):
        notes.append(('REVIEW', f'관계기업 {a}: 손상 시 지분법자본변동 누계 {s["R"] + s["N"]:,.0f} 은 그대로 둠(일반기업회계기준 처리 규정 원문 미확인, KC-EQM-019)'))
    # ---- 해외 환산(기능통화 구성요소 x 마감환율 - 미실현 - 손상)
    fx = 0
    if x['foreign'] and not (ev and lost):
        if lunrec or any(lti):
            notes.append(('REVIEW', f'관계기업 {a}: 해외 관계기업 지분법 중지 중 환산차이 미계산'))
        else:
            comp = p1 * fig['na'] + p1 * fv_c + g_rem_fc
            target = r0(comp * rc) - (u_c[0] + u_c[1]) - imp_ot
            fx = target - inv
            inv = target
            if ev:
                notes.append(('REVIEW', f'관계기업 {a}: 해외 관계기업 기중 일부처분, 처분 전후 환산차이는 기말 구성요소 기준 근사'))
    # ---- 상태
    s2 = dict(p=p1, inv=inv, R=s['R'] + oci_r_rec + fx - (disp['R_out'] if disp else 0), N=s['N'] + oci_n_rec - (disp['N_out'] if disp else 0),
              cta=s['cta'] + fx - (disp['cta_out'] if disp else 0), lti=lti, lunrec=lunrec, imp_gw=imp_gw, imp_ot=imp_ot,
              g_am=(s['g_am'] + am_fc) * sc_dec, g_imp=g_imp, g_m=s['g_m'] + (mon if life_m else 0),
              na=fig['na'], Rf=fig['R'], Nf=fig['N'], u_inv=(u_c[0] if not (ev and lost) else 0), u_ppe=(u_c[1] if not (ev and lost) else 0),
              cost=(r0(s['cost'] + disp['Cp'] - disp['Cr']) if dil else r0(s['cost'] * p1 / p0)) if ev else s['cost'], ob=s['ob'], obq=s['obq'], rate=rc)
    if dil or tr_o or s.get('tr') or 'gsc' in s:
        s2['gsc'] = s.get('gsc', p0 / p_acq if p_acq else 1.0) * sc_dec
        s2['tr'] = [] if (ev and lost) else tr_o
    if ev and lost:
        s2.update(lost=dict(date=ev['date'].isoformat(), cls=disp['cls'], t_r=disp['t_r'], acct=disp['ret_acct'], R_keep=disp['R_keep'],
                            N_keep=disp['N_keep']))
    # ---- 연결 분개
    book_o = s.get('book')
    entries = _entries(P, x, s, s2, src, dict(pl=pl_rec, R=oci_r_rec, N=oci_n_rec, fx=fx, div=div, imp=r0(imp) if not (ev and lost) else r0(row.get('imp', 0)),
                                              rev=r0(rev) if not (ev and lost) else r0(row.get('rev', 0))), disp, book_o, notes)
    s2['book'] = entries['book_c']
    s2['ob'], s2['obq'] = entries['ob'], entries['obq']
    P.asc[a] = dict(code=a, name=x['name'], kind=x['kind'], holder=h, basis=x['basis'], src=src, p_open=p0, p=p1, foreign=x['foreign'],
                    ra=ra, rc=rc, inv_open=inv0, inv=inv, pl=pl_rec, parts=parts, oci_r=oci_r_rec, oci_n=oci_n_rec, fx=fx, div=div,
                    imp=r0(imp), rev=r0(rev), na=fig['na'], ni=fig['ni'], R=fig['R'], N=fig['N'], na0=x['na0'], cost=x['cost'],
                    acq=x['acq'].isoformat(), acq_rate=x['acq_rate'], p_acq=p_acq, g0=g0, bargain_fc=bargain_fc, g_am=s2['g_am'],
                    g_imp=s2['g_imp'], g_rem=g_rem_fc, fv_rem=fv_c if not (ev and lost) else 0.0, fv_items=[dict(it) for it in x['ppa']],
                    u=list(u_c) if not (ev and lost) else [0, 0], imp_gw=imp_gw, imp_ot=imp_ot, lunrec=lunrec, lti=lti,
                    lost=bool(ev and lost), disp=disp, book=entries['book_c'], book_src=entries['book_src'], adj=entries['adj'],
                    life_m=life_m, end=end.isoformat(), half=m.half, ob=entries['ob'], lti_open=list(s['lti']), dlti=acc_l['dlti'],
                    lunrec_open=s['lunrec'], na_open=s['na'], R_open=s['Rf'], N_open=s['Nf'], g_imp_open=s['g_imp'], imp_ot_open=s['imp_ot'], gw_on=gw_on)
    if 'gsc' in s2:
        P.asc[a].update(gsc=s2['gsc'], tr=[dict(t_) for t_ in s2.get('tr') or []], tr_open=[dict(t_) for t_ in s.get('tr') or []],
                        dna=(ev['dna'] if dil else 0.0))
    for lvl, msg in notes:
        P.checks.append((msg, 0, lvl))
    P.asc_state = getattr(P, 'asc_state', {})
    P.asc_state[a] = s2


def _div(P, x, row):
    m = P.m
    if row.get('div') is not None:
        return r0(row['div'])
    return r0(sum(e['recv_amt'] for e in m.asc_div[P.k] if e['payer'] == x['code'] and e['recv'] in ('', x['holder'], '외부')
                  and e['recv'] != '외부'))


def _div_acct(P, x):
    row = P.m.asc_rows.get((x['code'], P.k)) or {}
    if row.get('acct_div'):
        return row['acct_div']
    return next((e['acct'] for e in P.m.asc_div[P.k] if e['payer'] == x['code'] and e['acct']), '')


def _reconstruct(P, x, fig, ra, g0, life_m, notes):
    """전기 이월 자료가 없는 관계기업의 기초: 순자산 분석(잔액) 산식으로 재구성(가정)."""
    m = P.m
    a = x['code']
    p = x['share']
    for e in x['events']:
        if e['date'] < P.F:
            p = e['p1']
            if e.get('typ'):
                m.errors.append(f'관계기업 {a}: 전기 이전 {e["typ"]}({e["date"].isoformat()}) 이 있으면 04_전기연결 이월 JSON 필요(재구성 범위 밖)')
    div_fc = _div(P, x, m.asc_rows.get((a, P.k)) or {}) / (p * ra) if p and ra else 0
    na_o = fig['na'] - fig['ni'] + div_fc
    ro = ra
    fvo = _fv_rem(x, P.F - ONE)
    g_m = _months(m, x['acq'], P.F - ONE) if life_m else 0
    g_m = min(g_m, life_m) if life_m else 0
    g_am = g0 * g_m / life_m if life_m else 0.0
    sc = p / x['share'] if x['share'] else 1.0
    u_inv, u_ppe = _u_parts(P, x, p, P.F - ONE, P.k, opening=True)
    if P.k > 0:
        u_inv = 0
    inv = r0(p * na_o * ro) + r0(p * fvo * ro) + r0((g0 - g_am) * sc * ro) - u_inv - u_ppe
    R = r0(p * (fig['R'] - x['R0']) * ro)
    N = r0(p * (fig['N'] - x['N0']) * ro)
    lunrec = 0
    if inv < 0:
        lunrec = -inv
        inv = 0
        notes.append(('REVIEW', f'관계기업 {a}: 재구성 기초 투자주식이 음수, 0 과 미인식 손실 {lunrec:,.0f} 로 가정'))
    m.assumptions.append(('관계기업', a, '전기 이월 자료 없음, 기초 투자주식을 순자산 분석(지분율 x 기초 순자산 + 공정가치 차액 잔액 + 투자차액 잔액 - 미실현)'
                          '으로 재구성. 기초 순자산 = 기말 - 당기순이익 + 배당, 기타포괄손익 당기 변동 0 가정', inv))
    m.requests.append((f'{a} 관계기업 전기말 지분법 장부금액·누계', '04_전기연결 이월 없음'))
    return dict(p=p, inv=inv, book=None, R=R, N=N, cta=0, ob=0, obq=0, lti=[0, 0], lunrec=lunrec, imp_gw=0, imp_ot=0, g_am=g_am * sc,
                g_imp=0.0, g_m=g_m, na=na_o, Rf=fig['R'], Nf=fig['N'], u_inv=u_inv, u_ppe=u_ppe, cost=r0(x['cost'] * sc))


def _dispose(P, x, s, ev, inv_t, r_cur, n_cur, lost, p0, notes):
    """처분일 투자주식 inv_t 에서 처분. 반환 금액 내역."""
    m = P.m
    pol = m.policy
    a = x['code']
    p1 = ev['p1']
    ratio = (p0 - p1) / p0
    R_t = s['R'] + r_cur
    N_t = s['N'] + n_cur
    row = m.asc_rows.get((a, P.k)) or {}
    out = dict(date=ev['date'].isoformat(), p0=p0, p1=p1, C=r0(ev['C']), inv_t=inv_t, lost=lost, cls=ev.get('cls'),
               gain_acct=ev['gain'] or row.get('acct_gain') or m.asc_accts['gain'], cash=ev['cash'])
    if not lost:
        o = r0(inv_t * ratio)
        rr, nn = r0(R_t * ratio), r0(N_t * ratio)
        out.update(out=o, R_out=rr, N_out=nn, cta_out=r0(s['cta'] * ratio), t_r=0, inv_after=inv_t - o, R_keep=0, N_keep=0, ret_acct='',
                   gain=r0(ev['C']) - o + rr)
        return out
    fair = consol_policy.assoc_loss_fair_value(pol)
    acct = row.get('ret_acct') or (consol_policy.loss_retained_account(pol, ev['cls']) if p1 > 0 else '')
    if p1 > 0:
        m.ensure(acct, '자산', acct)
    if p1 > 0 and fair:
        if row.get('fv') is None:
            m.errors.append(f'관계기업 {a} 영향력 상실: 잔여지분 공정가치 필수(관계기업 시트 잔여지분 공정가치 칸)')
            t_r = r0(inv_t * p1 / p0)
        else:
            t_r = r0(row['fv'])
    else:
        t_r = r0(inv_t * p1 / p0) if p1 > 0 else 0
    if fair or p1 <= 0:
        rr, nn, rk, nk = R_t, N_t, 0, 0
    else:
        rr, nn = r0(R_t * ratio), r0(N_t * ratio)
        rk, nk = R_t - rr, N_t - nn
        if rk or nk:
            notes.append(('REVIEW', f'관계기업 {a} 영향력 상실: 지분법자본변동 중 잔여지분 몫 {rk + nk:,.0f} 은 기타포괄손익누계에 남김'
                          '(일반기업회계기준 제8장 문단 8.31 처분 지분 관련분만 처분손익, 잔여 몫 처리 검토)'))
    # 재분류 제외 몫: K-IFRS 는 이익잉여금 대체. 일반기업회계기준은 지분법자본변동 전부 처분손익(문단 8.31)
    n_rec = consol_policy.assoc_oci_all_recycle(pol)
    gain = r0(ev['C']) + t_r - inv_t + rr + (nn if n_rec else 0)
    out.update(out=inv_t, R_out=rr, N_out=nn, cta_out=s['cta'], t_r=t_r, inv_after=0, R_keep=rk, N_keep=nk, ret_acct=acct, gain=gain,
               fair=fair, n_recycle=n_rec)
    if p1 > 0 and ev.get('cls') in ('FVOCI', 'FVPL'):
        notes.append(('INFO', f'관계기업 {a} 영향력 상실: 잔여지분 {ev["cls"]} {t_r:,.0f}. 이후 공정가치 변동은 보유회사 장부 입력대로(엔진 후속 측정 없음)'))
    return out


def _dilute(P, x, s, ev, inv_t, r_cur, n_cur, p0, na_b, notes):
    """영향력 유지 지분율 변동(추가취득, 불균등 유상증자·유상감자). 국내 관계기업만.
    감소(p1 < p0, 간주 처분, KC-EQM-020): 변동 후 투자주식 = 직전 장부금액 x p1/p0 + p1 x 순자산 변동,
      처분손익 = 변동 후 - 직전 - 납입 + 수령 + 재분류 기타포괄손익(지분법자본변동 x (p0 - p1)/p0).
    증가(p1 >= p0, 추가 지분 취득시점 구성 분석, KC-EQM-002): 변동 후 투자주식 = 직전 + 납입 - 수령,
      추가 투자차액 = 납입 - 수령 - (p1 x 변동 후 순자산 - p0 x 변동 전 순자산). 음수면 염가매수차익으로 투자주식 가산."""
    m = P.m
    a = x['code']
    p1, dna = ev['p1'], ev['dna']
    Cp = r0(ev['C']) if ev['typ'] != '유상감자' else 0
    Cr = r0(ev['C']) if ev['typ'] == '유상감자' else 0
    row = m.asc_rows.get((a, P.k)) or {}
    ga = ev['gain'] or row.get('acct_gain') or m.asc_accts['gain']
    if ga not in m.acc:
        m.ensure(ga, '수익', ga, role='처분손익')
    out = dict(date=ev['date'].isoformat(), typ=ev['typ'], p0=p0, p1=p1, C=r0(ev['C']), Cp=Cp, Cr=Cr, dna=dna, na_b=na_b, inv_t=inv_t,
               lost=False, cls=ev.get('cls'), gain_acct=ga, cash=ev['cash'],
               t_r=0, R_keep=0, N_keep=0, ret_acct='', dg=0.0, bargain=0, R_out=0, N_out=0, cta_out=0)
    if p1 < p0:
        ratio = (p0 - p1) / p0
        ia = r0(inv_t * p1 / p0 + p1 * dna)
        rr, nn = r0((s['R'] + r_cur) * ratio), r0((s['N'] + n_cur) * ratio)
        out.update(inv_after=ia, R_out=rr, N_out=nn, cta_out=r0(s['cta'] * ratio), gain=ia - inv_t - Cp + Cr + rr)
        notes.append(('INFO', f'관계기업 {a} {ev["typ"]} 지분율 {p0:.2%} 에서 {p1:.2%}: 간주 처분 손익 {out["gain"]:,.0f}'
                      '(K-IFRS 제1028호 문단 25, 일반기업회계기준 제8장 문단 8.32, KC-EQM-020)'))
    else:
        dg = Cp - Cr - (p1 * (na_b + dna) - p0 * na_b)
        ia = inv_t + Cp - Cr
        bg = 0
        if dg < 0:
            bg = r0(-dg)
            ia += bg
            notes.append(('REVIEW', f'관계기업 {a} {ev["typ"]}: 추가 지분 대가가 순자산 지분 증가보다 {bg:,.0f} 작음. 염가매수차익으로 이익 인식(지분변동 행 처분손익 계정, 검토)'))
        out.update(inv_after=ia, gain=bg, dg=max(dg, 0.0), bargain=bg)
        if p1 > p0:
            notes.append(('INFO', f'관계기업 {a} {ev["typ"]} 지분율 {p0:.2%} 에서 {p1:.2%}: 추가 지분 투자차액 {max(dg, 0):,.0f}'
                          '(추가 취득 시점 구성 분석, 일반기업회계기준 제8장 문단 8.11, KC-EQM-002)'))
    out['out'] = inv_t - out['inv_after']
    return out


def _lost_lines(P, x, S):
    """영향력 상실 뒤 연도: 잔여지분 연결 금액과 보유회사 장부 차이, 남긴 OCI 를 개시분개로 이어 둔다(후속 측정 REVIEW)."""
    m = P.m
    L = S['lost']
    a = x['code']
    book = S.get('book_after_loss')
    if book is None:
        return
    tag = f'개시 {P.fy}'
    memo = f'{x["name"]} 영향력 상실 잔여지분(연결 금액 이월)'
    lines = []
    if L['t_r'] or book:
        if L['acct'] and L['acct'] != x['inv_acct']:
            lines += [(L['acct'], L['t_r']), (x['inv_acct'], -book)]
        else:
            lines += [(x['inv_acct'], L['t_r'] - book)]
    acc = m.asc_accts
    lines += [(acc['oci_r'], -L['R_keep']), (acc['oci_n'], -L['N_keep'])]
    re_v = -sum(v for _, v in lines)
    lines.append((m.A['RE'], re_v))
    for acct, v in lines:
        P.add(a, '개시', KIND, memo, acct, r0(v), '', tag=tag)
    P.checks.append((f'관계기업 {a}: 영향력 상실({L["date"]}) 잔여지분 {L["cls"]} 연결 금액 {L["t_r"]:,.0f} 이월. 이후 측정은 보유회사 장부대로(검토)',
                     L['t_r'], 'REVIEW'))
    P.asc_state = getattr(P, 'asc_state', {})
    P.asc_state[a] = dict(S)


def _entries(P, x, s, s2, src, f, disp, book_o, notes):
    """연결조정분개. 원가 장부: 지분법 - 장부 차이를 개시·당기로, 지분법 장부: 분개 없이 대사."""
    m = P.m
    a = x['code']
    h = x['holder']
    acc = m.asc_accts
    inv_a = x['inv_acct']
    tag_o, tag_c = f'개시 {P.fy}', P.fy
    memo = f'{x["name"]} 지분법({x["kind"] or "관계기업"} {s["p"]:.2%}, 보유회사 {h})'
    res = dict(book_c=None, book_src='', adj=0, ob=s['ob'], obq=s['obq'])
    inv_c = s2['inv']
    if x['basis'] == 'equity':
        bk = (m.asc_rows.get((a, P.k)) or {}).get('book')
        if bk is None:
            bk = r0(m.bal[h][P.k].get(inv_a, 0))
        res.update(book_c=bk, book_src='보유회사 지분법 장부')
        if abs(bk - inv_c) > max(m.tol, 1):
            P.checks.append((f'관계기업 {a}: 보유회사 지분법 장부금액 {bk:,.0f} 과 엔진 지분법 재계산 {inv_c:,.0f} 차이(장부 지분법 계산 확인)',
                             bk - inv_c, 'REVIEW'))
        return res
    # 원가 장부
    if src == '취득':
        b_o = r0(x['cost'])
    elif book_o is not None:
        b_o = book_o
    else:
        b_o = s['cost']
    b_c, b_src = _book(P, x, s2['p'], s2['cost'] if not s2.get('lost') else r0(s['cost'] * disp['p1'] / disp['p0']))
    if s2.get('lost'):
        b_c_calc = r0(s['cost'] * disp['p1'] / disp['p0'])
        if b_src == '원가 x 지분율':
            b_c = b_c_calc
    res.update(book_c=b_c, book_src=b_src)
    if b_src == '보유회사 잔액' and not s2.get('lost'):
        calc = s2['cost']
        if abs(b_c - calc) > max(m.tol, 1):
            notes.append(('REVIEW', f'관계기업 {a}: 보유회사 장부 투자주식 {b_c:,.0f} 이 원가 x 지분율 {calc:,.0f} 와 다름(별도 손상 등 장부 조정은 '
                          '연결에서 지분법 금액으로 대체, KC-EQM-024)'))
    E = []
    # 개시
    if src != '취득':
        A0 = s['inv'] - b_o
        lines = [(inv_a, A0, '투자주식 = 지분법 기초 - 장부')]
        for j, la in enumerate(_lti_accts(P, x)):
            if s['lti'][j] and la:
                lines.append((la, -r0(s['lti'][j]), f'장기투자지분{j + 1} 손실 배분 누계'))
        lines.append((acc['oci_r'], -r0(s['R']), '지분법자본변동(재분류 대상) 기초 누계'))
        lines.append((acc['oci_n'], -r0(s['N']), '지분법자본변동(재분류 제외) 기초 누계'))
        if s['ob'] or s['obq']:
            lines.append((m.A['DTL'] if s['ob'] <= 0 else m.A['DTA'], s['ob'], '투자 일시적차이 이연법인세 기초'))
            lines.append((acc['oci_r'], s['obq'], '기타포괄손익 몫 세효과 기초'))
        lines.append((m.A['RE'], -sum(v for _, v, _ in lines), '기초 누적 지분법손익 - 수취배당(이익잉여금)'))
        for acct, v, sub in lines:
            P.add(a, '개시', KIND, memo, acct, r0(v), sub, tag=tag_o, **({'dtcat': '외부차이', 'dtside': 'OPEN'} if acct in (m.A['DTA'], m.A['DTL']) else {}))
        E += [(acct, r0(v), '개시') for acct, v, _ in lines]
        A_open = A0
    else:
        A_open = 0
    # 당기
    inc = _acct(P, x, 'inc')
    oci_r = _acct(P, x, 'oci_r')
    cur = []
    cur.append((inc, -f['pl'], '지분법손익(비현금 손익조정)', inc))
    cur.append((oci_r, -(f['R'] + f['fx']), '지분법자본변동(재분류 대상, 환산차이 포함)', None))
    cur.append((acc['oci_n'], -f['N'], '지분법자본변동(재분류 제외)', None))
    if f['div']:
        da = _div_acct(P, x)
        if not da:
            src = '관계기업 시트 수취 배당 칸' if (m.asc_rows.get((a, P.k)) or {}).get('div') is not None else '배당 시트'
            m.errors.append(f'관계기업 {a} 기준일{P.k + 1}: 보유회사 수취 배당 {f["div"]:,.0f}({src}) 의 배당금수익 계정 없음. 원가 장부 보유회사 배당금수익 '
                            '취소에 필요(관계기업 시트 보유회사 배당금수익 계정 칸 또는 배당 시트 계정 칸)')
        else:
            cur.append((da, f['div'], '보유회사 배당금수익 취소(투자주식 회수)', m.cfname.get('배당금수익 조정')))
    if f['imp']:
        m.ensure(acc['imp'], '비용', acc['imp'], role='손상차손')
        cur.append((acc['imp'], f['imp'], '관계기업 투자주식 손상차손(입력값)', acc['imp']))
    if f['rev']:
        m.ensure(acc['rev'], '수익', acc['rev'], role='기타수익')
        cur.append((acc['rev'], -f['rev'], '관계기업 투자주식 손상차손환입(입력값)', acc['rev']))
    for j, la in enumerate(_lti_accts(P, x)):
        dl = r0(s2['lti'][j]) - r0(s['lti'][j])
        if dl and la:
            cur.append((la, -dl, f'장기투자지분{j + 1} 손실 배분(지분법 중지 순투자)', None))
    tags = {}
    if disp:
        if disp['R_out']:
            cur.append((acc['oci_r'], disp['R_out'], '처분 지분 지분법자본변동 당기손익 재분류', None))
            tags[len(cur) - 1] = dict(oci='RECYCLE')
        if disp['N_out']:
            if disp.get('n_recycle'):
                cur.append((acc['oci_n'], disp['N_out'], '처분 지분 지분법자본변동 당기손익 재분류', None))
                tags[len(cur) - 1] = dict(oci='RECYCLE')
            else:
                cur.append((acc['oci_n'], disp['N_out'], '처분 지분 지분법자본변동(재분류 제외) 이익잉여금 대체', None))
                tags[len(cur) - 1] = dict(oci='STEP_TR')
                cur.append((m.A['RE'], -disp['N_out'], '', None))
        if disp['lost'] and disp['t_r'] and disp['ret_acct'] != inv_a:
            cur.append((disp['ret_acct'], disp['t_r'], '잔여지분 인식(' + ('공정가치' if disp.get('fair') else '상실 시점 장부금액 승계') + ')', None))
    if s2.get('lost') and disp['ret_acct'] == inv_a:
        A_close = disp['t_r'] - b_c
    elif s2.get('lost'):
        A_close = -b_c
    else:
        A_close = inv_c - b_c
    cur.append((inv_a, A_close - A_open, '투자주식 지분법 조정 당기 변동', None))
    # 투자 일시적차이 이연법인세(KC-DTX-017): 회사 시트 인식 Y
    ob, obq = s['ob'], s['obq']
    if x['ob'] and not s2.get('lost'):
        rate = x['ob_rate'] if x['ob_rate'] is not None else m.co[h]['tax']
        base = x['ob_base'] if x['ob_base'] is not None else s2['cost']
        target = -r0((inv_c - base) * rate)
        q = r0((s2['R'] + s2['N']) * rate)
        dq = q - s['obq']
        dob = target - s['ob']
        if dob or dq:
            cur.append((m.A['DTL'] if target <= 0 else m.A['DTA'], target, '투자 일시적차이 이연법인세 기말', None))
            tags[len(cur) - 1] = dict(dtside='PL', dtcat='외부차이')
            cur.append((m.A['DTL'] if s['ob'] <= 0 else m.A['DTA'], -s['ob'], '투자 일시적차이 이연법인세 기초 환원', None))
            tags[len(cur) - 1] = dict(dtside='PL', dtcat='외부차이')
            if dq:
                cur.append((oci_r, dq, '기타포괄손익 몫 세효과', None))
                tags[len(cur) - 1] = dict(oci='OB')
            cur.append((m.A['TAX'], -dob - dq, '투자 일시적차이 이연법인세 법인세비용', m.A['TAX']))
        ob, obq = target, q
    elif x['ob'] and s2.get('lost') and (s['ob'] or s['obq']):
        cur.append((m.A['DTL'] if s['ob'] <= 0 else m.A['DTA'], -s['ob'], '영향력 상실로 이연법인세 소멸', None))
        tags[len(cur) - 1] = dict(dtside='PL', dtcat='외부차이')
        cur.append((oci_r, -s['obq'], '기타포괄손익 몫 세효과 소멸', None))
        cur.append((m.A['TAX'], s['ob'] + s['obq'], '', m.A['TAX']))
        notes.append(('REVIEW', f'관계기업 {a}: 영향력 상실 잔여지분 투자 일시적차이 이연법인세 재계산 미반영'))
        ob, obq = 0, 0
    res.update(ob=ob, obq=obq)
    resid = -sum(r0(v) for _, v, _, _ in cur)
    if disp:
        cur.append((disp['gain_acct'], resid, '처분손익 조정(연결 처분손익 - 보유회사 장부 처분손익)', disp['gain_acct']))
        disp['G_adj'] = -resid
        disp['G_book'] = (-r0(m.bal[h][P.k].get(disp['gain_acct'], 0)) if disp['gain_acct'] in m.bal_rows.get(h, ()) else None)
        disp['G_con'] = (disp['G_book'] - resid) if disp['G_book'] is not None else None
        if disp['G_con'] is not None and abs(disp['G_con'] - disp['gain']) > max(m.tol, 2):
            notes.append(('REVIEW', f'관계기업 {a} 처분: 연결 처분손익 {disp["G_con"]:,.0f}(보유회사 장부 {disp["G_book"]:,.0f} + 조정) 이 '
                          f'기준식 {disp["gain"]:,.0f} 과 다름(보유회사 장부 처분손익·투자주식 원가 확인)'))
    elif resid:
        cur.append((inc, resid, '보유회사 장부 투자주식 변동(원가 기대와 차이) 조정', inc))
        notes.append(('REVIEW', f'관계기업 {a}: 처분 없이 보유회사 장부 투자주식이 {-resid:,.0f} 변동(별도 손상·추가 취득 등). 지분법손익에서 조정, 검토'))
    for i, (acct, v, sub, cf) in enumerate(cur):
        P.add(a, '당기', KIND, memo, acct, r0(v), sub, tag=tag_c, cf=cf if (acct in m.acc and m.acc[acct]['type'] in PL) else None,
              **tags.get(i, {}))
    res['adj'] = A_close
    # 종속기업 보유: 비지배 몫(1 - 유효지분율)
    if h != m.parent:
        _nci(P, x, h, src, cur)
    return res


def _lti_accts(P, x):
    row = P.m.asc_rows.get((x['code'], P.k)) or {}
    lt = row.get('lti') or [('', 0), ('', 0)]
    return [la for la, _ in lt]


def eff_share(m, h):
    """보유 종속기업 h 의 유효지분율."""
    st = getattr(m, 'st', None)
    if st and st.get('multi'):
        return st['e'].get(h, m.co[h]['share'])
    return m.co[h]['share']


def _nci(P, x, h, src, cur):
    """보유 종속기업의 비지배 몫: 개시 자본 조정의 n 몫(비지배지분), 당기 손익은 보유 종속기업 조정 순이익(asc_adj)으로 nci_current 가 배분,
    당기 기타포괄손익 n 몫은 여기서 비지배지분으로(KC-STR-015)."""
    m = P.m
    a = x['code']
    n = 1 - eff_share(m, h)
    if n <= 0:
        return
    acc = m.asc_accts
    memo = f'{x["name"]} 지분법 조정 중 보유 종속기업 {h} 비지배 몫 {n:.2%}'
    o = [e for e in P.E if e['blk'] == a and e['sec'] == '개시' and e['kind'] == KIND]
    eq_o = sum(e['amt'] for e in o if m.acc[e['acct']]['type'] not in EQUITY)
    oci_o = sum(e['amt'] for e in o if m.acc[e['acct']]['type'] == '자본-OCI누계')
    y = r0(n * eq_o)
    # 보유 종속기업이 전기 이월이면 그 블록 이월 분개에 비지배 순이익 누계(이익잉여금 몫)만 들어 있다. 기타포괄손익 누계 비지배 몫은
    # 관계기업 블록 당기 분개로만 냈으므로(이 블록은 매 기준일 다시 만든다) 이월 때도 개시에서 다시 배분한다(제1110호 문단 B94)
    carried = ((P.info.get(h) or {}).get('open') or {}).get('src') == '이월'
    # 비지배 몫 OCI 는 계정별로 r0(n x 누계 대변 잔액). 기초분 = 개시 누계 기준, 당기분 = 기말 누계 기준 - 기초분(전기말과 끝전까지 같게)
    by_o = {}
    for e in o:
        if m.acc[e['acct']]['type'] == '자본-OCI누계':
            by_o[e['acct']] = by_o.get(e['acct'], 0) - e['amt']
    sh_o = {k_: r0(n * v) for k_, v in by_o.items() if r0(n * v)}
    yo = sum(sh_o.values())
    if y and not carried:
        P.add(a, '개시', KIND, memo, m.A['NCI'], -y, '보유 종속기업 비지배 몫(기초)', tag=f'개시 {P.fy}', nci='OPEN')
        for acct, v in sorted(sh_o.items()):
            P.add(a, '개시', KIND, memo, acct, v, '', tag=f'개시 {P.fy}')
        P.add(a, '개시', KIND, memo, m.A['RE'], y - yo, '', tag=f'개시 {P.fy}')
    elif yo and carried:
        P.add(a, '개시', KIND, memo, m.A['NCI'], -yo, '보유 종속기업 비지배 몫(기초 기타포괄손익 누계)', tag=f'개시 {P.fy}', nci='OPEN')
        for acct, v in sorted(sh_o.items()):
            P.add(a, '개시', KIND, memo, acct, v, '', tag=f'개시 {P.fy}')
    pl = -sum(r0(v) for acct, v, _, _ in cur if m.acc[acct]['type'] in PL)
    P.asc_adj[h] = P.asc_adj.get(h, 0) + pl
    by_c = dict(by_o)
    for acct, v, _, _ in cur:
        if m.acc[acct]['type'] == '자본-OCI누계':
            by_c[acct] = by_c.get(acct, 0) - r0(v)
    tr_a = {}
    for e in P.E:
        if e['blk'] == a and e.get('oci') == 'STEP_TR' and m.acc[e['acct']]['type'] == '자본-OCI누계':
            tr_a[e['acct']] = tr_a.get(e['acct'], 0) + e['amt']
    # 단계취득 이전 보유지분 OCI 대체(STEP_TR)는 비지배 몫 배분에서 뺀다(종전과 같음)
    lines = {k_: r0(n * (v + tr_a.get(k_, 0))) - sh_o.get(k_, 0) for k_, v in by_c.items()}
    lines = {k_: v for k_, v in lines.items() if v}
    z = sum(lines.values())
    for i, (acct, v) in enumerate(sorted(lines.items())):
        P.add(a, '당기', KIND, memo, acct, v, '보유 종속기업 비지배 몫(기타포괄손익)' if i == 0 else '', tag=P.fy)
    if z:
        P.add(a, '당기', KIND, memo, m.A['NCI'], -z, '', tag=P.fy, nci='OCI')
    eq_c = eq_o + sum(r0(v) for acct, v, _, _ in cur if m.acc[acct]['type'] not in EQUITY and m.acc[acct]['type'] not in PL)
    P.asc_nci[h] = P.asc_nci.get(h, 0) + r0(n * eq_c)


# ------------------------------------------------------------------ 이월·검증 보조
def close_state(P):
    """다음 회계연도 기초로 넘길 관계기업 상태(연결이월 JSON 의 assoc)."""
    out = dict(((P.st or {}).get('assoc') or {}))
    for a, s2 in (getattr(P, 'asc_state', None) or {}).items():
        x = dict(s2)
        if x.get('lost') and 'book_after_loss' not in x:
            x['book_after_loss'] = (P.asc.get(a) or {}).get('book') or 0
        out[a] = x
    return out


def dt_expected(P):
    return sum(x['ob'] for x in (getattr(P, 'asc', None) or {}).values() if x.get('ob'))


def nci_extra(P):
    return dict(getattr(P, 'asc_nci', None) or {})


def retained_extra(P, s):
    """지배력 상실 잔여지분 다음 연도 지분법 시작용(consol_entries.close_state 가 retained 에 더한다): 상실일 피투자자 순자산과 공정가치 차액 잔여분."""
    m = P.m
    c = m.co[s]
    T = P.tr[s]
    from consol_common import TECH_DISPOSAL
    rate = c['disp_rate'] or 1.0
    na_fc = T['fc'].get(TECH_DISPOSAL, T['krw'].get(TECH_DISPOSAL, 0) / rate)
    L = P.led[s]
    fvd = []
    for i, it in enumerate(m.ppa[s]):
        rem = it['fvd'] - L['cum_fc'][i]
        if abs(rem) < EPS:
            continue
        fvd.append(dict(item=it['item'], fvd=it['fvd'], amort=it['amort'] and it['life'] > 0, life=it['life'], tax=it['tax'],
                        m0=L['cum_m'][i] if it['amort'] else 0))
    return dict(na_fc=na_fc, fvd=fvd, rate=rate)


def handles_retained(m, s):
    x = (getattr(m, 'assoc', None) or {}).get(s)
    return bool(x and x.get('from_ret'))
