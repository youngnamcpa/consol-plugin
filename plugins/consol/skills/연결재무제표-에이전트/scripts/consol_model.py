# -*- coding: utf-8 -*-
"""입력 정규화와 계정 매핑.

원시 입력(consol_io.read_folder)을 엔진이 쓰는 모델로 바꾼다.
  - 잔액은 부호 금액(차변 +, 대변 -), 기능통화
  - 빠진 자료는 가정값(노랑)으로 채우고 assumptions 와 requests(재요청 목록)에 남긴다
  - 계속 진행할 수 없는 결함은 errors 에 남긴다
"""
import datetime as dt

import consol_acq
import consol_assoc
import consol_eqm
import consol_ict
import consol_events
import consol_policy
import consol_pref
import consol_structure
from consol_common import (SETTINGS, KMAX, TYPES, SIGN, PL, s_, n_, to_date, fy_start, fy_end, fy_label, TECH_DISPOSAL, GW_IMP_ACCT,
                           EQUITY, TAX_SHEET, PEQ_SHEET, SET_HALF, SET_DTNET, SET_CTA, SET_CTL,
                           SET_CONF_MAT, IC_EXP_SHEET, IC_EXP_CAUSES, r0)

# 공시계정 표시구분 기본값 (공시계정 시트가 없을 때 이름으로 추정)
# 엔진이 새로 만드는 역할 계정(공시계정 시트에 그 이름 행이 없을 때)의 공시 배치.
#   same: 같은 성격의 줄 후보. 공시계정 시트에 있으면 그 줄에 합친다
#   cls : 후보가 없어 자체 줄로 둘 때의 손익 분류(이름만으로 분류가 틀리는 역할만). 없으면 종전 분류
# 어느 경우든 가정 행(INFO)에 배치 결과를 남긴다. 기타포괄손익 계정은 재분류 구분이 섞이지 않게 매핑하지 않는다
ROLE_DISC = {
    'PPA상각비': dict(same=('감가상각비', '무형자산상각비', '상각비'), cls='판매비와관리비'),
    '종속기업처분손익': dict(same=('종속기업처분손익', '종속기업투자처분손익'), cls=None),
    '지분법손익': dict(same=(), cls='지분법손익'),
    '처분손익': dict(same=(), cls=None),
    '재측정손익': dict(same=(), cls=None),
    '손상차손': dict(same=(), cls=None),
    '기타수익': dict(same=(), cls=None),
    '기타비용': dict(same=(), cls=None),
}

PL_CLASS_DEFAULT = [
    ('매출원가', '매출원가'), ('매출', '매출액'), ('영업수익', '매출액'), ('판매비', '판매비와관리비'), ('관리비', '판매비와관리비'),
    ('금융수익', '금융수익'), ('금융비용', '금융비용'), ('이자수익', '금융수익'), ('이자비용', '금융비용'), ('지분법', '지분법손익'),
    ('법인세', '법인세비용'), ('기타수익', '기타수익'), ('기타비용', '기타비용'), ('처분손익', '기타손익'), ('염가매수', '염가매수차익'),
    ('영업권상각', '판매비와관리비'),
]


def role_disc(m, a, t, d, role):
    """역할 계정 a 의 공시계정. 계정명·지정 공시계정이 공시계정 시트에 있으면 그대로, 아니면 같은 성격 후보 중 시트에 있는 첫 줄,
    그것도 없으면 d(자체 줄)로 두고 역할 분류를 붙인다. 배치 결과는 가정 행(INFO)."""
    dc = getattr(m, 'disc_cls', None)
    if dc is None:
        return d
    if a in dc or d in dc:
        return a if a in dc else d
    rule = ROLE_DISC.get(role) or {}
    for c in rule.get('same', ()):
        if c in dc:
            m.assumptions.append(('공시계정 배치', a, f'역할 계정({role}) 공시계정 미지정: 같은 성격의 공시계정 {c} 줄에 배치(다른 줄이면 공시계정 시트에 {a} 행 추가)', '-'))
            return c
    cls = rule.get('cls')
    if cls and t in PL:
        dc[d] = dict(cls=cls, order=3000 + len(dc), recycle=True, recycle_set=None)
    m.assumptions.append(('공시계정 배치', a, f'역할 계정({role}) 공시계정 미지정: 자체 줄 {d}'
                          + (f'(분류 {cls})' if cls and t in PL else '') + f'로 표시. 다른 줄이면 공시계정 시트에 {a} 행 추가', '-'))
    return d


def _rate_lookup(rates, ccy, k, kind, code=None):
    if code and (ccy, k, code) in rates:
        v = rates[(ccy, k, code)].get(kind)
        if v:
            return v
    v = rates.get((ccy, k, None), {}).get(kind)
    return v


class Model:
    pass


def build(raw):
    m = Model()
    # 관계기업·공동기업 행은 연결실체 입력에서 떼어 consol_assoc 가 지분법으로 처리한다(없으면 raw 그대로)
    raw, asc_raw = consol_assoc.split(raw)
    m.raw = raw
    m.errors = list(raw['errors'])
    m.assumptions = []   # (구분, 대상, 내용, 가정값)
    m.requests = []      # (자료, 사유)
    st = raw['settings']
    m.settings = st
    m.name = s_(st['연결실체명']) or '연결실체'
    m.sm = int(n_(st['회계연도 시작월']) or 1)
    m.half = int(n_(st['월할 기준일(이 날 이후 끝나면 그 달 포함)']) or 15)
    m.tol = n_(st['허용오차(원)']) or 1
    u = s_(st.get(SET_HALF)).replace(' ', '')
    if u not in ('', '월', '반월'):
        m.errors.append(f'설정: 상각 개월 단위 "{u}" 는 월 또는 반월')
    m.am_unit = '반월' if u == '반월' else '월'
    m.net = dict(dt=s_(st.get(SET_DTNET)).upper().startswith('Y'), cta=s_(st.get(SET_CTA)), ctl=s_(st.get(SET_CTL)))
    m.post_closing = s_(st['잔액 기준(마감전/마감후)']).startswith('마감후')
    m.dates = []
    for k in range(KMAX):
        d = to_date(st.get(f'기준일{k + 1}'))
        if d:
            m.dates.append(d)
    if not m.dates:
        m.errors.append('설정: 기준일이 하나도 없음')
    if m.dates != sorted(m.dates):
        m.errors.append('설정: 기준일은 오름차순이어야 함')
    m.K = len(m.dates)
    m.fy_start = [fy_start(d, m.sm) for d in m.dates]
    m.labels = [f'{fy_label(d, m.sm)} {d.isoformat()}' for d in m.dates]
    acc = {k: s_(st[k]) for k, _ in SETTINGS if k.endswith('계정')}
    m.A = dict(RE=acc['이익잉여금 계정'], NCI=acc['비지배지분 계정'], CTA=acc['해외사업환산손익 계정'], GW=acc['영업권 계정'],
               BARGAIN=acc['염가매수차익 계정'], DTA=acc['이연법인세자산 계정'], DTL=acc['이연법인세부채 계정'],
               TAX=acc['법인세비용 계정'], DISP=acc['종속기업처분손익 계정'])
    m.cash_disc = s_(st['현금 공시계정'])
    m.cfname = {k.replace('CF항목 ', ''): s_(v) for k, v in st.items() if k.startswith('CF항목 ')}

    # ---------------------------------------------------------------- 회사
    m.co = {}
    m.order = []
    for r in raw['회사']:
        code = s_(r[0])
        if not code:
            continue
        role = '지배' if s_(r[2]).startswith('지배') else '종속'
        c = dict(code=code, name=s_(r[1]) or code, role=role, ccy=s_(r[3]) or s_(st['표시통화']) or 'KRW',
                 tax=r[4], share=n_(r[5]) if r[5] not in (None, '') else (1.0 if role == '지배' else None),
                 inv_acct=s_(r[6]), acq=to_date(r[7]), cons=n_(r[8]), acq_rate=r[9], disp=to_date(r[10]),
                 disp_proceeds=n_(r[11]), disp_rate=r[12], disp_cash=n_(r[13]), ob=s_(r[14]).upper().startswith('Y'),
                 ob_base=r[15], ob_rate=r[16], memo=s_(r[17]), retained=n_(r[18]) if len(r) > 18 else 0.0)
        if len(r) > CTRL_COL and s_(r[CTRL_COL]):
            c['ctrl_basis'] = s_(r[CTRL_COL])      # 입력이 있을 때만 싣는다(결과 JSON meta.co 기준선 해시 유지)
        if len(r) > OB_OPEN_COL and s_(r[OB_OPEN_COL]) != '':
            c['ob_open'] = n_(r[OB_OPEN_COL])
            c['ob_open_oci'] = n_(r[OB_OPEN_COL + 1]) if len(r) > OB_OPEN_COL + 1 else 0.0
            if abs(c['ob_open_oci']) > abs(c['ob_open']) + 0.5 and c['ob_open_oci'] * c['ob_open'] > 0:
                m.assumptions.append(('투자 이연법인세', code, '기초 잔액보다 기타포괄손익 인식분이 큼(나머지는 이익잉여금 반대 방향)', c['ob_open_oci']))
        m.co[code] = c
        m.order.append(code)
    parents = [c for c in m.order if m.co[c]['role'] == '지배']
    m.parent = s_(st['지배기업 회사코드']) or (parents[0] if parents else (m.order[0] if m.order else ''))
    if m.parent not in m.co:
        m.errors.append(f'설정: 지배기업 회사코드 {m.parent} 가 회사 시트에 없음')
        return m
    m.co[m.parent]['role'] = '지배'
    m.co[m.parent]['share'] = 1.0
    m.subs = [c for c in m.order if c != m.parent]
    # 지분변동 시트 지배력상실 행: 회사 시트 처분 칸을 채우거나 대조한다(처분일·환율 처리 전에)
    consol_events.parse_loss(raw, m)
    m.pres = s_(st['표시통화']) or 'KRW'
    for code in m.order:
        m.co[code]['foreign'] = m.co[code]['ccy'] != m.pres
    # 소유관계 시트(다단계 지배구조): 지분율 검사 전에 유효지분율·직접 비지배율을 정한다. 시트가 없으면 m.st = None
    consol_structure.parse(raw, m)
    ptax = m.co[m.parent]['tax']
    for code in m.order:
        c = m.co[code]
        c['foreign'] = c['ccy'] != m.pres
        if c['tax'] in (None, ''):
            c['tax'] = n_(ptax) if ptax not in (None, '') else 0.0
            m.assumptions.append(('법인세율', code, '법인세율 미입력, 지배기업 세율 가정', c['tax']))
            m.requests.append((f'{code} 적용 법인세율', '회사 시트 법인세율 공란'))
        c['tax'] = n_(c['tax'])
        if code == m.parent:
            continue
        if c['share'] is None or not (0 <= c['share'] <= 1):
            m.errors.append(f'회사 {code}: 지배기업 지분율이 0 이상 1 이하가 아님')
            c['share'] = 1.0
        if not consol_structure.active(m):
            c['nci'] = 1 - c['share']
        if c['acq'] is None:
            m.errors.append(f'회사 {code}: 취득일 없음')
        if not c['inv_acct']:
            c['inv_acct'] = '종속기업투자'
            m.assumptions.append(('투자주식 계정', code, '지배 장부 투자주식 계정 미입력', c['inv_acct']))
        if c['retained'] and not c.get('loss'):
            # 지분변동 시트 지배력상실 행 없이 회사 시트 잔여 지분율만 있으면 잔여지분 분류·공정가치를 알 수 없다:
            # 전부 처분으로 계산하고 처분 기간에 REVIEW 를 낸다(지배력상실 행이 있으면 consol_entries.disposal 이 잔여지분 처리)
            if not c['disp']:
                m.errors.append(f'회사 {code}: 처분일 없이 처분 후 잔여 지분율 입력')
            elif not (0 < c['retained'] < c['share']):
                m.errors.append(f'회사 {code}: 처분 후 잔여 지분율은 0 초과 처분 전 지분율 미만이어야 함')
            else:
                m.assumptions.append(('처분', code, '잔여지분이 있는 지배력 상실을 전부 처분으로 계산(지분변동 시트 지배력상실 행 없음)',
                                      c['retained']))
        if c['ob_base'] in (None, ''):
            c['ob_base'] = c['cons']
        c['ob_base'] = n_(c['ob_base'])
        c['ob_rate'] = n_(c['ob_rate']) if c['ob_rate'] not in (None, '') else n_(ptax)
    m.co[m.parent]['nci'] = 0.0

    # ---------------------------------------------------------------- 환율
    m.rates = {}
    for r in raw['환율']:
        ccy, k = s_(r[0]), int(n_(r[1]))
        if not ccy or not (1 <= k <= m.K):
            continue
        key = (ccy, k - 1, s_(r[4]) or None)
        m.rates[key] = dict(close=n_(r[2]) or None, avg=n_(r[3]) or None)
    for code in m.order:
        c = m.co[code]
        if not c['foreign']:
            c['acq_rate'] = 1.0
            c['disp_rate'] = 1.0
            continue
        for k in range(m.K):
            for kind in ('close', 'avg'):
                if not _rate_lookup(m.rates, c['ccy'], k, kind, code):
                    prev = [_rate_lookup(m.rates, c['ccy'], j, kind, code) for j in range(m.K)]
                    prev = [p for p in prev if p]
                    v = prev[-1] if prev else 1.0
                    m.rates[(c['ccy'], k, code)] = dict(m.rates.get((c['ccy'], k, code), {}), **{kind: v})
                    m.assumptions.append(('환율', f'{c["ccy"]} 기준일{k + 1}', f'{"기말" if kind == "close" else "평균"}환율 미입력', v))
                    m.requests.append((f'{c["ccy"]} 기준일{k + 1} {"기말" if kind == "close" else "평균"}환율', '05_환율 누락'))
        if code != m.parent:
            if c['acq_rate'] in (None, ''):
                v = m.rate(code, 0, 'close')
                c['acq_rate'] = v
                m.assumptions.append(('환율', code, '취득일 환율 미입력, 첫 기준일 기말환율 가정', v))
                m.requests.append((f'{code} 취득일 환율', '회사 시트 공란'))
            c['acq_rate'] = n_(c['acq_rate'])
            if c['disp'] and c['disp_rate'] in (None, ''):
                k = next((j for j, d in enumerate(m.dates) if d >= c['disp']), m.K - 1)
                v = m.rate(code, k, 'close')
                c['disp_rate'] = v
                m.assumptions.append(('환율', code, '처분일 환율 미입력, 해당 기준일 기말환율 가정', v))
                m.requests.append((f'{code} 처분일 환율', '회사 시트 공란'))
            c['disp_rate'] = n_(c['disp_rate']) if c['disp_rate'] not in (None, '') else 1.0

    # ---------------------------------------------------------------- 계정과 잔액
    m.acc = {}            # 계정: dict(type, disc)
    m.acc_order = []
    m.bal = {c: [dict() for _ in range(m.K)] for c in m.order}
    m.bal_rows = {c: set() for c in m.order}     # 회사별 잔액 행이 있는 계정 (잔액 0 기준일 구분용)
    for r in raw['잔액']:
        code, a, disc, t = s_(r[0]), s_(r[1]), s_(r[2]), s_(r[3])
        if not code or not a:
            continue
        if code not in m.co:
            m.errors.append(f'잔액: 회사 시트에 없는 회사코드 {code}')
            continue
        if t not in TYPES:
            m.errors.append(f'잔액: 계정 {a}({code}) 계정유형 "{t}" 이 규약 밖')
            continue
        if a not in m.acc:
            m.acc[a] = dict(type=t, disc=disc or a)
            m.acc_order.append(a)
        elif m.acc[a]['type'] != t:
            m.errors.append(f'잔액: 계정 {a} 의 계정유형이 회사마다 다름 ({m.acc[a]["type"]} / {t})')
        m.bal_rows[code].add(a)
        for k in range(m.K):
            v = n_(r[4 + k])
            if v:
                m.bal[code][k][a] = m.bal[code][k].get(a, 0) + SIGN[t] * v
    for code in m.order:
        if not any(m.bal[code][k] for k in range(m.K)):
            if m.bal_rows[code]:
                # 잔액 행은 있고 금액이 모두 0(공란): 영업권·공정가치 차액만 있는 종속기업 등 정상 입력
                m.assumptions.append(('잔액', code, '잔액 행은 있으나 모든 기준일 금액 0, 회사 열 0 으로 계산', 0))
            else:
                m.errors.append(f'잔액: 회사 {code} 잔액 행이 없음(잔액 시트 누락 또는 회사코드 불일치)')
    for code in m.order:
        if not m.co[code]['foreign'] and m.A['CTA'] in m.bal_rows[code]:
            # 기능통화 = 표시통화 회사 장부의 해외사업환산손익(역할 계정명) 잔액은 연결 환산차이가 아니라 그 회사의 일반 OCI(재분류 대상)
            m.assumptions.append(('해외사업환산손익', code, f'기능통화가 표시통화와 같은 회사의 {m.A["CTA"]} 잔액은 회사 장부 기타포괄손익(재분류 대상)으로 처리,'
                                  ' 환산차이 독립 재계산에 회사 잔액(종속기업은 취득 후 변동의 지배 몫)을 더함', '-'))
    m.disposed_at = {}
    for code in m.subs:
        c = m.co[code]
        for k, d in enumerate(m.dates):
            if c['disp'] and fy_start(d, m.sm) <= c['disp'] <= d:
                m.disposed_at[(code, k)] = True
    if m.post_closing:
        for code in m.order:
            for k in range(m.K):
                if m.disposed_at.get((code, k)):
                    continue
                b = m.bal[code][k]
                ni_signed = sum(v for a, v in b.items() if m.acc[a]['type'] in PL)  # 차변 + 이므로 이익이면 음수
                if m.A['RE'] not in m.acc:
                    m.errors.append(f'설정: 이익잉여금 계정 {m.A["RE"]} 이 잔액에 없음')
                    break
                b[m.A['RE']] = b.get(m.A['RE'], 0) - ni_signed
        m.assumptions.append(('잔액 기준', '전체', '마감후 잔액을 받아 이익잉여금에서 당기순이익을 빼 마감전으로 환산', '-'))

    # 엔진이 쓰는 계정 보강
    m.acc_role = {}     # 엔진이 만든 역할 계정 {계정: 역할}. 일반기업회계기준 손익 단계 분류에서 명목 계정유형을 빼는 데 쓴다

    def ensure(a, t, disc=None, role=None):
        if a not in m.acc:
            d = disc or a
            if role:
                d = role_disc(m, a, t, d, role)
                m.acc_role[a] = role
            m.acc[a] = dict(type=t, disc=d)
            m.acc_order.append(a)
    ensure(m.A['RE'], '자본-이익잉여금', '이익잉여금')
    ensure(m.A['NCI'], '자본-기타', '비지배지분')
    ensure(m.A['GW'], '자산', '영업권')
    ensure(m.A['DTA'], '자산', '이연법인세자산')
    ensure(m.A['DTL'], '부채', '이연법인세부채')
    ensure(m.A['TAX'], '비용', '법인세비용')
    if any(m.co[c]['foreign'] for c in m.subs):
        ensure(m.A['CTA'], '자본-OCI누계', '기타포괄손익누계액')
    if m.disposed_at:
        ensure(TECH_DISPOSAL, '자산', TECH_DISPOSAL)  # 처분일 재구성 순자산 (처분 블록에서 0 으로 제거)
    m.ensure = ensure

    # ---------------------------------------------------------------- 취득시 자본
    m.acq_eq = {c: {} for c in m.subs}
    m.open_eq_in = {}     # {종속: {계정: 첫 기간 기초 부호 금액}} 입력이 있는 것만
    for r in raw['취득시 자본']:
        code, a = s_(r[0]), s_(r[1])
        if code in m.acq_eq and a:
            if a not in m.acc:
                m.errors.append(f'취득시 자본: 계정 {a} 이 잔액 계정에 없음')
                continue
            if s_(r[2]) != '' or len(r) < 5 or s_(r[4]) == '':
                m.acq_eq[code][a] = m.acq_eq[code].get(a, 0) + SIGN[m.acc[a]['type']] * n_(r[2])
            if len(r) > 4 and s_(r[4]) != '':
                if m.acc[a]['type'] not in EQUITY:
                    m.errors.append(f'취득시 자본: {code} {a} 첫 기간 기초 금액은 자본 계정만')
                    continue
                o = m.open_eq_in.setdefault(code, {})
                o[a] = o.get(a, 0) + SIGN[m.acc[a]['type']] * n_(r[4])
    for code in m.subs:
        if not m.acq_eq[code]:
            k0 = 0
            eq = {a: v for a, v in m.bal[code][k0].items() if m.acc[a]['type'] in ('자본-기타', '자본-이익잉여금', '자본-OCI누계')}
            m.acq_eq[code] = eq
            m.assumptions.append(('취득시 자본', code, '취득일 자본 미입력, 첫 기준일 마감전 자본으로 가정', sum(eq.values())))
            m.requests.append((f'{code} 취득일 자본(계정별)', '00_연결구조 취득시 자본 누락'))

    # ---------------------------------------------------------------- 공시계정 분류
    m.disc_cls = {}
    for i, r in enumerate(raw['공시계정']):
        d = s_(r[0])
        if d:
            rv = s_(r[3])
            # recycle_set: 입력에 명시한 재분류 여부(True/False), 공란이나 규약 밖 값이면 None (처분 시 판별 불가)
            rs = False if rv.startswith('비재분류') else (True if rv.startswith('재분류') else None)
            m.disc_cls[d] = dict(cls=s_(r[1]), order=n_(r[2]) or (1000 + i), recycle=not rv.startswith('비재분류'), recycle_set=rs)

    # ---------------------------------------------------------------- PPA, 내부거래, 배당, CF
    m.ppa = {c: [] for c in m.subs}
    for r in raw['PPA']:
        code = s_(r[0])
        if code not in m.ppa:
            if code == m.parent:
                m.errors.append(f'PPA: 회사코드 {code} 는 지배기업. 공정가치 차액은 피취득 종속기업 코드로 입력(역취득 등 지배기업 자산 재측정은 범위 밖)')
            elif code:
                m.errors.append(f'PPA: 회사코드 {code} 가 회사 시트의 종속기업이 아님')
            continue
        a = s_(r[2])
        if a not in m.acc:
            m.errors.append(f'PPA: 계정 {a} 이 잔액 계정에 없음 (계정유형 확인 필요)')
            continue
        amort = s_(r[4]).startswith('상각') and not s_(r[4]).startswith('상각 안')
        item = dict(item=s_(r[1]) or a, acct=a, fvd=n_(r[3]), amort=amort, life=int(n_(r[5])), accum=s_(r[6]),
                    exp=s_(r[7]), tax=n_(r[8]) if r[8] not in (None, '') else m.co[code]['tax'])
        if amort:
            if item['life'] <= 0:
                m.errors.append(f'PPA: {code} {item["item"]} 내용연수 없음')
            for a2, t2 in ((item['accum'], '자산'), (item['exp'], '비용')):
                if not a2:
                    m.errors.append(f'PPA: {code} {item["item"]} 상각누계액·상각비 계정 공란')
                elif t2 == '자산':
                    ensure(a2, t2, m.acc[a]['disc'])      # 상각누계액(잔액에 없을 때): 공정가치 차액 자산과 같은 공시계정
                else:
                    ensure(a2, t2, role='PPA상각비')
        m.ppa[code].append(item)
    _ppa_realization(m, raw, ensure)
    _gw_impairment(m, raw)
    _tax_rates(m, raw)
    _parent_equity(m, raw)

    def kof(v):
        k = int(n_(v)) - 1
        return k if 0 <= k < m.K else None

    m.ic_bs = [[] for _ in range(m.K)]
    for r in raw['채권채무']:
        k = kof(r[0])
        if k is None:
            continue
        m.ic_bs[k].append(dict(a_co=s_(r[1]), a_acct=s_(r[2]), a_amt=n_(r[3]), b_co=s_(r[4]), b_acct=s_(r[5]), b_amt=n_(r[6]), memo=s_(r[7]), **_ic_fx(r)))
    m.ic_pl = [[] for _ in range(m.K)]
    for r in raw['수익비용']:
        k = kof(r[0])
        if k is None:
            continue
        m.ic_pl[k].append(dict(a_co=s_(r[1]), a_acct=s_(r[2]), a_amt=n_(r[3]), b_co=s_(r[4]), b_acct=s_(r[5]), b_amt=n_(r[6]), memo=s_(r[7]), **_ic_fx(r)))
    m.un_inv = [[] for _ in range(m.K)]
    for r in raw['미실현_재고']:
        k = kof(r[0])
        if k is None:
            continue
        dup = n_(r[9]) if len(r) > 9 and s_(r[9]) != '' else 0
        dup_o = n_(r[10]) if len(r) > 10 and s_(r[10]) != '' else 0
        if dup < 0 or dup_o < 0 or (dup and r0(dup) > r0(n_(r[3]) * n_(r[4]))):
            m.errors.append(f'미실현_재고: 기준일{k + 1} {s_(r[1])}에서 {s_(r[2])}로 중복 평가충당금은 0 이상, 기말 미실현이익(내부재고 x 이익률) 이하로 적어 주십시오')
            dup = dup_o = 0
        row = dict(seller=s_(r[1]), buyer=s_(r[2]), inv=n_(r[3]), margin=n_(r[4]), inv_acct=s_(r[5]), cogs=s_(r[6]),
                   open=(n_(r[7]) if r[7] not in (None, '') else None), memo=s_(r[8]))
        if dup or dup_o:
            row.update(dup=dup, dup_o=dup_o)     # M20: 매입회사 재고평가충당금 중 미실현이익 몫(연결에서 중복). 없으면 종전 그대로
        m.un_inv[k].append(row)
    m.un_ppe = []
    for r in raw['미실현_유형자산']:
        if not s_(r[0]):
            continue
        lv = n_(r[6]) if s_(r[6]) != '' else 0
        ext = to_date(r[12]) if len(r) > 12 and s_(r[12]) != '' else None
        if lv < 0 or lv != int(lv):
            m.errors.append(f'미실현_유형자산: 거래 {s_(r[0])} 매입회사 내용연수(월) {r[6]} 은 0 이상 정수여야 함(0 또는 공란 = 비상각 자산)')
            lv = 0
        if ext is not None and to_date(r[1]) is not None and ext < to_date(r[1]):
            m.errors.append(f'미실현_유형자산: 거래 {s_(r[0])} 외부 처분일 {ext.isoformat()} 이 거래일보다 앞섬')
        row = dict(no=s_(r[0]), date=to_date(r[1]), seller=s_(r[2]), buyer=s_(r[3]), price=n_(r[4]), bv=n_(r[5]),
                   life=int(lv), asset=s_(r[7]), accum=s_(r[8]), dep=s_(r[9]), gain=s_(r[10]), memo=s_(r[11]), ext=ext)
        # M20 선택 칸: 상각 개시일, 연결 잔여 내용연수, 자본화 부대비용(연결 비용 계정, 자본화일). 모두 공란이면 종전 그대로
        x = list(r) + [None] * (21 - len(r))
        ds = to_date(x[13]) if s_(x[13]) != '' else None
        rl = n_(x[14]) if s_(x[14]) != '' else None
        cc = n_(x[15]) if s_(x[15]) != '' else 0
        cd = to_date(x[17]) if s_(x[17]) != '' else None
        lab = f'미실현_유형자산: 거래 {s_(r[0])}'
        # M21 선택 칸: 비상각 자산의 대체(건설중 완공 등). 대체일부터 대체 후 내용연수로 상각 자산과 같이 계산한다
        td = to_date(x[18]) if s_(x[18]) != '' else None
        tl = n_(x[19]) if s_(x[19]) != '' else None
        if td is not None or tl is not None or s_(x[20]):
            bad = []
            if lv:
                bad.append('대체일·대체 후 내용연수 칸은 비상각 자산(내용연수 0 또는 공란) 행에만 적어 주십시오')
            if td is None or tl is None or tl <= 0 or tl != int(tl):
                bad.append('대체일과 대체 후 내용연수(1 이상 정수, 월)를 함께 적어 주십시오')
            if ds is not None:
                bad.append('대체 행은 상각 개시일 칸 대신 대체일 칸을 씁니다')
            if ext is not None:
                bad.append('대체 행의 외부 처분은 아직 계산하지 않습니다. 처분 연도 조정은 수기조정으로 부탁드립니다')
            if td is not None and row['date'] is not None and td < row['date']:
                bad.append(f'대체일 {td.isoformat()} 이 거래일보다 앞섭니다')
            if not s_(r[8]) or not s_(r[9]):
                bad.append('대체 행은 감가상각누계액 계정과 감가상각비 계정을 적어 주십시오')
            if bad:
                m.errors.append(f'{lab} ' + '; '.join(bad))
            else:
                lv = int(tl)
                row.update(life=lv, ds=td, tr=dict(date=td, a0=row['asset'], a1=s_(x[20]) or row['asset']))
                ds = td
        if (ds is not None and not row.get('tr')) or rl is not None or cc:
            if not lv:
                m.errors.append(f'{lab} 상각 개시일·연결 잔여 내용연수·부대비용 칸은 상각 자산(내용연수 있음)에만 적어 주십시오')
            elif ext is not None and (rl is not None or cc):
                m.errors.append(f'{lab} 외부 처분일과 연결 잔여 내용연수·부대비용을 함께 쓰는 경우는 아직 계산하지 않습니다. 처분 연도 조정은 수기조정으로 부탁드립니다')
            elif ds is not None and row['date'] is not None and ds < row['date']:
                m.errors.append(f'{lab} 상각 개시일 {ds.isoformat()} 이 거래일보다 앞섭니다')
            elif rl is not None and (rl <= 0 or rl != int(rl)):
                m.errors.append(f'{lab} 연결 잔여 내용연수(월) {x[14]} 는 1 이상 정수로 적어 주십시오')
            elif cc and not s_(x[16]):
                m.errors.append(f'{lab} 부대비용 연결 비용 계정을 적어 주십시오')
            elif cc < 0:
                m.errors.append(f'{lab} 부대비용은 양수로 적어 주십시오')
            else:
                if ds is not None and not row.get('tr'):
                    row['ds'] = ds
                if rl is not None and int(rl) != int(lv):
                    row['rlife'] = int(rl)
                if cc:
                    row.update(cc=cc, cc_acct=s_(x[16]), cd=cd or ds or row['date'])
                    if s_(x[16]) not in m.acc:
                        ensure(s_(x[16]), '비용')
        m.un_ppe.append(row)
    m.div = [[] for _ in range(m.K)]
    for r in raw['배당']:
        k = kof(r[0])
        if k is None:
            continue
        cls = s_(r[7]).replace(' ', '') if len(r) > 7 else ''
        if cls not in ('',) + consol_pref.DIV_CLASSES:
            m.errors.append(f'배당: 기준일{k + 1} {s_(r[1])} 배당 구분 "{cls}" 는 보통주/우선주/취득전')
            cls = ''
        row = dict(payer=s_(r[1]), recv=s_(r[2]) or '외부', total=n_(r[3]), parent=n_(r[4]), acct=s_(r[5]), memo=s_(r[6]),
                   cls='' if cls == '보통주' else cls)
        dd = to_date(r[8]) if len(r) > 8 else None
        if dd is not None:
            row['date'] = dd          # 배당일(지분변동 이벤트 연도): 이벤트 전 배당은 이벤트 전 지분율, 이벤트일 순자산에서 차감
        m.div[k].append(row)
    consol_ict.parse(raw, m)       # 내부충당금·내부사채·내부리스(U16), 내부보증(M20). 시트 없으면 빈 목록
    # 내부거래차이(M20, 선택): 양쪽 금액 차이의 원인과 조정 계정
    m.ic_exp = [[] for _ in range(m.K)]
    for r in raw.get(IC_EXP_SHEET, []):
        k = kof(r[0])
        kind = s_(r[1]).replace(' ', '')
        lab = f'내부거래차이 기준일{s_(r[0])} {s_(r[2])}/{s_(r[3])}'
        if k is None or kind not in ('채권채무', '수익비용') or not s_(r[2]) or not s_(r[3]) or not s_(r[6]) or s_(r[4]) == '':
            m.errors.append(f'{lab}: 기준일 번호, 구분(채권채무/수익비용), 앞 회사, 뒤 회사, 차이 금액, 조정 계정을 모두 적어 주십시오')
            continue
        cause = s_(r[5])
        if cause not in IC_EXP_CAUSES:
            m.errors.append(f'{lab}: 원인 "{cause}" 는 {"/".join(IC_EXP_CAUSES)} 중 하나로 적어 주십시오')
            continue
        a, t = s_(r[6]), s_(r[7])
        if a not in m.acc:
            if t in ('자산', '부채', '수익', '비용'):
                ensure(a, t)
            else:
                m.errors.append(f'{lab}: 조정 계정 {a} 이 잔액 계정에 없음(새 계정이면 유형을 적어 주십시오)')
                continue
        m.ic_exp[k].append(dict(bs=kind == '채권채무', a_co=s_(r[2]), b_co=s_(r[3]), amt=n_(r[4]), cause=cause, acct=a, memo=s_(r[8])))
    m.cfint = [[] for _ in range(m.K)]
    for r in raw['CF내부거래']:
        k = kof(r[0])
        if k is None:
            continue
        m.cfint[k].append(dict(co=s_(r[1]), act=s_(r[2]), item=s_(r[3]), amt=n_(r[4]), memo=s_(r[5])))
    m.cf = {c: [[] for _ in range(m.K)] for c in m.order}
    for r in raw['CF']:
        code, k = s_(r[0]), kof(r[1])
        if code not in m.cf or k is None:
            continue
        m.cf[code][k].append(dict(act=s_(r[2]), grp=s_(r[3]), item=s_(r[4]), amt=n_(r[5]), tag=s_(r[6]), target=s_(r[7])))
    m.manual = [[] for _ in range(m.K)]
    for r in raw['수기조정']:
        k = kof(r[0])
        if k is None:
            continue
        a, t = s_(r[4]), s_(r[5])
        if a not in m.acc:
            if t in TYPES:
                ensure(a, t)
            else:
                m.errors.append(f'수기조정: 새 계정 {a} 의 계정유형 공란')
                continue
        m.manual[k].append(dict(co=s_(r[1]), tag=s_(r[2]), memo=s_(r[3]), acct=a, amt=n_(r[6]) - n_(r[7]), sub=s_(r[8]),
                                nci=s_(r[9]).upper()[:1] if len(r) > 9 else ''))
    # 투자주식 장부 기준(원가/지분법)과 지분법 누계 (지분법이면 원가 환원 분개, consol_eqm)
    consol_eqm.parse(raw, m)
    for k in range(m.K):
        for e in m.ic_bs[k] + m.ic_pl[k]:
            for a in (e['a_acct'], e['b_acct']):
                if a not in m.acc:
                    m.errors.append(f'내부거래: 계정 {a} 이 잔액 계정에 없음')
        for e in m.un_inv[k]:
            for a in (e['inv_acct'], e['cogs']):
                if a not in m.acc:
                    m.errors.append(f'미실현_재고: 계정 {a} 이 잔액 계정에 없음')
        for e in m.div[k]:
            if e['payer'] != m.parent and e['acct'] and e['acct'] not in m.acc:
                m.errors.append(f'배당: 배당금수익 계정 {e["acct"]} 이 잔액 계정에 없음')
    for e in m.un_ppe:
        for a in ((e['asset'], e['gain']) if e['life'] == 0 else (e['asset'], e['accum'], e['dep'], e['gain'])) + ((e['tr']['a1'],) if e.get('tr') else ()):
            if a not in m.acc:
                m.errors.append(f'미실현_유형자산: 계정 {a} 이 잔액 계정에 없음')

    # 04_전기연결
    m.carry = {}
    for cj in raw['carry']:
        m.carry[to_date(cj['fy_end'])] = cj
    m.open_equity = {}
    for r in raw['open_equity']:
        k = int(n_(r[0])) - 1
        if 0 <= k < m.K and s_(r[1]):
            m.open_equity.setdefault(k, {})[s_(r[1])] = n_(r[2])
    # 확정연결(선택): 확정된 연결재무제표 금액. 엔진 재구성 금액과 줄마다 대사(verify V45). 계산에는 쓰지 않는다
    m.confirmed = []
    for r in raw.get('confirmed', []):
        lab = f'확정연결 {s_(r[2])}'
        try:
            k = int(n_(r[0])) - 1
        except (TypeError, ValueError):
            k = -1
        fs_ = s_(r[1]).replace(' ', '')
        fs_ = {'재무상태표': 'BS', 'BS': 'BS', '손익계산서': 'PL', '포괄손익계산서': 'PL', 'PL': 'PL'}.get(fs_)
        if not (0 <= k < m.K) or fs_ is None or not s_(r[2]) or s_(r[3]) == '':
            m.errors.append(f'{lab}: 기준일 번호(1~{m.K}), 재무제표(재무상태표/손익계산서), 공시계정, 확정 금액을 모두 적어 주십시오')
            continue
        m.confirmed.append(dict(k=k, fs=fs_, name=s_(r[2]), amt=n_(r[3]), expl=n_(r[4]) if s_(r[4]) != '' else 0,
                                why=s_(r[5]) if len(r) > 5 else ''))
    m.conf_mat = n_(st.get(SET_CONF_MAT)) if s_(st.get(SET_CONF_MAT)) != '' else None
    # 기준일에 어느 회사도 CF 를 넣지 않았으면 연결 현금흐름표를 만들지 않는다(consol_cf.build_cf, V11 INFO).
    # 일부 회사만 빠졌으면 그 회사의 현금 증감 전액을 기타 영업활동으로 가정한다
    m.cf_none = [not any(m.cf[c][k] for c in m.order) for k in range(m.K)]
    for k in range(m.K):
        if m.cf_none[k]:
            m.assumptions.append(('현금흐름', f'기준일{k + 1}', 'CF 입력 없음, 연결 현금흐름표 미작성', '-'))
            m.requests.append((f'기준일{k + 1} 회사별 현금흐름표', '01_회사별 CF 없음(연결 현금흐름표 미작성)'))
            continue
        for code in m.order:
            c_ = m.co.get(code) or {}
            if code != m.parent and ((c_.get('acq') and c_['acq'] > m.dates[k])
                                     or (c_.get('disp') and c_['disp'] < fy_start(m.dates[k], m.sm))):
                continue          # 그 기준일에 아직 취득 전이거나 이미 처분된 종속기업: CF 재요청 대상 아님
            if not m.cf[code][k]:
                m.assumptions.append(('현금흐름', f'{code} 기준일{k + 1}', 'CF 미입력, 현금 증감 전액을 기타 영업활동으로 가정', '-'))
                m.requests.append((f'{code} 기준일{k + 1} 현금흐름표', '01_회사별 CF 누락'))
    # 지배력 유지 지분변동 이벤트(00_연결구조 지분변동 시트 또는 07_지분변동). 없으면 m.events 빈 dict
    consol_events.parse(raw, m)
    consol_structure.finalize(m)
    # 적용기준 정책 (기준 분기는 consol_policy 안에서만). 입력 결함은 m.errors 로
    m.policy = consol_policy.build(raw, m)
    consol_assoc.parse(m, asc_raw)
    consol_events.setup(m)
    consol_structure.setup(m)
    consol_pref.parse(raw, m)      # 우선주·보통주 외 비지배 요소(U19). 시트 없으면 m.pref 빈 dict
    consol_acq.parse(raw, m)       # 이전대가 구성·취득관련원가·조건부대가·측정기간 조정·취득 전 결의 배당(U15)
    _control_review(m)
    return m


def _control_review(m):
    """지분율 50% 이하 종속기업의 지배력 판단 근거(회사 시트 23번째 칸)와 지분 0% 종속기업(계약·의결권 위임으로 지배) 점검.

    지분 0% 종속기업은 순자산 전부를 비지배지분으로 연결한다(K-IFRS 제1103호 문단 43, 44). 지분율 50% 이하는 근거 칸이 비면 REVIEW
    (제1110호 문단 7, B38). 근거가 있으면 INFO 로 조서에 남긴다. 금액 계산은 바꾸지 않는다."""
    m.ctrl_checks = {}     # {종속기업: [(메시지, 값, 등급)]}. consol_structure.pre_period 가 기준일마다 검토 항목으로 싣는다
    for s in m.subs:
        c = m.co[s]
        # 다단계(소유관계 시트)는 의결권 단순합산, 아니면 회사 시트 지배기업 지분율
        sh = (m.st.get('vote') or {}).get(s, c['share']) if consol_structure.active(m) else c['share']
        if sh is None or sh > 0.5 + 1e-9:
            continue
        if c.get('ctrl_basis'):
            m.ctrl_checks.setdefault(s, []).append((f'{s} 지분율 {sh:.2%} 종속기업 지배력 판단 근거: {c["ctrl_basis"]}', sh, 'INFO'))
        else:
            m.ctrl_checks.setdefault(s, []).append((f'{s} 지분율 {sh:.2%} 로 종속기업 연결. 회사 시트 지배력 판단 근거 칸이 비어 있습니다. '
                                                    '계약, 의결권 위임, 사실상 지배력 등 근거를 적어 주십시오(K-IFRS 제1110호 문단 7, B38)', sh, 'REVIEW'))
        if c['share'] <= 1e-9 and not consol_structure.active(m):
            if c['cons']:
                m.ctrl_checks.setdefault(s, []).append((f'{s} 지분 0% 종속기업에 취득대가 {c["cons"]:,.0f} 입력. 계약만으로 지배력을 얻으면 이전대가가 '
                                                        '없고 순자산 전부가 비지배지분입니다(K-IFRS 제1103호 문단 43, 44). 취득대가가 지분 대가가 아니면 0 으로 '
                                                        '넣어 주십시오', c['cons'], 'REVIEW'))
            if c['disp'] or s in (getattr(m, 'events', None) or {}) or s in (getattr(m, 'steps', None) or {}):
                m.errors.append(f'회사 {s}: 지분 0% 종속기업의 처분·지분변동은 아직 자동 처리하지 않습니다. 수기조정으로 넣어 주시면 반영됩니다')


OB_OPEN_COL = 25       # 회사 시트 26·27번째 칸: 투자 이연법인세 기초 잔액과 그중 기타포괄손익 인식분
CTRL_COL = 22          # 회사 시트 23번째 칸: 지배력 판단 근거(지분율 50% 이하 종속기업)


def _ppa_realization(m, raw, ensure):
    """03_PPA PPA실현 시트(U10): 비상각 PPA 항목(토지, 취득 재고 등)의 외부 처분·판매 실현 이벤트.

    행이 있는 항목에만 real = [dict(date, ratio, acct)] 을 단다(없으면 항목 dict 불변, 결과 불변).
    비율은 취득일 공정가치 차액 대비이고 누계 1 이하. 상각 항목은 처분 실현을 받지 않는다(V01)."""
    for r in raw.get('PPA실현', []):
        code, name = s_(r[0]), s_(r[1])
        if code not in m.ppa:
            m.errors.append(f'PPA실현: 회사코드 {code} 가 회사 시트의 종속기업이 아님')
            continue
        its = [it for it in m.ppa[code] if it['item'] == name]
        if len(its) != 1:
            m.errors.append(f'PPA실현: {code} 항목 {name} 이 PPA 시트에 없거나 같은 이름이 여럿')
            continue
        it = its[0]
        d = to_date(r[2])
        q = n_(r[3]) if s_(r[3]) != '' else 1.0
        acct = s_(r[4])
        acq = m.co[code]['acq']
        bad = []
        if it['amort']:
            bad.append('상각 항목은 처분·판매 실현 입력 대상이 아님(취득 재고 등 판매 비율로 실현할 차액은 비상각으로 입력)')
        if d is None or (acq and d <= acq):
            bad.append('실현일이 없거나 취득일 이전')
        if not 0 < q <= 1:
            bad.append(f'실현 비율 {q} 은 0 초과 1 이하')
        if acct not in m.acc or m.acc[acct]['type'] not in PL:
            bad.append(f'실현 손익 계정 {acct or "(공란)"} 이 잔액 시트의 손익 계정이 아님')
        if bad:
            m.errors.append(f'PPA실현: {code} {name} ' + ', '.join(bad))
            continue
        it.setdefault('real', []).append(dict(date=d, ratio=q, acct=acct))
    for code, its in m.ppa.items():
        for it in its:
            if it.get('real'):
                it['real'].sort(key=lambda x: x['date'])
                tot = sum(x['ratio'] for x in it['real'])
                if tot > 1 + 1e-9:
                    m.errors.append(f'PPA실현: {code} {it["item"]} 실현 비율 누계 {tot:.4f} 이 1 초과')


def _ic_fx(r):
    """내부거래 행 끝 세 칸(거래통화, 앞 회사·뒤 회사 거래통화 금액). 셋 다 있을 때만."""
    if len(r) < 11 or s_(r[8]) == '' or s_(r[9]) == '' or s_(r[10]) == '':
        return {}
    return dict(ccy=s_(r[8]).upper(), a_fc=n_(r[9]), b_fc=n_(r[10]))


def _tax_rates(m, raw):
    """03_PPA 기간별세율 시트: m.tax_k {(종속, k): dict(ppa, ob)}, k = -1 은 첫 기간 전. 세율은 다음 행이 나올 때까지 이어진다."""
    m.tax_k = {}
    for i, r in enumerate(raw.get(TAX_SHEET) or [], 2):
        s = s_(r[0])
        if not s:
            continue
        k = int(n_(r[1])) - 1
        if s not in m.subs or s_(r[1]) == '' or not -1 <= k < m.K:
            m.errors.append(f'기간별세율: {i}행 회사코드 {s} 또는 기준일 번호 {s_(r[1])} 확인')
            continue
        x = {}
        for key, v in (('ppa', r[2]), ('ob', r[3])):
            if s_(v) != '':
                x[key] = n_(v)
                if not 0 <= x[key] < 1:
                    m.errors.append(f'기간별세율: {i}행 세율 {s_(v)} 은 0 이상 1 미만')
        if (s, k) in m.tax_k:
            m.errors.append(f'기간별세율: {s} 기준일 번호 {k + 1} 행 중복')
        m.tax_k[(s, k)] = x


def tax_at(m, s, k, key):
    """기준일 k(0 부터, -1 = 첫 기간 전)에 쓰는 기간별 세율. 그 기준일까지 입력한 마지막 행, 없으면 None."""
    out = None
    for j in range(-1, k + 1):
        v = (m.tax_k.get((s, j)) or {}).get(key)
        if v is not None:
            out = v
    return out


def _parent_equity(m, raw):
    """00_연결구조 지배기업자본변동 시트: 지배기업 자본 항목 사이 대체. m.peq[k] = [dict(kind, dec, inc, amt, memo)]."""
    m.peq = [[] for _ in range(m.K)]
    for i, r in enumerate(raw.get(PEQ_SHEET) or [], 2):
        k = int(n_(r[0])) - 1
        dec, inc, v = s_(r[2]), s_(r[3]), n_(r[4])
        if not 0 <= k < m.K:
            m.errors.append(f'지배기업자본변동: {i}행 기준일 번호 {s_(r[0])} 확인')
            continue
        bad = [a or '(공란)' for a in (dec, inc) if a not in m.acc or m.acc[a]['type'] not in EQUITY or a == m.A['NCI']]
        if bad:
            m.errors.append(f'지배기업자본변동: {i}행 계정 {", ".join(bad)} 이 지배기업 자본 계정이 아님')
            continue
        if v <= 0 or dec == inc:
            m.errors.append(f'지배기업자본변동: {i}행 금액은 양수이고 두 계정이 달라야 함')
            continue
        m.peq[k].append(dict(kind=s_(r[1]) or '기타', dec=dec, inc=inc, amt=v, memo=s_(r[5])))


def _gw_impairment(m, raw):
    """03_PPA 영업권손상 시트(U11): 기준일별 영업권 손상차손 입력(손상검사 계산은 범위 밖). m.gw_imp {(종속, k): dict(amt, acct)}.

    금액은 기능통화, 회계연도 시작부터 그 기준일까지 누계(기준일마다 개시 상태에서 다시 계산하므로). 음수(환입)는 V01."""
    m.gw_imp = {}
    m.gw_imp0 = {}        # 첫 기간 전 손상 누계(기준일 번호 0). 이월 자료 없이 재구성할 때 개시분개
    for r in raw.get('영업권손상', []):
        code = s_(r[0])
        k = int(n_(r[1])) - 1
        v = n_(r[2])
        acct = s_(r[3]) or GW_IMP_ACCT
        if code not in m.subs:
            m.errors.append(f'영업권손상: 회사코드 {code} 가 회사 시트의 종속기업이 아님')
            continue
        if s_(r[1]) == '0' or (r[1] not in (None, '') and n_(r[1]) == 0):
            if v < 0:
                m.errors.append(f'영업권손상: {code} 첫 기간 전 손상 누계 {v:,.0f} 은 0 이상')
            elif v:
                m.gw_imp0[code] = m.gw_imp0.get(code, 0) + v
            continue
        if not 0 <= k < m.K:
            m.errors.append(f'영업권손상: {code} 기준일 번호 {s_(r[1])} 범위 밖')
            continue
        if v < 0:
            m.errors.append(f'영업권손상: {code} 기준일{k + 1} 금액 {v:,.0f} 은 손상차손 환입. 영업권 손상차손은 환입하지 않음')
            continue
        if not v:
            continue
        if (code, k) in m.gw_imp:
            m.errors.append(f'영업권손상: {code} 기준일{k + 1} 행 중복')
            continue
        if acct not in m.acc:
            m.ensure(acct, '비용', acct, role='손상차손')
        elif m.acc[acct]['type'] != '비용':
            m.errors.append(f'영업권손상: 손상차손 계정 {acct} 의 계정유형이 비용이 아님')
            continue
        m.gw_imp[(code, k)] = dict(amt=v, acct=acct)


def rate(m, code, k, kind):
    c = m.co[code]
    if not c['foreign']:
        return 1.0
    return _rate_lookup(m.rates, c['ccy'], k, kind, code) or 1.0


Model.rate = rate
