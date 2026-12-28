# -*- coding: utf-8 -*-
"""지배력을 유지하는 소유지분 변동(지분변동 이벤트): 추가취득, 일부처분, 종속기업 유상증자·감자·자기주식 거래.

입력
  00_연결구조 지분변동 시트(또는 07_지분변동.xlsx 의 지분변동 시트) 이벤트 한 행 (HEAD)
  회사 시트 지배기업 지분율 = 지배력 획득(취득일) 지분율. 이후 지분율은 이벤트 행의 지분율 전후로만 바뀐다.
  이전 연도 이벤트도 지분변동 시트에 남긴다(지분율 사슬 확인 V26). 계산은 연결이월 JSON 이 이어받는다.

처리 (금액 부호: 차변 +)
  - 자본거래다. 종속기업 자산·부채(영업권 포함)는 그대로 두고 지배·비지배 장부금액만 조정, 차액은 자본(지배 귀속)
  - 비지배지분 조정 dNCI = n′ x (NA_e + K) - n x NA_e. NA_e = 이벤트 직전 연결상 순자산(공정가치 차액 순액 포함,
    상향 미실현 순액 차감, 영업권 제외), K = 종속기업 자본 변동(증자 +, 감자·자기주식 취득 -)
  - 지배기업 투자주식 변동(Δinv)과 지배기업 장부 처분손익(G = 지배 수취 현금 + Δinv)은 연결에서 제거
  - 기타포괄손익누계(종속기업 OCI 계정, 해외사업환산차이, 공정가치 차액 환산차이)는 지배 몫을 새 지분율로 맞추고
    상대계정은 비지배지분(OCI 재귀속, 자본변동표에서는 지분변동 줄. 기타포괄손익 아님)
  - 차액은 정책 자본거래 계정(consol_policy.eqtx_accounts). 일반기업회계기준은 연결자본잉여금, 차감할 때 지분거래로 쌓인
    연결자본잉여금이 부족하면 연결자본조정(연결실체 전체 누계를 이벤트 일자 순서로 차감)
  - 일반기업회계기준 일부처분(정책 goodwill_on_partial_disposal): 기본 nci_transfer 는 영업권을 그대로 두고 지배기업 몫 영업권 x d/p 를
    비지배지분으로 대체한다(제4장 문단 실4.33 처분 장부금액, 적용사례6 분개). 이후 영업권 상각은 비지배 영업권 비율만큼 비지배지분 귀속.
    선택값 pro_rata 는 영업권 d/p 제거. 영업권 상각은 이벤트 전후로 나눠 계산한다
  - 당기순이익·기타포괄손익 귀속은 이벤트 전후 지분율의 기간 가중 평균(n_eff) 으로 안분

이벤트일 순자산 근사 규칙(기간 중 이벤트)
  w = 이벤트일까지 손익 비율. 입력 칸이 공란이면 일할: (이벤트일 - 기간 시작일) 일수 / 기간 일수.
  기간 시작일 = 회계연도 시작일(당기 취득이면 취득일). 이벤트일 당일 손익부터 새 지분율.
  NA_e = 기초 연결상 순자산 + w x (기간 포괄손익 변동: 기말 - 기초 - 당기 자본 변동 + 배당) + 앞선 이벤트 자본 변동.
  배당은 이벤트 뒤로 본다(배당 시트에 일자 없음). OCI 재귀속 금액도 기초와 기말 누계를 w 로 보간한다.
  해외종속기업 자본 변동은 이벤트일 환율(공란 = 기간 평균환율)로 환산한다.

현금흐름(consol_cf.build_cf 가 cf_adjust 호출)
  - 추가취득·일부처분 현금: 지배기업 CF 의 연결태그 지분거래 줄(투자활동)을 재무활동 줄로 옮긴다
  - 종속기업 증자·감자 중 지배기업 납입·환급분: 지배기업 지분거래 줄과 종속기업 지분거래 줄에서 함께 제거(내부 현금흐름).
    외부 주주 납입·환급분만 종속기업 재무활동으로 남는다
  - 비현금 대가: 현금흐름표에서 빼고 REVIEW(비현금거래 주석 검토)

단계취득(U14, step_acquisition): 유형 단계취득 행(이벤트일 = 회사 시트 취득일)과 단계취득 칸(STEP_COL 부터). 투자자본상계가 투자주식을
  이전 보유지분 공정가치 + 추가 대가로 제거하고, 이 모듈이 지배기업 장부 투자주식과의 차이를 연결에만 있던 지분법 누계, 재측정 차손익,
  이전 보유지분 기타포괄손익(직접 처분 시 방법)으로 나눈다. 지분율 사슬(V26)에는 넣지 않는다(회사 시트 지분율 = 지배력 획득일 지분율).
  단계취득 칸이 공란이거나 이벤트일이 취득일과 다른 행은 계산하지 않고 REVIEW.

지배력 상실(U08, parse_loss): 유형 지배력상실 행(이벤트일 = 처분일, 지분율 전 p, 후 r = 잔여 지분율, 지배기업 대가 = 처분대가)과
  지배력상실 칸(LOSS_COL 부터). 처분 회계처리는 consol_entries.disposal 이 회사 시트 처분 경로로 하고, 이 모듈은 입력·계정·CF 점검만 한다.

범위 밖(REVIEW, 계산하지 않음): 지분법 장부 종속기업의 이벤트.
투자 일시적차이 이연법인세의 지분거래 세효과 자본 직접 배분(KC-DTX-024)은 미반영, REVIEW.
"""
import datetime as dt

import consol_policy
from consol_common import EQUITY, PL, r0, s_, n_, to_date, fy_start

ONE = dt.timedelta(days=1)
KIND = '지분변동'
SHEET = '지분변동'
HEAD = ['회사코드(종속)', '이벤트일', '유형(추가취득/일부처분/유상증자/유상감자/자기주식취득/자기주식처분/단계취득/지배력상실/무상증자/주식배당/무상감자/결손보전/이익소각)', '지배기업 지분율(전)', '지배기업 지분율(후)',
        '지배기업 대가(표시통화: 추가취득 지급, 일부처분 수취, 증자 납입, 감자 환급)', '현금 여부(Y/N, 공란 = Y)',
        '종속기업 순자산 변동액(기능통화, 절대값. 증자·자기주식처분 증가, 감자·자기주식취득 감소)', '이벤트일 환율(해외, 공란 = 기간 평균환율)',
        '이벤트일까지 손익 비율(0~1, 공란 = 일할)', '지배기업 장부 투자주식 변동액(표시통화, 증가 +, 공란 = 자동)',
        '지배기업 장부 처분손익 계정(처분손익이 있을 때)', '비고',
        # 단계취득 행만 쓰는 칸 (STEP_COL 부터)
        '단계취득: 이전 보유지분 분류(관계기업/FVOCI/FVPL)', '단계취득: 이전 보유지분 취득일 공정가치(표시통화)',
        '단계취득: 이전 보유지분 지배기업 장부금액(표시통화, 공란 = 투자주식 취득대가 - 지배기업 대가)',
        '단계취득: 관계기업 기초 누적 지분법 조정(연결 이익잉여금, 지배기업 장부 밖)',
        '단계취득: 관계기업 당기 지분법손익(취득일 전, 지배기업 장부 밖, 이익 +)',
        '단계취득: 관계기업 당기 수취배당(취득일 전, 지배기업 장부 배당금수익)',
        '단계취득: 이전 보유지분 기타포괄손익 계정', '단계취득: 이전 보유지분 기타포괄손익 기초 누계(이익 +)',
        '단계취득: 이전 보유지분 기타포괄손익 당기 변동(취득일 전, 이익 +)',
        '단계취득: 기타포괄손익 처리(재분류/이익잉여금대체/유지, 공란 = 직접 처분 시 기본)',
        '단계취득: 재측정손익 계정(공란 = 단계취득재측정손익)', '단계취득: 지분법손익 계정(공란 = 지분법손익)',
        '단계취득: 배당금수익 계정(공란 = 배당금수익)',
        # 지배력상실 행만 쓰는 칸 (LOSS_COL 부터)
        '지배력상실: 잔여지분 분류(관계기업/공동기업/FVOCI/FVPL, 잔여 지분율 0 이면 공란)',
        '지배력상실: 잔여지분 상실일 공정가치(표시통화, K-IFRS 필수)',
        '지배력상실: 상실일 순자산 근거(손익입력/일할/입력비율/근접재무상태표, 공란 = 손익입력)',
        '지배력상실: 잔여지분 연결 계정(공란 = 분류별 기본)',
        '지배력상실: 지배기업 장부 잔여지분 계정(공란 = 투자주식 계정)',
        '지배력상실: 지배기업 장부 잔여지분 장부금액(표시통화, 공란 = 자동)',
        # 일부처분·지배력상실 행: 같은 처분손익 계정을 여러 건이 함께 쓸 때 건별 금액(GAIN_COL)
        '지배기업 장부 처분손익 금액(일부처분·지배력상실 건별, 이익 +, 공란 = 자동)',
        # 유상증자 행: 지분율이 바뀌는 증자의 발행비 분할(ICOST_COL)
        '유상증자: 종속기업 신주발행비 총액(표시통화, 지분율이 바뀌는 증자는 필수. 공란이면 발행비를 연결 비용으로 바꾸지 않고 REVIEW)',
        # 단계취득 행: 지배기업 별도재무제표가 이전 보유지분을 원가(누적원가)로 바꾸며 인식한 손익(SEP_COL)
        '단계취득: 지배기업 장부 이전 보유지분 대체손익(별도재무제표가 금융자산을 누적원가로 바꾸며 인식한 손익, 이익 +, 공란 = 없음)',
        '단계취득: 지배기업 장부 대체손익 계정(대체손익이 있으면 필수)']
STEP_COL = 13
LOSS_COL = 26
GAIN_COL = 32
ICOST_COL = 33
SEP_COL = 34
TYPES = {'추가취득': 'BUY', '일부처분': 'SELL', '유상증자': 'ISSUE', '증자': 'ISSUE', '유상감자': 'REDUCE', '감자': 'REDUCE',
         '자기주식취득': 'TS_BUY', '자기주식처분': 'TS_SELL', '단계취득': 'STEP', '지배력상실': 'LOSS',
         '무상증자': 'NOOP', '주식배당': 'NOOP', '무상감자': 'NOOP', '결손보전': 'NOOP', '이익소각': 'NOOP'}
TYPE_NAME = dict(BUY='추가취득', SELL='일부처분', ISSUE='유상증자', REDUCE='유상감자', TS_BUY='자기주식취득', TS_SELL='자기주식처분',
                 STEP='단계취득', LOSS='지배력 상실', NOOP='무상 자본변동')
CAPITAL = ('ISSUE', 'REDUCE', 'TS_BUY', 'TS_SELL')
K_SIGN = dict(ISSUE=1, REDUCE=-1, TS_BUY=-1, TS_SELL=1)
CASH_SIGN = dict(BUY=-1, SELL=1, ISSUE=-1, REDUCE=1, TS_BUY=1, TS_SELL=-1)    # 지배기업 현금(수취 +)
CF_TAG = '지분거래'
CF_ITEM = '종속기업 지분 거래(지배력 유지)'
CF_INT_ITEM = '종속기업 자본 변동 중 지배기업 납입·환급분 제거'
EPS = 1e-9


# ------------------------------------------------------------------ 입력
def parse(raw, m):
    """지분변동 시트를 읽어 m.events {종속기업: [이벤트]} 를 만든다. 결함은 m.errors, 범위 밖 유형은 m.ev_review."""
    m.events = {}
    m.ev_noop = {}         # 무상 자본변동 행(무상증자·주식배당·무상감자·결손보전·이익소각): 계산 없음, 자본 내부 대체 판정용
    m.steps = {}
    m.ev_review = []
    for i, r in enumerate(raw.get(SHEET, []), 2):
        code = s_(r[0])
        if not code:
            continue
        where = f'지분변동 {i}행 {code}'
        if code not in m.co or code == m.parent:
            m.errors.append(f'{where}: 종속기업이 아닌 회사코드')
            continue
        c = m.co[code]
        d = to_date(r[1])
        typ = TYPES.get(s_(r[2]).replace(' ', '').replace('(지배력유지)', ''))
        if d is None:
            m.errors.append(f'{where}: 이벤트일 없음')
            continue
        if typ is None:
            m.errors.append(f'{where}: 유형 "{s_(r[2])}" 는 규약 밖(추가취득/일부처분/유상증자/유상감자/자기주식취득/자기주식처분)')
            continue
        if typ == 'STEP' and c['acq'] and d == c['acq']:
            _parse_step(m, r, i, code, c, d, where)
            continue
        if typ == 'STEP':
            m.ev_review.append((d, code, f'{code} {d.isoformat()} 단계취득: 이벤트일이 회사 시트 취득일(지배력 획득일)과 달라 범위 밖. '
                                '계산하지 않음. 단계취득 행은 이벤트일 = 취득일로 입력'))
            continue
        if typ == 'LOSS':
            continue           # 지배력상실 행은 parse_loss 가 회사 시트 처리 전에 읽었다
        p0, p1 = n_(r[3]), n_(r[4])
        ev = dict(s=code, date=d, type=typ, p0=p0, p1=p1, C=abs(n_(r[5])), cash=not s_(r[6]).upper().startswith('N'),
                  K_fc=abs(n_(r[7])) * K_SIGN.get(typ, 0), rate=(n_(r[8]) or None), w=(None if s_(r[9]) == '' else n_(r[9])),
                  dinv=(None if s_(r[10]) == '' else n_(r[10])), gain_acct=s_(r[11]), memo=s_(r[12]), row=i,
                  gain_in=(None if len(r) <= GAIN_COL or s_(r[GAIN_COL]) == '' else n_(r[GAIN_COL])),
                  icost=(None if len(r) <= ICOST_COL or s_(r[ICOST_COL]) == '' else abs(n_(r[ICOST_COL]))))
        if typ == 'NOOP':
            ev['noop_fc'] = abs(n_(r[7]))          # 무상감자·결손보전 금액(기능통화): 유상 증감자와 겹친 해의 대체 환율 가중치
        bad = []
        if not (0 < p0 <= 1 and 0 < p1 <= 1):
            bad.append('지분율 전후는 0 초과 1 이하')
        if typ == 'BUY' and not p1 > p0:
            bad.append('추가취득은 지분율(후) > 지분율(전)')
        if typ == 'SELL' and not p1 < p0:
            bad.append('일부처분은 지분율(후) < 지분율(전)')
        if typ in ('BUY', 'SELL') and n_(r[7]):
            bad.append('추가취득·일부처분은 종속기업 순자산 변동액 공란')
        if ev['gain_in'] is not None and typ != 'SELL':
            bad.append('지배기업 장부 처분손익 금액 칸은 일부처분·지배력상실 행만')
        if ev['gain_in'] is not None and ev['dinv'] is not None and abs(ev['gain_in'] - (CASH_SIGN['SELL'] * ev['C'] + ev['dinv'])) > 0.5:
            bad.append(f'지배기업 장부 처분손익 금액 {ev["gain_in"]:,.0f} 이 대가 {ev["C"]:,.0f} + 장부 투자주식 변동액 {ev["dinv"]:,.0f} 와 다름')
        if ev['icost'] is not None and typ != 'ISSUE':
            bad.append('신주발행비 총액 칸은 유상증자 행만')
        if typ in CAPITAL and not n_(r[7]):
            bad.append(f'{TYPE_NAME[typ]}은 종속기업 순자산 변동액 필수')
        if typ == 'NOOP' and abs(p1 - p0) > EPS:
            bad.append('무상 자본변동(무상증자·주식배당·무상감자)은 지분율이 바뀌지 않음')
        if ev['w'] is not None and not (0 <= ev['w'] <= 1):
            bad.append('이벤트일까지 손익 비율은 0~1')
        if c['acq'] and d < c['acq']:
            bad.append('이벤트일이 취득일 전')
        if c['disp'] and d >= c['disp']:
            bad.append('이벤트일이 처분일 이후(지배력 상실 뒤)')
        if ev['rate'] is not None and not c['foreign']:
            ev['rate'] = None
        if bad:
            m.errors.append(f'{where}: ' + '; '.join(bad))
            continue
        if typ == 'NOOP':
            m.ev_noop.setdefault(code, []).append(ev)    # 순자산·지분율 불변: 연결 영향 없음(KC-NCI-018). 재구성 판정용(equity_reclass)
            continue
        if p1 <= 0.5:
            m.ev_review.append((d, code, f'{code} {d.isoformat()} {TYPE_NAME[typ]} 후 지분율 {p1:.2%}: 지배력 유지 여부 확인'
                                '(지배력 상실이면 회사 시트 처분일로 입력)'))
        m.events.setdefault(code, []).append(ev)
    for s, evs in m.events.items():
        evs.sort(key=lambda e: (e['date'], e['row']))
        if s in getattr(m, 'eqm_basis', {}) and m.eqm_basis[s] == consol_policy.BASIS_EQUITY:
            m.ev_review.append((evs[0]['date'], s, f'{s} 지분법 장부 종속기업의 지분변동 이벤트: 지분법 장부금액 변동 처리 미검증, '
                                '지배기업 장부 투자주식 변동액 칸을 원가 기준으로 입력했는지 확인'))
        for e in evs:
            if e['gain_acct'] and e['gain_acct'] not in m.acc:
                m.ensure(e['gain_acct'], '수익', e['gain_acct'], role='종속기업처분손익')
            for k, d in enumerate(m.dates):
                if m.fy_start[k] <= e['date'] <= d and m.disposed_at.get((s, k)):
                    m.errors.append(f'지분변동 {e["row"]}행 {s}: 같은 회계기간에 처분(지배력 상실)이 있어 지배력 유지 지분변동과 함께 계산할 수 없음')
                    break
    for s, lo in (getattr(m, 'losses', None) or {}).items():
        # 지배력상실 처분 전 지분율 = 회사 시트 지분율에서 상실일 전 지분변동을 적용한 지분율(V26 사슬)
        p_chain, _ = _chain(m, s, lo['date'])
        if abs(p_chain - lo['p']) > EPS:
            m.errors.append(f'지분변동 {lo["row"]}행 {s} 지배력상실: 지분율(전) {lo["p"]:.4%} 가 지분율 사슬 {p_chain:.4%} 와 다름')


def setup(m):
    """정책이 정해진 뒤: 자본거래 차액 계정(이벤트가 있을 때), 단계취득 계정, 지배력상실 잔여지분 계정을 만든다."""
    if getattr(m, 'steps', None):
        _setup_steps(m)
    if getattr(m, 'losses', None):
        _setup_losses(m)
    if not getattr(m, 'events', None):
        return
    for a, disc in consol_policy.eqtx_accounts(m.policy):
        m.ensure(a, '자본-기타', disc)
    if any(m.co[s]['foreign'] for s in m.events):
        m.ensure(m.A['CTA'], '자본-OCI누계', '기타포괄손익누계액')


def _chain(m, s, upto):
    """회사 시트 지분율에서 시작해 upto 이전(미만) 이벤트를 차례로 적용한 지분율과 사슬 불일치 목록."""
    p = m.co[s].get('share_acq', m.co[s]['share'])
    bad = []
    for e in m.events.get(s, []):
        if e['date'] >= upto:
            break
        if abs(e['p0'] - p) > EPS:
            bad.append(dict(date=e['date'].isoformat(), row=e['row'], expected=p, input=e['p0']))
        p = e['p1']
    return p, bad


def _use(c, p):
    c['share'] = p
    c['nci'] = 1 - p
    if c.get('ev_direct'):
        c['n_dir'] = 1 - p      # 소유관계 시트가 있어도 지배기업 단독 직접 보유 종속기업은 직접 비지배율 = 1 - 지분율


# ------------------------------------------------------------------ 기간 시작
def open_shares(P):
    """기간 시작: 이벤트가 있는 종속기업의 지분율을 기초 지분율로 둔다(취득·개시 분개가 쓰는 값)."""
    m = P.m
    if not getattr(m, 'events', None):
        return
    P.ev = {}
    direct = ((getattr(m, 'st', None) or {}).get('direct')) or set()
    for s, evs in m.events.items():
        c = m.co[s]
        c.setdefault('share_acq', c['share'])
        if s in direct:
            c['ev_direct'] = True
        if s not in P.scope:
            continue
        start = c['acq'] if c['acq'] >= P.F else P.F
        p_open, bad = (c['share_acq'], []) if c['acq'] >= P.F else _chain(m, s, P.F)
        _use(c, p_open)
        cur = [e for e in evs if P.F <= e['date'] <= P.d]
        early = [e for e in evs if e['date'] < P.F]
        carry_share = None
        st_s = ((P.st or {}).get('subs') or {}).get(s)
        if st_s is not None and 'share' in st_s:
            carry_share = st_s['share']
        # 이월 자료 없이 이전 이벤트가 있으면 consol_entries.reconstruct 가 구간별로 재구성하거나(국내) 범위 밖 결함으로 막는다
        N = (P.d - start).days + 1
        for e in cur:
            e_w = e['w'] if e['w'] is not None else max(0, (e['date'] - start).days) / N
            e['_w'] = e_w
        P.ev[s] = dict(p_open=p_open, start=start, cur=cur, chain_bad=bad, carry_share=carry_share)
    P.ev_caps = []          # (일자, 종속기업, 이벤트 번호, 자본 계정 부호 금액)
    P.ev_cap_subs = {s for s, x in P.ev.items() if any(e['type'] in CAPITAL for e in x['cur'])}


def adjust_translation(P, s):
    """해외종속기업 당기 자본 변동(자본-기타)을 이벤트일 환율로 다시 환산한다(평균환율 대비 차이는 환산차이로)."""
    m = P.m
    X = (getattr(P, 'ev', None) or {}).get(s)
    c = m.co[s]
    if not X or not c['foreign']:
        return
    T = P.tr[s]
    caps = [e for e in X['cur'] if e['type'] in CAPITAL]
    if not caps:
        return
    ra = T['ra']
    ktot = sum(e['K_fc'] for e in caps)
    rw = sum(e['K_fc'] * (e['rate'] or ra) for e in caps) / ktot if ktot else ra
    O = P.info[s]['open']
    CTA = m.A['CTA']
    # 같은 해 자본 내부 대체(무상감자·결손보전 등): 자본-기타 변동 중 유상 변동으로 설명되지 않는 금액 rf 가 이익잉여금 직접 변동과 같으면
    # 양쪽을 같은 환율로 환산한다(순자산이 그대로인 대체라 환산차이가 생기지 않는다). 환율은 무상 자본변동 행의 이벤트일 환율, 없으면 평균환율
    fc, o = T['fc'], O['fc']
    caps_a = [a for a in dict.fromkeys(list(fc) + list(o)) if a in m.acc and m.acc[a]['type'] == '자본-기타']
    rf = sum(fc.get(a, 0) - o.get(a, 0) for a in caps_a) + ktot
    RE = m.A['RE']
    d_re = fc.get(RE, 0) - o.get(RE, 0) - T['div_fc']
    inner = abs(rf) >= 0.5 and abs(rf + d_re) <= 1
    nn = [e for e in (getattr(m, 'ev_noop', None) or {}).get(s, []) if P.F <= e['date'] <= P.d and e['rate']]
    wt = sum(e.get('noop_fc') or 0 for e in nn)
    rn = (sum((e.get('noop_fc') or 0) * e['rate'] for e in nn) / wt if wt else nn[0]['rate']) if nn else ra
    if abs(rw - ra) < EPS and not (inner and abs(rn - ra) >= EPS):
        return
    shift = {}
    if inner:
        big = max(caps_a, key=lambda a: (fc.get(a, 0) - o.get(a, 0)) * (1 if rf > 0 else -1))
        shift = {big: r0(rf * (rn - rw)), RE: r0(d_re * rn) - r0(d_re * ra)}
        P.info[s]['recl_fx'] = dict(fc=rf, rate=rn)
    rows = []
    for row in T['rows']:
        a, t, v, kind, r, x = row
        if t == '자본-기타' and a in T['eq_hist'] and v != O['fc'].get(a, 0):
            nx = O['hist'].get(a, 0) + r0((v - O['fc'].get(a, 0)) * rw) + shift.get(a, 0)
            dlt = nx - x
            T['krw'][a] = T['krw'].get(a, 0) + dlt
            T['eq_hist'][a] = nx
            T['cta'] -= dlt
            T['krw'][CTA] = T['krw'].get(CTA, 0) - dlt
            row = (a, t, v, '역사적(이벤트일 환율)', nx / v if v else 0, nx)
        elif a == RE and shift.get(RE) and a in T['eq_hist']:
            nx = x + shift[RE]
            T['krw'][a] = T['krw'].get(a, 0) + shift[RE]
            T['eq_hist'][a] = nx
            T['cta'] -= shift[RE]
            T['krw'][CTA] = T['krw'].get(CTA, 0) - shift[RE]
            row = (a, t, v, '역사적(이벤트일 환율)', nx / v if v else 0, nx)
        rows.append(row)
    T['rows'] = [(a, t, v, kd, r, (T['cta'] if (a == CTA and kd == '환산차이') else x)) for a, t, v, kd, r, x in rows]


def begin(P, s):
    """취득·개시 분개 직후: 기초 연결상 순자산 원천(공정가치 차액 순액)을 잡아 둔다. 이벤트 없으면 None."""
    X = (getattr(P, 'ev', None) or {}).get(s)
    if X is None:
        return None
    L = P.led[s]
    X['fvd_open'] = sum(L['fvd_book']) + sum(L['acc_book']) + L['dtl_book']
    pts = [(e['_w'], e['p1']) for e in X['cur']]
    n_eff, w_prev, p = 0.0, 0.0, X['p_open']
    for w, p1 in pts:
        n_eff += (1 - p) * (w - w_prev)
        w_prev, p = w, p1
    n_eff += (1 - p) * (1 - w_prev)
    X['p_end'] = p
    X['n_eff'] = n_eff
    X['p_eff'] = 1 - n_eff
    return X


def gw_amort_split(P, s, X, end):
    """일반기업회계기준 일부처분: 상각을 이벤트 전후로 나눈다. 정책별로 이벤트일에
      nci_transfer(기본, 제4장 적용사례6): 영업권은 그대로 두고 지배기업 몫 영업권 x d/p 를 비지배지분으로 대체(비지배 영업권 비율 갱신)
      pro_rata(선택값): 영업권 d/p 제거
    해당 정책이 아니거나 일부처분이 없으면 False(호출자가 평소대로 상각). 추가취득은 비지배 영업권이 있을 때만 나눈다."""
    from consol_entries import gw_amort
    m = P.m
    L = P.led[s]
    c = m.co[s]
    pro = consol_policy.gw_partial_pro_rata(m.policy)
    xfer = consol_policy.gw_partial_nci_transfer(m.policy)
    if xfer and c['foreign']:
        # 해외 종속기업 영업권의 비지배 몫 환산은 미구현: 처분비율 제거로 계산하고 검토
        pro, xfer = True, False
        P.checks.append((f'{s} 일부처분 영업권: 해외 종속기업은 비지배 영업권 대체(nci_transfer) 미구현, 처분비율 제거로 계산', 0, 'REVIEW'))
    if not (pro or xfer):
        return False
    cur = [e for e in X['cur'] if e['type'] == 'SELL' or (xfer and e['type'] == 'BUY' and L.get('gw_nci', 0) > 0)]
    if not cur:
        return False
    start = None
    for e in cur:
        if e['date'] > (c['acq'] if c['acq'] >= P.F else P.F):
            gw_amort(P, s, e['date'] - ONE, start=start)
            start = e['date']
        if pro:
            q = (e['p0'] - e['p1']) / e['p0']
            e['_gw_rm'], e['_gw_cta'] = _gw_remove(P, s, q)
        else:
            e['_gw_nci'] = _gw_nci_shift(P, s, e)
    gw_amort(P, s, end, start=start)
    return True


def _gw_nci_shift(P, s, e):
    """nci_transfer: 영업권 장부금액 중 비지배 몫 변동액(비지배 증가 +). 일부처분은 지배기업 몫 x d/p 를 비지배로,
    추가취득은 비지배 몫 x (취득 지분율 / 취득 전 비지배율) 를 지배기업으로 되돌린다. L['gw_nci'] 는 비지배 영업권 비율."""
    L = P.led[s]
    book = L['gw_book']
    g = L.get('gw_nci', 0.0)
    if not book:
        return 0
    if e['type'] == 'SELL':
        q = (e['p0'] - e['p1']) / e['p0']
        amt = r0((1 - g) * book * q)
        L['gw_nci'] = g + (1 - g) * q
    else:
        q = (e['p1'] - e['p0']) / (1 - e['p0'])
        amt = -r0(g * book * q)
        L['gw_nci'] = g * (1 - q)
        P.checks.append((f'{s} {e["date"].isoformat()} 추가취득: 비지배 영업권 {-amt:,.0f} 을 지배기업 몫으로 되돌림(취득 지분 비율). '
                         '일반기업회계기준 제4장 문단 실4.31 은 순자산 추가 지분액만 정하므로 검토', -amt, 'REVIEW'))
    return amt


def _gw_remove(P, s, q):
    """영업권 장부금액과 보조원장을 (1 - q) 로 줄인다. 반환 (제거 원화, 제거분 환산차이 누계)."""
    m = P.m
    c = m.co[s]
    L = P.led[s]
    if not L['gw_book'] or L['gw_fc'] <= 0:
        return 0, 0
    book = L['gw_book']
    amort = 'gw_am_m' in L
    hist_before = None
    if c['foreign']:
        ents = sum(e['amt'] for e in P.E if e['blk'] == s and e['acct'] == m.A['GW'] and e['kind'] in ('영업권상각', '수기조정'))
        hist_before = r0(L['gw_fc'] * c['acq_rate']) + (ents if amort else 0) + L.get('gw_hist_adj', 0)
    for key in ('gw_fc', 'gw_am_fc', 'gw_imp_fc'):
        if key in L:
            L[key] *= (1 - q)
    if c['foreign']:
        rm = r0(q * book)
        cta = r0(q * (book - hist_before))
        L['gw_hist_adj'] = (1 - q) * hist_before - r0(L['gw_fc'] * c['acq_rate']) - (ents if amort else 0)
    else:
        after = (r0(L['gw_fc']) - r0(L.get('gw_am_fc', 0)) - r0(L.get('gw_imp_fc', 0))) if amort else r0((1 - q) * book)
        rm = book - after
        cta = 0
    L['gw_book'] = book - rm
    return rm, cta


# ------------------------------------------------------------------ 이벤트 분개
def _oci_parts(P, s, X):
    """OCI 누계 구성요소별 (계정, 기초 사후 누계, 기말 사후 누계). 부호: 대변 -(이익). 100% 기준, 영업권 환산차이 제외."""
    m = P.m
    c = m.co[s]
    T = P.tr[s]
    O = P.info[s]['open']
    acq_in = c['acq'] >= P.F
    acq_h = {a: r0(v * c['acq_rate']) for a, v in m.acq_eq[s].items()}
    out = []
    accts = [a for a in list(T['eq_hist']) + list(O['hist']) if m.acc.get(a, {}).get('type') == '자본-OCI누계' and a != m.A['CTA']]
    for a in dict.fromkeys(accts):
        o = (acq_h.get(a, 0) if acq_in else O['hist'].get(a, 0)) - acq_h.get(a, 0)
        e = T['eq_hist'].get(a, 0) - acq_h.get(a, 0)
        out.append((a, o, e))
    if c['foreign']:
        cta_o = 0 if acq_in else T['cta_open']
        cta_e = T['cta']
        f_end = -_fvd_cta(P, s)
        net = -sum(e['amt'] for e in P.E if e['blk'] == s and e['sec'] == '당기' and e['kind'] == '환산'
                   and ((e['acct'] == m.A['CTA'] and e.get('oci') == 'FVD') or e['acct'] == m.A['NCI']))
        f_open = 0 if acq_in else f_end + net
        out.append((m.A['CTA'], cta_o + f_open, cta_e + f_end))
    return out


def _fvd_cta(P, s):
    """공정가치 차액(순액) 환산차이 누계(100%, 차변 + = 원화 증가). consol_fs.cta_expected 와 같은 식."""
    m = P.m
    c = m.co[s]
    L = P.led[s]
    fvd_now = sum(L['fvd_book']) + sum(L['acc_book']) + L['dtl_book']
    fvd_hist = sum(r0(it['fvd'] * c['acq_rate']) for it in m.ppa[s])
    fvd_hist -= r0(sum(it['fvd'] * it['tax'] for it in m.ppa[s]) * c['acq_rate'])
    accum = [it['accum'] for it in m.ppa[s]]
    amort_hist = sum(-e['amt'] for e in P.E if e['blk'] == s and e['kind'] == 'PPA상각' and e['acct'] in accum)
    tax_hist = sum(e['amt'] for e in P.E if e['blk'] == s and e['kind'] == 'PPA상각' and e['acct'] == m.A['DTL'])
    return fvd_now - (fvd_hist - amort_hist + tax_hist)


def post(P, s, X):
    """이벤트 분개(equity_transaction: 추가취득·일부처분, sub_capital_change: 증자·감자·자기주식). 자본 계정 줄은 finalize 가 단다."""
    m = P.m
    c = m.co[s]
    T = P.tr[s]
    L = P.led[s]
    O = P.info[s]['open']
    acq_in = c['acq'] >= P.F
    na_end = sum(v for a, v in T['krw'].items() if (m.acc[a]['type'] if a in m.acc else '자산') in ('자산', '부채'))
    fvd_end = sum(L['fvd_book']) + sum(L['acc_book']) + L['dtl_book']
    up_end = P.up_bal.get(s, 0)
    up_open = up_end + P.adj.get(s, 0)
    if acq_in:
        na_open = -sum(r0(v * c['acq_rate']) for v in m.acq_eq[s].values())
    else:
        na_open = -(sum(O['hist'].values()) + O['cta'])
    nax_end = na_end + fvd_end - up_end
    nax_open = na_open + X['fvd_open'] - (0 if acq_in else up_open)
    ra = T['ra']
    caps = [e for e in X['cur'] if e['type'] in CAPITAL]
    for e in X['cur']:
        e['_K'] = r0(e['K_fc'] * (e['rate'] or ra)) if e['type'] in CAPITAL else 0
    # 종속기업 자본-기타 계정 당기 변동(원화): 자본 변동 이벤트의 제거 대상
    cap_chg = {a: v - (0 if acq_in else O['hist'].get(a, 0)) for a, v in T['eq_hist'].items()
               if m.acc[a]['type'] == '자본-기타' and v - (0 if acq_in else O['hist'].get(a, 0))}
    if acq_in:
        acq_h = {a: r0(v * c['acq_rate']) for a, v in m.acq_eq[s].items()}
        cap_chg = {a: T['eq_hist'][a] - acq_h.get(a, 0) for a in T['eq_hist']
                   if m.acc[a]['type'] == '자본-기타' and T['eq_hist'][a] - acq_h.get(a, 0)}
    k_tot = sum(e['_K'] for e in caps)
    recl = P.info[s].get('recl', 0)       # 같은 기간 자본 내부 대체(결손보전 등, consol_entries.equity_reclass)로 이익잉여금과 주고받은 금액
    if caps:
        got = -sum(cap_chg.values()) + recl
        if abs(got - k_tot) > max(m.tol, 1) + len(cap_chg):
            m.errors.append(f'{s} 기준일{P.k + 1}: 지분변동 자본 변동 합계 {k_tot:,.0f} 과 종속기업 자본-기타 계정 당기 변동 {got:,.0f} 불일치')
    D = T['div_krw']
    flow = nax_end - nax_open - k_tot + D
    parts = _oci_parts(P, s, X)
    tag = P.fy
    memo0 = f'{c["name"]} 지분변동'
    p = X['p_open']
    cum_k = 0
    rows = []
    last_cap = caps[-1] if caps else None
    inv_book = c['cons'] + L.get('ev_inv', 0)
    for i, e in enumerate(X['cur']):
        w = e['_w']
        p0, p1 = e['p0'], e['p1']
        n0, n1 = 1 - p0, 1 - p1
        # 배당일 칸이 이벤트일 전이면 그 배당은 이벤트일 순자산에서 뺀다(공란은 종전대로 이벤트 뒤 배당)
        na_e = nax_open + w * flow + cum_k - div_before(P, s, e['date'])
        K = e['_K']
        d_nci = r0(n1 * (na_e + K) - n0 * na_e)
        cash_p = CASH_SIGN[e['type']] * e['C']
        auto = None
        if e['dinv'] is not None:
            dinv = e['dinv']
        elif e['type'] == 'SELL' and e.get('gain_in') is not None:
            dinv = r0(e['gain_in'] - cash_p)        # 건별 장부 처분손익 입력: 장부 투자주식 변동 = 처분손익 - 수취 대가
        elif e['type'] == 'SELL':
            dinv = -r0(inv_book * (p0 - p1) / p0)
            auto = f'장부 투자주식 {inv_book:,.0f} x 처분비율 {(p0 - p1) / p0:.6f} = {inv_book * (p0 - p1) / p0:,.2f} 원 단위 사사오입'
        else:
            dinv = -cash_p
        gain = r0(cash_p + dinv)
        memo = f'{memo0} {TYPE_NAME[e["type"]]}({e["date"].isoformat()}) 지분율 {p0:.2%}에서 {p1:.2%}로'
        lines = []
        if e is last_cap:
            for a, v in cap_chg.items():
                lines.append((a, -v, '종속기업 자본 변동 제거', {}))
            if recl:
                lines.append((m.A['RE'], recl, '자본 내부 대체(결손보전 등) 이익잉여금 몫 제거, 연결 영향 없음', {}))
        if dinv:
            lines.append((c['inv_acct'], -r0(dinv), '지배기업 장부 투자주식 변동 제거', {}))
        if gain:
            if not e['gain_acct']:
                m.errors.append(f'지분변동 {e["row"]}행 {s}: 지배기업 장부 처분손익 {gain:,.0f} 이 있는데 처분손익 계정 공란')
            else:
                lines.append((e['gain_acct'], gain, '지배기업 장부 처분손익 제거(연결은 자본거래)', dict(cf=e['gain_acct'])))
        oci_rows = []
        for a, o, en in parts:
            val = r0((p1 - p0) * (o + w * (en - o)))
            if val:
                oci_rows.append((a, val))
        r_tot = sum(v for _, v in oci_rows)
        lines.append((m.A['NCI'], -d_nci + r_tot, f'비지배지분 조정 = {n1:.2%} x (NA_e {na_e:,.0f} + 자본변동 {K:,.0f}) - {n0:.2%} x NA_e',
                      dict(nci='EQTX')))
        for a, v in oci_rows:
            lines.append((a, v, '기타포괄손익누계 지배 몫 재귀속(상대계정 비지배지분)', dict(oci='EQTX')))
        if r_tot:
            lines.append((m.A['NCI'], -r_tot, '기타포괄손익누계 재귀속', dict(nci='EQTX')))
        if e.get('_gw_nci'):
            lines.append((m.A['NCI'], -e['_gw_nci'], ('처분 지분 몫 영업권 비지배지분 대체' if e['_gw_nci'] > 0
                                                      else '비지배 영업권 지배기업 몫으로 환원') + f'(비지배 영업권 비율 {L["gw_nci"]:.4f})',
                          dict(nci='EQTX')))
        if e.get('_gw_rm'):
            lines.append((m.A['GW'], -e['_gw_rm'], f'영업권 처분비율 {(p0 - p1) / p0:.4f} 제거', {}))
            if e.get('_gw_cta'):
                lines.append((m.A['CTA'], e['_gw_cta'], '제거 영업권 환산차이 누계', dict(oci='EQTX')))
        ic = _issue_cost(P, s, e, K, cash_p, n1)
        lines += ic
        for a, v, sub, kw in lines:
            P.add(s, '당기', KIND, memo, a, v, sub, tag=tag, **kw)
        plug = -sum(v for _, v, _, _ in lines)
        P.ev_caps.append((e['date'], s, e['row'], plug, memo))
        rows.append(dict(date=e['date'].isoformat(), type=TYPE_NAME[e['type']], p0=p0, p1=p1, w=w, na_e=round(na_e), K=K,
                         d_nci=d_nci, cash_p=cash_p, cash=e['cash'], dinv=dinv, gain=gain, oci=dict(oci_rows),
                         gw_rm=e.get('_gw_rm', 0), gw_nci=e.get('_gw_nci', 0), cap=plug, row=e['row'])
                    | ({'dinv_auto': auto} if auto else {}))
        if dinv:
            L['ev_inv'] = L.get('ev_inv', 0) + dinv
            inv_book += dinv
        cum_k += K
        p = p1
    _use(c, p)
    if c['ob'] and X['cur']:
        P.checks.append((f'{s} 지분변동과 투자 일시적차이 이연법인세: 기말 지분율로 다시 계산해 법인세비용으로 반영. 지분거래 세효과의 자본 직접 배분'
                         '(KC-DTX-024)과 투자 세무기준액 변동(회사 시트)은 미반영, 검토', 0, 'REVIEW'))
    for e in X['cur']:
        if not e['cash'] and e['C']:
            P.checks.append((f'{s} {e["date"].isoformat()} {TYPE_NAME[e["type"]]} 비현금 대가 {e["C"]:,.0f}: 현금흐름표에서 제외, 비현금거래 주석 검토',
                             e['C'], 'REVIEW'))
    X['rows'] = rows
    X['nax'] = dict(open=nax_open, end=nax_end, flow=flow, na_open=na_open, fvd_open=X['fvd_open'], up_open=up_open)


ISSUE_COST_ACCT = '종속기업 신주발행비'
ISSUE_COST_DISC = '판매비와관리비'


def _issue_cost(P, s, e, K, cash_p, n1):
    """유상증자의 신주발행비(KC-NCI-019). 지배기업 납입액 C, 종속기업 순자산 증가 K(발행비 차감 후), 지분율 p.
    지분율 불변: 발행 총액 = C / p, 발행비 = C / p - K. 지배기업 납입분 해당 발행비 E = p x 발행비 = C - p x K.
    지분율 변동: 발행비 총액 X(입력 칸)로 발행 총액 = K + X, 지배기업 납입분 해당 발행비 E = X x C / (K + X)
      (지배기업 단독 증자면 E = X). 칸이 공란이면 분할하지 않고 REVIEW.
    E 는 연결실체 내부 자금거래 비용이라 연결 당기손익(분개가 없으면 자본거래 차액에 남는 금액과 같다). 비지배 납입분 해당 발행비는 종속기업
    자본 차감(순자산)으로 둔다. 귀속은 발행 직전 지분율대로: 비지배 몫 n0 x E 를 순이익 귀속에서 빼고 같은 금액을 지분변동(자본)으로 돌려
    비지배 장부금액은 증자 후 n1 x 순자산을 유지(지분율 불변이면 n0 = n1)."""
    m = P.m
    if e['type'] != 'ISSUE' or e['p1'] <= 0 or not e['C']:
        return []
    paid = -cash_p if cash_p else 0
    X = e.get('icost')
    changed = abs(e['p0'] - e['p1']) > EPS
    if changed:
        if X is None:
            P.checks.append((f'{s} {e["date"].isoformat()} 지분율이 바뀌는 유상증자({e["p0"]:.2%}에서 {e["p1"]:.2%}로): 신주발행비 총액 칸 공란이라 '
                             '발행비 중 지배기업 납입분을 연결 비용으로 바꾸지 않음(자본거래 차액에 남음). 발행비가 있으면 지분변동 시트 신주발행비 총액 입력'
                             '(KC-NCI-019)', 0, 'REVIEW'))
            return []
        if K + X <= 0:
            return []
        E = r0(X * paid / (K + X))
    else:
        E = r0(paid - e['p1'] * K)
        if X is not None and K + X > 0 and abs(E - X * paid / (K + X)) > max(m.tol, 1):
            P.checks.append((f'{s} {e["date"].isoformat()} 유상증자: 신주발행비 총액 {X:,.0f} 기준 지배기업 납입분 {X * paid / (K + X):,.0f} 이 '
                             f'납입액 - 지분율 x 순자산 증가 {E:,.0f} 과 다름(입력 확인)', E, 'REVIEW'))
    if E <= max(m.tol, 0.5):
        if E < -max(m.tol, 1):
            P.checks.append((f'{s} {e["date"].isoformat()} 유상증자: 지배기업 납입액 {paid:,.0f} 이 지분율 x 순자산 증가 {e["p1"] * K:,.0f} 보다 작음'
                             '(신주발행비 아님, 입력 확인)', E, 'REVIEW'))
        return []
    m.ensure(ISSUE_COST_ACCT, '비용', ISSUE_COST_DISC)
    how = (f'발행비 {X:,.0f} x 납입 {paid:,.0f} / 발행 총액 {K + X:,.0f}' if changed
           else f'납입 {paid:,.0f} - 지분율 x 순자산 증가 {K:,.0f}')
    out = [(ISSUE_COST_ACCT, E, ('지분율 변동' if changed else '지분율 불변') + f' 증자 신주발행비 중 지배기업 납입분 = {how}',
            dict(cf=ISSUE_COST_ACCT))]
    y = r0((1 - e['p0']) * E)
    if y:
        out.append((m.A['NCI'], y, '신주발행비 비용 중 비지배 귀속(순이익)', dict(nci='NI')))
        out.append((m.A['RE'], -y, '신주발행비 비용 중 비지배 귀속(순이익)', {}))
        out.append((m.A['NCI'], -y, '신주발행비 비지배 귀속분 지분변동 대체(비지배 장부금액 유지)', dict(nci='EQTX')))
        P.info[s]['issue_cost_nci'] = P.info[s].get('issue_cost_nci', 0) + y
    P.checks.append((f'{s} {e["date"].isoformat()} ' + ('지분율 변동' if changed else '지분율 불변') + f' 유상증자 신주발행비 {E:,.0f}: 연결 당기손익(KC-NCI-019). 발행비 지급 현금은 '
                     '종속기업 재무활동에 남김(현금흐름 분류 검토)', E, 'REVIEW'))
    return out


def finalize(P):
    """자본거래 차액 줄: 이벤트 일자 순으로 정책 계정에 단다. 일반기업회계기준은 연결자본잉여금, 차감 부족분 연결자본조정."""
    m = P.m
    if not getattr(m, 'events', None):
        return
    accts = consol_policy.eqtx_accounts(m.policy)
    names = [a for a, _ in accts]
    prev = ((P.st or {}).get('eqtx') or {}).get('close') or getattr(P, 'recon_eqtx', None) or {}   # 재구성 개시: 첫 기간 전 이벤트 차액 누계
    open_ = {a: prev.get(a, 0) for a in names}
    bal = dict(open_)
    evs = []
    for d, s, row, plug, memo in sorted(getattr(P, 'ev_caps', []), key=lambda x: (x[0], x[1], x[2])):
        amt = -plug                 # 지배 자본 증가 +
        split = {}
        if len(names) == 1 or amt >= 0:
            split[names[0]] = amt
        else:
            use = min(-amt, max(bal[names[0]], 0))
            if use:
                split[names[0]] = -use
            if -amt - use:
                split[names[1]] = -(-amt - use)
        for a, v in split.items():
            bal[a] += v
            P.add(s, '당기', KIND, memo, a, -v, '자본거래 차액(지배 귀속)' if a == names[0] else '연결자본잉여금 부족분', tag=P.fy, eqtx='CAP')
        evs.append(dict(date=d.isoformat(), s=s, row=row, amount=amt, split=split))
    P.eqtx = dict(accts=dict(accts), open=open_, events=evs, close=bal)


def share_at(m, s, t, default):
    """종속기업 s 의 일자 t 지배기업 지분율(지분변동 사슬). 이벤트일 당일부터 새 지분율. 사슬 밖이면 default."""
    evs = sorted((e for e in (getattr(m, 'events', None) or {}).get(s, []) if e['type'] != 'NOOP'), key=lambda e: e['date'])
    if not evs:
        return default
    before = [e for e in evs if e['date'] <= t]
    return before[-1]['p1'] if before else evs[0]['p0']


def div_before(P, s, t):
    """기간 배당 중 배당일 입력이 있고 t 전인 보통주 배당 합(표시통화)."""
    return sum(d['total'] for d in P.m.div[P.k] if d['payer'] == s and not d.get('cls') and d.get('date') and d['date'] < t)


def info(P, s):
    """결과 JSON 용 종속기업 지분변동 내역(V26, V07, V08). 이벤트가 있는 종속기업만."""
    X = (getattr(P, 'ev', None) or {}).get(s)
    if X is None:
        return None
    m = P.m
    _, bad_all = _chain(m, s, dt.date.max)
    return dict(p_open=X['p_open'], p_end=X.get('p_end', X['p_open']), n_eff=X.get('n_eff', 1 - X['p_open']),
                carry_share=X['carry_share'], share_acq=m.co[s].get('share_acq', m.co[s]['share']),
                chain_bad=bad_all, events=X.get('rows', []), nax=X.get('nax'),
                chain=[dict(date=e['date'].isoformat(), p0=e['p0'], p1=e['p1']) for e in m.events[s] if e['date'] <= P.d])


def period_reviews(P):
    for d, s, msg in getattr(P.m, 'ev_review', []):
        if P.F <= d <= P.d:
            P.checks.append((msg, 0, 'REVIEW'))


# ------------------------------------------------------------------ 현금흐름
def cf_adjust(m, P, col, order, find, key_of, put, scope, elim, notes):
    """지배력 유지 지분거래 현금: 지배기업 지분거래 줄을 재무활동으로 옮기고, 종속기업 자본 변동 중 지배기업 납입·환급분은 내부거래로 제거."""
    X = getattr(P, 'ev', None)
    if not X:
        return None
    out = dict(fin=0, internal=0, items=[], fin_item=CF_ITEM)
    fxe = {}
    for s, x in X.items():
        cur = [e for e in x['cur']]
        if not cur:
            continue
        ext = sum(CASH_SIGN[e['type']] * e['C'] for e in cur if e['cash'] and e['type'] in ('BUY', 'SELL'))
        intl = sum(CASH_SIGN[e['type']] * e['C'] for e in cur if e['cash'] and e['type'] in CAPITAL)
        tagged = []
        for kk in order:
            for code, v in col[kk].items():
                if code == m.parent and any(i['tag'] == CF_TAG and i['item'] == kk[2] and i['target'] in ('', s) for i in m.cf[m.parent][P.k]):
                    tagged.append((kk, v))
        sub_tag = [kk for kk in order if s in col[kk] and any(i['tag'] == CF_TAG and i['item'] == kk[2] for i in m.cf[s][P.k])]
        tot = sum(v for _, v in tagged)
        if not tagged:
            if ext or intl:
                notes.append(('REVIEW', f'CF: {s} 지분변동 현금 {ext + intl:,.0f} 의 지배기업 항목(연결태그 지분거래) 없음, 재무활동 재분류·내부 제거 못함'))
            continue
        if abs(tot - (ext + intl)) > max(m.tol, 1):
            notes.append(('REVIEW', f'CF: {s} 지배기업 지분거래 줄 합계 {tot:,.0f} 과 지분변동 현금(이벤트) {ext + intl:,.0f} 이 다름, 줄 합계로 처리'))
        for kk, v in tagged:
            put(scope, kk, -v)
            out['items'].append(kk[2])
        fin = tot - intl
        if fin:
            put(scope, key_of('재무', CF_TAG, CF_ITEM), fin)
            out['fin'] += fin
        if intl:
            kk = sub_tag[0] if sub_tag else key_of('재무', '내부거래', CF_INT_ITEM)
            if not sub_tag:
                notes.append(('REVIEW', f'CF: {s} 자본 변동 현금 항목(종속기업 연결태그 지분거래) 없음, 지배기업 납입·환급분 제거를 새 줄로 처리'))
            put(elim, kk, intl)
            out['internal'] += intl
            c = m.co[s]
            kt = sum(e['K_fc'] for e in cur if e['cash'] and e['type'] in CAPITAL)
            if sub_tag and c['foreign'] and kt:
                # 해외 종속기업 증자·감자 현금은 거래일 환율로 환산(K-IFRS 제1007호 문단 25, 26). 회사 줄은 평균환율이라 차이를 같은 줄에서 바로잡고
                # 환율변동효과를 같은 금액 반대로 둔다
                ra = P.tr[s]['ra']
                rw = sum(e['K_fc'] * (e['rate'] or ra) for e in cur if e['cash'] and e['type'] in CAPITAL) / kt
                fc = sum(i['amt'] for i in m.cf[s][P.k] if i['tag'] == CF_TAG)
                dlt = r0(fc * rw) - sum(col[x][s] for x in sub_tag)
                if dlt:
                    put(elim, sub_tag[0], dlt)
                    fxe[s] = -dlt
                    notes.append(('INFO', f'CF: {s} 자본 변동 현금을 거래일 환율 {rw:,.4f} 로 환산(평균환율 {ra:,.4f} 대비 {dlt:,.0f}), 환율변동효과에서 같은 금액 조정'))
    out['items'] = sorted(set(out['items']))
    if fxe:
        out['fx_evt'] = fxe
    return out


# ------------------------------------------------------------------ 단계취득 (U14)
STEP_KIND = '단계취득'
STEP_GAIN = '단계취득재측정손익'
STEP_EQPL = '지분법손익'
STEP_DIV = '배당금수익'
STEP_CLS = {'관계기업': '관계기업', '공동기업': '관계기업', '지분법': '관계기업', 'FVOCI': 'FVOCI', '기타포괄손익-공정가치': 'FVOCI',
            '기타포괄손익공정가치': 'FVOCI', '매도가능증권': 'FVOCI', '매도가능': 'FVOCI', 'FVPL': 'FVPL', '당기손익-공정가치': 'FVPL',
            '당기손익공정가치': 'FVPL', '단기매매증권': 'FVPL', '단기매매': 'FVPL'}
STEP_TREAT_IN = {'재분류': 'recycle', '당기손익': 'recycle', '당기손익재분류': 'recycle', '이익잉여금대체': 'transfer', '대체': 'transfer',
                 '비재분류': 'transfer', '유지': 'keep'}
STEP_TREAT_NAME = dict(recycle='당기손익 재분류', transfer='이익잉여금 대체', keep='유지')


def _parse_step(m, r, i, code, c, d, where):
    """단계취득 행(이벤트일 = 회사 시트 취득일): 이전 보유지분 입력을 m.steps[종속기업] 에 둔다. 결함은 m.errors."""
    def x(j):
        return r[STEP_COL + j] if len(r) > STEP_COL + j else None

    def blank(v):
        return v is None or s_(v) == ''
    if code in m.steps:
        m.errors.append(f'{where}: 단계취득 행 중복(종속기업마다 한 행)')
        return
    if blank(x(0)) and blank(x(1)):
        # 단계취득 칸(분류, 공정가치)이 없는 행: 재측정하지 않고 회사 시트 취득대가로 상계(종전 처리)
        m.ev_review.append((d, code, f'{code} {d.isoformat()} 단계취득: 이전 보유지분 분류·취득일 공정가치 칸 공란이라 재측정 범위 밖, '
                            '회사 시트 취득대가로 상계(취득대가에 이전 보유지분 공정가치가 들어 있는지 확인)'))
        return
    p0, p1 = n_(r[3]), n_(r[4])
    cls = STEP_CLS.get(s_(x(0)).replace(' ', '').upper() if s_(x(0)).isascii() else s_(x(0)).replace(' ', ''))
    C = abs(n_(r[5]))
    treat_raw = s_(x(9)).replace(' ', '')
    treat = STEP_TREAT_IN.get(treat_raw) if treat_raw else None
    st = dict(s=code, date=d, cls=cls, p0=p0, p1=p1, C=C, cash=not s_(r[6]).upper().startswith('N'), fv=n_(x(1)),
              bv_sep=(c['cons'] - C) if blank(x(2)) else n_(x(2)), bv_sep_src='자동' if blank(x(2)) else '입력',
              re_open=n_(x(3)), pl_cur=n_(x(4)), div_cur=n_(x(5)), oci_acct=s_(x(6)), oci_open=n_(x(7)), oci_cur=n_(x(8)),
              treat=treat, treat_src='입력' if treat else '기본', gain_acct=s_(x(10)) or STEP_GAIN, eqpl_acct=s_(x(11)) or STEP_EQPL,
              div_acct=s_(x(12)) or STEP_DIV, memo=s_(r[12]), row=i,
              sep_gain=(n_(r[SEP_COL]) if len(r) > SEP_COL and not blank(r[SEP_COL]) else 0.0),
              sep_acct=(s_(r[SEP_COL + 1]) if len(r) > SEP_COL + 1 else ''))
    eqm = getattr(m, 'eqm_basis', {}).get(code) == consol_policy.BASIS_EQUITY
    st['loc'] = 'con' if (cls == '관계기업' and not eqm) else 'parent'
    bad = []
    if cls is None:
        bad.append(f'이전 보유지분 분류 "{s_(x(0))}" 는 관계기업/FVOCI/FVPL 이어야 함')
    if not (0 < p0 < p1 <= 1):
        bad.append('단계취득은 0 < 지분율(전, 이전 보유지분) < 지분율(후) <= 1')
    if abs(p1 - c['share']) > EPS:
        bad.append(f'지분율(후) {p1:.4%} 는 회사 시트 지배기업 지분율 {c["share"]:.4%}(지배력 획득일 지분율)과 같아야 함')
    if blank(x(1)) or st['fv'] < 0:
        bad.append('이전 보유지분 취득일 공정가치 필수(0 이상)')
    if n_(r[7]):
        bad.append('단계취득은 종속기업 순자산 변동액 공란')
    if st['bv_sep'] < 0:
        bad.append(f'이전 보유지분 지배기업 장부금액 {st["bv_sep"]:,.0f} 이 음수(회사 시트 취득대가 = 지배기업 장부 투자주식 전체, 지배기업 대가 = 추가 취득 대가)')
    if cls != '관계기업' and (st['re_open'] or st['pl_cur'] or st['div_cur']):
        bad.append('관계기업 지분법 칸(기초 누적 조정, 당기 지분법손익, 수취배당)은 이전 보유지분이 관계기업일 때만')
    if cls == '관계기업' and eqm and (st['re_open'] or st['pl_cur'] or st['div_cur']):
        bad.append('투자주식 장부 기준 지분법 종속기업: 이전 지분법 누계·당기 지분법손익·수취배당은 지배기업 장부에 있으므로 관계기업 지분법 칸 공란')
    if cls == 'FVPL' and (st['oci_open'] or st['oci_cur']):
        bad.append('FVPL 이전 보유지분은 기타포괄손익 칸 공란')
    if (st['oci_open'] or st['oci_cur']) and not st['oci_acct']:
        bad.append('이전 보유지분 기타포괄손익 금액이 있으면 계정 필수')
    if st['oci_acct'] and st['oci_acct'] == m.A['CTA']:
        bad.append(f'이전 보유지분 기타포괄손익 계정은 해외사업환산손익 역할 계정({m.A["CTA"]})과 다른 계정으로')
    if treat_raw and treat is None:
        bad.append(f'기타포괄손익 처리 "{treat_raw}" 는 재분류/이익잉여금대체/유지')
    if st['sep_gain'] and not st['sep_acct']:
        bad.append('지배기업 장부 대체손익 금액이 있으면 계정 필수')
    if st['sep_gain'] and st['sep_acct'] and st['sep_acct'] not in m.acc:
        bad.append(f'지배기업 장부 대체손익 계정 {st["sep_acct"]} 이 잔액 시트에 없음(지배기업 장부 계정)')
    if st['sep_gain'] and cls == '관계기업' and not eqm:
        bad.append('지배기업 장부 대체손익은 이전 보유지분이 금융자산(FVOCI/FVPL)이거나 지분법 장부일 때만(원가 장부 관계기업은 관계기업 지분법 칸)')
    if bad:
        m.errors.append(f'{where}: ' + '; '.join(bad))
        return
    if p0 > 0.5:
        m.ev_review.append((d, code, f'{code} {d.isoformat()} 단계취득 이전 보유지분 {p0:.2%}: 50% 초과, 이전에 지배력이 없었는지 확인'))
    m.steps[code] = st


def _oci_recycle_flag(m, a):
    x = m.disc_cls.get(m.acc[a]['disc']) if a in m.acc else m.disc_cls.get(a)
    return x.get('recycle_set') if x else None


def _setup_steps(m):
    """정책이 정해진 뒤: 재측정 귀속, OCI 처리 기본값, 계정."""
    pol = getattr(m, 'policy', None)
    std = pol.standard if pol is not None else consol_policy.STD_IFRS
    for s, st in m.steps.items():
        st['dest'] = consol_policy.step_remeasure_dest(pol, st['cls'])
        has_oci = bool(st['oci_open'] or st['oci_cur'] or st['dest'] == 'oci')
        if st['treat'] is None:
            rf = _oci_recycle_flag(m, st['oci_acct']) if st['oci_acct'] else None
            st['treat'], unk = consol_policy.step_oci_default(pol, st['cls'], rf)
            st['treat_unknown'] = bool(unk and (st['oci_open'] or st['oci_cur']))
        where = f'지분변동 {st["row"]}행 {s} 단계취득'
        if st['treat'] == 'keep' and st['dest'] != 'oci':
            m.errors.append(f'{where}: 기타포괄손익 유지는 {std} 에서 FVOCI 지분상품만(그 밖은 직접 처분 시 방법대로 재분류 또는 이익잉여금 대체)')
        if st['treat'] == 'recycle' and st['cls'] == 'FVOCI' and st['dest'] == 'oci':
            m.errors.append(f'{where}: FVOCI 지분상품 기타포괄손익은 당기손익으로 재분류하지 않음(유지 또는 이익잉여금대체)')
        if st['dest'] == 'oci' and not st['oci_acct']:
            m.errors.append(f'{where}: FVOCI 이전 보유지분은 기타포괄손익 계정 필수(재측정 차손익 귀속)')
        if has_oci and st['oci_acct']:
            m.ensure(st['oci_acct'], '자본-OCI누계', st['oci_acct'])
            if m.acc[st['oci_acct']]['type'] != '자본-OCI누계':
                m.errors.append(f'{where}: 기타포괄손익 계정 {st["oci_acct"]} 의 계정유형이 자본-OCI누계가 아님')
        m.ensure(st['gain_acct'], '수익', st['gain_acct'], role='재측정손익')
        if st['pl_cur']:
            m.ensure(st['eqpl_acct'], '수익', STEP_EQPL, role='지분법손익')
        if st['div_cur']:
            m.ensure(st['div_acct'], '수익', st['div_acct'])
        m.ensure(m.co[s]['inv_acct'], '자산', m.co[s]['inv_acct'])


def step_acquisition(P, s, sec, tag_open, tag_acq):
    """단계취득 분개(투자자본상계 직후). 투자자본상계는 투자주식을 연결상 취득대가(이전 보유지분 공정가치 + 추가 대가)로 제거하고,
    이 분개가 지배기업 장부 투자주식을 그 금액으로 맞춘다(차변 투자주식 합계 = 공정가치 + 추가 대가 - 지배기업 장부 투자주식).

      개시  관계기업(원가 장부): 연결에만 있던 기초 누적 지분법 조정(이익잉여금)과 기타포괄손익 기초 누계
      취득  관계기업(원가 장부): 취득일 전 당기 지분법손익, 기타포괄손익 변동, 수취배당(배당금수익 취소, 투자주식 차감)
            재측정: 공정가치 - 연결상 장부금액. 당기손익(정책 step_acq_remeasure_to), K-IFRS FVOCI 지분상품은 기타포괄손익
            이전 보유지분 기타포괄손익: 직접 처분 시 방법(재분류 대상 당기손익, 비대상 이익잉여금 대체, FVOCI 지분상품 유지 또는 대체)
    지배기업 장부가 지분법(투자주식 장부 기준 지분법)이거나 금융자산이면 지분법 누계·기타포괄손익은 지배기업 잔액에 있다(loc = parent)."""
    m = P.m
    c = m.co[s]
    st = m.steps[s]
    inv, RE = c['inv_acct'], m.A['RE']
    con = st['loc'] == 'con'
    oa, ga = st['oci_acct'], st['gain_acct']
    memo = f'{c["name"]} 단계취득({c["acq"].isoformat()}) 이전 보유지분 {st["cls"]} {st["p0"]:.2%} 재측정'
    op, aq = [], []
    if con:
        if st['re_open']:
            op += [(inv, r0(st['re_open']), '관계기업 기초 누적 지분법 조정(연결 이익잉여금)', {}), (RE, -r0(st['re_open']), '', {})]
        if st['oci_open']:
            op += [(inv, r0(st['oci_open']), '관계기업 기타포괄손익 기초 누계', {}), (oa, -r0(st['oci_open']), '', {})]
        if st['pl_cur']:
            aq += [(inv, r0(st['pl_cur']), '취득일 전 관계기업 지분법손익', {}),
                   (st['eqpl_acct'], -r0(st['pl_cur']), '취득일 전 관계기업 지분법손익(비현금 손익조정)', dict(cf=st['eqpl_acct']))]
        if st['oci_cur']:
            aq += [(inv, r0(st['oci_cur']), '취득일 전 관계기업 기타포괄손익', {}), (oa, -r0(st['oci_cur']), '', {})]
        if st['div_cur']:
            aq += [(st['div_acct'], r0(st['div_cur']), '취득일 전 관계기업 수취배당 배당금수익 취소(지분법: 투자주식 차감)',
                    dict(cf=m.cfname.get('배당금수익 조정') or st['div_acct'])), (inv, -r0(st['div_cur']), '', {})]
    adj = (st['re_open'] + st['oci_open'] + st['pl_cur'] + st['oci_cur'] - st['div_cur']) if con else 0
    # 지배기업 별도재무제표가 이전 보유지분을 누적원가로 바꾸며 인식한 대체손익 gs(이익 +): 연결상 장부금액은 대체 전 금액(= 장부금액 - gs)이고
    # 별도 손익은 연결에서 제거한다(연결 재측정은 공정가치 - 대체 전 장부금액만, K-IFRS 제1103호 문단 42)
    gs = r0(st.get('sep_gain') or 0)
    if gs:
        sa = st['sep_acct']
        aq += [(sa, gs, '지배기업 별도 장부 이전 보유지분 원가 대체손익 제거(연결은 대체 전 장부금액 승계)',
                dict(cf=sa) if m.acc[sa]['type'] in PL else {}),
               (inv, -gs, '', {})]
    bv_con = st['bv_sep'] - gs + adj
    G = r0(st['fv'] - bv_con)
    if G:
        aq.append((inv, G, f'이전 보유지분 재측정 = 공정가치 {st["fv"]:,.0f} - 연결상 장부금액 {bv_con:,.0f}', {}))
        if st['dest'] == 'oci':
            aq.append((oa, -G, '재측정 차손익(FVOCI 지분상품, 기타포괄손익)', {}))
        else:
            aq.append((ga, -G, '단계취득 재측정 차손익(당기손익)', dict(cf=ga)))
    T = r0(st['oci_open'] + st['oci_cur'] + (G if st['dest'] == 'oci' else 0))
    if T and st['treat'] == 'recycle':
        aq += [(oa, T, '이전 보유지분 기타포괄손익 당기손익 재분류(직접 처분 시 방법)', dict(oci='RECYCLE')),
               (ga, -T, '기타포괄손익 재분류', dict(cf=ga))]
    elif T and st['treat'] == 'transfer':
        aq += [(oa, T, '이전 보유지분 기타포괄손익 이익잉여금 대체(직접 처분 시 방법)', dict(oci='STEP_TR')),
               (RE, -T, '', dict(oci='STEP_TR'))]
    for lines, sc, tg in ((op, '개시', tag_open), (aq, sec, tag_acq)):
        for a, v, sub, kw in lines:
            P.add(s, sc, STEP_KIND, memo, a, v, sub, tag=tg, **kw)
    inv_dr = sum(v for a, v, _, _ in op + aq if a == inv)
    res = dict(cls=st['cls'], p0=st['p0'], p1=st['p1'], fv=st['fv'], C=st['C'], cash=st['cash'], inv_book=c['cons'],
               inv_cons=r0(st['fv'] + st['C']), inv_dr=inv_dr, bv_sep=st['bv_sep'], bv_sep_src=st['bv_sep_src'], bv_con=bv_con,
               re_open=st['re_open'], pl_cur=st['pl_cur'], div_cur=st['div_cur'], oci_acct=oa, oci_open=st['oci_open'],
               oci_cur=st['oci_cur'], loc=st['loc'], dest=st['dest'], treat=st['treat'], G=G, oci_total=T, gain_acct=ga, sec=sec,
               sep_gain=gs, sep_acct=st.get('sep_acct', ''))
    P.info[s]['step'] = res
    if (not gs and st['cls'] in ('FVOCI', 'FVPL') and (st['oci_open'] or st['oci_cur']) and G
            and abs(st['bv_sep'] + st['oci_open'] + st['oci_cur'] - st['fv']) < 0.5):
        P.checks.append((f'{s} 단계취득: 이전 보유지분 지배기업 장부금액 {st["bv_sep"]:,.0f} 이 공정가치 - 기타포괄손익 누계(원가)와 같음. 별도재무제표가 '
                         '누적원가로 바꾸며 손익을 인식했으면 지분변동 시트 지배기업 장부 대체손익·계정 칸 입력(공란이면 재측정 차손익 '
                         f'{G:,.0f} 을 연결에서 다시 인식하고 별도 대체손익은 남음)', G, 'REVIEW'))
    if st.get('treat_unknown'):
        P.checks.append((f'{s} 단계취득: 이전 보유지분 기타포괄손익 계정 {oa} 의 재분류 여부 판별 불가(공시계정 시트 OCI 재분류 칸 공란), '
                         '이익잉여금 대체로 계산', T, 'REVIEW'))
    if st['cls'] == 'FVOCI' and st['treat'] == 'keep' and T:
        P.checks.append((f'{s} 단계취득: FVOCI 지분상품 기타포괄손익 누계 {T:,.0f} 유지(이익잉여금 대체는 기타포괄손익 처리 칸에 이익잉여금대체)', T, 'INFO'))
    if c['ob']:
        P.checks.append((f'{s} 단계취득과 투자 일시적차이 이연법인세: 영업권(이전 보유지분 공정가치 포함) 기준 장부금액으로 기말 재계산해 법인세비용 반영. '
                         '이전 보유지분 관련 기존 이연법인세(관계기업·금융자산 투자 일시적차이) 제거와 재측정 차손익 세효과 귀속(OCI 분)은 미반영, 검토',
                         G, 'REVIEW'))
    if st['bv_sep_src'] == '자동' and getattr(m, 'eqm_basis', {}).get(s) == consol_policy.BASIS_EQUITY:
        P.checks.append((f'{s} 단계취득: 지분법 장부 종속기업의 이전 보유지분 장부금액을 취득대가 - 지배기업 대가로 계산. 지배기업 장부가 재측정을 이미 했으면 '
                         '취득대가(지분법 시트 취득원가)가 공정가치 + 추가 대가여야 재측정 손익이 0(KC-GAAP-016)', st['bv_sep'], 'INFO'))
    return res


def step_cf_check(m, P, s, tagged_total, notes):
    """종속기업 취득 순현금: 지배기업 연결태그 종속취득대가 줄은 이번 추가 대가 현금만이어야 한다(이전 보유지분 대가는 과거 투자활동)."""
    st = (getattr(m, 'steps', None) or {}).get(s)
    if not st:
        return
    exp = -st['C'] if st['cash'] else 0
    if tagged_total is not None and abs(tagged_total - exp) > max(m.tol, 1):
        notes.append(('REVIEW', f'CF: {s} 단계취득 종속취득대가 줄 {tagged_total:,.0f} 이 추가 대가 현금 {exp:,.0f} 과 다름'
                      '(이전 보유지분 대가는 과거 투자활동, 취득 순현금은 이번 추가 대가 현금 - 취득 현금)'))
    if not st['cash'] and st['C']:
        notes.append(('REVIEW', f'CF: {s} 단계취득 추가 대가 {st["C"]:,.0f} 비현금: 현금흐름표에서 제외, 비현금거래 주석 검토'))


# ------------------------------------------------------------------ 지배력 상실 (U08)
LOSS_CLS = {'관계기업': '관계기업', '지분법': '관계기업', '공동기업': '공동기업', 'FVOCI': 'FVOCI', '기타포괄손익-공정가치': 'FVOCI',
            '기타포괄손익공정가치': 'FVOCI', '매도가능증권': 'FVOCI', '매도가능': 'FVOCI', 'FVPL': 'FVPL', '당기손익-공정가치': 'FVPL',
            '당기손익공정가치': 'FVPL', '단기매매증권': 'FVPL', '단기매매': 'FVPL'}
LOSS_BASIS = {'': 'pl', '손익입력': 'pl', '일할': 'daily', '입력비율': 'ratio', '근접재무상태표': 'nearest'}
LOSS_BASIS_NAME = dict(pl='손익입력(잔액 손익 = 상실일까지)', daily='일할', ratio='입력비율', nearest='근접 재무상태표')
LOSS_KIND = '지배력상실'


def parse_loss(raw, m):
    """지분변동 시트 지배력상실 행을 회사 시트 처리 전에 읽어 m.losses {종속기업: 입력} 을 만들고 회사 시트 처분 칸을 채운다.

    규약(회사 시트와 충돌 없이)
      회사 시트 처분일·처분대가·처분일 환율·처분 후 잔여 지분율이 공란이면 이 행 값으로 채운다. 둘 다 있으면 같아야 한다(다르면 V01).
      처분일 현금(종속기업 보유 현금)은 회사 시트 칸만 쓴다. 회사 시트에 잔여 지분율만 있고 이 행이 없으면 종전대로 전부 처분 + REVIEW.
    """
    m.losses = {}
    std = consol_policy.norm_standard(raw['settings'].get(consol_policy.SETTING_KEY)) or consol_policy.STD_IFRS
    for i, r in enumerate(raw.get(SHEET, []), 2):
        code = s_(r[0])
        if not code or TYPES.get(s_(r[2]).replace(' ', '')) != 'LOSS':
            continue
        where = f'지분변동 {i}행 {code} 지배력상실'
        if code not in m.co or code == m.parent:
            continue                    # parse 가 회사코드 결함을 낸다
        c = m.co[code]

        def x(j):
            return r[LOSS_COL + j] if len(r) > LOSS_COL + j else None
        d = to_date(r[1])
        p, rr = n_(r[3]), n_(r[4])
        bad = []
        if d is None:
            continue                    # parse 가 이벤트일 결함을 낸다
        if code in m.losses:
            bad.append('지배력상실 행 중복(종속기업마다 한 행)')
        if not (0 < p <= 1 and 0 <= rr < p):
            bad.append('0 < 지분율(전) <= 1, 0 <= 지분율(후, 잔여) < 지분율(전)')
        if rr > 0.5:
            bad.append(f'잔여 지분율 {rr:.2%} 가 50% 초과(지배력 상실 여부 확인, 지배력 유지면 일부처분 행)')
        if n_(r[7]):
            bad.append('지배력상실은 종속기업 순자산 변동액 공란')
        if any(s_(r[j]) != '' for j in range(STEP_COL, LOSS_COL) if j < len(r)):
            bad.append('단계취득 칸은 공란')
        cls_raw = s_(x(0))
        cls = LOSS_CLS.get(cls_raw.replace(' ', '').upper() if cls_raw.isascii() else cls_raw.replace(' ', '')) if cls_raw else None
        if rr > 0 and cls is None:
            bad.append(f'잔여지분 분류 "{cls_raw}" 는 관계기업/공동기업/FVOCI/FVPL 이어야 함')
        fv = None if s_(x(1)) == '' else n_(x(1))
        if rr > 0 and std == consol_policy.STD_IFRS and (fv is None or fv < 0):
            bad.append('K-IFRS 잔여지분 상실일 공정가치 필수(0 이상)')
        basis_raw = s_(x(2)).replace(' ', '')
        basis = LOSS_BASIS.get(basis_raw)
        if basis is None:
            bad.append(f'상실일 순자산 근거 "{basis_raw}" 는 손익입력/일할/입력비율/근접재무상태표')
        w = None if s_(r[9]) == '' else n_(r[9])
        if basis == 'ratio' and (w is None or not 0 <= w <= 1):
            bad.append('입력비율 근거는 이벤트일까지 손익 비율 칸(0~1) 필수')
        if basis != 'ratio' and w is not None:
            bad.append('이벤트일까지 손익 비율 칸은 입력비율 근거일 때만')
        bv_sep = None if s_(x(5)) == '' else n_(x(5))
        C = abs(n_(r[5]))
        # 회사 시트 처분 칸과 대조, 공란이면 채움
        if c['disp'] is None:
            c['disp'] = d
        elif c['disp'] != d:
            bad.append(f'이벤트일 {d.isoformat()} 이 회사 시트 처분일 {c["disp"].isoformat()} 과 다름')
        if not c['disp_proceeds']:
            c['disp_proceeds'] = C
        elif abs(c['disp_proceeds'] - C) > 0.5:
            bad.append(f'처분대가 {C:,.0f} 가 회사 시트 처분대가 {c["disp_proceeds"]:,.0f} 와 다름')
        if not c['retained']:
            c['retained'] = rr
        elif abs(c['retained'] - rr) > EPS:
            bad.append(f'지분율(후) {rr:.4%} 가 회사 시트 처분 후 잔여 지분율 {c["retained"]:.4%} 와 다름')
        rate = None if s_(r[8]) == '' else n_(r[8])
        if rate is not None:
            if c['disp_rate'] in (None, ''):
                c['disp_rate'] = rate
            elif abs(n_(c['disp_rate']) - rate) > EPS:
                bad.append(f'이벤트일 환율 {rate} 이 회사 시트 처분일 환율 {c["disp_rate"]} 과 다름')
        if bad:
            m.errors.append(f'{where}: ' + '; '.join(bad))
            continue
        # 일할 비율: 회계연도 시작일(당기 취득이면 취득일)부터 상실일 전날까지 일수 / 그 기준일 기간 일수(지분변동 이벤트와 같은 규칙)
        k_end = next((dd for dd in m.dates if fy_start(dd, m.sm) <= d <= dd), None)
        if basis == 'daily' and k_end is not None:
            start = max(fy_start(d, m.sm), c['acq'] or fy_start(d, m.sm))
            w = max(0, (d - start).days) / ((k_end - start).days + 1)
        m.losses[code] = dict(s=code, date=d, p=p, r=rr, d=p - rr, C=C, cash=not s_(r[6]).upper().startswith('N'), cls=cls, fv=fv,
                              basis=basis, w=w if basis in ('daily', 'ratio') else None, acct_con=s_(x(3)), acct_sep=s_(x(4)),
                              bv_sep=bv_sep, gain_acct=s_(r[11]), memo=s_(r[12]), row=i, std=std,
                              gain_in=(None if len(r) <= GAIN_COL or s_(r[GAIN_COL]) == '' else n_(r[GAIN_COL])))
        c['loss'] = m.losses[code]


def _setup_losses(m):
    """정책이 정해진 뒤: 잔여지분 연결 계정(분류별 기본은 consol_policy.loss_retained_account)."""
    for s, lo in m.losses.items():
        c = m.co[s]
        lo['acct_sep'] = lo['acct_sep'] or c['inv_acct']
        if lo['r'] > 0:
            lo['acct_con'] = lo['acct_con'] or consol_policy.loss_retained_account(m.policy, lo['cls'])
            m.ensure(lo['acct_con'], '자산', lo['acct_con'])
            m.ensure(lo['acct_sep'], '자산', lo['acct_sep'])
            if m.acc[lo['acct_con']]['type'] != '자산':
                m.errors.append(f'지분변동 {lo["row"]}행 {s} 지배력상실: 잔여지분 연결 계정 {lo["acct_con"]} 의 계정유형이 자산이 아님')
        if lo['gain_acct'] and lo['gain_acct'] not in m.acc:
            m.errors.append(f'지분변동 {lo["row"]}행 {s} 지배력상실: 지배기업 장부 처분손익 계정 {lo["gain_acct"]} 이 잔액에 없음')


def loss_cf_check(m, P, s, tagged_total, notes):
    """종속기업 처분 순현금(K-IFRS 제1007호 문단 39, 42): 지배기업 연결태그 종속처분대가 줄은 현금 처분대가와 같아야 한다.
    비현금 대가는 현금흐름표에서 빼고 비현금거래 주석 검토(REVIEW)."""
    lo = (getattr(m, 'losses', None) or {}).get(s)
    if not lo:
        return
    exp = lo['C'] if lo['cash'] else 0
    if tagged_total is not None and abs(tagged_total - exp) > max(m.tol, 1):
        notes.append(('REVIEW', f'CF: {s} 지배력상실 종속처분대가 줄 {tagged_total:,.0f} 이 현금 처분대가 {exp:,.0f} 과 다름'
                      '(처분 순현금 = 현금 처분대가 - 처분 종속기업 보유 현금)'))
    if not lo['cash'] and lo['C']:
        notes.append(('REVIEW', f'CF: {s} 지배력상실 처분대가 {lo["C"]:,.0f} 비현금: 현금흐름표에서 제외(처분 순현금 = 0 - 처분 종속기업 보유 현금), '
                      '비현금거래 주석 검토'))
