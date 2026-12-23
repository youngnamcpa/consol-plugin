# -*- coding: utf-8 -*-
"""G8 민감도: 정상 입력·엔진 결과·엔진 코드에 고의 오류를 넣고 verify 가 FAIL 하는지 본다.

usage
  python mutate.py [--fast | --full] [--only M01,M07] [--out <폴더>] [--quiet]
  --fast 대표 12종, --full 전체(설계: G8 은 full 게이트)

기준 입력(정상, verify exit 0 을 먼저 확인)
  A  synth_random 강제 기능: 해외 종속(USD·EUR) + 원화 종속, PPA, 내부 재고·채권채무·대여금·유형자산, 배당, 투자 일시적차이, 2개년
  G  일반기업회계기준, 영업권 상각, 2개년                E  지분변동 이벤트(추가취득·일부처분·유상증자), 2개년
  U  종속기업 우선주(타인 보유) + 조건부대가 부채·자본화 취득관련원가(U19, U15), 2개년
  L  사례 라이브러리 C-NCI-03(실사례 규약 입력)
주입 층
  결과  엔진 result.json 을 고친 뒤 verify 만 다시 돌린다
  입력  입력(spec)·연결이월 JSON 을 고친 뒤 엔진 + verify
  엔진  monkeypatch 로 엔진 함수 결과를 왜곡한 뒤 엔진 + verify(같은 프로세스, 끝나면 원복)
판정: 주입마다 FAIL 이 난 V 코드 목록. FAIL 0 이면 미검출(exit 1).
참고 주입(공백): verify 로 원리상 잡을 수 없는 오류. 표에 사유와 함께 싣고 게이트 판정에서는 뺀다(현재 없음).
  종전 공백 P01~P05(환율, 취득시 자본, 내부거래·미실현 원천)는 verify 입력 폴더 대사 V32~V35 로 메워 게이트에 넣었다.
  P01(입력 환율표 기말·평균 맞바꿈)은 정답 환율이 입력에 없어 V32 REVIEW(평균환율 범위 밖)를 검출로 본다.
결과: <out>/g8.json, <out>/g8_표.md. exit 0 전부 검출, 1 미검출 있음, 3 기준 입력 준비 실패.
"""
import contextlib
import copy
import io
import json
import os
import shutil
import sys

sys.dont_write_bytecode = True
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import consol_paths  # noqa: E402

GW = consol_paths.gates_dir()

import invariants  # noqa: E402
import synth_random as sr  # noqa: E402

BASE_FORCE = {
    'A': dict(years=2, n_cos=3, features=dict(foreign=True, ppa=True, ic_inv=True, ic_bal=True, ic_loan=True, ic_ppe=True, div=True,
                                             events=False, multi=False, assoc=False, kgaap=False, outside=True, oci=False, midyear=False,
                                             bargain=False, pref=False, cc=False)),
    'G': dict(years=2, n_cos=2, features=dict(foreign=False, ppa=False, ic_inv=False, ic_bal=False, ic_loan=False, ic_ppe=False, div=True,
                                             events=False, multi=False, assoc=False, kgaap=True, outside=False, oci=False, midyear=False,
                                             bargain=False, pref=False, cc=False)),
    'E': dict(years=2, n_cos=2, features=dict(foreign=False, ppa=False, ic_inv=False, ic_bal=False, ic_loan=False, ic_ppe=False, div=True,
                                             events=True, multi=False, assoc=False, kgaap=False, outside=False, oci=False, midyear=False,
                                             bargain=False, pref=False, cc=False)),
    'U': dict(years=2, n_cos=2, features=dict(foreign=False, ppa=False, ic_inv=False, ic_bal=False, ic_loan=False, ic_ppe=False, div=True,
                                             events=False, multi=False, assoc=False, kgaap=False, outside=False, oci=False, midyear=False,
                                             bargain=False, pref=True, cc=True)),
}


def _need(name, spec):
    """기준 입력 조건."""
    cos = {r[0]: r for r in spec['회사']}
    if name == 'A':
        fx = {c for c, r in cos.items() if r[3] != 'KRW'}
        ie = spec.get('수익비용') or []
        return (fx and any(r[1] in fx or r[4] in fx for r in ie) and spec.get('채권채무') and spec.get('미실현_재고')
                and spec.get('미실현_유형자산') and any(r[2] != '외부' and r[1] != 'P' for r in spec.get('배당') or [])
                and any(r[1] in fx for r in spec.get('배당') or []) and any(r[4] == '상각' for r in spec.get('PPA') or []))
    if name == 'G':
        return True
    if name == 'E':
        return bool(spec.get('지분변동'))
    if name == 'U':
        return bool(spec.get('우선주')) and bool(spec.get('조건부대가'))
    return True


def prepare(root):
    """기준 입력을 찾고(시드 1부터) 실행한다. 반환 {이름: dict(spec, res, seed)}."""
    bases = {}
    for name, force in BASE_FORCE.items():
        for seed in range(1, 400):
            spec, _ = sr.gen(seed, force)
            if not _need(name, spec):
                continue
            res = invariants.run_spec(spec, os.path.join(root, 'base', name))
            if res['code'] == 0 and not res['err']:
                if name == 'G' and not any(e['kind'] == '영업권상각' for P in res['R']['periods'] for e in P['entries']):
                    continue
                bases[name] = dict(spec=spec, res=res, seed=seed)
                break
    import consol_cases
    meta, spec, _ = consol_cases.load_case('C-NCI-03')
    res = invariants.run_spec(spec, os.path.join(root, 'base', 'L'))
    if res['code'] == 0:
        bases['L'] = dict(spec=spec, res=res, seed='C-NCI-03')
    return bases


# ------------------------------------------------------------------ 주입 도우미
def verify_only(R, work):
    import verify_consol
    os.makedirs(work, exist_ok=True)
    rj = os.path.join(work, 'result.json')
    with open(rj, 'w', encoding='utf-8') as fh:
        json.dump(R, fh, ensure_ascii=False)
    with contextlib.redirect_stdout(io.StringIO()):
        code = verify_consol.main(rj, os.path.join(work, 'verify.json'))
    rows = json.load(open(os.path.join(work, 'verify.json'), encoding='utf-8'))['rows']
    return dict(code=code, rows=rows, err='')


@contextlib.contextmanager
def patched(mod, name, fn):
    orig = getattr(mod, name)
    setattr(mod, name, fn(orig))
    try:
        yield
    finally:
        setattr(mod, name, orig)


def _sub(spec, foreign=None):
    for r in spec['회사']:
        if r[2] == '종속' and (foreign is None or (r[3] != 'KRW') == foreign):
            return r[0]
    return None


def _carry_spec(b):
    """2개년 기준 입력의 2차연도 단독 + 1차연도 연결이월 JSON."""
    R = b['res']['R']
    d1 = R['periods'][0]['date'][:10]
    s = sr.single_year(b['spec'], 2)
    s['연결이월'] = [json.load(open(b['res']['carry'][d1], encoding='utf-8'))]
    return s


# ------------------------------------------------------------------ 주입 목록: (ID, 층, 기준, 설명, 함수, 대표, PROBE)
def m_entry_amt(b, w):
    R = copy.deepcopy(b['res']['R'])
    e = next(e for e in R['periods'][-1]['entries'] if e['kind'] == '투자자본상계')
    e['amt'] += 1000
    return verify_only(R, w)


def m_entry_drop(b, w):
    R = copy.deepcopy(b['res']['R'])
    E = R['periods'][-1]['entries']
    i = next(i for i, e in enumerate(E) if e['kind'] == '내부거래')
    del E[i]
    return verify_only(R, w)


def m_bs_line_drop(b, w):
    R = copy.deepcopy(b['res']['R'])
    bs = R['periods'][-1]['fs']['bs']
    i = next(i for i, x in enumerate(bs) if x['disc'] == '재고자산')
    del bs[i]
    return verify_only(R, w)


def m_pl_line_amt(b, w):
    R = copy.deepcopy(b['res']['R'])
    pl = R['periods'][-1]['fs']['pl']
    pl[1]['inc'] -= 1000
    pl[1]['amt'] += 1000
    return verify_only(R, w)


def m_cf_line_amt(b, w):
    R = copy.deepcopy(b['res']['R'])
    ln = next(x for x in R['periods'][-1]['cf']['lines'] if x['act'] == '투자')
    ln['cons'] += 1000
    return verify_only(R, w)


def m_cons_amt(b, w):
    R = copy.deepcopy(b['res']['R'])
    c = R['periods'][-1]['cons']
    c['재고자산'] = c.get('재고자산', 0) + 1000
    return verify_only(R, w)


def m_nci_close(b, w):
    R = copy.deepcopy(b['res']['R'])
    P = R['periods'][-1]
    P['fs']['nci']['close'] += 1000
    P['fs']['nci']['ni'] += 1000
    return verify_only(R, w)


def m_share_noevent(b, w):
    """이벤트 없이 지분율 변경: 2차연도 단독 입력의 회사 시트 지분율을 바꾼다(이월 JSON 은 그대로)."""
    s = _carry_spec(b)
    sub = next(e[0] for e in b['spec']['지분변동'])
    for r in s['회사']:
        if r[0] == sub:
            r[5] = round(r[5] - 0.05, 2)
    return invariants.run_spec(s, w)


def m_share_noevent_multi(b, w):
    """이벤트 없이 지분율 변경(2개년 일괄): 지분변동 행을 지워 2차연도 지분율이 회사 시트로 돌아가게 한다."""
    s = copy.deepcopy(b['spec'])
    s['지분변동'] = []
    # 지배기업 장부는 이벤트 후 상태 그대로(투자주식·현금·처분손익) 둔다
    return invariants.run_spec(s, w)


def m_carry_nci(b, w):
    """연결이월 JSON 비지배지분 누계 변경(차대는 이익잉여금으로 맞춤)."""
    s = _carry_spec(b)
    st = s['연결이월'][0]['state']
    for code, x in st['subs'].items():
        for e in x['carry']:
            if e['kind'] == '비지배지분' and e['acct'] == '비지배지분':
                e['amt'] -= 1_000_000
                for e2 in x['carry']:
                    if e2['kind'] == '비지배지분' and e2['acct'] != '비지배지분':
                        e2['amt'] += 1_000_000
                        break
                return invariants.run_spec(s, w)
    raise RuntimeError('이월 JSON 에 비지배지분 누계 없음')


def m_carry_cons_eq(b, w):
    """연결이월 JSON 기초 연결자본(이익잉여금) 변경."""
    s = _carry_spec(b)
    ce = s['연결이월'][0]['state']['cons_eq']
    k = next(k for k in ce if '이익잉여금' in k)
    ce[k] += 1_000_000
    return invariants.run_spec(s, w)


def m_ic_one_side(b, w):
    """내부 채권채무 한쪽 누락: 채무 금액 0."""
    s = copy.deepcopy(b['spec'])
    s['채권채무'][0][6] = 0
    return invariants.run_spec(s, w)


def m_ic_pl_one_side(b, w):
    """내부 수익비용 한쪽 금액 변경."""
    s = copy.deepcopy(b['spec'])
    s['수익비용'][0][6] = s['수익비용'][0][6] - 1_000_000
    return invariants.run_spec(s, w)


def m_fx_swap(b, w):
    """환율 바꿔치기(입력): 해외 통화 2차연도 기말·평균 환율을 맞바꾼다."""
    s = copy.deepcopy(b['spec'])
    for r in s['환율']:
        if r[1] == 2:
            r[2], r[3] = r[3], r[2]
    return invariants.run_spec(s, w)


def m_bal_row_drop(b, w):
    """회사 잔액 한 줄 누락(종속기업 재고자산)."""
    s = copy.deepcopy(b['spec'])
    sub = _sub(s)
    i = next(i for i, r in enumerate(s['잔액']) if r[0] == sub and r[3] == '자산' and any(isinstance(v, (int, float)) and v for v in r[4:]))
    del s['잔액'][i]
    return invariants.run_spec(s, w)


def m_cf_tag(b, w):
    """CF 태그 제거: 지배기업 당기순이익 줄의 연결태그를 지우고 항목명을 바꾼다."""
    s = copy.deepcopy(b['spec'])
    for r in s['CF']:
        if r[0] == 'P' and r[6] == '당기순이익':
            r[6] = ''
            r[4] = '법인세비용차감전순이익'
    return invariants.run_spec(s, w)


def m_cf_line_drop(b, w):
    """회사 CF 한 줄 누락(종속기업 유형자산 취득)."""
    s = copy.deepcopy(b['spec'])
    sub = _sub(s)
    i = next(i for i, r in enumerate(s['CF']) if r[0] == sub and r[4] == '유형자산의 취득')
    del s['CF'][i]
    return invariants.run_spec(s, w)


def m_cost(b, w):
    """취득대가(회사 시트)와 지배기업 장부 투자주식 불일치."""
    s = copy.deepcopy(b['spec'])
    for r in s['회사']:
        if r[2] == '종속':
            r[8] += 1_000_000
            break
    return invariants.run_spec(s, w)


def m_div_receipt(b, w):
    """내부배당 수취액 변경(지배기업 배당금수익 장부와 배당 시트 불일치)."""
    s = copy.deepcopy(b['spec'])
    r = next(r for r in s['배당'] if r[2] != '외부' and r[1] != 'P')
    r[4] += 1_000_000
    return invariants.run_spec(s, w)


def m_acq_equity(b, w):
    """취득시 자본 변경(종속기업 이익잉여금, 대차 없이)."""
    s = copy.deepcopy(b['spec'])
    r = next(r for r in s['취득시 자본'] if r[1] == '이익잉여금')
    r[2] += 1_000_000
    return invariants.run_spec(s, w)


def _eng(b, w, mod_name, fn_name, wrap):
    mod = __import__(mod_name)
    with patched(mod, fn_name, wrap):
        return invariants.run_spec(b['spec'], w)


def e_fx_pl_close(b, w):
    """엔진: 해외 손익을 평균환율 대신 마감환율로 환산(기록 환율은 평균 그대로)."""
    import consol_common

    def wrap(orig):
        def f(m, code, k, open_eq, disposed=False):
            T = orig(m, code, k, open_eq, disposed)
            if m.co[code]['foreign'] and not disposed:
                for a, v in T['fc'].items():
                    if a in m.acc and m.acc[a]['type'] in ('수익', '비용'):
                        T['krw'][a] = consol_common.r0(v * T['rc'])
                cta_old = T['cta']
                rest = sum(v for a, v in T['krw'].items() if a != m.A['CTA']) + 0
                T['cta'] = -rest
                T['krw'][m.A['CTA']] = T['cta']
                T['ni'] = -sum(v for a, v in T['krw'].items() if a in m.acc and m.acc[a]['type'] in ('수익', '비용'))
                _ = cta_old
            return T
        return f
    return _eng(b, w, 'consol_entries', 'translate', wrap)


def e_fx_rate_swap(b, w):
    """엔진: 환율 조회가 기말과 평균을 바꿔 돌려준다(환율 바꿔치기)."""
    import consol_model

    def wrap(orig):
        def build(raw):
            m = orig(raw)
            r0 = m.rate

            def rate(code, k, kind):
                return r0(code, k, {'close': 'avg', 'avg': 'close'}.get(kind, kind))
            m.rate = rate
            return m
        return build
    return _eng(b, w, 'consol_model', 'build', wrap)


def e_nci_ratio(b, w):
    """엔진: 비지배 순이익 배분 비율 왜곡(조정 순이익의 90% 만 배분)."""
    import consol_entries

    def wrap(orig):
        def f(P, s, ni_adj, sec='당기', re_delta=False):
            return orig(P, s, ni_adj * 0.9 if not re_delta else ni_adj, sec, re_delta)
        return f
    return _eng(b, w, 'consol_entries', 'nci_current', wrap)


def e_pref_nip(b, w):
    """엔진(U19): 우선주 몫 순이익 누락(비지배 순이익을 보통주 비율로만 배분)."""
    def wrap(orig):
        def f(m, P, s, ni_adj, end):
            nip, det = orig(m, P, s, ni_adj, end)
            return 0.0, det
        return f
    return _eng(b, w, 'consol_pref', 'ni_share', wrap)


def e_cc_remeasure(b, w):
    """엔진(U15): 조건부대가(부채) 공정가치 변동 당기 분개 누락(개시 이월·정보는 그대로)."""
    def wrap(orig):
        def f(P, s, tag_open, tag_cur):
            n0 = len(P.E)
            orig(P, s, tag_open, tag_cur)
            P.E[n0:] = [e for e in P.E[n0:] if not (e['kind'] == '조건부대가' and e['sec'] == '당기')]
        return f
    return _eng(b, w, 'consol_acq', 'contingent', wrap)


def e_gw_amort(b, w):
    """엔진: 영업권 상각 누락."""
    def wrap(orig):
        def f(P, s, end, sec='당기', ra=None, fold=False, start=None):
            return 0
        return f
    return _eng(b, w, 'consol_entries', 'gw_amort', wrap)


def e_ppa_amort(b, w):
    """엔진: PPA 상각 누락(분개 없음, 상각액 0)."""
    def wrap(orig):
        def f(P, s, end, sec='당기', ra=None, label=None):
            return 0, 0
        return f
    return _eng(b, w, 'consol_entries', 'ppa_amort', wrap)


def e_dividends(b, w):
    """엔진: 내부배당 제거·비지배 배당 차감 누락(분개 없이 금액만 돌려준다)."""
    def wrap(orig):
        def f(P, s, sec='당기'):
            n0 = len(P.E)
            out = orig(P, s, sec)
            del P.E[n0:]
            return out
        return f
    return _eng(b, w, 'consol_entries', 'dividends', wrap)


def e_round(b, w):
    """엔진: 표시통화 반올림을 버림으로(원 단위 끝전 왜곡)."""
    import consol_fx
    import math

    def wrap(orig):
        def f(m, code, k, open_eq, disposed=False):
            T = orig(m, code, k, open_eq, disposed)
            if m.co[code]['foreign']:
                for a, v in T['fc'].items():
                    if a in m.acc and m.acc[a]['type'] in ('자산', '부채'):
                        T['krw'][a] = math.floor(v * T['rc']) - 1
                T['cta'] = -sum(v for a, v in T['krw'].items() if a != m.A['CTA'])
                T['krw'][m.A['CTA']] = T['cta']
            return T
        return f
    _ = consol_fx
    return _eng(b, w, 'consol_entries', 'translate', wrap)


def e_ic_skip(b, w):
    """엔진: 내부거래(채권채무·수익비용) 상계 누락. verify 가 02 시트를 읽어 V34 로 잡는다."""
    def wrap(orig):
        def f(P):
            return None
        return f
    return _eng(b, w, 'consol_entries', 'ic_entries', wrap)


def e_unreal_skip(b, w):
    """엔진: 미실현 재고 제거 누락. verify 가 02 미실현_재고 시트를 읽어 V35 로 잡는다."""
    def wrap(orig):
        def f(P):
            return None
        return f
    return _eng(b, w, 'consol_entries', 'unrealized_inventory', wrap)


# 종전 공백 5종(P01~P05)은 verify 입력 폴더 대사(V32~V35, verify_input.py)로 메웠다. 입력 환율표 자체의 기말·평균 맞바꿈(P01)은
# 입력 안에 정답 환율이 없어 FAIL 근거가 없고, 평균환율이 기초·기말 범위 밖이면 V32 REVIEW 로 알린다(환율이 기간 중 크게 오르내리면
# 정상 입력도 범위 밖일 수 있음). 그래서 P01 은 V32 REVIEW 를 검출로 본다(REVIEW_HIT).
REVIEW_HIT = {'P01': ('V32', '범위 밖')}
# (ID, 층, 기준, 주입, 함수, fast 대표, 공백 사유(있으면 게이트 제외))
CATALOG = [
    ('M01', '결과', 'A', '분개 한 줄 금액 변경(투자자본상계 +1,000)', m_entry_amt, True, ''),
    ('M02', '결과', 'A', '차대 한쪽 누락(내부거래 분개 한 줄 삭제)', m_entry_drop, True, ''),
    ('M03', '결과', 'A', '공시 매핑 누락(재무상태표 재고자산 줄 삭제, 합계 그대로)', m_bs_line_drop, True, ''),
    ('M04', '결과', 'A', '공시 손익 줄 금액 변경(합계 그대로)', m_pl_line_amt, False, ''),
    ('M05', '결과', 'A', '연결 현금흐름표 투자활동 줄 금액 변경(합계 그대로)', m_cf_line_amt, False, ''),
    ('M06', '결과', 'A', '연결 시산 계정 금액 변경(재고자산 +1,000)', m_cons_amt, False, ''),
    ('M07', '결과', 'A', '비지배지분 기말·순이익 변경', m_nci_close, False, ''),
    ('M08', '입력', 'E', '지분율 변경(이벤트 없이, 2차연도 단독 회사 시트)', m_share_noevent, True, ''),
    ('M09', '입력', 'E', '지분율 변경(이벤트 행 삭제, 지배기업 장부는 이벤트 후)', m_share_noevent_multi, False, ''),
    ('M10', '입력', 'A', '이월 JSON 비지배지분 누계 변경(대변 이익잉여금)', m_carry_nci, True, ''),
    ('M11', '입력', 'A', '이월 JSON 기초 연결자본(이익잉여금) 변경', m_carry_cons_eq, False, ''),
    ('M12', '입력', 'A', '내부거래 한쪽 누락(채권채무 채무 금액 0)', m_ic_one_side, True, ''),
    ('M13', '입력', 'A', '내부거래 수익비용 한쪽 금액 변경', m_ic_pl_one_side, False, ''),
    ('M15', '입력', 'L', '회사 잔액 한 줄 누락(종속기업)', m_bal_row_drop, False, ''),
    ('M16', '입력', 'A', 'CF 태그 제거(지배기업 당기순이익 줄 태그·항목명)', m_cf_tag, True, ''),
    ('M17', '입력', 'A', '회사 CF 한 줄 누락(종속기업 유형자산 취득)', m_cf_line_drop, False, ''),
    ('M18', '입력', 'A', '취득대가와 지배기업 장부 투자주식 불일치', m_cost, False, ''),
    ('M19', '입력', 'A', '내부배당 수취액 과다(배당 시트 > 지배기업 장부)', m_div_receipt, False, ''),
    ('M21', '엔진', 'A', '해외 손익을 마감환율로 환산(기록 환율은 평균)', e_fx_pl_close, True, ''),
    ('M23', '엔진', 'A', '비지배 순이익 배분 비율 왜곡(90%)', e_nci_ratio, True, ''),
    ('M24', '엔진', 'G', '영업권 상각 누락(일반기업회계기준)', e_gw_amort, True, ''),
    ('M25', '엔진', 'A', 'PPA 상각 누락', e_ppa_amort, False, ''),
    ('M26', '엔진', 'A', '내부배당 제거·비지배 배당 차감 누락', e_dividends, False, ''),
    ('M27', '엔진', 'A', '해외 자산·부채 환산 끝전 버림 왜곡', e_round, False, ''),
    ('M28', '엔진', 'U', '우선주 몫 순이익 누락(보통주 비율로만 비지배 배분)', e_pref_nip, False, ''),
    ('M29', '엔진', 'U', '조건부대가 부채 공정가치 변동 분개 누락', e_cc_remeasure, False, ''),
    ('P01', '입력', 'A', '환율 바꿔치기(2차연도 기말·평균 맞바꿈, V32 REVIEW 검출)', m_fx_swap, False, ''),
    ('P02', '엔진', 'A', '환율 조회 기말·평균 바꿔치기', e_fx_rate_swap, True, ''),
    ('P03', '입력', 'A', '취득시 자본 변경(이익잉여금, 대차 없이)', m_acq_equity, False, ''),
    ('P04', '엔진', 'A', '내부거래 상계 누락', e_ic_skip, True, ''),
    ('P05', '엔진', 'A', '미실현 재고 제거 누락', e_unreal_skip, False, ''),
]


def main(argv):
    full = '--full' in argv
    only = set(argv[argv.index('--only') + 1].split(',')) if '--only' in argv else None
    root = argv[argv.index('--out') + 1] if '--out' in argv else os.path.join(GW, 'g8')
    if os.path.isdir(root):
        shutil.rmtree(root, ignore_errors=True)
    os.makedirs(root)
    bases = prepare(root)
    need = {c[2] for c in CATALOG}
    missing = need - set(bases)
    if missing:
        print(f'G8 기준 입력 준비 실패: {sorted(missing)}  exit 3')
        return 3
    rows = []
    for mid, layer, bk, desc, fn, rep, probe in CATALOG:
        if only and mid not in only:
            continue
        if not full and not rep and not only:
            continue
        w = os.path.join(root, 'mut', mid)
        res = {}
        try:
            res = fn(bases[bk], w)
            err = res.get('err', '')
            fails = sorted({r['code'] for r in res.get('rows', []) if r['result'] == 'FAIL'})
            if err and not fails:
                fails = ['실행오류']
            first = next((f"{r['code']} {r['name']}" for r in res.get('rows', []) if r['result'] == 'FAIL'), err)
        except Exception as e:      # noqa: BLE001  주입 자체 오류(엔진 함수 이름 변경 등)
            fails, first = [], f'주입 오류 {e!r}'[:200]
        caught = bool(fails) and fails != ['실행오류']
        hit = REVIEW_HIT.get(mid)
        if not caught and hit and any(r['code'] == hit[0] and r['result'] == 'REVIEW' and hit[1] in r['name']
                                     for r in res.get('rows', [])):
            caught = True
            fails = [f'{hit[0]}(REVIEW)']
        rows.append(dict(id=mid, layer=layer, base=bk, desc=desc, rep=rep, probe=probe, codes=fails, caught=caught or (fails == ['실행오류']),
                         first=str(first)[:200]))
    gate_rows = [r for r in rows if not r['probe']]
    miss = [r for r in gate_rows if not r['caught']]
    md = ['| ID | 층 | 기준 | 주입 | 검출 V | 판정 | 공백 사유 |', '|---|---|---|---|---|---|---|']
    for r in rows:
        st = ('검출' if r['caught'] else '미검출') + (' (공백, 게이트 제외)' if r['probe'] else '')
        md.append(f"| {r['id']} | {r['layer']} | {r['base']} | {r['desc']} | {', '.join(r['codes']) or '-'} | {st} |"
                  + (f" {r['probe']} |" if r['probe'] else ' |'))
    with open(os.path.join(root, 'g8_표.md'), 'w', encoding='utf-8') as fh:
        fh.write('\n'.join(md) + '\n')
    rep_ = dict(mode='full' if full else 'fast', bases={k: v['seed'] for k, v in bases.items()}, rows=rows,
                missed=[r['id'] for r in miss], probes_missed=[r['id'] for r in rows if r['probe'] and not r['caught']])
    with open(os.path.join(root, 'g8.json'), 'w', encoding='utf-8') as fh:
        json.dump(rep_, fh, ensure_ascii=False, indent=1)
    if '--quiet' not in argv:
        for line in md:
            print(line)
    shutil.rmtree(os.path.join(root, 'mut'), ignore_errors=True)
    shutil.rmtree(os.path.join(root, 'base'), ignore_errors=True)
    print(f"G8 주입 {len(gate_rows)}종: 검출 {len(gate_rows) - len(miss)}, 미검출 {len(miss)}"
          + (f" ({', '.join(r['id'] for r in miss)})" if miss else '')
          + (f" | 공백 주입 {sum(1 for r in rows if r['probe'])}종(미검출 {', '.join(rep_['probes_missed']) or '없음'}, 게이트 제외)" if any(r['probe'] for r in rows) else '')
          + f" | 기준 시드 {rep_['bases']} | {os.path.join(root, 'g8.json')}  exit {1 if miss else 0}")
    return 1 if miss else 0


if __name__ == '__main__':
    consol_paths.utf8_console()
    if any(a in ('-h', '--help') for a in sys.argv[1:]):
        print(__doc__)
        sys.exit(2)
    sys.exit(main(sys.argv[1:]))
