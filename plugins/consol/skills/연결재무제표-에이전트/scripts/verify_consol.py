# -*- coding: utf-8 -*-
"""연결재무제표 검증 게이트. 엔진 결과 JSON 만 읽어 다시 더하고 대사한다. FAIL 이 하나라도 있으면 exit 1.

검증 항목 (기준일마다)
  V01 입력 결함        V02 회사별 대차(기능통화·표시통화)   V03 조정 블록별 대차   V04 연결 대차·공시BS 대차
  V05 투자와 자본 상계 후 잔액 0                            V06 내부거래 상계 후 잔액 0
  V07 비지배지분 롤포워드(기초+순이익+OCI-배당±지분변동=기말) 와 독립 재계산(지분율 x 순자산) 대사
  V08 지배·비지배 순이익 귀속 합계                            V09 환산차이 롤포워드와 독립 재계산 대사
  V10 이연법인세 롤포워드(범주별)와 독립 재계산 대사          V11 현금흐름표 기말현금 대사(회사별·연결)
  V12 자본변동표 대사(이익잉여금·OCI·비지배지분)              V13 공시 손익·포괄손익 귀속 합계
  V14 기간 연속성(전기말 = 당기초)
  V15 지배기업 개별 당기순이익·순자산 = 연결 지배기업 귀속(정책 check_parent_separate_tieout = v15, 지분법 장부 종속기업만일 때).
      차이는 REVIEW(회사 장부 오류 가능성) 와 차이 원인 후보
  V17 영업권 롤포워드(기초 + 취득 - 상각 - 손상 ± 환산 - 처분 - 지분변동 제거 = 기말)와 상각 후 잔액 독립 재계산(상각하는 종속기업)
  V18 자본거래 차액 누적 롤포워드(기초 누계 + 당기 이벤트 차액 = 기말 누계 = 연결조정 잔액), 지분변동 이벤트가 있을 때
  V19 단계취득 재측정 손익 독립 재계산(공정가치 - 연결상 장부금액, 이전 보유지분 OCI 재분류·대체), 단계취득이 있는 취득 기준일.
      지배력 상실(지배력상실 행): 처분손익 기준별 식 독립 재계산, 잔여 투자 금액(K-IFRS 공정가치, 일반기업회계기준 장부금액 승계식)
  V20 지배력 유지 지분거래 현금흐름: 재분류 줄이 재무활동, 지배기업 지분거래 줄이 연결에서 0.
      이자·배당 분류 정책(cf_interest_dividend 가 company_input 이 아닐 때): 이자·배당 줄 활동 = 정책 활동(독립 표)
  V40 내부 사채 의제상환 대차 차액 = 취득일 차액 또는 전기말 미상환 차액, 내부 리스 기초 누적 효과 = 전기말(내부사채·내부리스 시트)
  V21 PPA 차액 항목별 롤포워드(기초 + 취득 - 상각 - 실현 ± 환산 = 기말)와 실현 비율 입력 기준 독립 재계산(PPA실현 시트가 있는 종속기업)
  V22 관계기업·공동기업 지분법(관계기업이 있을 때): 투자주식 흐름(기초 + 지분법손익 + 지분법 기타포괄손익 + 장기투자지분 배분 변동 - 배당
      - 손상 + 환입 ± 환산 - 처분 = 기말)과 순자산 분석 잔액(지분율 x 순자산 + 공정가치 차액 잔액 + 투자차액 잔액 - 미실현 지분 - 손상 누계
      + 장기투자지분 배분 + 미인식 손실, 기말환율 환산) 독립 재계산. 영향력 상실 기간은 처분손익 기준식
  V26 기준일 간 지분율 변동 = 지분변동 이벤트(이벤트 없는 지분율 변동, 이월 지분율 불일치는 FAIL)
  V23 소유 행렬(소유관계 시트 다단계 구조): 유효지분율 e = d (I - A)^-1 독립 재계산, 0~1, 직접 비지배율 = 1 - 연결실체 보유분 합,
      (I - A) 가역, 순환 탐지, 최상위 지배기업 지정
  V24 다단계 귀속: 비지배 순이익 = Σ n_j X_j (X = (I - A)^-1 u, 전통법 선택 시 지배기업 열 포함), 지배 귀속 = u_P + Σ e_j u_j,
      지배 + 비지배 = 연결순이익. 다단계 구조에서 V07 독립 재계산은 비지배 = Σ n_j Y_j (Y 연립방정식), V08 은 V24 식
  V27 공시 줄 합계(G8 민감도로 추가): 공시 재무상태표 구분별 줄 합 = 구분 합계(자산, 부채, 자본), 공시 손익 줄 합 = 당기순이익
  V28 연결 현금흐름표 줄 대사(G8): 줄마다 회사 합 = 합산, 합산 + 내부거래 제거 + 손익조정 + 연결범위 = 연결, 줄 합 = 활동별 합계 = 순증감,
      기초 + 기초조정 + 순증감 + 환율변동효과 = 기말
  V29 환산 독립 재계산(G8): 회사별 자산·부채 = 기능통화 x 마감환율, 수익·비용 = 기능통화 x 평균환율(국내 1), 원 단위 반올림
  V30 PPA 상각 누계 독립 재계산(G8): 상각 항목별 누적 개월 = min(취득일부터 기준일까지 월수, 내용연수), 누적 상각(기능통화)
      = 공정가치 차액 x 누적 개월 / 내용연수. 처분 기간 제외. 월할 기준일을 결과에서 알 수 없으면 1~31일 중 하나로 설명되면 INFO
  V31 내부배당 제거 후 배당금수익 계정(배당 분개의 수익 계정) 연결 잔액이 차변이 아님(배당 시트 수취액 > 지배기업 장부 배당금수익, G8).
      허용 = 허용오차 + 지급회사 수(원 단위 반올림)
  V32~V35 입력 폴더 대사(G8 공백, verify_input.py): V32 환율(엔진 환율 = 입력, 평균환율 범위 REVIEW), V33 취득시 자본 이익잉여금,
      V34 내부거래 상계 계정별 독립 재계산, V35 미실현 재고 제거 독립 재계산. 입력 폴더는 --input, 없으면 결과 JSON 옆 input 폴더
  V05 확장(U15, 취득대가 시트): 종속기업 블록 투자주식 제거 = 취득대가 + 자본화 취득관련원가 + 장부 조건부대가 - 취득일 공정가치
  V41 우선주(U19, 우선주 시트): 우선주 몫 순이익(실4.14, 실4.15, 제1110호 B95), 우선주 몫 롤포워드, 취득일 비지배지분 독립 재계산.
      V08 비지배순이익 = 보통주 비율 x (조정 순이익 - 우선주 몫) + 우선주 비지배 비율 x 우선주 몫
  V42 측정기간 조정(U15): 확정 영업권 = 잠정 - 지배 몫 x Σ 차액 변동 x (1 - 세율), 비지배지분 같은 식, 잠정·확정 금액 = 입력,
      확정일 전 기준일 비교표시 재작성 INFO, 전기 이월 잠정 금액 재작성 개시 영업권 대사
  V43 조건부대가(U15): 부채 분류 연결 부채 = 기말 공정가치, 평가손익 = 누적 차이 변동. 자본 분류 재측정 손익 0
  V45 확정 연결재무제표 대사(04_전기연결 확정연결 시트가 있을 때): 확정 금액 - 엔진 재구성 금액 - 설명한 차이 가 중요성 금액(설정, 공란 = 허용오차)
      이하. 넘으면 FAIL(입력이나 엔진이 반영하지 못한 사실이 있다는 신호). 설명한 차이가 있으면 사유와 함께 REVIEW.
      엔진에만 있는 공시 줄(확정연결 시트에 같은 재무제표 줄이 있는 기준일)은 중요성 초과 시 REVIEW
REVIEW·INFO 는 실패로 보지 않는다.

usage: python verify_consol.py <result.json> [--report <out.json>] [--input <입력 폴더>]
"""
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import verify_input  # noqa: E402

PL = ('수익', '비용')


def _eval(nodes, leaves, src):
    """양식 노드를 독립으로 다시 계산한다(엔진 consol_fs._node_vals 와 별개 구현)."""
    vals = {}
    pending = list(nodes)
    for _ in range(len(nodes) + 1):
        rest = []
        for n in pending:
            t = n['type']
            if t == 'head':
                continue
            if t == 'leaves':
                vals[n['key']] = sum(x[1] for x in leaves.get(n['key'], []))
            elif t == 'value':
                vals[n['key']] = src[n['src']]
            elif t == 'sum' and all(x in vals for x in n['of']):
                vals[n['key']] = sum(vals[x] for x in n['of'])
            elif t in ('calc', 'check') and all(x in vals for x, _ in n['terms']):
                vals[n['key']] = sum(s * vals[x] for x, s in n['terms'])
            else:
                rest.append(n)
        pending = rest
    return vals


def _anchor(f, path):
    cur = f
    for p in path.split('.'):
        cur = cur[p]
    return cur


def form_checks(k, lab, f, add):
    import os
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    import consol_policy
    fv = f['form']
    form = consol_policy.load_form(fv['id'])
    src = dict(own_ni=f['own_ni'], nci_ni=f['nci_ni'], ni=f['ni'])
    src['nci.close'] = f['nci']['close']
    tag = f'{lab} [{form["titles"]["BS"]} {fv["id"]} 양식]'
    for st, code in (('bs', 'V04'), ('pl', 'V13')):
        vals = _eval(form[st], fv[st]['leaves'], src)
        for n in form[st]:
            if n['type'] == 'head':
                continue
            key = n['key']
            d = vals.get(key, 0) - fv[st]['vals'].get(key, 0)
            add(k, code, f'{tag} {n["label"].strip()} 재계산 = 엔진', d, key in vals and abs(d) < 0.5)
            if n.get('anchor'):
                d = vals.get(key, 0) - _anchor(f, n['anchor'])
                add(k, code, f'{tag} {n["label"].strip()} = 공시 합계({n["anchor"]})', d, abs(d) < 0.5)
            if n['type'] == 'check':
                add(k, code, f'{tag} {n["label"]}', vals.get(key), abs(vals.get(key, 1)) < 0.5)
        # 잎 줄 합계 = 엔진 공시 줄 합계 (분류 누락·중복 없음)
        if st == 'bs':
            tot = sum(x[1] for xs in fv['bs']['leaves'].values() for x in xs)
            ref = sum(x['amt'] for x in f['bs'] if not x.get('nci'))
        else:
            exp = set(form['pl_expense_groups'])
            tot = sum((-x[1] if g in exp else x[1]) for g, xs in fv['pl']['leaves'].items() for x in xs)
            ref = sum(x['inc'] for x in f['pl'])
        add(k, code, f'{tag} {st.upper()} 분류 잎 줄 합계 = 엔진 공시 줄 합계', tot - ref, abs(tot - ref) < 0.5)
    ce, cv = f['ce'], fv['ce']
    bsv = fv['bs']['vals']
    for c in cv['cols']:
        mv = sum(x.get(c, 0) for x in cv['mv'].values())
        d = cv['open'][c] + mv - cv['close'][c]
        lvl = 'FAIL' if ce['src'] != '역산' else 'INFO'
        add(k, 'V12', f'{tag} 자본변동표 {c} 기초 + 변동 - 기말', d, abs(d) < 0.5, level=lvl)
        d = cv['close'][c] - bsv.get(c, 0)
        add(k, 'V12', f'{tag} 자본변동표 {c} 기말 = 재무상태표', d, abs(d) < 0.5)
    d = ce['close_nci'] - bsv.get('비지배지분', 0)
    add(k, 'V12', f'{tag} 자본변동표 비지배지분 기말 = 재무상태표', d, abs(d) < 0.5)


def _months(a, b, half):
    """a 부터 b 까지 상각 개월 수(양 끝 달 포함, 시작일이 half 일 초과면 시작 달 제외, 종료일이 half 일 미만이면 종료 달 제외)."""
    if b < a:
        return 0
    n = (b.year - a.year) * 12 + (b.month - a.month) + 1
    n -= 1 if a.day > half else 0
    n -= 1 if b.day < half else 0
    return max(n, 0)


def _am_months(a, b, half, unit='월'):
    """영업권·공정가치 차액 상각 개월. 반월이면 매월 15일까지와 16일부터를 반 달씩 하나씩 센다(엔진과 다른 방식의 독립 계산)."""
    if unit != '반월':
        return _months(a, b, half)
    import datetime as dt
    if b < a:
        return 0
    n = 0
    y, mth = a.year, a.month
    nx = b + dt.timedelta(days=1)
    while (y, mth) <= (nx.year, nx.month):
        for d0, d1 in ((1, 15), (16, 31)):
            begun = (y, mth, d1) >= (a.year, a.month, a.day)          # 시작일이 이 반월 안이거나 그 전
            past = (nx.year, nx.month, nx.day) > (y, mth, d1) or (d0 == 16 and (nx.year, nx.month) > (y, mth))
            n += 1 if begun and past else 0
        y, mth = (y + 1, 1) if mth == 12 else (y, mth + 1)
    return n / 2


def _fv_rem_v(items, acq, end, half):
    import datetime as dt
    tot = 0.0
    for it in items:
        st = dt.date.fromisoformat(it['start']) if it.get('start') else acq
        if it['amort'] and it['life'] > 0:
            mon = min(_months(st, end, half), it['life'] - it.get('m0', 0))
            tot += it['fvd'] * (1 - it['tax']) * (1 - (it.get('m0', 0) + mon) / it['life'])
        else:
            tot += it['fvd'] * (1 - it['tax']) * (1 - sum(q for t_, q in (it.get('real') or ()) if t_ <= end.isoformat()))
    return tot


def v22(k, lab, P, meta, add, tol):
    """V22 관계기업 지분법 흐름과 순자산 분석 독립 재계산."""
    import datetime as dt
    for a, x in sorted((P.get('assoc') or {}).items()):
        d = x.get('disp') or {}
        flow = (x['inv_open'] + x['pl'] + x['oci_r'] + x['oci_n'] + x['dlti'] - x['div'] - x['imp'] + x['rev'] + x['fx']
                - (d.get('out', 0) if d else 0))
        add(k, 'V22', f'{lab} {a} 투자주식 흐름(기초 + 지분법손익 + 기타포괄손익 + 장기투자지분 배분 - 배당 - 손상 + 환입 ± 환산 - 처분 = 기말)',
            round(flow - x['inv'], 2), abs(flow - x['inv']) < 0.5)
        if d.get('typ'):
            # 영향력 유지 지분율 변동(추가취득·유상증자·유상감자) 독립 재계산
            if d['p1'] < d['p0']:
                ia = d['inv_t'] * d['p1'] / d['p0'] + d['p1'] * d['dna']
                gi = ia - d['inv_t'] - d['Cp'] + d['Cr'] + d['R_out']
                dgi = 0.0
            else:
                dgi = d['Cp'] - d['Cr'] - (d['p1'] * (d['na_b'] + d['dna']) - d['p0'] * d['na_b'])
                ia = d['inv_t'] + d['Cp'] - d['Cr'] + max(-dgi, 0)
                gi = max(-dgi, 0)
            add(k, 'V22', f'{lab} {a} {d["typ"]} 지분율 {d["p0"]:.4%} 에서 {d["p1"]:.4%}: 변동 후 투자주식(감소 = 장부 x p1/p0 + p1 x 순자산 변동, '
                '증가 = 장부 + 납입 - 수령 + 염가매수) 독립 재계산', round(ia - d['inv_after'], 2), abs(ia - d['inv_after']) <= 1)
            add(k, 'V22', f'{lab} {a} {d["typ"]} 손익(감소 = 변동 후 - 직전 - 납입 + 수령 + 재분류 기타포괄손익, 증가 = 염가매수) 독립 재계산',
                round(gi - d['gain'], 2), abs(gi - d['gain']) <= 1)
            add(k, 'V22', f'{lab} {a} {d["typ"]} 추가 투자차액 = 납입 - 수령 - (p1 x 변동 후 순자산 - p0 x 변동 전 순자산) 독립 재계산',
                round(max(dgi, 0) - d['dg'], 4), abs(max(dgi, 0) - d['dg']) < 0.01)
        if x['lost']:
            g = d['C'] + d['t_r'] - d['inv_t'] + d['R_out'] + (d['N_out'] if d.get('n_recycle') else 0)
            add(k, 'V22', f'{lab} {a} 영향력 상실 처분손익 = 대가 + 잔여지분 - 처분 직전 장부금액 + 재분류 기타포괄손익', round(g - d['gain'], 2),
                abs(g - d['gain']) < 0.5)
            continue
        acq = dt.date.fromisoformat(x['acq'])
        end = dt.date.fromisoformat(x['end'])
        p = x['p']
        fv = _fv_rem_v(x['fv_items'], acq, end, x['half'])
        g0 = max(x['cost'] / x['acq_rate'] - x['p_acq'] * (x['na0'] + _fv_rem_v(x['fv_items'], acq, acq, x['half'])), 0.0)
        gsc = x.get('gsc', p / x['p_acq'])     # 지분율 감소 비율 누적(추가 지분은 아래 트랜치로 따로)
        g_tr = 0.0
        for t_ in x.get('tr') or []:
            td = dt.date.fromisoformat(t_['date'])
            g_tr += t_['g'] * ((1 - min(_months(td, end, x['half']), x['life_m']) / x['life_m']) if x['life_m'] else 1.0)
        if x['life_m'] and x['g_imp'] == 0 and x['src'] != '재구성':
            mon = min(_months(acq, end, x['half']), x['life_m'])
            g = g0 * (1 - mon / x['life_m']) * gsc + g_tr
        elif x['gw_on'] and x['life_m']:
            g = x['g_rem']          # 손상 후 잔여 내용연수 상각, 재구성 기초: 엔진 잔액(상각 누계) 사용
        else:
            g = g0 * gsc - x['g_imp'] + g_tr
        rc = x['rc']
        # 피투자자 순자산은 기초 + 당기순이익 + 기타포괄손익 변동 - 지급 배당(수취 배당 / 지분율)으로 다시 세운다. 보고 순자산과 다르면
        # 증자·감자 등 순자산 직접 변동(범위 밖) REVIEW
        na_i = (x['na_open'] + x['ni'] + (x['R'] - x['R_open']) + (x['N'] - x['N_open']) - (x['div'] / (p * x['ra']) if p and x['ra'] else 0)
                + x.get('dna', 0))
        dna = round(p * (x['na'] - na_i) * rc, 2)
        if abs(dna) > max(tol, 1):
            add(k, 'V22', f'{lab} {a} 피투자자 순자산 변동 = 당기순이익 + 기타포괄손익 변동 - 배당(지분 환산 차이)', dna, False, level='REVIEW',
                note='증자·감자·자기주식 등 피투자자 자본거래 또는 배당 입력 확인(지분율 변동 없는 자본거래는 범위 밖)')
        comp = round(p * (x['na'] if x['foreign'] else na_i) * rc + p * fv * rc + g * rc)
        bal = comp - sum(x['u']) - x['imp_ot'] + sum(x['lti']) + x['lunrec']
        years = max(1, end.year - acq.year + 1)
        lim = max(tol, 0.5 * 8 * years)
        add(k, 'V22', f'{lab} {a} 투자주식 = 지분율 x 순자산 + 공정가치 차액 잔액 + 투자차액 잔액 - 미실현 - 손상 + 장기투자지분 배분 + 미인식 손실'
            '(독립 재계산)', round(bal - x['inv'], 2), abs(bal - x['inv']) <= lim, note=f'허용 {lim} (반올림 줄 수 x 경과 연수)')
        ag = x['g_rem'] - g
        if x['life_m'] and x['g_imp'] == 0 and x['src'] != '재구성':
            add(k, 'V22', f'{lab} {a} 투자차액 상각 후 잔액(기능통화) 독립 재계산 = 엔진', round(ag, 4), abs(ag) < 0.01)


def v17(k, lab, P, meta, add):
    import datetime as dt
    for s in P['scope'][1:]:
        g = P['info'][s].get('gw')
        if not g:
            continue
        roll = g['open'] + g['acq'] - g['amort'] - g['imp'] + g['fx'] - g['disp'] - g.get('eqtx', 0) - g['close']
        add(k, 'V17', f'{lab} {s} 영업권 롤포워드(기초 + 취득 - 상각 - 손상 ± 환산 - 처분' + (' - 지분변동 제거' if 'eqtx' in g else '')
            + ' - 기말)', roll, abs(roll) < 0.5)
        co = meta['co'][s]
        if not g['life_m']:
            # 상각하지 않는 영업권(K-IFRS)의 손상 입력(U11): 기말 = (취득 영업권 - 기초 손상 누계 - 당기 손상 입력) x 환율
            rate = P['tr'][s]['rc'] if co['foreign'] else co['acq_rate']
            net = round((g['gw_fc'] - g['imp_open_fc'] - g['imp_in']) * rate)
            got = g['close'] + g['disp'] if 'disp' in P['info'][s] else g['close']
            add(k, 'V17', f'{lab} {s} 영업권 = 취득 영업권 - 손상차손 누계(입력값) 독립 재계산', got - net, abs(got - net) <= 2 if co['foreign'] else 1)
            continue
        if g['imp_fc']:
            add(k, 'V17', f'{lab} {s} 영업권 상각 후 잔액 독립 재계산', '', False, level='INFO', note='손상 이후 기간은 잔액 / 남은 개월 상각(롤포워드만 대사)')
            continue
        acq = dt.date.fromisoformat(co['acq'][:10])
        if g['basis'] == '연할':
            y = acq.year if acq.month >= g['sm'] else acq.year - 1
            acq = dt.date(y, g['sm'], 1)
        disp = co.get('disp')
        end = dt.date.fromisoformat(disp[:10]) if (disp and 'disp' in P['info'][s]) else dt.date.fromisoformat(P['date'][:10])
        cum = min(_am_months(acq, end, g['half'], g.get('unit', '월')), g['life_m'])
        if co['foreign']:
            net = round(g['gw_fc'] * (1 - cum / g['life_m']) * P['tr'][s]['rc'])
            tol = 2
        else:
            gw0 = round(g['gw_fc'] * co['acq_rate'])
            net = gw0 - round(gw0 * cum / g['life_m'] + 1e-9)
            tol = 1
        got = g['close'] + g['disp'] if 'disp' in P['info'][s] else g['close']
        add(k, 'V17', f'{lab} {s} 영업권 상각 후 잔액 = 취득 영업권 x (1 - {cum}/{g["life_m"]}개월) 독립 재계산', got - net,
            abs(got - net) <= tol, note=f'{g["basis"]}, 허용 {tol}' + (', 처분 직전 잔액' if 'disp' in P['info'][s] else ''))


def v21(k, lab, P, meta, add):
    """V21 PPA 차액 항목별 롤포워드(비상각 항목 실현 이벤트가 있는 종속기업): 기초 + 취득 - 상각 - 실현 ± 환산 = 기말,
    기말 = (차액 x (1 - 실현 비율 입력 누계) - 상각 누계) x 환율 독립 재계산."""
    import datetime as dt
    for s in P['scope'][1:]:
        rf = P['info'][s].get('ppa_rf')
        if not rf or 'disp' in P['info'][s]:
            continue
        co = meta['co'][s]
        acq = dt.date.fromisoformat(co['acq'][:10])
        for x in rf:
            roll = x['open'] + x['acq'] - x['amort'] - x['real'] + x['fx'] - x['close']
            add(k, 'V21', f'{lab} {s} PPA {x["item"]} 롤포워드(기초 + 취득 - 상각 - 실현 ± 환산 - 기말)', roll, abs(roll) < 0.5)
            rem = x['fvd'] * (1 - x['q_in'])
            if x['amort_on'] and x['life'] > 0:
                rem -= x['fvd'] * min(_am_months(acq, dt.date.fromisoformat(x['end']), x['half'], x.get('unit', '월')), x['life']) / x['life']
            rate = P['tr'][s]['rc'] if co['foreign'] else co['acq_rate']
            exp = round(rem * rate)
            add(k, 'V21', f'{lab} {s} PPA {x["item"]} 기말 = 차액 x (1 - 실현 비율 {x["q_in"]:.4f}) - 상각 누계(독립 재계산)', x['close'] - exp,
                abs(x['close'] - exp) <= (2 if co['foreign'] else 1))
            if abs(x['rl'] - x['q_in']) > 1e-9:
                add(k, 'V21', f'{lab} {s} PPA {x["item"]} 실현 비율 누계 = 입력 누계', round(x['rl'] - x['q_in'], 6), False)


def v40(k, lab, P, add, tol):
    """V40 내부거래 유형 확장(U16): 내부 사채 대차 차액 = 취득일 차액(취득 연도) 또는 전기말 미상환 차액, 내부 리스 대차 차액 = 전기말 누적 효과."""
    x = P.get('ic_rows') or {}
    for b in x.get('bond', []):
        if b['new']:
            exp = -(b['B0'] - b['C0'])
            add(k, 'V40', f'{lab} 내부사채 {b["no"]} 사채 - 투자채권 + 이자수익 - 이자비용 = 취득일 사채 장부금액 - 취득가', b['plug'] - exp,
                abs(b['plug'] - exp) < max(tol, 1), note='취득 연도 상환손익 = 대차 차액')
        elif b['exp_plug'] is not None:
            add(k, 'V40', f'{lab} 내부사채 {b["no"]} 개시 이익잉여금 = 전기말 미상환 차액', b['plug'] - b['exp_plug'], abs(b['plug'] - b['exp_plug']) < max(tol, 1))
        else:
            add(k, 'V40', f'{lab} 내부사채 {b["no"]} 개시 이익잉여금 {-b["plug"]:,.0f}(전기 이월 없음, 대사 생략)', '', False, level='INFO')
    for e in x.get('lease', []):
        if e['exp_X'] is None:
            add(k, 'V40', f'{lab} 내부리스 {e["no"]} 기초 누적 효과 {-e["X"]:,.0f}(전기 이월 없음, 대사 생략)', '', False, level='INFO')
        elif e['new']:
            add(k, 'V40', f'{lab} 내부리스 {e["no"]} 개시 연도 대차 차액 0(사용권자산 = 리스부채 + 감가상각비 + 이자비용 - 리스수익)', e['X'],
                abs(e['X']) < max(tol, 1), level='REVIEW', note='리스개설직접원가·선급 리스료가 있으면 차이')
        else:
            add(k, 'V40', f'{lab} 내부리스 {e["no"]} 기초 누적 효과 = 전기말', e['X'] - e['exp_X'], abs(e['X'] - e['exp_X']) < max(tol, 1))


def v26(k, lab, P, prev, add):
    """지분율 사슬: 회사 시트(취득일) 지분율, 이벤트 지분율(전, 후), 이월 지분율, 다음 기준일 기초 지분율이 이어지는지."""
    for s in P['scope'][1:]:
        ev = P['info'][s].get('ev')
        if not ev:
            continue
        add(k, 'V26', f'{lab} {s} 이벤트 지분율(전) = 직전 지분율(이벤트 없는 지분율 변동 없음)', len(ev['chain_bad']), not ev['chain_bad'],
            note='; '.join(f"{x['date']} {x['row']}행 입력 {x['input']:.4%}, 직전 {x['expected']:.4%}" for x in ev['chain_bad'])[:300])
        p = ev['share_acq']
        for x in ev['chain']:
            if x['date'] < P['fy_start']:
                p = x['p1']
        if P['info'][s]['open_src'] == '취득일':
            p = ev['share_acq']
        add(k, 'V26', f'{lab} {s} 기초 지분율 = 회사 시트 지분율과 이전 이벤트 사슬', ev['p_open'] - p, abs(ev['p_open'] - p) < 1e-9)
        if ev['carry_share'] is not None:
            d = ev['carry_share'] - ev['p_open']
            add(k, 'V26', f'{lab} {s} 전기 이월 지분율 = 이벤트 사슬 기초 지분율', d, abs(d) < 1e-9,
                note='이월 지분율과 다름: 지분변동 시트에 이전 연도 이벤트가 빠졌거나 회사 시트 지분율이 취득일 지분율이 아님')
        q = ev['p_open']
        for x in ev['events']:
            q = x['p1']
        add(k, 'V26', f'{lab} {s} 기말 지분율 = 기초 + 당기 이벤트', ev['p_end'] - q, abs(ev['p_end'] - q) < 1e-9)
        if prev is not None and (prev['info'].get(s) or {}).get('ev') and P['fy_start'] > prev['date']:
            d = ev['p_open'] - prev['info'][s]['ev']['p_end']
            add(k, 'V26', f'{lab} {s} 기초 지분율 = 전기말 지분율', d, abs(d) < 1e-9)


def v18(k, lab, P, prev, add):
    x = P.get('eqtx')
    if not x:
        return
    E = P['entries']
    for a in x['accts']:
        mv = sum(e['split'].get(a, 0) for e in x['events'])
        d = x['open'].get(a, 0) + mv - x['close'].get(a, 0)
        add(k, 'V18', f'{lab} 자본거래 차액({a}) 기초 누계 + 당기 이벤트 - 기말 누계', d, abs(d) < 0.5)
        bal = -sum(e['amt'] for e in E if e['acct'] == a and e['kind'] == '지분변동')
        d = bal - x['close'].get(a, 0)
        add(k, 'V18', f'{lab} 자본거래 차액({a}) 기말 누계 = 연결조정 잔액(개시 이월 + 당기)', d, abs(d) < 0.5)
        if prev is not None and prev.get('eqtx') and P['fy_start'] > prev['date']:
            d = x['open'].get(a, 0) - prev['eqtx']['close'].get(a, 0)
            add(k, 'V18', f'{lab} 자본거래 차액({a}) 기초 누계 = 전기말', d, abs(d) < 0.5)
    for e in x['events']:
        d = sum(e['split'].values()) - e['amount']
        add(k, 'V18', f"{lab} {e['s']} {e['date']} 자본거래 차액 배분 합계 = 차액", d, abs(d) < 0.5)
        if len(x['accts']) > 1 and e['amount'] >= 0:
            add(k, 'V18', f"{lab} {e['s']} {e['date']} 차액 이익은 연결자본잉여금", e['split'].get(list(x['accts'])[0], 0) - e['amount'],
                e['split'].get(list(x['accts'])[0], 0) == e['amount'])


# V20 이자·배당 분류 독립 표(엔진 consol_policy 와 별개): 정책 값별 (이자수취, 이자지급, 배당수취, 배당지급) 활동
_CF_ID = {'kgaap_fixed': ('영업', '영업', '영업', '재무'), 'all_operating': ('영업', '영업', '영업', '영업'),
          'investing_financing': ('투자', '재무', '투자', '재무')}
_CF_TAG = {'이자수취': 0, '이자지급': 1, '배당수취': 2, '배당지급': 3}


def _cf_kind(item, tag):
    if tag in _CF_TAG:
        return _CF_TAG[tag]
    nm = item.replace(' ', '')
    rec, pay = ('수취', '수입', '받은'), ('지급', '지출', '납부')
    for j, (w, vs) in enumerate((('이자', rec), ('이자', pay), ('배당', rec), ('배당', pay[:2]))):
        if w in nm and any(v in nm for v in vs):
            return j
    return None


def v20_id(k, lab, P, add):
    """V20 확장(U05): 이자·배당 줄의 연결 현금흐름표 활동 = 정책 활동."""
    cf = P['cf']
    x = cf.get('idpol')
    if not x or cf.get('omitted'):
        return
    tgt = _CF_ID.get(x['value'])
    add(k, 'V20', f'{lab} 이자·배당 현금흐름 정책 {x["value"]} 목표 활동 = 독립 표', x['value'], tgt is not None
        and all(x['targets'].get(lb) == a for lb, a in zip(('이자 수취', '이자 지급', '배당 수취', '배당 지급'), tgt)))
    if tgt is None:
        return
    for ln in cf['lines']:
        j = _cf_kind(ln['item'], x['tags'].get(ln['item'], ''))
        if j is not None and ln['act'] in ('영업', '투자', '재무'):
            add(k, 'V20', f'{lab} 이자·배당 줄 {ln["item"]} 활동 = 정책({tgt[j]})', ln['act'], ln['act'] == tgt[j])


def v20(k, lab, P, add):
    v20_id(k, lab, P, add)
    cf = P['cf']
    x = cf.get('eqtx')
    if not x or cf.get('omitted'):
        return
    for ln in cf['lines']:
        if ln['item'] == x['fin_item']:
            add(k, 'V20', f'{lab} 지배력 유지 지분거래 현금 줄 {ln["item"]} 활동 = 재무', ln['act'], ln['act'] == '재무')
    par = P['scope'][0]
    for it in x['items']:
        v = sum(ln['cos'].get(par, 0) + ln['scope'] for ln in cf['lines'] if ln['item'] == it)
        add(k, 'V20', f'{lab} 지배기업 지분거래 줄 {it} 지배기업 금액 재분류 후 0', v, abs(v) < 0.5)


def v05_step(k, lab, P, meta, add):
    """V05 확장(단계취득): 투자자본상계의 투자주식 = 이전 보유지분 공정가치 + 추가 대가, 단계취득 분개 투자주식 = 그 금액 - 장부 투자주식."""
    for s in P['scope'][1:]:
        x = P['info'][s].get('step')
        if not x or x.get('sec') != '취득시점':
            continue
        inv = meta['co'][s]['inv_acct']
        E = [e for e in P['entries'] if e['blk'] == s and e['acct'] == inv]
        acq = -sum(e['amt'] for e in E if e['kind'] == '투자자본상계')
        exp = round(x['fv'] + x['C'])
        add(k, 'V05', f'{lab} {s} 단계취득 상계 투자주식 = 이전 보유지분 공정가치 + 추가 대가', acq - exp, abs(acq - exp) < 0.5)
        dr = sum(e['amt'] for e in E if e['kind'] == '단계취득')
        exp2 = exp - round(meta['co'][s]['cons'])
        add(k, 'V05', f'{lab} {s} 단계취득 투자주식 조정 = (공정가치 + 추가 대가) - 지배기업 장부 투자주식', dr - exp2, abs(dr - exp2) < 0.5)


def v19(k, lab, P, meta, add):
    """단계취득 재측정 손익 독립 재계산. 입력값(공정가치, 장부금액, 지분법 누계, OCI)에서 다시 계산해 분개 합계와 대사."""
    for s in P['scope'][1:]:
        x = P['info'][s].get('step')
        if not x or x.get('sec') != '취득시점':
            continue
        adj = (x['re_open'] + x['oci_open'] + x['pl_cur'] + x['oci_cur'] - x['div_cur']) if x['loc'] == 'con' else 0
        adj -= x.get('sep_gain', 0)          # 지배기업 별도 장부 대체손익(누적원가 전환): 연결상 장부금액 = 장부금액 - 대체손익
        g = round(x['fv'] - (x['bv_sep'] + adj))
        t = round(x['oci_open'] + x['oci_cur'] + (g if x['dest'] == 'oci' else 0))
        exp_pl = (g if x['dest'] == 'pl' else 0) + (t if x['treat'] == 'recycle' else 0)
        if x.get('sep_gain') and x.get('sep_acct') == x['gain_acct']:
            exp_pl -= x['sep_gain']          # 대체손익 제거 줄이 재측정손익과 같은 계정이면 그 금액만큼 줄어든다
        E = [e for e in P['entries'] if e['blk'] == s and e['kind'] == '단계취득']
        got_pl = -sum(e['amt'] for e in E if e['acct'] == x['gain_acct'])
        add(k, 'V19', f'{lab} {s} 단계취득 당기손익 = 재측정 차손익 + 기타포괄손익 재분류(독립 재계산)', got_pl - exp_pl, abs(got_pl - exp_pl) < 0.5,
            note=f'재측정 {g:,.0f} = 공정가치 {x["fv"]:,.0f} - 연결상 장부금액 {x["bv_sep"] + adj:,.0f}')
        if x['dest'] == 'oci':
            got = -sum(e['amt'] for e in E if e['acct'] == x['oci_acct'] and not e.get('oci'))
            add(k, 'V19', f'{lab} {s} 단계취득 재측정 차손익(기타포괄손익)', got - g, abs(got - g) < 0.5)
        if x['treat'] == 'transfer' and t:
            got = sum(e['amt'] for e in E if e['acct'] == x['oci_acct'] and e.get('oci') == 'STEP_TR')
            add(k, 'V19', f'{lab} {s} 단계취득 기타포괄손익 이익잉여금 대체', got - t, abs(got - t) < 0.5)


def v19_loss(k, lab, P, meta, add):
    """V19 확장(지배력 상실, 지분변동 시트 지배력상실 행): 처분손익을 기준별 식으로 다시 계산해 엔진 대차 차액과 대사하고
    잔여 투자 금액을 대사한다. 엔진은 처분 블록 대차 차액(종속기업처분손익 조정)으로 처분손익을 내므로 식 계산과 경로가 다르다.
      K-IFRS(공정가치): G = 처분대가 + 잔여지분 공정가치 - (연결상 순자산 지배 몫 + 영업권) + 재분류 OCI
      일반기업회계기준(장부금액 승계): G = 처분대가 - (연결상 순자산 지배 몫 + 영업권) x d/p + 재분류 OCI(처분비율)
      잔여 투자: K-IFRS 공정가치, 일반기업회계기준 (연결상 순자산 지배 몫 + 영업권) x r/p"""
    for s in P['scope'][1:]:
        x = (P['info'][s].get('disp') or {}).get('loc')
        if not x:
            continue
        E = [e for e in P['entries'] if e['blk'] == s and e['sec'] == '처분' and e['kind'] == '처분']
        rec = sum(e['amt'] for e in E if e.get('oci') == 'RECYCLE')       # 차변(OCI 누계 감소) = 처분손익 증가
        base = x['na_p'] + x['gw']
        if x['r'] > 0 and x['fair']:
            exp = x['C'] + x['fv'] - base + rec
            f = '처분대가 + 잔여지분 공정가치 - (순자산 지배 몫 + 영업권) + 재분류 OCI'
        else:
            exp = x['C'] - base * x['d'] / x['p'] + rec
            f = '처분대가 - (순자산 지배 몫 + 영업권) x d/p + 재분류 OCI'
        got = x['G_sep'] - x['plug']
        add(k, 'V19', f'{lab} {s} 지배력 상실 처분손익 = {f}(독립 재계산)', round(got - exp, 2), abs(got - exp) < 1,
            note=f'엔진 {got:,.0f} = 지배기업 장부 {x["G_sep"]:,.0f} - 조정 {x["plug"]:,.0f}, 식 {exp:,.0f}')
        if x['r'] > 0:
            exp_r = round(x['fv']) if x['fair'] else base * x['r'] / x['p']
            got_r = sum(e['amt'] for e in E if e['acct'] == x['acct_con'] and e['sub'].startswith('잔여지분 인식'))
            add(k, 'V19', f'{lab} {s} 잔여 투자 = ' + ('상실일 공정가치' if x['fair'] else '(순자산 지배 몫 + 영업권) x r/p(장부금액 승계)'),
                round(got_r - exp_r, 2), abs(got_r - exp_r) < 1)
        if x['f_oci'] != 1:
            keep = x['cta_keep'] + sum(x['oci_keep'].values())
            add(k, 'V19', f'{lab} {s} 지배력 상실 기타포괄손익 처분비율 실현 후 잔여 몫(r/p)', keep, True, level='INFO')


def v15(k, lab, P, meta, add):
    pol = meta.get('policy')
    if not pol or pol['fields'].get('check_parent_separate_tieout') != 'v15':
        return
    subs = P['scope'][1:]
    eqs = [s for s in subs if 'eqm' in P['info'][s]]
    if not eqs:
        return
    non = [s for s in subs if s not in eqs]
    if non:
        add(k, 'V15', f'{lab} 지배기업 개별 = 연결 지배지분 대사 생략', len(non), False, level='INFO',
            note='지분법 원가 환원을 하지 않은 종속기업(원가 장부 또는 처분 기간): ' + ', '.join(non))
        return
    acc = meta['acc']
    tol = max(meta['tol'], 0.5)
    pt = P['tr'][meta['parent']]
    p_ni = pt['ni']
    p_na = sum(v for a, v in pt['krw'].items() if acc.get(a, {}).get('type') in ('자산', '부채'))
    f = P['fs']
    o_ni = f['own_ni']
    o_eq = f['bs_tot']['자본'] - f['nci']['close']
    d_ni, d_na = p_ni - o_ni, p_na - o_eq
    hints = []
    if d_ni or d_na:
        E = P['entries']
        kinds = {e['kind'] for e in E}
        if any(P['info'][s]['eqm']['book'] <= 0 for s in eqs):
            hints.append('지분법 중지(투자주식 장부금액 0 이하, 미인식 손실)')
        lives = (pol.get('params') or {}).get('goodwill_useful_life_years') or {}
        if pol['fields'].get('goodwill_amortization') != 'none' and any(s not in lives and '*' not in lives for s in eqs):
            hints.append('연결 영업권 내용연수 미입력(연결은 상각 안 함, 지분법은 투자차액 상각)')
        else:
            hints.append('투자차액 상각 내용연수·기간 기준이 연결 영업권과 다름')
        if kinds & {'미실현재고', '미실현유형자산'}:
            hints.append('내부거래 미실현손익(하향 전액·상향 지분율) 지분법 반영액')
        if 'PPA상각' in kinds:
            hints.append('공정가치 차액 상각·세효과 지분법 반영액')
        if '외부차이이연법인세' in kinds:
            hints.append('종속기업 투자 일시적차이 이연법인세(연결 조정에만 있음)')
        if '수기조정' in kinds:
            hints.append('수기조정')
        if any(a in P['cons'] and P['cons'][a] for a in ('내부거래 불일치(채권채무, 검토)', '내부거래 불일치(손익, 검토)')):
            hints.append('내부거래 불일치 검토 계정')
        hints.append('지분법 시트 누계 입력 또는 회사 장부 지분법 계산 오류')
        if d_ni and abs(d_na - d_ni) < tol:
            hints.insert(0, '순자산 차이 = 당기순이익 차이(당기분)')
        elif not d_ni:
            hints.insert(0, '당기순이익 일치, 순자산 차이는 기초 누적 또는 자본변동')
    note = ('차이 원인 후보: ' + '; '.join(hints)) if hints else ''
    add(k, 'V15', f'{lab} 지배기업 개별 당기순이익 = 연결 당기순이익 지배기업 귀속', d_ni, abs(d_ni) < tol, level='REVIEW', note=note)
    add(k, 'V15', f'{lab} 지배기업 개별 순자산 = 연결 지배기업지분', d_na, abs(d_na) < tol, level='REVIEW', note=note)


def _gauss(M, b):
    """가우스 소거(엔진 consol_structure._solve 와 별개 구현). 특이하면 None."""
    n = len(M)
    a = [[float(x) for x in M[i]] + [float(b[i])] for i in range(n)]
    for c in range(n):
        p = max(range(c, n), key=lambda r: abs(a[r][c]))
        if abs(a[p][c]) < 1e-12:
            return None
        a[c], a[p] = a[p], a[c]
        for r in range(c + 1, n):
            f = a[r][c] / a[c][c]
            for j in range(c, n + 1):
                a[r][j] -= f * a[c][j]
    x = [0.0] * n
    for i in range(n - 1, -1, -1):
        x[i] = (a[i][n] - sum(a[i][j] * x[j] for j in range(i + 1, n))) / a[i][i]
    return x


def _attr(subs, Am, u, extra=None):
    """X_j = u_j + Σ_k a_jk X_k (extra = (parent, d, b, uP) 면 지배기업 열 포함). 반환 dict 또는 None."""
    nodes = ([extra[0]] if extra else []) + list(subs)
    ix = {x: i for i, x in enumerate(nodes)}
    n = len(nodes)
    M = [[1.0 if i == j else 0.0 for j in range(n)] for i in range(n)]
    rhs = [0.0] * n
    for s in subs:
        rhs[ix[s]] = u.get(s, 0)
        for k_, a in (Am.get(s) or {}).items():
            if k_ in ix:
                M[ix[s]][ix[k_]] -= a
    if extra:
        P_, d, b, uP = extra
        rhs[ix[P_]] = uP
        for s in subs:
            M[ix[P_]][ix[s]] -= d.get(s, 0)
        for s, bs in b.items():
            if s in ix:
                M[ix[s]][ix[P_]] -= bs
    x = _gauss(M, rhs)
    return None if x is None else {nd: x[ix[nd]] for nd in nodes}


def v23(R, add):
    """V23 소유 행렬 검사(실행 전체 1회)."""
    st = R['meta'].get('structure')
    if not st:
        return
    subs = st['subs']
    Am, d = st['A'], st['d']
    ix = {s: i for i, s in enumerate(subs)}
    n = len(subs)
    # e = d (I - A)^-1  <=>  (I - A)^T e = d
    M = [[(1.0 if i == j else 0.0) - (Am.get(subs[j]) or {}).get(subs[i], 0) for j in range(n)] for i in range(n)]
    e = _gauss(M, [d.get(s, 0) for s in subs]) if n else []
    add(-1, 'V23', '소유 행렬 (I - A) 가역(독립 재계산)', 0 if e is not None else 1, e is not None)
    for s in subs:
        if e is None:
            break
        es = e[ix[s]]
        add(-1, 'V23', f'{s} 유효지분율 독립 재계산 = 엔진', round(es - st['e'][s], 9), abs(es - st['e'][s]) < 1e-9)
        add(-1, 'V23', f'{s} 유효지분율 0 이상 1 이하', round(es, 9), -1e-9 <= es <= 1 + 1e-9)
        ns = 1 - d.get(s, 0) - sum((Am.get(h) or {}).get(s, 0) for h in subs)
        add(-1, 'V23', f'{s} 직접 비지배율 = 1 - 연결실체 보유분 합', round(ns - st['n'][s], 9), abs(ns - st['n'][s]) < 1e-9 and ns >= -1e-9)
    for msg, v, ok, lvl in st['v23']:
        add(-1, 'V23', msg, v, ok, level=lvl)
    for c in st['scc']:
        add(-1, 'V23', f'순환 탐지: {", ".join(c)}', len(c), False, level='INFO')
    add(-1, 'V23', f'최상위 지배기업 {R["meta"]["parent"]} 지정(설정 지배기업 회사코드)', R['meta']['parent'], R['meta']['parent'] not in subs)


def v24(k, lab, P, meta, add, tol):
    """V24 다단계 귀속과 V07 다단계 독립 재계산. 다단계 구조가 아니면 False(종전 V07·V08 식)."""
    st = meta.get('structure')
    mt = P.get('mt')
    if not st or not mt:
        return False
    f = P['fs']
    E = P['entries']
    A = meta['A']
    acc = meta['acc']
    Am, d, e, nn = st['A'], st['d'], st['e'], st['n']
    S = mt['subs']
    subs = [s for s in st['subs'] if s in S]
    # 처분 기간 종속기업(mt 원천에서 빠짐): 처분일까지 조정 순이익을 귀속 합계에 넣는다. 다른 종속기업과 보유 관계가 없을 때만
    # (보유 관계가 있는 다단계 종속기업 처분은 V01 범위 밖)
    linked = {x for s_, row in Am.items() for x, a in (row or {}).items() if a} | {s_ for s_, row in Am.items() if any((row or {}).values())}
    # 종속기업 묶음 전체 처분(M21, st['group_disp']): 묶음 회사끼리의 보유 관계로 귀속 X 를 따로 푼다
    gd = set(st.get('group_disp') or ())
    gtop = {h for s_ in gd for h in st['subs'] if (Am.get(h) or {}).get(s_)}
    grp = gd | {h for h in gtop if h not in gd}
    disp = [s for s in P['scope'][1:] if s not in S and s in st['subs'] and 'disp' in (P['info'].get(s) or {}) and (s not in linked or s in grp)]
    nlines = sum(1 for x in E if x['acct'] == A['NCI'])
    # 귀속 원천 u_j = 조정 순이익 - 보유분 영업권 상각 몫(보유회사 귀속)
    u = {s: S[s]['ni_adj'] for s in subs}
    for s in subs:
        G = sum(S[s]['gw_parts'].values())
        if S[s]['gw_amort'] and G > 0:
            for h, v in S[s]['gw_parts'].items():
                if h in u:
                    u[h] -= S[s]['gw_amort'] * v / G
    tr_ni = sum(t['ni'] for t in P['tr'].values())
    pl_adj = sum(x['amt'] for x in E if acc.get(x['acct'], {}).get('type') in PL and x['sec'] != '개시')
    ni_cons = tr_ni - pl_adj
    X = _attr(subs, Am, u)
    if X is None:
        add(k, 'V24', f'{lab} 귀속 연립방정식 해 없음', 1, False)
        return True
    for s in disp:
        u[s] = P['info'][s].get('ni_adj', 0)
        X[s] = u[s]
    dg = [s for s in disp if s in grp]
    if dg:
        Xg = _attr(dg, {s: {k_: a for k_, a in (Am.get(s) or {}).items() if k_ in dg} for s in dg}, u)
        if Xg is None:
            add(k, 'V24', f'{lab} 처분 묶음 귀속 연립방정식 해 없음', 1, False)
            return True
        X.update(Xg)
    subs_a = subs + disp
    # 지배기업 단독 직접 보유 종속기업의 지분변동(n_eff 가 있는 종속기업): 귀속은 이벤트 전후 기간 가중 비지배율,
    # 비지배 영업권 상각 몫·지분율 불변 증자 신주발행비 비지배 몫은 비지배 순이익에서 뺀다(V08 과 같은 식)
    ev_of = {s: (P['info'][s].get('ev') or {}).get('n_eff') for s in disp}
    n_ni = {s: S[s].get('n_eff', nn[s]) for s in subs} | {s: (ev_of[s] if ev_of[s] is not None else nn[s]) for s in disp}
    e_ni = {s: (1 - S[s]['n_eff']) if 'n_eff' in S[s] else e[s] for s in subs} | {s: (e[s] if s in grp else 1 - n_ni[s]) for s in disp}
    ev_x = sum(P['info'][s].get('gw_nci_amort', 0) + P['info'][s].get('issue_cost_nci', 0) for s in subs_a if (s in S and 'n_eff' in S[s]) or s in disp)
    nci_t = sum(n_ni[s] * X[s] for s in subs_a) - ev_x
    uP = ni_cons - sum(u.values())
    own_t = uP + sum(e_ni[s] * u[s] for s in subs_a) + ev_x
    add(k, 'V24', f'{lab} 지배(u_P + Σ e u) + 비지배(Σ n X) = 연결순이익(유효지분율과 귀속 해 일치)', round(own_t + nci_t - ni_cons, 4),
        abs(own_t + nci_t - ni_cons) < 0.5)
    sim = mt.get('sim')
    if st.get('method') == 'simultaneous' and sim:
        b = sim['b']
        Xs = _attr(subs, Am, u, extra=(meta['parent'], d, b, uP))
        if Xs is None:
            add(k, 'V24', f'{lab} 전통법 연립방정식 해 없음', 1, False)
            return True
        nci_x = sum(n_ni[s] * Xs.get(s, X.get(s, 0)) for s in subs_a) - ev_x
        own_x = (1 - sum(b.values())) * Xs[meta['parent']] + ev_x
        add(k, 'V24', f'{lab} 전통법: 지배 (1 - Σb) X_P + 비지배 Σ n X = 연결순이익', round(own_x + nci_x - ni_cons, 4), abs(own_x + nci_x - ni_cons) < 0.5)
    else:
        nci_x, own_x = nci_t, own_t
    lim = max(tol, len(P['scope']) + 0.5 * sum(1 for x in E if x['acct'] == A['NCI'] and x.get('nci') == 'NI'))
    add(k, 'V24', f'{lab} 비지배 순이익 = Σ 직접 비지배율 x 귀속 X(다단계 독립 재계산)', round(f['nci_ni'] - nci_x, 2), abs(f['nci_ni'] - nci_x) <= lim,
        note=f'허용 {lim}')
    add(k, 'V24', f'{lab} 지배 귀속 순이익 = 다단계 독립 재계산', round(f['own_ni'] - own_x, 2), abs(f['own_ni'] - own_x) <= lim, note=f'허용 {lim}')
    # V07 다단계: 비지배지분 = Σ n_j Y_j (Y_j = 조정 순자산 + Σ_k a_jk (Y_k - Y_k0)), 전통법 귀속 누계는 분개 그대로
    z = {s: S[s]['na'] + S[s]['fvd'] - S[s]['up'] - S[s]['inv_fx'] for s in subs}
    for t in mt.get('treasury', []):
        if t['h'] in z:
            z[t['h']] -= t['adj']
    for s in subs:
        G = sum(S[s]['gw_parts'].values())
        if G > 0 and S[s]['gwd']:
            for h, v in S[s]['gw_parts'].items():
                if h in z:
                    z[h] += S[s]['gwd'] * v / G
    miss = sorted({k_ for s in subs for k_, a in (Am.get(s) or {}).items() if k_ in S and a and S[k_]['y0'] is None})
    if miss:
        # 취득일 조정 순자산 Y0 를 모르면 0 으로 두지 않는다(보유회사 Y 과대). 구 이월 JSON 등
        add(k, 'V07', f'{lab} 비지배지분 다단계 독립 재계산 생략: 취득일 조정 순자산(y0) 미상 {", ".join(miss)}(이월 JSON 갱신 또는 첫 기간 재구성)',
            len(miss), False, level='INFO')
        return True
    rhs = {s: z[s] - sum(a * S[k_]['y0'] for k_, a in (Am.get(s) or {}).items() if k_ in S and a) for s in subs}
    Y = _attr(subs, Am, rhs)
    if Y is None:
        add(k, 'V07', f'{lab} 비지배지분 다단계 연립방정식 해 없음', 1, False)
        return True
    sim_cum = -sum(x['amt'] for x in E if x['acct'] == A['NCI'] and x['kind'] == '상호보유귀속')
    exp = sum(S[s].get('n_end', nn[s]) * Y[s] + S[s].get('gw_nci', 0) * S[s]['gw_book'] for s in subs) + sim_cum
    lim7 = max(tol, 0.5 * nlines)
    add(k, 'V07', f'{lab} 비지배지분 = Σ 직접 비지배율 x Y(다단계 연립방정식 독립 재계산)', round(f['nci']['close'] - exp, 2),
        abs(f['nci']['close'] - exp) <= lim7, note=f'허용 {lim7} (반올림 줄 수)')
    known = {'투자자본상계', 'PPA상각', '환산', '비지배지분', '배당', '내부거래', '미실현재고', '미실현유형자산', '수기조정', '영업권상각',
             '자기주식', '보유분평가환원', '보유회사환산', '상호보유귀속', '외부차이이연법인세', '영업권손상'}
    other = sorted(set(mt.get('kinds', [])) - known)
    if other:
        add(k, 'V24', f'{lab} 다단계 독립 재계산 범위 밖 분개 종류: {", ".join(other)}', len(other), False, level='INFO')
    return True


def _r0(x):
    from decimal import Decimal, ROUND_HALF_UP
    return int(Decimal(repr(float(x))).quantize(Decimal('1'), rounding=ROUND_HALF_UP))


def v27(k, lab, f, add):
    """공시 줄 합계: 줄을 빼거나 바꿨는데 합계가 그대로면 잡는다."""
    for sec in ('자산', '부채', '자본'):
        d = sum(x['amt'] for x in f['bs'] if x['sec'] == sec) - f['bs_tot'][sec]
        add(k, 'V27', f'{lab} 공시 재무상태표 {sec} 줄 합 = {sec} 합계', d, abs(d) < 0.5)
    d = sum(x['inc'] for x in f['pl']) - f['pl_sub']['ni']
    add(k, 'V27', f'{lab} 공시 손익 줄 합 = 당기순이익', d, abs(d) < 0.5)


def v28(k, lab, cf, add):
    """연결 현금흐름표 줄 대사(현금흐름 입력이 있는 기준일)."""
    if cf.get('omitted'):
        return
    bad = [ln['item'] for ln in cf['lines'] if abs(sum(ln['cos'].values()) - ln['sum']) >= 0.5
           or abs(ln['sum'] + ln['elim'] + ln['plx'] + ln['scope'] - ln['cons']) >= 0.5]
    add(k, 'V28', f'{lab} 현금흐름 줄별 회사 합 = 합산, 합산 + 제거 + 손익조정 + 연결범위 = 연결', len(bad), not bad, note=', '.join(bad[:5]))
    for a, v in cf['acts'].items():
        d = sum(ln['cons'] for ln in cf['lines'] if ln['act'] == a) - v
        add(k, 'V28', f'{lab} 현금흐름 {a}활동 줄 합 = 활동 합계', d, abs(d) < 0.5)
    d = sum(ln['cons'] for ln in cf['lines']) - cf['flows']
    add(k, 'V28', f'{lab} 현금흐름 줄 합 = 현금 순증감', d, abs(d) < 0.5)
    d = cf['opening'] + cf['open_adj'] + cf['flows'] + cf['fx'] - cf['closing']
    add(k, 'V28', f'{lab} 기초현금 + 기초조정 + 순증감 + 환율변동효과 = 기말현금', d, abs(d) < 0.5)


def v29(k, lab, P, meta, add):
    """환산 독립 재계산: 회사 시산 표시통화 금액을 기능통화 금액과 환율로 다시 계산한다(자본은 역사적 환율이라 제외)."""
    acc = meta['acc']
    for c, t in P['tr'].items():
        fx = meta['co'].get(c, {}).get('foreign', False)
        bad = []
        for a, v in t['fc'].items():
            typ = acc.get(a, {}).get('type', '자산')
            if typ in ('자산', '부채'):
                rate = t['rc']
            elif typ in PL:
                rate = t['ra']
            else:
                continue
            exp = _r0(v * (rate if fx else 1.0))
            if abs(exp - t['krw'].get(a, 0)) >= 0.5:
                bad.append(f'{a} {t["krw"].get(a, 0):,.0f} (재계산 {exp:,.0f})')
        add(k, 'V29', f'{lab} {c} 환산 독립 재계산(자산·부채 x 마감환율, 손익 x 평균환율)', len(bad), not bad, note='; '.join(bad[:4]))


def v30(k, lab, P, meta, add):
    """PPA 상각 누계 독립 재계산(상각 누락·이중 상각을 잡는다)."""
    import datetime as dt
    halves = {g['half'] for x in P['info'].values() for g in [x.get('gw') or {}] if g.get('half')}
    half = next(iter(halves)) if len(halves) == 1 else None
    end = dt.date.fromisoformat(P['date'][:10])
    for s in P['scope'][1:]:
        L = (P.get('led') or {}).get(s) or {}
        if 'cum_m' not in L or 'disp' in P['info'].get(s, {}):
            continue
        acq = dt.date.fromisoformat(meta['co'][s]['acq'][:10])
        for i, it in enumerate(meta['ppa'].get(s) or []):
            if not it['amort'] or it['life'] <= 0 or i >= len(L['cum_m']):
                continue
            exp = min(_am_months(acq, end, half if half else 15, meta.get('amort_unit', '월')), it['life'])
            got = L['cum_m'][i]
            lvl, note = 'FAIL', ''
            if got != exp and half is None and 'amort_unit' not in meta and got in {min(_months(acq, end, h), it['life']) for h in range(1, 32)}:
                lvl, note = 'INFO', '월할 기준일 15일 아님(결과에서 알 수 없음), 다른 기준일로 설명됨'
            add(k, 'V30', f'{lab} {s} PPA {it["item"]} 누적 상각 개월 = 취득일부터 월수(내용연수 한도) 독립 재계산', got - exp, got == exp,
                level=lvl, note=note)
            d = L['cum_fc'][i] - it['fvd'] * got / it['life']
            add(k, 'V30', f'{lab} {s} PPA {it["item"]} 누적 상각(기능통화) = 공정가치 차액 x {got}/{it["life"]}개월', round(d, 4), abs(d) < 0.01)


def v31(k, lab, P, acc, tol, add):
    """내부배당 제거 과다: 배당 분개가 쓰는 수익 계정이 연결에서 차변 잔액이면 배당 시트 수취액이 장부보다 크다."""
    E = [e for e in P['entries'] if e['kind'] == '배당' and acc.get(e['acct'], {}).get('type') == '수익']
    for a in sorted({e['acct'] for e in E}):
        lim = tol + len({e['blk'] for e in E if e['acct'] == a})
        v = P['cons'].get(a, 0)
        add(k, 'V31', f'{lab} 내부배당 제거 후 {a} 연결 잔액 차변 아님(수취액 과다 제거 없음)', v, v <= lim, note=f'허용 {lim:g}')


def _d(x):
    import datetime as dt
    return x if isinstance(x, dt.date) else dt.date.fromisoformat(str(x)[:10])


def _pref_nip(p, row, ni_adj, mon):
    """일반기업회계기준 제4장 문단 실4.14, 실4.15, K-IFRS 제1110호 문단 B95: 우선주 몫 순이익."""
    due = row['due'] if row.get('due') is not None else p['rate'] * p['par'] * mon / 12
    dp = due + row.get('arrears', 0) if p['cum'] else row.get('decl_p', 0)
    dc = row.get('decl_c', 0) if (p['cum'] or row.get('decl_p')) else 0
    return dp + (ni_adj - dp - dc) * p['k'] if p['part'] else dp


def v41(k, lab, P, meta, prev, add):
    """V41 우선주(U19): 우선주 몫 순이익, 우선주 몫 롤포워드, 취득일 비지배지분을 입력 사본에서 독립 재계산. 반환 {종속: (n_c, n_p, NIp)}."""
    import datetime as dt
    mp_ = meta.get('pref')
    out = {}
    if not mp_:
        return out
    F, end = _d(P['fy_start']), _d(P['date'])
    for s in P['scope'][1:]:
        x = mp_['subs'].get(s)
        pi = P['info'][s].get('pref')
        if not x or pi is None:
            continue
        p = x['pref']
        co = meta['co'][s]
        acq = _d(co['acq'])
        n_c = co['nci']
        n_p = (1 - p['h']) if p else 0.0
        row = mp_['per'].get(f'{s}|{k}') or {}
        ni_adj = P['info'][s]['ni_adj']
        nip = _pref_nip(p, row, ni_adj, _months(max(F, acq), end, mp_['half'])) if p else 0.0
        out[s] = (n_c, n_p, nip)
        add(k, 'V41', f'{lab} {s} 우선주 몫 순이익 독립 재계산(누적 {"예" if p and p["cum"] else "아니오"}, 참가 {"예" if p and p["part"] else "아니오"})',
            round(pi.get('nip', 0) - nip, 2), abs(pi.get('nip', 0) - nip) < 0.5)
        a = P['info'][s].get('acq') or {}
        fv_net = round(a.get('fv_net_fc', 0) * a.get('rate', 1) + 1e-9) if a else None
        q0 = 0.0
        if p:
            q0 = p['k'] * fv_net if (p['resid'] and fv_net is not None) else p['claim'] + p['arrears0']
        if acq >= F and a:
            mo = sum(o['meas'] for o in x['others'])
            nq = mo
            if p and mp_['fvq'] and not p['resid'] and p['meas'] is not None:
                mp = p['meas']
            else:
                mp = n_p * q0
            if p and mp_['fvq'] and not p['resid']:
                nq += mp
            D = (q0 if (p and (p['resid'] or not mp_['fvq'])) else 0.0) + (nq if mp_['denom'] == 'net' else 0.0)
            exp = round(n_c * (fv_net - D) + 1e-9) + round(mp + 1e-9) + sum(round(o['meas'] + 1e-9) for o in x['others'])
            add(k, 'V41', f'{lab} {s} 취득일 비지배지분 = 보통주 비율 x (순자산 공정가치 - 우선주 몫) + 우선주·기타 요소 측정액', a['nci'] - exp,
                abs(a['nci'] - exp) <= 1)
            q_open, src = q0, '취득일'
        elif prev is not None and (prev['info'].get(s) or {}).get('pref', {}).get('q_close') is not None:
            q_open, src = prev['info'][s]['pref']['q_close'], '전기말'
        elif not P['state_src'].startswith('없음'):
            add(k, 'V41', f'{lab} {s} 기초 우선주 몫 {pi.get("q_open", 0):,.0f}(전기 이월, 대사 생략)', '', False, level='INFO')
            q_open, src = pi.get('q_open', 0), '이월'
        else:
            gap = _months(acq, F - dt.timedelta(days=1), mp_['half']) if p and p['cum'] else 0
            q_open, src = q0 + (p['rate'] * p['par'] * gap / 12 if gap else 0), '재구성'
        add(k, 'V41', f'{lab} {s} 기초 우선주 몫({src}) = 엔진', round(pi.get('q_open', 0) - q_open, 2), abs(pi.get('q_open', 0) - q_open) <= 1)
        qc = q_open + nip + pi.get('k_res', 0) * (pi.get('oci', 0) + pi.get('dre', 0)) - pi.get('paid', 0)
        add(k, 'V41', f'{lab} {s} 우선주 몫 롤포워드(기초 + 우선주 몫 순이익 + 잔여재산 분배분 - 지급 배당 = 기말)', round(pi.get('q_close', 0) - qc, 2),
            abs(pi.get('q_close', 0) - qc) <= 1)
    return out


def v05_acq(k, lab, P, meta, add):
    """V05 확장(U15): 종속기업 블록 투자주식 제거 합계 = 취득대가 + 자본화 취득관련원가 + (장부 조건부대가 - 취득일 공정가치)."""
    for s in P['scope'][1:]:
        co = meta['co'][s]
        ax = co.get('acqx')
        if not ax:
            continue
        cc = P['info'][s].get('cc') or {}
        B = cc.get('B', ax['cc']['fv0']) if ax.get('cc') else 0.0
        exp = -(round(co['cons'] + 1e-9) + round(ax['ac'] + 1e-9) + round(B - (ax['cc']['fv0'] if ax.get('cc') else 0) + 1e-9))
        E = [e for e in P['entries'] if e['blk'] == s and e['acct'] == co['inv_acct']]
        q = P['info'][s].get('eqm')
        if q:
            # 지분법 장부: 원가 환원 분개가 투자주식을 장부금액에서 취득원가로 바꾼 뒤 상계한다. 환원액은 따로 대사
            u = sum(e['amt'] for e in E if e['kind'] == '지분법환원')
            eu = -round(q['unwind'])
            add(k, 'V05', f'{lab} {s} 지분법 장부 원가 환원 투자주식 = 취득원가 - 장부금액', u - eu, abs(u - eu) <= 1)
            E = [e for e in E if e['kind'] != '지분법환원']
        got = sum(e['amt'] for e in E)
        add(k, 'V05', f'{lab} {s} 투자주식 제거 = 취득대가 + 자본화 취득관련원가 + 장부 조건부대가 - 취득일 공정가치', got - exp, abs(got - exp) < 0.5)


def v42(k, lab, P, meta, add):
    """V42 측정기간 조정(U15): 확정 영업권 = 잠정 영업권 - (1 - 비지배율) x Σ 차액 x (1 - 세율), 비지배지분도 같은 식, 잠정·확정 금액 = 입력."""
    for s in P['scope'][1:]:
        mi = P['info'][s].get('mpa')
        if not mi:
            continue
        co = meta['co'][s]
        n = co['nci']
        prov_in = (co.get('mpa') or {}).get('prov', {})
        fin_in = {it['item']: it['fvd'] for it in meta['ppa'][s]}
        bad = [r['item'] for r in mi['rows'] if abs(r['prov'] - prov_in.get(r['item'], 0)) > 0.5 or abs(r['final'] - fin_in.get(r['item'], 0)) > 0.5]
        add(k, 'V42', f'{lab} {s} 측정기간 조정 잠정·확정 금액 = 입력(측정기간조정 시트, PPA 시트)', len(bad), not bad, note=', '.join(bad))
        ds = sum(r['delta'] * (1 - r['tax']) for r in mi['rows'])
        tl = len(mi['rows']) + 1
        if mi['gw_prov'] >= 0 and mi['gw_final'] >= 0:
            e = mi['gw_prov'] - (1 - n) * ds
            add(k, 'V42', f'{lab} {s} 확정 영업권 = 잠정 영업권 - 지배 몫 x Σ 공정가치 차액 변동 x (1 - 세율)', round(mi['gw_final'] - e, 2), abs(mi['gw_final'] - e) <= tl)
        e = mi['nci_prov'] + n * ds
        add(k, 'V42', f'{lab} {s} 확정 비지배지분(취득일) = 잠정 + 비지배율 x Σ 공정가치 차액 변동 x (1 - 세율)', round(mi['nci_final'] - e, 2), abs(mi['nci_final'] - e) <= tl)
        if mi.get('restated'):
            add(k, 'V42', f'{lab} {s} 측정기간 조정: 확정일 {mi["date"]} 전 기준일, 확정 금액으로 소급 재작성한 비교표시(잠정 영업권 {mi["gw_prov"]:,.0f}, '
                f'확정 영업권 {mi["gw_final"]:,.0f})', '', False, level='INFO')
        op = mi.get('open')
        if op and not co.get('gw_life'):
            g = op['lines'].get(meta['A']['GW'], 0)
            add(k, 'V42', f'{lab} {s} 전기 이월 잠정 금액 재작성 개시 영업권 = 확정 - 잠정', g - (mi['gw_final'] - mi['gw_prov']),
                abs(g - (mi['gw_final'] - mi['gw_prov'])) <= tl)


def v10_rate(k, lab, P, meta, add):
    """V10 기간별 세율: PPA 이연법인세 = 잔여 공정가치 차액 x 그 기간 세율, 기타포괄손익으로 인식했던 투자 이연법인세 몫의 세율 변동은 기타포괄손익."""
    tk = meta.get('tax_k') or {}
    for s in P['scope'][1:]:
        L = (P.get('led') or {}).get(s) or {}
        if 'disp' in P['info'].get(s, {}):
            continue
        rs = [tk[f'{s}|{j}'].get('ppa') for j in range(-1, k + 1) if f'{s}|{j}' in tk]
        rs = [x for x in rs if x is not None]
        its = meta['ppa'].get(s) or []
        if rs and its and P['info'][s]['open_src'] != '이월' or (rs and its and L.get('ptx')):
            rl = L.get('rl') or [0.0] * len(its)
            rem = sum(it['fvd'] * (1 - q) - a for it, q, a in zip(its, rl, L['cum_fc']))
            rate = P['tr'][s]['rc'] if meta['co'][s]['foreign'] else 1.0
            exp = -_r0(rem * rs[-1] * rate)
            add(k, 'V10', f'{lab} {s} PPA 이연법인세 = 잔여 공정가치 차액 x 기간 세율 {rs[-1]:.2%}', L['dtl_book'] - exp, abs(L['dtl_book'] - exp) <= 1)
        ob = P['info'][s].get('ob') or {}
        if ob.get('oci_re'):
            E = [e for e in P['entries'] if e['blk'] == s and e['kind'] == '외부차이이연법인세']
            for a in ob['oci_re']:
                q = sum(e['amt'] for e in E if e['sec'] == '개시' and e['acct'] == a)
                got = sum(e['amt'] for e in E if e['sec'] == '당기' and e['acct'] == a and '세율 변동' in e['sub'])
                exp = q * (ob['rate'] / ob['prev_rate'] - 1)
                add(k, 'V10', f'{lab} {s} 투자 이연법인세 기타포괄손익 인식분({a}) 세율 변동', round(got - exp, 2), abs(got - exp) < 1)


def v43(k, lab, P, meta, prev, add):
    """V43 조건부대가(U15): 부채 분류는 연결 부채 = 기말 공정가치, 평가손익 = 누적 차이 변동. 자본 분류는 손익 없음."""
    for s in P['scope'][1:]:
        ci = P['info'][s].get('cc')
        ax = (meta['co'][s].get('acqx') or {}).get('cc')
        if not ci or not ax:
            continue
        acct, plv = ax['acct'], ax['pl']
        E = [e for e in P['entries'] if e['blk'] == s and e['kind'] == '조건부대가']
        if ax['cls'] == '자본':
            plx = sum(e['amt'] for e in E if meta['acc'].get(e['acct'], {}).get('type') in PL)
            add(k, 'V43', f'{lab} {s} 조건부대가(자본 분류) 재측정 손익 0', plx, plx == 0)
            continue
        lb = -P['tr'][P['scope'][0]]['krw'].get(acct, 0)
        x = (ci['B'] - ax['fv0']) + (ci['FV'] - lb)
        own = sum(-t['krw'].get(acct, 0) for c, t in P['tr'].items() if c != P['scope'][0])
        cons = -P['cons'].get(acct, 0) - own
        add(k, 'V43', f'{lab} {s} 연결 조건부대가 부채 = 기말 공정가치', round(cons - ci['FV'], 2), abs(cons - ci['FV']) < 0.5)
        if _d(meta['co'][s]['acq']) >= _d(P['fy_start']):
            xp = 0.0
        elif prev is not None and (prev['info'].get(s) or {}).get('cc'):
            pc = prev['info'][s]['cc']
            xp = pc['X']
        else:
            xp = ci['X_prev']
            add(k, 'V43', f'{lab} {s} 조건부대가 기초 누적 차이 {xp:,.0f}(전기 자료 없음, 대사 생략)', '', False, level='INFO')
        pl = sum(e['amt'] for e in E if e['sec'] == '당기' and e['acct'] == plv)
        add(k, 'V43', f'{lab} {s} 조건부대가 평가손익 = 누적 차이(투자 + 공정가치 - 장부) 변동', round(pl - (x - xp), 2), abs(pl - (x - xp)) <= 2)


CONF_TOT = {'자산총계': ('BS', '자산'), '부채총계': ('BS', '부채'), '자본총계': ('BS', '자본'), '영업이익': ('PL', 'op'), '당기순이익': ('PL', 'ni')}


def v45(k, lab, P, meta, add):
    """확정 연결재무제표(보통 전기) 줄마다 엔진 재구성 금액과 대사. 설명 없는 중요성 초과 차이는 FAIL."""
    cf = meta.get('confirmed') or {}
    rows = [r for r in cf.get('rows') or [] if r['k'] == k]
    if not rows:
        return
    mat = cf.get('mat') or meta['tol']
    f = P['fs']
    eng = {'BS': {}, 'PL': {}}
    for x in f['bs']:
        eng['BS'][x['disc']] = eng['BS'].get(x['disc'], 0) + x['amt']
    for x in f['pl']:
        eng['PL'][x['disc']] = eng['PL'].get(x['disc'], 0) + x['amt']
    seen = {'BS': set(), 'PL': set()}
    for r in rows:
        fs_, nm = r['fs'], r['name']
        if nm in CONF_TOT:
            t, key = CONF_TOT[nm]
            e = f['bs_tot'][key] if t == 'BS' else (f['pl_sub']['op'] if key == 'op' else f['ni'])
        else:
            e = eng[fs_].get(nm, 0)
            seen[fs_].add(nm)
        d = round(r['amt'] - e)
        rest = d - round(r['expl'])
        name = f'{lab} 확정 연결 {"재무상태표" if fs_ == "BS" else "손익계산서"} {nm} 차이'
        if abs(rest) > mat:
            note = (f'확정 {r["amt"]:,.0f}, 엔진 {e:,.0f}, 차이 {d:,.0f}' + (f', 설명한 차이 {r["expl"]:,.0f}' if r['expl'] else '')
                    + f', 중요성 {mat:,.0f}. 입력이나 엔진이 반영하지 못한 사실이 있을 수 있습니다. 원인을 확인하시어 입력이나 수기조정에 반영하시거나, '
                    '확정연결 시트 설명한 차이 칸에 금액과 사유를 적어 주시겠습니까')
            add(k, 'V45', name, rest, False, note=note)
        elif r['expl']:
            add(k, 'V45', name, rest, False, level='REVIEW',
                note=f'설명한 차이 {r["expl"]:,.0f}: {r["why"] or "사유 공란"}. 사유가 맞는지 검토 부탁드립니다')
        else:
            add(k, 'V45', name, rest, True, note=f'중요성 {mat:,.0f}')
    for fs_ in ('BS', 'PL'):
        if not any(r['fs'] == fs_ and r['name'] not in CONF_TOT for r in rows):
            continue
        for nm, v in eng[fs_].items():
            if nm not in seen[fs_] and abs(v) > mat:
                add(k, 'V45', f'{lab} 확정 연결 {"재무상태표" if fs_ == "BS" else "손익계산서"} {nm} 확정본에 없는 줄 차이', round(-v), False, level='REVIEW',
                    note=f'엔진 {v:,.0f}. 확정연결 시트에 같은 공시계정 이름이 없습니다. 이름이 다르면 맞춰 적어 주시겠습니까')


def main(path, report=None, inp=None):
    """inp: 입력 폴더 경로 또는 consol_io.read_folder 원시 dict(V32~V35 입력 대사). 없으면 결과 JSON 옆 input 폴더, 그것도 없으면 생략(INFO)."""
    R = json.load(open(path, encoding='utf-8'))
    if inp is None:
        cand = os.path.join(os.path.dirname(os.path.abspath(path)), 'input')
        inp = cand if os.path.isdir(cand) else None
    meta = R['meta']
    acc = meta['acc']
    A = meta['A']
    tol = meta['tol']
    rows = []

    def add(k, code, name, val, ok, level='FAIL', note=''):
        rows.append(dict(k=k, code=code, name=name, value=val, result='PASS' if ok else level, note=note))

    add(-1, 'V01', '입력 결함 없음', len(R['errors']), not R['errors'], note='; '.join(R['errors'])[:500])
    v23(R, add)
    prev = None
    for P in R['periods']:
        k = P['k']
        lab = P['label']
        E = P['entries']
        cons = P['cons']
        # V02
        for c, t in P['tr'].items():
            add(k, 'V02', f'{lab} {c} 대차(기능통화)', round(sum(t['fc'].values()), 2), abs(sum(t['fc'].values())) < 0.5)
            add(k, 'V02', f'{lab} {c} 대차(표시통화)', sum(t['krw'].values()), abs(sum(t['krw'].values())) < 0.5)
        # V03
        blocks = {}
        for e in E:
            blocks.setdefault((e['blk'], e['sec']), 0)
            blocks[(e['blk'], e['sec'])] += e['amt']
        for (b, s), v in blocks.items():
            add(k, 'V03', f'{lab} 조정 블록 {b} {s} 대차', v, v == 0)
        # V04
        add(k, 'V04', f'{lab} 연결 시산 대차', sum(cons.values()), abs(sum(cons.values())) < 0.5)
        bt = P['fs']['bs_tot']
        d = bt['자산'] - bt['부채'] - bt['자본']
        add(k, 'V04', f'{lab} 공시 재무상태표 대차', d, abs(d) < 0.5)
        # V05
        for a in sorted({x for s in P['scope'][1:] for x in (meta['co'][s].get('inv_accts') or [meta['co'][s]['inv_acct']])}):
            v5 = cons.get(a, 0)
            note = '지배기업 장부 취득원가와 00 취득대가 불일치 또는 종속기업 외 투자 포함 여부 확인'
            autos = [(s, x) for s in P['scope'][1:] if meta['co'][s]['inv_acct'] == a
                     for x in ((P['info'][s].get('ev') or {}).get('events') or []) if x.get('dinv_auto')]
            if abs(v5) >= tol and autos and abs(v5) <= len(autos) + 0.5:
                # 끝전 원인: 일부처분 장부 투자주식 변동액을 자동 계산(사사오입)했고 회사 장부는 다른 끝전 처리(절사 등)일 때
                note = ('원인 후보: 일부처분 지배기업 장부 투자주식 변동액 자동 계산 끝전(' + '; '.join(f'{s} {x["date"]} {-x["dinv"]:,.0f}({x["dinv_auto"]})'
                        for s, x in autos[:3]) + '). 회사 장부 처분 원가와 다르면 지분변동 시트 지배기업 장부 투자주식 변동액 칸에 장부 금액 입력')
            add(k, 'V05', f'{lab} 투자주식({a}) 상계 후 잔액', v5, abs(v5) < tol, note=note)
        for s in P['scope'][1:]:
            cap = [a for a, v in P['tr'][s]['krw'].items() if acc.get(a, {}).get('type') == '자본-기타' and a != A['NCI']]
            v = sum(P['tr'][s]['krw'][a] for a in cap) + sum(e['amt'] for e in E if e['blk'] == s and e['acct'] in cap)
            add(k, 'V05', f'{lab} {s} 자본(자본금 등) 상계 후 잔액', v, abs(v) < tol)
        # V06
        for a in ('내부거래 불일치(채권채무, 검토)', '내부거래 불일치(손익, 검토)'):
            if a in cons:
                add(k, 'V06', f'{lab} {a}', cons[a], abs(cons[a]) < tol,
                    note='채권·채무 또는 수익·비용 금액이 서로 다름. 원인을 확인하셨으면 02_내부거래 내부거래차이 시트에 원인과 조정 계정을 적어 주십시오')
        for a in ('내부거래 환산 차이(채권채무, 검토)', '내부거래 환산 차이(손익, 검토)'):
            if a in cons:
                add(k, 'V06', f'{lab} {a}', cons[a], False, level='REVIEW', note='거래통화 금액과 환율로 설명되는 차이. 적용 환율 통일 또는 외화환산손익 정리 확인')
        ic_lines = [e for e in E if e['kind'] == '내부거래' and e.get('ic') in ('BS', 'PL', 'FXD', 'EXP')]
        add(k, 'V06', f'{lab} 내부거래 상계 분개 차대 합계' + ('(환산 차이 포함)' if any(e['ic'] == 'FXD' for e in ic_lines) else ''),
            sum(e['amt'] for e in ic_lines), sum(e['amt'] for e in ic_lines) == 0)
        # V07
        f = P['fs']
        n = f['nci']
        roll = n['open'] + n['acq'] + n['ni'] + n['oci'] + n['div'] + n['disp'] + n.get('other', 0) + n.get('eqtx', 0)
        add(k, 'V07', f'{lab} 비지배지분 롤포워드(기초+취득+순이익+OCI-배당-처분' + ('+지분변동' if 'eqtx' in n else '') + '-기말)',
            roll - n['close'], abs(roll - n['close']) < 0.5)
        multi = v24(k, lab, P, meta, add, tol)
        exp = sum(P['nci_exp'].values())
        nlines = sum(1 for e in E if e['acct'] == A['NCI'])
        if not multi:
            add(k, 'V07', f'{lab} 비지배지분 = 지분율 x (순자산 + FV차액 - 상향 미실현) 독립 재계산', n['close'] - exp,
                abs(n['close'] - exp) <= max(tol, 0.5 * nlines), note=f'허용 {max(tol, 0.5 * nlines)} (반올림 줄 수)')
        pnip = v41(k, lab, P, meta, prev, add)
        # V08
        tr_ni = sum(t['ni'] for t in P['tr'].values())
        pl_adj = sum(e['amt'] for e in E if acc.get(e['acct'], {}).get('type') in PL)
        add(k, 'V08', f'{lab} 연결순이익 = 회사별 순이익 합 - 조정 손익', f['ni'] - (tr_ni - pl_adj), f['ni'] == tr_ni - pl_adj)
        add(k, 'V08', f'{lab} 지배 귀속 + 비지배 귀속 = 연결순이익', f['own_ni'] + f['nci_ni'] - f['ni'], f['own_ni'] + f['nci_ni'] == f['ni'])
        # 지분변동 이벤트가 있으면 이벤트 전후 지분율의 기간 가중 비지배율(n_eff)
        nn = {s: ((P['info'][s].get('ev') or {}).get('n_eff', meta['co'][s]['nci'])) for s in P['scope'][1:]}
        # 비지배 영업권(일부처분 nci_transfer)의 상각 몫과 지분율 불변 증자 신주발행비의 비지배 몫은 비지배 순이익에서 뺀다
        nci_ni2 = sum(round(nn[s] * P['info'][s]['ni_adj'] + 1e-9) - P['info'][s].get('gw_nci_amort', 0) - P['info'][s].get('issue_cost_nci', 0)
                      for s in P['scope'][1:] if nn[s] > 0 and s not in pnip)
        # 우선주(U19): 보통주 비율 x (조정 순이익 - 우선주 몫) + 우선주 비지배 비율 x 우선주 몫
        nci_ni2 += sum(round(nc * (P['info'][s]['ni_adj'] - q) + 1e-9) + round(npf * q + 1e-9) for s, (nc, npf, q) in pnip.items())
        if not multi:
            add(k, 'V08', f'{lab} 비지배순이익 = 비지배율 x 조정 후 종속기업 순이익', f['nci_ni'] - nci_ni2, abs(f['nci_ni'] - nci_ni2) <= len(P['scope']))
        # V09
        if A['CTA'] in cons:
            ob = sum(e['amt'] for e in E if e['acct'] == A['CTA'] and e['kind'] == '외부차이이연법인세')
            exp_cta = -sum(x['sub'] + x['gw'] + x['fvd'] - x.get('hold', 0) for x in P['cta_exp'].values()) + ob
            add(k, 'V09', f'{lab} 해외사업환산손익 = 독립 재계산(종속 환산차이 지배몫 + 영업권 + FV차액 - 외부차이 세효과)',
                cons[A['CTA']] - exp_cta, abs(cons[A['CTA']] - exp_cta) <= max(tol, 2 * (k + 1)), note='반올림 허용 기간수 x 2')
            opn = sum(e['amt'] for e in E if e['acct'] == A['CTA'] and e['sec'] == '개시')
            opn += sum(P['tr'][s]['cta_open'] for s in P['scope'][1:] if P['info'][s]['open_src'] != '취득일')
            mv = -sum(x['gen'] + x['recycle'] for dsc, x in f['ci']['oci'].items() if dsc == acc[A['CTA']]['disc'])
            mv -= f['ce']['mv'].get('eqtx', {}).get(acc[A['CTA']]['disc'], 0)      # 지분변동 OCI 재귀속(포괄손익 아님)
            other_oci = [a for a, v in acc.items() if v['type'] == '자본-OCI누계' and v['disc'] == acc[A['CTA']]['disc'] and a != A['CTA']]
            own_book = [s for s, x in P['cta_exp'].items() if x.get('own_book')]
            if own_book:
                add(k, 'V09', f'{lab} 해외사업환산손익 역할 계정에 기능통화 = 표시통화 회사({", ".join(own_book)}) 장부 잔액: 일반 기타포괄손익으로 처리, '
                    '환산차이 롤포워드 생략(자본변동표 V12 로 대사)', '', False, level='INFO')
            elif not other_oci:
                add(k, 'V09', f'{lab} 환산차이 롤포워드(기초 + 당기 변동 = 기말)', opn + mv - cons[A['CTA']], abs(opn + mv - cons[A['CTA']]) < 0.5)
        # V10
        for x in P['dt_rf']:
            add(k, 'V10', f'{lab} 이연법인세 {x["cat"]} 롤포워드 기말 = 독립 재계산', x['diff'], abs(x['diff']) < tol)
        dt_accts = (A['DTA'], A['DTL'])
        co_dt = sum(t['krw'].get(a, 0) for t in P['tr'].values() for a in dt_accts)
        man = sum(e['amt'] for e in E if e['acct'] in dt_accts and e['kind'] in ('수기조정', '내부보증'))     # 입력 금액 그대로 제거하는 줄
        tb_dt = sum(cons.get(a, 0) for a in dt_accts)
        d = tb_dt - co_dt - man - sum(x['close'] for x in P['dt_rf'])
        add(k, 'V10', f'{lab} 연결 이연법인세 = 회사별 + 연결조정 범주 합', d, abs(d) < 0.5)
        v10_rate(k, lab, P, meta, add)
        # V11
        cf = P['cf']
        if cf.get('omitted'):
            add(k, 'V11', f'{lab} 현금흐름 입력 없음: 연결 현금흐름표 미작성, 현금흐름 검증 생략', '', False, level='INFO')
        else:
            for c, x in cf['cos'].items():
                add(k, 'V11', f'{lab} {c} 현금흐름표 기말현금 대사(기능통화)', round(x['diff_fc'], 2), abs(x['diff_fc']) < 0.5)
            ok_ = abs(cf['closing'] - cf['bs_cash']) < 0.5
            add(k, 'V11', f'{lab} 연결 현금흐름표 기말현금 = 연결 재무상태표 현금', cf['closing'] - cf['bs_cash'], ok_,
                **({} if ok_ else dict(note='CF내부거래 제거액이 양쪽 회사에서 서로 다르면 그 차이가 남습니다. 외화 내부 대여·상환처럼 양쪽 환산 환율이 달라 생긴 차이라면 '
                                          'CF내부거래 시트에 활동 환율변동효과 행으로 적어 주시겠습니까')))
            ni_line = next((ln['cons'] for ln in cf['lines'] if ln['item'] == cf['ni_line'] and ln['act'] == '영업'), None)
            add(k, 'V11', f'{lab} 현금흐름표 당기순이익 = 연결 당기순이익', (ni_line or 0) - f['ni'], ni_line == f['ni'])
        # V12
        ce = f['ce']
        lvl = 'FAIL' if ce['src'] != '역산' else 'INFO'
        for dsc, v in ce['diff'].items():
            if dsc in ce['capital_discs'] and dsc not in ce.get('capital_checked', []):
                continue    # 기초 이월 또는 지배기업 기초 자본이 없어 자본 구성 변동을 잔차로 채운 경우
            add(k, 'V12', f'{lab} 자본변동표 {dsc} 기초 + 변동 - 기말', v, abs(v) < 0.5 and ce['src'] != '역산', level=lvl,
                note='기초 연결자본 미입력으로 역산' if ce['src'] == '역산' else '')
        # V13
        pl_ni = f['pl_sub']['ni']
        add(k, 'V13', f'{lab} 공시 손익계산서 당기순이익 = 연결 시산', pl_ni - f['ni'], pl_ni == f['ni'])
        ci = f['ci']
        add(k, 'V13', f'{lab} 총포괄손익 = 당기순이익 + 기타포괄손익', ci['tci'] - ci['ni'] - ci['oci_total'], abs(ci['tci'] - ci['ni'] - ci['oci_total']) < 0.5)
        add(k, 'V13', f'{lab} 총포괄손익 귀속 합계', ci['own_tci'] + ci['nci_tci'] - ci['tci'], abs(ci['own_tci'] + ci['nci_tci'] - ci['tci']) < 0.5)
        if ci['parent_unknown']:
            add(k, 'V13', f'{lab} 지배기업 기초 OCI 미상 계정', len(ci['parent_unknown']), False, level='REVIEW', note=', '.join(ci['parent_unknown']))
        if ci.get('parent_derived'):
            add(k, 'V13', f'{lab} 지배기업 기초 OCI 누계 = 개시자본 연결 OCI - 종속기업 기초 몫(전기 이월 없음)', len(ci['parent_derived']), False,
                level='INFO', note=', '.join(ci['parent_derived']))
        # V14
        if prev is not None and P['fy_start'] > prev['date'] and P['state_src'].startswith('이월'):
            pf = prev['fs']
            add(k, 'V14', f'{lab} 기초 비지배지분 = 전기말', f['nci']['open'] - pf['nci']['close'], f['nci']['open'] == pf['nci']['close'])
            if not cf.get('omitted'):
                # 전기 CF 미작성이면 전기말 재무상태표 현금과 대사
                pc = prev['cf']['bs_cash'] if prev['cf'].get('omitted') else prev['cf']['closing']
                add(k, 'V14', f'{lab} 기초 현금 = 전기말', cf['opening'] + cf['open_adj'] - pc, cf['opening'] + cf['open_adj'] == pc)
            for dsc in ce['discs']:
                if dsc in ce['open'] and any(x['disc'] == dsc for x in pf['bs'] if x['sec'] == '자본'):
                    pv = next(x['amt'] for x in pf['bs'] if x['sec'] == '자본' and x['disc'] == dsc and not x.get('nci'))
                    add(k, 'V14', f'{lab} 기초 {dsc} = 전기말', ce['open'][dsc] - pv, abs(ce['open'][dsc] - pv) < 0.5)
        v05_step(k, lab, P, meta, add)
        v05_acq(k, lab, P, meta, add)
        v42(k, lab, P, meta, add)
        v43(k, lab, P, meta, prev, add)
        v45(k, lab, P, meta, add)
        v15(k, lab, P, meta, add)
        v17(k, lab, P, meta, add)
        v19(k, lab, P, meta, add)
        v19_loss(k, lab, P, meta, add)
        v18(k, lab, P, prev, add)
        v20(k, lab, P, add)
        v26(k, lab, P, prev, add)
        v21(k, lab, P, meta, add)
        v40(k, lab, P, add, tol)
        v22(k, lab, P, meta, add, tol)
        # 고정 줄 양식(정책 양식): 줄 값을 잎 줄에서 다시 더하고 엔진 공시 합계와 대사 (V04 대차, V13 손익, V12 자본 구분)
        if f.get('form'):
            form_checks(k, lab, f, add)
        v27(k, lab, f, add)
        v28(k, lab, cf, add)
        v29(k, lab, P, meta, add)
        v30(k, lab, P, meta, add)
        v31(k, lab, P, acc, tol, add)
        # REVIEW / INFO
        for name, v, lvl in P['checks']:
            add(k, 'R', f'{lab} {name}', v, False, level=lvl)
        for lvl, note in cf['notes']:
            add(k, 'R', f'{lab} {note}', '', False, level=lvl)
        if P['fy_start'] <= P['date']:
            prev = P
    # V32~V35 입력 폴더 대사(결과 JSON 에 원천이 없는 환율·취득시 자본·내부거래·미실현 재고)
    verify_input.checks(R, inp, add)
    pol = meta.get('policy')
    if pol:
        for lvl, field, msg in pol['review']:
            add(-1, 'P', f'정책({pol["standard"]}) {field}: {msg}', '', False, level=lvl)
    for a in R['assumptions']:
        add(-1, 'I', f'가정: {a[0]} {a[1]} {a[2]}', a[3], False, level='INFO')
    n_fail = sum(1 for r in rows if r['result'] == 'FAIL')
    if report:
        with open(report, 'w', encoding='utf-8') as fh:
            json.dump(dict(rows=rows, fail=n_fail), fh, ensure_ascii=False, indent=1)
    for r in rows:
        if r['result'] != 'PASS':
            print(f"  [{r['result']}] {r['code']} {r['name']} = {r['value']} {r['note']}")
    cnt = {x: sum(1 for r in rows if r['result'] == x) for x in ('PASS', 'FAIL', 'REVIEW', 'INFO')}
    print(f'검증 {len(rows)}건: ' + ', '.join(f'{k_} {v}' for k_, v in cnt.items()))
    return 1 if n_fail else 0


if __name__ == '__main__':
    import consol_paths
    consol_paths.utf8_console()
    rep = sys.argv[sys.argv.index('--report') + 1] if '--report' in sys.argv else None
    inp_ = sys.argv[sys.argv.index('--input') + 1] if '--input' in sys.argv else None
    sys.exit(main(sys.argv[1], rep, inp_))
