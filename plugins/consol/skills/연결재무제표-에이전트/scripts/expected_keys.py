# -*- coding: utf-8 -*-
"""사례 기대값 키 표준. 키 문자열 -> 엔진 result.json 에서 값을 꺼내는 규칙을 이 파일 한 곳에 둔다.

키 형식: <키>@<기준일 번호(1부터)>.  예: BS.영업권@1, PL.연결순이익@2
  BS.자산총계 / BS.부채총계 / BS.자본총계      공시 재무상태표 합계
  BS.<공시계정>                                  공시 재무상태표 해당 공시계정 금액(정상잔액)
  BS.비지배지분                                  공시 재무상태표 비지배지분
  PL.연결순이익 / PL.지배귀속 / PL.비지배귀속    당기순이익과 귀속
  PL.<공시계정>                                  공시 손익계산서 해당 공시계정 금액(정상잔액, 비용은 양수)
  OCI.기타포괄손익 / OCI.지배귀속 / OCI.비지배귀속 / OCI.총포괄손익 / OCI.지배총포괄 / OCI.비지배총포괄
  CE.<자본 공시계정>_기말 / CE.<자본 공시계정>_기초   자본변동표 기말·기초
  NCI.기초 / NCI.취득 / NCI.순이익 / NCI.기타포괄 / NCI.배당 / NCI.처분 / NCI.기말   비지배지분 변동
  CF.영업 / CF.투자 / CF.재무 / CF.환율효과 / CF.기초현금 / CF.기말현금
  ENTRY.<분개종류>.합계                           해당 종류 조정분개 차변 합계
  ENTRY.<분개종류>.<계정>                         해당 종류 조정분개의 계정 순액(차변 +, 대변 -)
  ENTRY.<분개종류>:<구분>.<계정>                  구분(취득시점/개시/당기)으로 좁힌 계정 순액
  ENTRY.<분개종류>.<계정1>+<계정2>                여러 계정 순액의 합(예: 자산과 상각누계액을 순액으로)
  ENTRY.<분개종류>[:<구분>].차변합계              해당 종류(구분) 조정분개 차변 합계(= .합계)
  CFL.<항목>                                      연결 현금흐름표 해당 항목 금액(연결조정 후, 유입 +)
  CFL.<활동>/<항목>                               활동(영업/투자/재무)으로 좁힌 항목 금액
  ADJ.<계정>                                      전체 연결조정의 계정 순액(차변 +, 대변 -)
  DT.<범주>.기말                                  이연법인세 범주(PPA, 미실현재고, 미실현유형자산, 외부차이) 기말(차변 +)
값이 엔진 결과에 없으면 None 을 돌려준다(러너가 '키 없음' 으로 판정).
"""

NCI_KEYS = {'기초': 'open', '취득': 'acq', '순이익': 'ni', '기타포괄': 'oci', '배당': 'div', '처분': 'disp', '기말': 'close'}
OCI_KEYS = {'기타포괄손익': 'oci_total', '지배귀속': 'oci_own', '비지배귀속': 'oci_nci', '총포괄손익': 'tci',
            '지배총포괄': 'own_tci', '비지배총포괄': 'nci_tci'}
CF_ACTS = ('영업', '투자', '재무')


def split(key):
    k, _, n = key.rpartition('@')
    if not k or not n.isdigit():
        raise ValueError(f'키 형식 오류: {key} (예: BS.영업권@1)')
    return k, int(n)


def _d(x):
    return dict(x) if isinstance(x, list) else x


def _bs(fs, disc):
    rows = [x for x in fs['bs'] if x['disc'] == disc]
    if disc == '비지배지분':
        rows = [x for x in fs['bs'] if x.get('nci')] or rows
    return sum(x['amt'] for x in rows) if rows else None


def get(R, key):
    k, n = split(key)
    ps = [p for p in R['periods'] if p['k'] == n - 1]
    if not ps:
        return None
    P = ps[0]
    fs = P['fs']
    head, _, rest = k.partition('.')
    if head == 'BS':
        tot = _d(fs['bs_tot'])
        if rest in ('자산총계', '부채총계', '자본총계'):
            return tot[rest[:2]]
        v = _bs(fs, rest)
        return 0 if v is None and rest in ('영업권', '비지배지분') else v
    if head == 'PL':
        if rest == '연결순이익':
            return fs['ni']
        if rest == '지배귀속':
            return fs['own_ni']
        if rest == '비지배귀속':
            return fs['nci_ni']
        rows = [x for x in fs['pl'] if x['disc'] == rest]
        return sum(x['amt'] for x in rows) if rows else None
    if head == 'OCI':
        return _d(fs['ci']).get(OCI_KEYS.get(rest, '-'))
    if head == 'CE':
        ce = _d(fs['ce'])
        disc, _, when = rest.rpartition('_')
        side = {'기말': 'close', '기초': 'open'}.get(when)
        if side is None:
            return None
        return (ce.get(side) or {}).get(disc)
    if head == 'NCI':
        return _d(fs['nci']).get(NCI_KEYS.get(rest, '-'))
    if head == 'CF':
        cf = P['cf']
        if rest in CF_ACTS:
            return (cf.get('acts') or {}).get(rest)
        return {'환율효과': cf.get('fx'), '기초현금': cf.get('opening'), '기말현금': cf.get('closing')}.get(rest)
    if head == 'ENTRY':
        kind, _, acct = rest.partition('.')
        kind, _, sec = kind.partition(':')
        es = [e for e in P['entries'] if e['kind'] == kind and (not sec or e.get('sec') == sec)]
        if acct in ('합계', '차변합계'):
            return sum(e['amt'] for e in es if e['amt'] > 0)
        accts = set(acct.split('+'))
        return sum(e['amt'] for e in es if e['acct'] in accts)
    if head == 'CFL':
        act, _, item = rest.rpartition('/')
        ls = [x for x in (P.get('cf') or {}).get('lines') or [] if x.get('item') == item and (not act or x.get('act') == act)]
        return sum(x.get('cons') or 0 for x in ls) if ls else None
    if head == 'ADJ':
        return sum(e['amt'] for e in P['entries'] if e['acct'] == rest)
    if head == 'DT':
        cat, _, f = rest.partition('.')
        for x in P['dt_rf']:
            if x['cat'] == cat:
                return x.get({'기말': 'close', '당기': 'pl', '기초': 'open'}.get(f, '-'))
        return None
    return None


def scale_ok(key):
    """V1(금액 배율)에서 배율을 곱하는 키인지. 금액 키는 모두 곱한다."""
    return True
