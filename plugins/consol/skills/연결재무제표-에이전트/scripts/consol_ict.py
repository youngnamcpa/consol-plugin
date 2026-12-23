# -*- coding: utf-8 -*-
"""내부거래 유형 확장(U16): 내부 채권 대손충당금, 내부 사채 의제상환, 내부 리스(리스이용자 사용권자산·리스부채).

02_내부거래 시트(선택, 없으면 결과 불변)
  내부충당금  기준일별 한 행: 채권회사, 채무회사, 충당금 계정, 기말 충당금(내부 채권분), 기초 충당금(공란 = 전기말 이월), 대손상각비 계정
  내부사채    기준일별 한 행: 거래번호, 취득일, 발행회사, 취득회사, 사채 계정·장부금액(내부 보유분), 투자채권 계정·장부금액, 이자비용 계정·당기액,
              이자수익 계정·당기액, 취득일 사채 장부금액, 취득가, 상환손익 계정
  내부리스    기준일별 한 행: 리스번호, 리스 개시일, 리스제공자, 리스이용자, 사용권자산 계정·장부금액(순액), 리스부채 계정·장부금액,
              리스수익 계정·당기액, 감가상각비 계정·당기액, 이자비용 계정·당기액, 기초 누적 리스수익(리스제공자, 지분 귀속 분리)
이 시트에 적은 잔액·손익은 채권채무·수익비용 시트에 다시 적지 않는다(이중 제거). 내부 현금 수수는 CF내부거래 시트로 제거한다.

처리(K-IFRS 제1110호 문단 B86, 일반기업회계기준 제4장 문단 4.9. 사채는 K-IFRS 제1109호 문단 3.3.1, 3.3.3, B3.3.2)
  충당금  개시: 차) 충당금 A_o / 대) 이익잉여금. 당기: 차) 충당금 (A_k - A_o) / 대) 대손상각비. 귀속 = 채권회사.
  사채    차) 사채 B / 대) 투자채권 C, 차) 이자수익 IR / 대) 이자비용 IE, 대차 차액 = 취득 연도는 사채상환손익(B0 - C0), 이후 연도는
          이익잉여금(전기말 B - C). 귀속 = 발행회사(발행기업 기준).
  리스    차) 리스부채 LL, 리스수익 LR / 대) 사용권자산 ROU, 감가상각비 Dep, 이자비용 Int, 대차 차액 = 이익잉여금(기초 누적 효과).
          귀속: 리스수익은 리스제공자, 감가상각비·이자비용은 리스이용자. 리스제공자의 기초자산과 감가상각은 그대로 둔다(운용리스 형태).
세효과는 계산하지 않는다(REVIEW 없음, 필요하면 수기조정). 분개 종류는 이월하지 않고 기준일마다 입력으로 다시 만든다.
"""
from consol_common import r0, s_, n_, to_date

KINDS = ('내부충당금', '내부사채', '내부리스')
ALLOW_HEAD = ['기준일 번호', '채권회사', '채무회사', '충당금 계정(채권회사)', '기말 충당금(표시통화, 내부 채권분, 양수)',
              '기초 충당금(표시통화, 공란 = 전기말 이월)', '대손상각비 계정', '적요']
BOND_HEAD = ['기준일 번호', '거래번호', '취득일(연결실체 내 취득)', '발행회사', '취득회사', '사채 계정(발행회사)', '사채 장부금액(내부 보유분, 기준일)',
             '투자채권 계정(취득회사)', '투자채권 장부금액(기준일)', '이자비용 계정', '당기 이자비용(내부 보유분, 회계연도 누계)', '이자수익 계정',
             '당기 이자수익(회계연도 누계)', '취득일 사채 장부금액', '취득가', '상환손익 계정(공란 = 사채상환손익)', '적요']
LEASE_HEAD = ['기준일 번호', '리스번호', '리스 개시일', '리스제공자', '리스이용자', '사용권자산 계정', '사용권자산 장부금액(순액, 기준일)',
              '리스부채 계정', '리스부채 장부금액(기준일)', '리스수익 계정', '당기 리스수익(회계연도 누계)', '감가상각비 계정', '당기 감가상각비',
              '이자비용 계정', '당기 이자비용', '기초 누적 리스수익(리스제공자, 공란 = 전기말 이월 또는 0)', '적요']
SHEETS = {'내부충당금': ALLOW_HEAD, '내부사채': BOND_HEAD, '내부리스': LEASE_HEAD}
NUMCOLS = {'내부충당금': (5, 6), '내부사채': (7, 9, 11, 13, 14, 15), '내부리스': (7, 9, 11, 13, 15, 16)}
DATECOLS = {'내부사채': (3,), '내부리스': (3,)}
BOND_GAIN = '사채상환손익'


def parse(raw, m):
    """m.ic_allow / ic_bond / ic_lease: 기준일별 행 목록. 시트가 없으면 빈 목록(결과 불변)."""
    m.ic_allow = [[] for _ in range(m.K)]
    m.ic_bond = [[] for _ in range(m.K)]
    m.ic_lease = [[] for _ in range(m.K)]

    def kof(v):
        k = int(n_(v)) - 1
        return k if 0 <= k < m.K else None

    def acct(a, label, t=None):
        if a not in m.acc:
            if t:
                m.ensure(a, t, a)
                return True
            m.errors.append(f'{label}: 계정 {a or "(공란)"} 이 잔액 계정에 없음')
            return False
        return True

    def cos(label, *codes):
        bad = [c for c in codes if c not in m.co or c in getattr(m, 'assoc', {})]
        if bad:
            m.errors.append(f'{label}: 회사코드 {", ".join(bad)} 가 연결실체 회사가 아님')
        return not bad
    for r in raw.get('내부충당금', []):
        k = kof(r[0])
        lab = f'내부충당금 기준일{s_(r[0])} {s_(r[1])}'
        if k is None or not cos(lab, s_(r[1]), s_(r[2])):
            continue
        if not (acct(s_(r[3]), lab) and acct(s_(r[6]), lab)):
            continue
        if n_(r[4]) < 0 or n_(r[5]) < 0:
            m.errors.append(f'{lab}: 충당금은 양수로 입력')
            continue
        m.ic_allow[k].append(dict(cr=s_(r[1]), dr=s_(r[2]), acct=s_(r[3]), close=n_(r[4]), open=(n_(r[5]) if s_(r[5]) != '' else None),
                                  exp=s_(r[6]), memo=s_(r[7])))
    for r in raw.get('내부사채', []):
        k = kof(r[0])
        lab = f'내부사채 {s_(r[1])} 기준일{s_(r[0])}'
        if k is None or not cos(lab, s_(r[3]), s_(r[4])):
            continue
        d = to_date(r[2])
        if d is None or d > m.dates[k]:
            m.errors.append(f'{lab}: 취득일이 없거나 기준일 뒤')
            continue
        g = s_(r[15]) or BOND_GAIN
        if not all(acct(s_(r[i]), lab) for i in (5, 7, 9, 11)) or not acct(g, lab, '수익'):
            continue
        m.ic_bond[k].append(dict(no=s_(r[1]), date=d, iss=s_(r[3]), hold=s_(r[4]), b_acct=s_(r[5]), B=n_(r[6]), c_acct=s_(r[7]), C=n_(r[8]),
                                 ie_acct=s_(r[9]), IE=n_(r[10]), ir_acct=s_(r[11]), IR=n_(r[12]), B0=n_(r[13]), C0=n_(r[14]), gain=g,
                                 memo=s_(r[16])))
    for r in raw.get('내부리스', []):
        k = kof(r[0])
        lab = f'내부리스 {s_(r[1])} 기준일{s_(r[0])}'
        if k is None or not cos(lab, s_(r[3]), s_(r[4])):
            continue
        d = to_date(r[2])
        if d is None or d > m.dates[k]:
            m.errors.append(f'{lab}: 리스 개시일이 없거나 기준일 뒤')
            continue
        if s_(r[3]) == s_(r[4]):
            m.errors.append(f'{lab}: 리스제공자와 리스이용자가 같음')
            continue
        if not all(acct(s_(r[i]), lab) for i in (5, 7, 9, 11, 13)):
            continue
        m.ic_lease[k].append(dict(no=s_(r[1]), date=d, lessor=s_(r[3]), lessee=s_(r[4]), rou_acct=s_(r[5]), ROU=n_(r[6]),
                                  ll_acct=s_(r[7]), LL=n_(r[8]), lr_acct=s_(r[9]), LR=n_(r[10]), dep_acct=s_(r[11]), Dep=n_(r[12]),
                                  int_acct=s_(r[13]), Int=n_(r[14]), lr_cum=(n_(r[15]) if s_(r[15]) != '' else None), memo=s_(r[16])))


def active(m):
    return any(getattr(m, x, None) and any(getattr(m, x)) for x in ('ic_allow', 'ic_bond', 'ic_lease'))


def _attr(P, co, ni_eff, eq_close, open_amt, blk, kind, memo, tag_open):
    """회사 co 귀속: 당기 순이익 효과(P.adj), 기말 자본 효과(P.up_bal, 비지배 독립 재계산), 개시 이익잉여금 몫의 비지배 배분."""
    m = P.m
    if co == m.parent or m.co[co].get('nci', 0) <= 0:
        return
    P.adj[co] = P.adj.get(co, 0) + ni_eff
    P.up_bal[co] = P.up_bal.get(co, 0) - eq_close
    if (P.info.get(co) or {}).get('open', {}).get('src') == '이월':
        return      # 전기 비지배 귀속은 이월된 비지배지분 분개에 이미 있다(개시 재구성·입력 기초만 배분)
    y = r0(m.co[co]['nci'] * open_amt)
    if y:
        P.add(blk, '개시', kind, memo + ' 비지배 배분', m.A['NCI'], y, '', tag=tag_open, nci='OPEN')
        P.add(blk, '개시', kind, memo + ' 비지배 배분', m.A['RE'], -y, '', tag=tag_open)


def _in(P, *codes):
    from consol_entries import in_scope
    m = P.m
    return all(x == m.parent or in_scope(m, x, P.k) for x in codes)


def period(P, tag_open):
    m = P.m
    if not active(m):
        return
    k = P.k
    st = P.st or {}
    rows = {}
    P.ic_x = dict(allow={}, bond={}, lease={})
    # ---------------------------------------------------------------- 내부 채권 대손충당금
    st_al = st.get('ic_allow') or {}
    cur = {}
    for e in m.ic_allow[k]:
        cur[(e['cr'], e['dr'], e['acct'], e['exp'])] = e
    for key in list(dict.fromkeys([tuple(x.split('|')) for x in st_al] + list(cur))):
        cr, dr, acct, exp = key
        if not _in(P, cr, dr):
            continue
        e = cur.get(key)
        a_o = (e['open'] if (e and e['open'] is not None) else st_al.get('|'.join(key), 0))
        a_k = e['close'] if e else 0
        blk = cr if cr != m.parent else dr
        memo = f'{cr} 내부 채권({dr}) 대손충당금 제거 {e["memo"] if e else "(기말 행 없음, 0)"}'.strip()
        x_o, x_k = r0(a_o), r0(a_k)
        if x_o:
            P.add(blk, '개시', '내부충당금', memo, acct, x_o, '기초 충당금 환원', tag=tag_open)
            P.add(blk, '개시', '내부충당금', memo, m.A['RE'], -x_o, '', tag=tag_open)
        if x_k - x_o:
            P.add(blk, '당기', '내부충당금', memo, acct, x_k - x_o, '당기 충당금 증감 환원', tag=P.fy)
            P.add(blk, '당기', '내부충당금', memo, exp, -(x_k - x_o), '대손상각비(환입) 제거', tag=P.fy, cf=exp)
        _attr(P, cr, x_k - x_o, x_k, -x_o, blk, '내부충당금', memo, tag_open)
        P.ic_x['allow']['|'.join(key)] = x_k
        rows.setdefault('allow', []).append(dict(key='|'.join(key), open=x_o, close=x_k))
    # ---------------------------------------------------------------- 내부 사채 의제상환
    st_bd = st.get('ic_bond') or {}
    for e in m.ic_bond[k]:
        if not _in(P, e['iss'], e['hold']):
            continue
        blk = e['iss'] if e['iss'] != m.parent else e['hold']
        B, C, IE, IR = r0(e['B']), r0(e['C']), r0(e['IE']), r0(e['IR'])
        memo = f'{e["no"]} {e["hold"]} 보유 {e["iss"]} 발행 사채 의제상환 {e["memo"]}'.strip()
        plug = -(B - C + IR - IE)
        new = e['date'] >= P.F
        if not new and plug:
            # 개시: 전기말 미상환 차액(사채 - 투자채권)만큼 이익잉여금. 블록·구간 대차를 맞추려고 상대는 사채 계정
            P.add(blk, '개시', '내부사채', memo, m.A['RE'], plug, '전기말 미상환 차액(사채 - 투자채권) 누적 손익', tag=tag_open)
            P.add(blk, '개시', '내부사채', memo, e['b_acct'], -plug, '', tag=tag_open)
        P.add(blk, '당기', '내부사채', memo, e['b_acct'], B + (plug if not new else 0), '발행회사 사채(내부 보유분) 제거', tag=P.fy)
        P.add(blk, '당기', '내부사채', memo, e['c_acct'], -C, '취득회사 투자채권 제거', tag=P.fy)
        if IR:
            P.add(blk, '당기', '내부사채', memo, e['ir_acct'], IR, '이자수익 제거', tag=P.fy, cf=e['ir_acct'])
        if IE:
            P.add(blk, '당기', '내부사채', memo, e['ie_acct'], -IE, '이자비용 제거', tag=P.fy, cf=e['ie_acct'])
        if new:
            gain = r0(e['B0']) - r0(e['C0'])
            if plug:
                P.add(blk, '당기', '내부사채', memo, e['gain'], plug, f'취득일 사채 장부금액 {e["B0"]:,.0f} - 취득가 {e["C0"]:,.0f}', tag=P.fy, cf=e['gain'])
            ni_eff = -plug + IE - IR
            open_amt = 0
            exp_plug = -gain
        else:
            ni_eff = IE - IR
            open_amt = plug
            prev = st_bd.get(e['no'])
            exp_plug = -prev if prev is not None else None
        _attr(P, e['iss'], ni_eff, B - C, open_amt, blk, '내부사채', memo, tag_open)
        P.ic_x['bond'][e['no']] = B - C
        rows.setdefault('bond', []).append(dict(no=e['no'], new=new, B=B, C=C, IE=IE, IR=IR, plug=plug, exp_plug=exp_plug,
                                                B0=r0(e['B0']), C0=r0(e['C0'])))
    # ---------------------------------------------------------------- 내부 리스
    st_ls = st.get('ic_lease') or {}
    for e in m.ic_lease[k]:
        if not _in(P, e['lessor'], e['lessee']):
            continue
        lessor, lessee = e['lessor'], e['lessee']
        blk = lessee if lessee != m.parent else lessor
        ROU, LL, LR, Dep, Int = r0(e['ROU']), r0(e['LL']), r0(e['LR']), r0(e['Dep']), r0(e['Int'])
        memo = f'{e["no"]} {lessor} 제공 {lessee} 이용 내부 리스 제거 {e["memo"]}'.strip()
        X = ROU + Dep + Int - LL - LR
        new = e['date'] >= P.F
        if X:
            P.add(blk, '개시', '내부리스', memo, m.A['RE'], X, '기초 누적 효과(감가상각비·이자비용 - 리스수익)', tag=tag_open)
            P.add(blk, '개시', '내부리스', memo, e['ll_acct'], -X, '', tag=tag_open)
        P.add(blk, '당기', '내부리스', memo, e['ll_acct'], LL + X, '리스이용자 리스부채 제거', tag=P.fy)
        P.add(blk, '당기', '내부리스', memo, e['rou_acct'], -ROU, '리스이용자 사용권자산(순액) 제거', tag=P.fy)
        if LR:
            P.add(blk, '당기', '내부리스', memo, e['lr_acct'], LR, '리스제공자 리스수익 제거', tag=P.fy, cf=e['lr_acct'])
        if Dep:
            P.add(blk, '당기', '내부리스', memo, e['dep_acct'], -Dep, '사용권자산 감가상각비 제거', tag=P.fy, cf=e['dep_acct'])
        if Int:
            P.add(blk, '당기', '내부리스', memo, e['int_acct'], -Int, '리스부채 이자비용 제거', tag=P.fy, cf=e['int_acct'])
        st_lr = st.get('ic_lease_lr') or {}
        lr_o = r0(e['lr_cum']) if e['lr_cum'] is not None else (0 if new else r0(st_lr.get(e['no'], 0)))
        _attr(P, lessor, -LR, -(lr_o + LR), lr_o, blk, '내부리스', memo, tag_open)
        _attr(P, lessee, Dep + Int, -(X - lr_o) + Dep + Int, X - lr_o, blk, '내부리스', memo, tag_open)
        P.ic_x['lease'][e['no']] = -X + Dep + Int - LR
        P.ic_x.setdefault('lease_lr', {})[e['no']] = lr_o + LR
        prev = st_ls.get(e['no'])
        rows.setdefault('lease', []).append(dict(no=e['no'], new=new, ROU=ROU, LL=LL, LR=LR, Dep=Dep, Int=Int, X=X,
                                                 exp_X=(0 if new else (-prev if prev is not None else None))))
    P.ic_rows = rows


def close_state(P, st):
    x = getattr(P, 'ic_x', None)
    if not x:
        return
    for name, key in (('allow', 'ic_allow'), ('bond', 'ic_bond'), ('lease', 'ic_lease'), ('lease_lr', 'ic_lease_lr')):
        v = {a: b for a, b in (x.get(name) or {}).items() if b}
        if v:
            st[key] = v
