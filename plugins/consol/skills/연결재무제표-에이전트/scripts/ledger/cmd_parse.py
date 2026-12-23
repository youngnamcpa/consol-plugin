# -*- coding: utf-8 -*-
"""parse: 스캔대상목록의 자료를 모두 읽어 표준 줄로 쓰고, 계정 대사(L04)·거래처 잔액 대사(L05)와 여쭐 질문을 낸다.

스캔대상목록.json
  {"기준일": "2026-12-31", "시작일": "2026-01-01",
   "자료": [{"번호": 1, "회사": "P", "종류": "분개장", "파일": "/…/P_분개장.xlsx"},
            {"번호": 2, "회사": "P", "종류": "시산표", "파일": "/…/P_시산표.xlsx"},
            {"번호": 3, "회사": "P", "종류": "거래처잔액", "파일": "/…/P_거래처잔액.xlsx", "계정": "외상매출금"}]}
scan(manifest_path, work, keep_tmp=False) -> 보고 dict(원천, 대사, 질문, 실패, 종료코드)
"""
import datetime as dt
import shutil
from collections import defaultdict

from .cli import command
from . import draft as D
from .balance import parse_balance, ledger_balances, reconcile, reconcile_parties
from .common import parse_date, col_letter, gate_kr, emit
from .header import FIELD_KR
from .journal import parse_journal
from .schema import write_csv, J_FIELDS, B_FIELDS
from .source import kind_of, prepare, label, KIND_LABEL
from .xlsx import write_book


def _period(man):
    end = parse_date(man.get('기준일'))
    st = parse_date(man.get('시작일'))
    if end and not st:
        try:
            st = dt.date(end.year - 1, end.month, end.day) + dt.timedelta(days=1)
        except ValueError:
            st = dt.date(end.year - 1, end.month, 28) + dt.timedelta(days=1)
    return dict(시작=st, 끝=end)


def _end_tb(bals, period):
    """대사에 쓸 시산표 줄: 기준일이 다른 시산표(취득일·처분일 기준 등)가 함께 있으면 기말 기준일 것만."""
    tb = [b for b in bals if b.src_kind == 'tb']
    dates = {b.as_of for b in tb}
    if len(dates) > 1:
        end = period['끝'] if period['끝'] in dates else max(d for d in dates if d)
        tb = [b for b in tb if b.as_of == end]
    return tb


def scan(manifest, work, keep_tmp=False):
    man = D.jload(manifest) if isinstance(manifest, str) else manifest
    P = D.paths(work)
    D.jdump(P['manifest'], man)
    specs = D.jload(P['specs'], {})
    period = _period(man)
    results = []
    J = defaultdict(list)          # 회사 -> 분개장 줄
    L = defaultdict(list)          # 회사 -> 원장 줄
    B = defaultdict(list)          # 회사 -> 잔액 줄(시산표, 거래처잔액, 거래처목록, 원장 기초·기말)
    led_open = defaultdict(dict)
    tables = {}
    for i, src in enumerate(man.get('자료') or [], 1):
        src = dict(src)
        src.setdefault('번호', i)
        kind = kind_of(src)
        if kind is None:
            try:
                book, preps = prepare(src, P['tmp'], specs)
                kind = preps[0].kind if preps else 'journal'
                book.close()
            except Exception:
                kind = 'journal'
            src['종류'] = KIND_LABEL.get(kind, kind)
        co = src.get('회사') or ''
        if kind in ('journal', 'ledger'):
            r = parse_journal(src, P['tmp'], specs, period)
            if r.status in ('ok', 'fail'):
                (J if r.kind == 'journal' else L)[co].extend(r.lines)
                if r.kind == 'ledger':
                    lb = ledger_balances(r)
                    B[co].extend(lb)
                    for b in lb:
                        led_open[co][('c', b.acct_code) if b.acct_code else ('n', b.acct_norm)] = b.open_signed
        else:
            r = parse_balance(src, P['tmp'], specs, as_of=parse_date(src.get('기준일')) or period['끝'])
            if r.status in ('ok', 'fail'):
                B[co].extend(r.balances)
                if r.rows:
                    tables[str(src['번호'])] = dict(회사=co, 종류=src.get('종류'), 행=r.rows)
        results.append(r)
    for co in set(J) | set(L):
        write_csv(f"{P['std']}/분개_{co}.csv", J.get(co, []) + L.get(co, []), J_FIELDS)
    for co in B:
        write_csv(f"{P['std']}/잔액_{co}.csv", B[co], B_FIELDS)
    for k, t in tables.items():
        D.jdump(f"{P['std']}/표_{k}.json", t)
    # 계정 대사(L04)와 거래처 잔액 대사(L05)
    recon, precon, gates = [], [], []
    for co in sorted(set(J) | set(L)):
        lines = J.get(co) or L.get(co) or []
        if not lines:
            continue
        tb = _end_tb(B.get(co, []), period)
        if J.get(co) and not tb:
            tb = [b for b in B.get(co, []) if b.src_kind == 'ledger']
        if not tb:
            continue
        opens = led_open.get(co) if (L.get(co) and not J.get(co)) else None
        rows = reconcile(lines, tb, opens)
        for x in rows:
            x['회사'] = co
        recon += rows
        bad = [x for x in rows if x['판정'] == '차이' or (x['판정'] == '잔액 자료에 없음' and (x['차변'] - x['대변']) != 0)]
        gates.append(dict(코드='L04', 회사=co, 내용='분개장 계정별 집계 = 잔액 자료 기말', 결과='FAIL' if bad else 'PASS',
                          상세=f'계정 {len(rows)}개, 차이 {len(bad)}개' + (': ' + ', '.join(f"{x['계정명']} {x['차이'] if x['차이'] is not None else ''}" for x in bad[:5]) if bad else '')))
    for co in sorted(B):
        pl = [b for b in B[co] if b.src_kind == 'party_balance']
        tb = _end_tb(B[co], period)
        if not pl or not tb:
            continue
        rows = reconcile_parties(pl, tb)
        for x in rows:
            x['회사'] = co
        precon += rows
        bad = [x for x in rows if x['차이'] not in (0, None)]
        gates.append(dict(코드='L05', 회사=co, 내용='거래처별 잔액 합 = 시산표 같은 계정 잔액', 결과='FAIL' if bad else 'PASS',
                          상세=f'계정 {len(rows)}개, 차이 {len(bad)}개'))
    questions = [q for r in results for q in r.questions]
    summ = [r.summary() for r in results]
    fails = [dict(자료=r.label, **g) for r in results for g in r.failed] + [g for g in gates if g['결과'] == 'FAIL']
    D.jdump(P['parsed'], dict(기간=period, 원천=summ, 대사검증=gates))
    D.jdump(P['recon'], dict(계정대사=recon, 거래처잔액대사=precon))
    D.jdump(P['questions'], questions)
    _excel(P, results, recon, precon, questions)
    if not keep_tmp:
        shutil.rmtree(P['tmp'], ignore_errors=True)
    code = 1 if fails else (3 if questions else 0)
    return dict(원천=[dict(자료=s['자료'], 회사=s['회사'], 종류=s['종류'], 상태=s['상태'], 줄수=s['줄수'], 전표키=s['전표키'],
                         검증=[g['코드'] + ' ' + g['결과'] for g in s['검증']]) for s in summ],
                대사=[dict(코드=g['코드'], 회사=g['회사'], 결과=g['결과'], 상세=g['상세']) for g in gates],
                질문수=sum(len(q['항목']) for q in questions), 실패=fails, 종료코드=code, 확인엑셀=P['x_parse'])


def _excel(P, results, recon, precon, questions):
    rows = []
    for r in results:
        c = r.counts
        rows.append([r.label, r.src.get('회사'), KIND_LABEL.get(r.kind, r.kind), r.sheet,
                     (r.header.row + 1) if (r.header and r.header.row is not None) else None, r.voucher_key, c.get('원본'), c.get('데이터'),
                     c.get('합계'), c.get('이월·월계·누계'), c.get('전기이월'), c.get('0원'), c.get('공백', 0) + c.get('반복머리글', 0) + c.get('계정머리', 0),
                     r.n_vouchers or None, len(r.unbalanced) or None,
                     ', '.join(gate_kr(g) for g in r.gates), {'ok': '읽음', 'fail': '확인 필요', 'question': '여쭐 내용 있음',
                                                                           'error': '열지 못함'}.get(r.status, r.status)])
    s1 = dict(name='원천 읽기', head=['원천', '회사', '종류', '시트', '머리행', '전표키', '원본 행', '데이터', '합계·소계', '이월·월계·누계', '전기이월', '0원',
                                     '공백 등', '전표 수', '차대 불일치', '검증', '상태'],
              rows=rows, money=(6, 7, 8, 9, 10, 11, 12, 13, 14), review_col=16, review_values=('확인 필요', '여쭐 내용 있음', '열지 못함'),
              check=dict(label='차이', col=0, sums={6: '=G{0}-SUM(H{0}:M{0})'}))
    n = len(rows)
    s1['check']['sums'] = {6: f'=SUM(G2:G{n + 1})-SUM(H2:M{n + 1})' if n else 0}
    mrows = []
    for r in results:
        if not r.header:
            continue
        hd = r.header
        for f, j in hd.cols.items():
            mrows.append([r.label, FIELD_KR.get(f, f), col_letter(j), hd.labels[j] if j < len(hd.labels) else '',
                          {'exact': '머리글 일치', 'contains': '머리글 포함', 'neighbor': '옆 열로 판정', 'spec': '확정 매핑'}.get(hd.how.get(f), '')])
    s2 = dict(name='열 매핑', head=['원천', '표준 칸', '열', '원천 머리글', '판정'], rows=mrows)
    rrows = []
    for i, x in enumerate(recon, 2):
        rrows.append([x['회사'], x['계정코드'], x['계정명'], x['기초'], x['차변'], x['대변'], f'=D{i}+E{i}-F{i}' if x['기초'] is not None else None,
                      x['잔액기말'], f'=H{i}-G{i}' if (x['잔액기말'] is not None and x['기초'] is not None) else None, x['판정'], x['기초출처']])
    s3 = dict(name='계정 대사', head=['회사', '계정코드', '계정명', '기초', '분개장 차변', '분개장 대변', '분개장 기말', '잔액 자료 기말', '차이', '판정', '기초 출처'],
              rows=rrows, money=(3, 4, 5, 6, 7, 8), review_col=9, review_values=('차이', '잔액 자료에 없음'),
              check=dict(label='차이', col=0, sums={8: None}))
    prow = [[x['회사'], x['계정명'], x['거래처합'], x['시산표'], f'=D{i}-C{i}' if x['시산표'] is not None else None] for i, x in enumerate(precon, 2)]
    s4 = dict(name='거래처 잔액 대사', head=['회사', '계정', '거래처별 합', '시산표', '차이'], rows=prow, money=(2, 3, 4),
              check=dict(label='차이', col=0, sums={4: None}))
    sheets = [s1, s3, s4, s2]
    if questions:
        qrows = []
        for q in questions:
            for it in q['항목']:
                qrows.append([q['자료'], it['번호'], it['문구'], ', '.join(it.get('후보') or []), it.get('추정') or '', None])
        sheets.insert(1, dict(name='여쭐 내용', head=['원천', '번호', '여쭐 내용', '후보 열', '추정', '답'], rows=qrows, keyin=(5,),
                              widths=[14, 6, 90, 14, 8, 14]))
    write_book(P['x_parse'], sheets)


@command('parse', '원천 자료를 읽어 표준 줄, 계정 대사, 여쭐 질문, 확인용 엑셀을 만든다')
def setup(p):
    p.add_argument('manifest', help='스캔대상목록.json')
    p.add_argument('work', help='작업 폴더(원천스캔 하위 폴더를 만든다)')
    p.add_argument('--keep-tmp', action='store_true', help='변환 임시 파일을 남긴다')


def run(args):
    rep = scan(args.manifest, args.work, args.keep_tmp)
    emit(rep)
    return rep['종료코드']


setup.run = run
