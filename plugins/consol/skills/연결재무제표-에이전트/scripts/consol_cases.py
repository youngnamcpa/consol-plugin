# -*- coding: utf-8 -*-
"""사례 라이브러리 회귀 러너.

usage
  python consol_cases.py list [--topic NCI] [--gaap K-IFRS] [--support 지원] [--variant V1]
  python consol_cases.py run  [--all | --id C-NCI-03,C-ACQ-01 | --topic NCI | --mode partial] [--jobs 4] [--out <폴더>] [--quiet]
  python consol_cases.py lock <사례ID | --all>      # 오케스트레이터만. expected.json 해시와 현재 PASS 여부를 locks.json 에 기록

사례 폴더 cases/<사례ID>/
  case.json      중립 메타(id, scenario, topics, gaap, difficulty, engine_support, expected_status, tolerance, variant, mode, balancing,
                 policy = [[정책 필드, 값]] 선택. 입력 정책 행 뒤에 더한다)
                 mode: full(회사별 시산 전체) / partial(원천 숫자만으로 만든 최소 시산. balancing 에 균형 규칙 표시,
                 기대값은 조정분개 단위 ENTRY.* · 연결CF 항목 CFL.* 등 균형 계정과 무관한 키)
  input/         00~06 입력 규약을 JSON 으로 둔 것(시트명: 행 목록, 설정은 항목: 값). 러너가 xlsx 입력 폴더로 만든 뒤 엔진에 넣는다
  expected.json  {"keys": {"BS.영업권@1": 값, ...}, "xfail_keys": [...]}  (키 규칙은 expected_keys.py)

판정
  PASS      기대값 전 키가 허용오차 이내, verify exit 0
  KNOWN_DIFF 불일치 키가 전부 diff_class 원천오류(기대값 자료 오류 확인)이고 차이가 기록 차이와 허용오차 이내. 종료 영향 없음
  DIFF      차이 있음(또는 키 없음, 원천오류 키의 차이가 기록과 다름)  exit 1
  NEG_OK    음성 사례(case.json expect_mismatch=true, 기대값 자료의 산술 오류가 확인된 정답): 엔진이 verify 통과하고
            불일치 키가 1개 이상이며 전부 diff_class 원천오류 기록 차이와 허용오차 이내. 일치하거나 차이가 기록과 다르면 DIFF
  XFAIL     engine_support=미지원 사례, 또는 diff_class '*' 가 엔진결함(수정 예정)인 사례가 예상대로 실패(차이, 예외, verify FAIL)
  XPASS     미지원 표시인데 통과                                      exit 4
  ERROR     엔진 예외, verify FAIL, 잠금 해시 불일치                  exit 1
  NOEXPECT  기대값 없음. verify 통과만 확인(verify FAIL 이면 ERROR)
  잠금된 PASS 사례가 PASS 가 아니면 회귀로 본다(exit 1).
산출: <작업 루트>/_work/regress/<일시>/차이표.json (작업 루트 = 환경변수 CONSOL_HOME, consol_paths), 차이표.xlsx (하우스스타일)
원인분류: cases/diff_class.json {사례ID: {키: [분류, 메모(, 기록 차이)]}}. 분류는 엔진결함 / 입력해석 / 원천오류 / 끝전 / 미분류. 없으면 미분류.
  원천오류: 독립 손계산으로 기대값 자료 쪽 오류를 확인한 키. 셋째 칸 = 기록 차이(엔진 - 기대값). 기대값은 고치지 않는다.
exit: 0 통과, 1 DIFF·ERROR·회귀, 2 사용법, 4 XPASS 또는 잠금 미등록. 겹치면 1 > 4.
"""
import concurrent.futures as cf
import contextlib
import datetime as dt
import hashlib
import io
import json
import os
import shutil
import subprocess
import sys
import traceback

sys.dont_write_bytecode = True
HERE = os.path.dirname(os.path.abspath(__file__))
SKILL = os.path.dirname(HERE)
CASES = os.path.join(SKILL, 'cases')
LOCKS = os.path.join(CASES, 'locks.json')
DIFFCLS = os.path.join(CASES, 'diff_class.json')
sys.path.insert(0, HERE)
import consol_paths  # noqa: E402

WORKROOT = consol_paths.regress_dir()

import expected_keys  # noqa: E402

FILES = {'00': ('00_연결구조', ('설정', '회사', '취득시 자본', '공시계정', '지분법', '지분변동', '소유관계', '관계기업', '우선주', '우선주기간',
                                '취득대가', '조건부대가', '지배기업자본변동')),
         '01': ('01_회사별', ('잔액', 'CF')),
         '02': ('02_내부거래', ('채권채무', '수익비용', '미실현_재고', '미실현_유형자산', '배당', 'CF내부거래', '내부충당금', '내부사채', '내부리스', '내부보증', '내부거래차이')),
         '03': ('03_PPA', ('PPA', 'PPA실현', '영업권손상', '측정기간조정', '기간별세율')),
         '05': ('05_환율', ('환율', '자본환율')),
         '06': ('06_수기조정', ('수기조정',))}
DATE_SET = tuple(f'기준일{k}' for k in range(1, 7))


# ------------------------------------------------------------------ 사례 읽기
def case_ids():
    out = []
    for d in sorted(os.listdir(CASES)):
        if os.path.exists(os.path.join(CASES, d, 'case.json')):
            out.append(d)
    return out


def load_case(cid):
    d = os.path.join(CASES, cid)
    meta = json.load(open(os.path.join(d, 'case.json'), encoding='utf-8'))
    spec = {}
    idir = os.path.join(d, 'input')
    for f in sorted(os.listdir(idir)) if os.path.isdir(idir) else []:
        if f.endswith('.json'):
            spec.update(json.load(open(os.path.join(idir, f), encoding='utf-8')))
    ep = os.path.join(d, 'expected.json')
    exp = json.load(open(ep, encoding='utf-8')) if os.path.exists(ep) else None
    return meta, spec, exp


def exp_hash(cid):
    p = os.path.join(CASES, cid, 'expected.json')
    if not os.path.exists(p):
        return None
    d = json.load(open(p, encoding='utf-8'))
    return hashlib.sha256(json.dumps(d, sort_keys=True, ensure_ascii=False).encode()).hexdigest()


# ------------------------------------------------------------------ 입력 폴더 만들기
def _date(v):
    if isinstance(v, str) and len(v) >= 10 and v[4] == '-' and v[7] == '-':
        try:
            return dt.date.fromisoformat(v[:10])
        except ValueError:
            return v
    return v


def materialize(spec, folder):
    """spec(시트명 -> 행) 을 입력 폴더 규약의 xlsx 로 쓴다. 빈 양식(make_template) 위에 채운다."""
    import openpyxl
    import consol_io
    from consol_io import DATECOLS
    if os.path.exists(folder):
        shutil.rmtree(folder)
    consol_io.make_template(folder)
    for pre, (stem, sheets) in FILES.items():
        path = os.path.join(folder, f'{stem}.xlsx')
        wb = openpyxl.load_workbook(path)
        if pre == '00':
            ws = wb['설정']
            st = spec.get('설정', {})
            for r in range(2, ws.max_row + 1):
                k = ws.cell(r, 1).value
                if k in st:
                    ws.cell(r, 2).value = _date(st[k]) if k in DATE_SET else st[k]
            for fld, val in spec.get('정책') or []:      # 정책 덮어쓰기: [정책 필드, 값] 행을 정책 시트 6열로
                pw = wb['정책']
                for r in range(2, pw.max_row + 1):
                    if pw.cell(r, 1).value == fld:
                        pw.cell(r, 6).value = val
        for sh in sheets:
            if sh == '설정':
                continue
            rows = spec.get(sh) or []
            ws = wb[sh]
            dc = DATECOLS.get(sh, ())
            for i, row in enumerate(rows, 2):
                for j, v in enumerate(row, 1):
                    ws.cell(i, j).value = _date(v) if j in dc else v
        wb.save(path)
    for sh in ('개시자본', '확정연결'):
        rows = spec.get(sh) or []
        if rows:
            path = os.path.join(folder, '04_전기연결', '개시자본.xlsx')
            wb = openpyxl.load_workbook(path)
            for i, row in enumerate(rows, 2):
                for j, v in enumerate(row, 1):
                    wb[sh].cell(i, j).value = v
            wb.save(path)
    for i, cj in enumerate(spec.get('연결이월') or []):
        with open(os.path.join(folder, '04_전기연결', f'연결이월_{i}.json'), 'w', encoding='utf-8') as fh:
            json.dump(cj, fh, ensure_ascii=False)
    return folder


# ------------------------------------------------------------------ 한 사례 실행(별도 프로세스)
def run_engine(spec, work):
    """입력 폴더 생성 -> 읽기 -> 엔진 -> result.json -> verify. (result_path, verify_code, 메시지)"""
    import consol_io
    import consol_model
    import consol_engine
    import verify_consol
    from run_consol import meta_of
    os.makedirs(work, exist_ok=True)
    inp = materialize(spec, os.path.join(work, 'input'))
    raw = consol_io.read_folder(inp)
    m = consol_model.build(raw)
    if m.errors and not m.dates:
        return None, 2, '입력 결함: ' + '; '.join(m.errors)[:300]
    results, _ = consol_engine.compute(m)
    R = dict(meta=meta_of(m), periods=results, errors=m.errors, assumptions=m.assumptions,
             requests=list(dict.fromkeys(tuple(x) for x in m.requests)))
    rj = os.path.join(work, 'result.json')
    with open(rj, 'w', encoding='utf-8') as fh:
        fh.write(consol_engine.dumps(R))
    buf = io.StringIO()
    with contextlib.redirect_stdout(buf):
        code = verify_consol.main(rj, os.path.join(work, 'verify.json'))
    fails = [ln.strip() for ln in buf.getvalue().splitlines() if '[FAIL]' in ln]
    return rj, code, '; '.join(fails)[:400]


def compare(R, exp, tol):
    rows = []
    for key, ev in (exp.get('keys') or {}).items():
        try:
            gv = expected_keys.get(R, key) if R else None
        except Exception as e:  # 키 규칙 오류
            gv = None
            rows.append(dict(key=key, exp=ev, got=None, diff=None, ok=False, note=f'키 오류 {e!r}'[:200]))
            continue
        if gv is None:
            rows.append(dict(key=key, exp=ev, got=None, diff=None, ok=False, note='키 없음'))
            continue
        d = round(gv - ev, 4)
        rows.append(dict(key=key, exp=ev, got=gv, diff=d, ok=abs(d) <= tol, note=''))
    return rows


def one(cid, work):
    meta, spec, exp = load_case(cid)
    if meta.get('policy'):          # case.json 정책 지정(예: 전통법 정답 사례의 mutual_parent_method): [정책 필드, 값] 행
        spec['정책'] = list(spec.get('정책') or []) + [list(x) for x in meta['policy']]
    sup = meta.get('engine_support', '지원')
    sup0 = sup.split('(')[0].strip() if isinstance(sup, str) else '지원'
    tol = float((meta.get('tolerance') or {}).get('value', 1) if isinstance(meta.get('tolerance'), dict) else meta.get('tolerance') or 1)
    out = dict(id=cid, support=sup0, mode=meta.get('mode', 'full'), verdict=None, verify=None, msg='', rows=[])
    try:
        with contextlib.redirect_stdout(io.StringIO()):
            rj, vcode, msg = run_engine(spec, os.path.join(work, cid))
        R = json.load(open(rj, encoding='utf-8')) if rj else None
        out['verify'] = vcode
        out['msg'] = msg
    except Exception as e:
        R, vcode = None, None
        out['msg'] = f'엔진 예외 {e!r}'[:300]
        out['trace'] = traceback.format_exc()[-1500:]
    if exp is None or not (exp.get('keys') or {}):
        if R is None or vcode != 0:
            out['verdict'] = 'XFAIL' if sup0 == '미지원' else 'ERROR'
        else:
            out['verdict'] = 'NOEXPECT'
        return out
    rows = compare(R, exp, tol)
    xk = set(exp.get('xfail_keys') or [])
    for r in rows:
        r['xfail'] = r['key'] in xk
    out['rows'] = rows
    bad = [r for r in rows if not r['ok'] and not r['xfail']]
    ok_engine = R is not None and vcode == 0
    defect = (diff_classes().get(cid, {}).get('*') or [''])[0] == '엔진결함'
    if meta.get('expect_mismatch') and sup0 != '미지원' and not defect:
        if not ok_engine:
            out['verdict'] = 'ERROR'
        elif bad and all(known_ok(cid, r, tol) for r in bad):
            out['verdict'] = 'NEG_OK'
        else:
            out['verdict'] = 'DIFF'
            out['msg'] = ('음성 사례인데 기대값 자료 오류 키가 엔진과 일치 ' if not bad else '음성 사례 차이가 기록과 다름 ') + out['msg']
        return out
    if sup0 == '미지원' or defect:
        out['verdict'] = 'XPASS' if ok_engine and not bad else 'XFAIL'
    elif not ok_engine:
        out['verdict'] = 'ERROR'
    elif bad and all(known_ok(cid, r, tol) for r in bad):
        out['verdict'] = 'KNOWN_DIFF'
    else:
        out['verdict'] = 'DIFF' if bad else 'PASS'
    return out


def diff_classes():
    return json.load(open(DIFFCLS, encoding='utf-8')) if os.path.exists(DIFFCLS) else {}


def known_ok(cid, row, tol, dc=None):
    """원천오류로 기록된 키이고 현재 차이(엔진 - 기대값)가 기록 차이와 허용오차 이내인지."""
    ent = (dc if dc is not None else diff_classes()).get(cid, {}).get(row['key'])
    if not ent or ent[0] != '원천오류' or len(ent) < 3 or row.get('diff') is None:
        return False
    row['known'] = ent[2]
    return abs(row['diff'] - ent[2]) <= tol


# ------------------------------------------------------------------ 산출
def write_report(res, outdir):
    os.makedirs(outdir, exist_ok=True)
    dc = diff_classes()
    table = []
    for r in res:
        for x in r.get('rows') or []:
            if x['ok']:
                continue
            cls, note = (dc.get(r['id'], {}).get(x['key']) or dc.get(r['id'], {}).get('*')
                         or (['범위밖(xfail)', ''] if x.get('xfail') else ['미분류', '']))[:2]
            table.append(dict(사례=r['id'], 키=x['key'], 기대=x['exp'], 엔진=x['got'], 차이=x['diff'], 판정=r['verdict'],
                              원인분류=cls, 메모=note or x.get('note', '')))
        if r['verdict'] == 'ERROR' or (r['verdict'] == 'XFAIL' and not r.get('rows')):
            cls, note = (dc.get(r['id'], {}).get('*') or ['미분류', ''])[:2]
            table.append(dict(사례=r['id'], 키='(실행)', 기대=None, 엔진=None, 차이=None, 판정=r['verdict'],
                              원인분류=cls, 메모=(note + ' ' if note else '') + r.get('msg', '')))
    with open(os.path.join(outdir, '차이표.json'), 'w', encoding='utf-8') as fh:
        json.dump(dict(results=res, diff_table=table), fh, ensure_ascii=False, indent=1)
    try:
        _xlsx(res, table, os.path.join(outdir, '차이표.xlsx'))
    except ImportError:
        pass
    return table


def _xlsx(res, table, path):
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter as CL
    F = '나눔바른고딕'
    thin = Side(style='thin', color='FFBFBFBF')
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    NUM = '#,##0;[Red](#,##0);-'
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    def sheet(name, head, rows, numcols=()):
        ws = wb.create_sheet(name)
        ws.sheet_view.showGridLines = False
        for j, h in enumerate(head, 1):
            c = ws.cell(1, j, h)
            c.font = Font(name=F, size=11, bold=True, color='FFFFFFFF')
            c.fill = PatternFill('solid', fgColor='FF000000')
            c.alignment = Alignment(horizontal='center', vertical='center')
            c.border = box
            ws.column_dimensions[CL(j)].width = 16 if j not in (1, 2) else 22
        for i, row in enumerate(rows, 2):
            for j, v in enumerate(row, 1):
                c = ws.cell(i, j, v)
                c.font = Font(name=F, size=11)
                c.border = box
                if j in numcols:
                    c.number_format = NUM
        ws.freeze_panes = 'A2'
        return ws

    cnt = {}
    for r in res:
        cnt[r['verdict']] = cnt.get(r['verdict'], 0) + 1
    srows = [(k, v) for k, v in sorted(cnt.items())]
    ws = sheet('요약', ['판정', '건수'], srows, numcols=(2,))
    n = len(srows) + 2
    ws.cell(n, 1, '합계').font = Font(name=F, size=11, bold=True)
    ws.cell(n, 2, f'=SUM(B2:B{n - 1})').number_format = NUM
    ws.cell(n + 1, 1, '검증(사례 수 차이)').font = Font(name=F, size=11)
    ws.cell(n + 1, 2, f'=B{n}-{len(res)}').number_format = NUM
    sheet('사례별', ['사례', '모드', '지원', '판정', 'verify', '키 수', '불일치 키', '메시지'],
          [(r['id'], r.get('mode', 'full'), r['support'], r['verdict'], r['verify'], len(r.get('rows') or []),
            sum(1 for x in r.get('rows') or [] if not x['ok']), r.get('msg', '')) for r in res], numcols=(6, 7))
    sheet('차이표', ['사례', '키', '기대', '엔진', '차이', '판정', '원인분류', '메모'],
          [(t['사례'], t['키'], t['기대'], t['엔진'], t['차이'], t['판정'], t['원인분류'], t['메모']) for t in table],
          numcols=(3, 4, 5))
    wb.properties.creator = ''
    wb.properties.lastModifiedBy = ''
    wb.save(path)


# ------------------------------------------------------------------ 명령
def _filter(ids, args):
    def opt(name):
        return args[args.index(name) + 1] if name in args else None
    topic, gaap, sup, var = opt('--topic'), opt('--gaap'), opt('--support'), opt('--variant')
    mode = opt('--mode')
    idset = set(opt('--id').split(',')) if opt('--id') else None
    out = []
    for cid in ids:
        meta = json.load(open(os.path.join(CASES, cid, 'case.json'), encoding='utf-8'))
        if idset and cid not in idset:
            continue
        if topic and topic not in meta.get('topics', []):
            continue
        if gaap and meta.get('gaap') != gaap:
            continue
        if sup and not str(meta.get('engine_support', '')).startswith(sup):
            continue
        if var and (meta.get('variant') or {}).get('type') != var:
            continue
        if mode and meta.get('mode', 'full') != mode:
            continue
        out.append((cid, meta))
    return out


def cmd_list(args):
    sel = _filter(case_ids(), args)
    for cid, m in sel:
        v = m.get('variant') or {}
        print(f"{cid:<12} {m.get('mode', 'full'):<7} {','.join(m.get('topics', [])):<8} {m.get('gaap', ''):<7} {str(m.get('engine_support', '')):<24} "
              f"{m.get('expected_status', ''):<6} {v.get('type', '')}/{v.get('seed', '')}")
    print(f'{len(sel)}건')
    return 0


def _child(cid, work):
    p = subprocess.run([sys.executable, os.path.abspath(__file__), '_one', cid, work],
                       capture_output=True, text=True, encoding='utf-8', errors='replace',
                       env=consol_paths.child_env(PYTHONDONTWRITEBYTECODE='1'), timeout=600)
    try:
        return json.loads(p.stdout.strip().splitlines()[-1])
    except Exception:
        return dict(id=cid, support='?', verdict='ERROR', verify=None, msg=(p.stderr or p.stdout)[-300:], rows=[])


def cmd_run(args):
    if not any(a in args for a in ('--all', '--id', '--topic', '--support', '--variant', '--gaap', '--mode')):
        print(__doc__)
        return 2
    sel = [c for c, _ in _filter(case_ids(), args)]
    if not sel:
        print('대상 사례 없음')
        return 0
    jobs = int(args[args.index('--jobs') + 1]) if '--jobs' in args else 4
    stamp = dt.datetime.now().strftime('%Y%m%d_%H%M%S')
    outdir = args[args.index('--out') + 1] if '--out' in args else os.path.join(WORKROOT, stamp)
    work = os.path.join(outdir, 'run')
    with cf.ThreadPoolExecutor(max_workers=jobs) as ex:
        res = list(ex.map(lambda c: _child(c, work), sel))
    locks = json.load(open(LOCKS, encoding='utf-8')) if os.path.exists(LOCKS) else {}
    unlocked, regress = [], []
    for r in res:
        lk = locks.get(r['id'])
        h = exp_hash(r['id'])
        if lk is None:
            unlocked.append(r['id'])
        elif h is not None and lk.get('sha') != h:
            r['verdict'] = 'ERROR'
            r['msg'] = 'expected.json 잠금 해시 불일치(변조 또는 잠금 갱신 필요)'
        elif (lk.get('pass') and r['verdict'] != 'PASS') or (lk.get('verdict') in ('KNOWN_DIFF', 'NEG_OK') and r['verdict'] != lk.get('verdict')):
            regress.append(r['id'])
    table = write_report(res, outdir)
    cnt = {}
    for r in res:
        cnt[r['verdict']] = cnt.get(r['verdict'], 0) + 1
    if '--quiet' not in args:
        for r in res:
            if r['verdict'] not in ('PASS', 'XFAIL', 'NOEXPECT'):
                bad = [x for x in r.get('rows') or [] if not x['ok']]
                print(f"[{r['verdict']}] {r['id']} ({r.get('mode', 'full')}) " + (f"{len(bad)}키 불일치 " if bad else '') + r.get('msg', '')[:160])
    uncls = sum(1 for t in table if t['원인분류'] == '미분류' and t['판정'] in ('DIFF', 'ERROR'))
    code = 1 if (cnt.get('DIFF') or cnt.get('ERROR') or regress) else 4 if (cnt.get('XPASS') or unlocked) else 0
    bym = {}
    for r in res:
        m_ = r.get('mode', 'full')
        bym.setdefault(m_, {}).setdefault(r['verdict'], 0)
        bym[m_][r['verdict']] += 1
    print(' / '.join(f"{m_}: " + ', '.join(f'{k} {v}' for k, v in sorted(c.items())) for m_, c in sorted(bym.items())))
    print(f"사례 {len(res)}건: " + ', '.join(f'{k} {v}' for k, v in sorted(cnt.items())) +
          f" | 미분류 {uncls} | 회귀 {len(regress)} | 잠금 미등록 {len(unlocked)} | 차이표 {outdir}  exit {code}")
    return code


def cmd_lock(args):
    ids = case_ids() if '--all' in args else [a for a in args if not a.startswith('--')]
    if not ids:
        print(__doc__)
        return 2
    locks = json.load(open(LOCKS, encoding='utf-8')) if os.path.exists(LOCKS) else {}
    stamp = dt.datetime.now().strftime('%Y%m%d_%H%M%S')
    work = os.path.join(WORKROOT, stamp + '_lock', 'run')
    with cf.ThreadPoolExecutor(max_workers=4) as ex:
        res = list(ex.map(lambda c: _child(c, work), ids))
    for r in res:
        locks[r['id']] = {'sha': exp_hash(r['id']), 'pass': r['verdict'] == 'PASS', 'verdict': r['verdict']}
    with open(LOCKS, 'w', encoding='utf-8') as fh:
        json.dump(dict(sorted(locks.items())), fh, ensure_ascii=False, indent=1)
    print(f'잠금 {len(res)}건, PASS {sum(1 for r in res if r["verdict"] == "PASS")}')
    return 0


def main(argv):
    if not argv or argv[0] in ('-h', '--help'):
        print(__doc__)
        return 2
    if argv[0] == '_one':
        r = one(argv[1], argv[2])
        print(json.dumps(r, ensure_ascii=False, default=str))
        return 0
    return {'list': cmd_list, 'run': cmd_run, 'lock': cmd_lock}.get(argv[0], lambda a: (print(__doc__), 2)[1])(argv[1:])


if __name__ == '__main__':
    consol_paths.utf8_console()
    sys.exit(main(sys.argv[1:]))
