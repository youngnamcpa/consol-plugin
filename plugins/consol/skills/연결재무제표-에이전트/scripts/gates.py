# -*- coding: utf-8 -*-
"""연결재무제표 스킬 통합 게이트.

usage
  python gates.py [--fast | --full] [--only G3,G6] [--fail-fast] [--lock]
  --lock : 현재 결과로 기준선 해시를 잠근다(오케스트레이터만, 진행 기록에 결정 사유를 남길 것)

단계
  G0 환경·원천   venv(openpyxl), 재계산 엔진(LibreOffice 또는 Windows Excel), 로컬 원천 매니페스트(크기 0 초과, 해시 일치)
  G1 정적        py_compile, 스킬 폴더 허용 구조, 캐시 폴더 없음, 카드·사례 메타 금지 필드
  G2 단위        scripts/tests/test_*.py (없으면 미구현)
  G3 사례 회귀   합성 2개년(독립 손계산 대조), 이월 단독연도(2개년 결과와 동일), 기준선 해시, 작업 폴더 실사례
  G4 불변식      invariants.py: 시드 고정 무작위 합성(synth_random) fast 50건, full 500건. verify 전부 PASS(REVIEW 허용 목록)와
                 대차·귀속·롤포워드·순서 불변·배율·퇴화(100%, 원화, 내부거래 없음)·이월. 실패 시드와 최소 재현은 _work/gates/g4/
  G5 렌더 대조   합성 산출 엑셀 재계산(consol_recalc) 대조. full 은 대규모 합성 2건(synth_big, K-IFRS·일반기업회계기준)을 run·verify·render_check 로
  G6 금칙어      회사명 금칙어: 스킬 폴더, 산출 엑셀
  G7 인용        스킬 폴더의 기준서 문단 표기가 로컬 기준서 원문 또는 검증 목록에 있는지
  G8 민감도      mutate.py: 결과·입력·엔진 고의 오류 주입 시 verify FAIL. fast 대표 12종, full 전체. 검출표 _work/gates/g8/g8_표.md
  G9 출처 금칙어 참고문헌 금칙어: 스킬 폴더, 산출 엑셀

exit: 0 통과, 1 실패, 2 사용법, 3 미실시(환경 미비 또는 미구현 단계 포함), 4 기준선 갱신 필요. 겹치면 1 > 3 > 4.
  개발 전용 자원(금칙어.txt, 출처금칙어.txt, 자료/, local_cases.json)이 없어 건너뛴 항목은 SKIP(개발 전용)으로 표시하고 exit 에 넣지 않는다.
결과: <작업>/_work/gates/<일시>/gates.json, <작업>/_work/gates/latest.json  (<작업> = consol_paths.home(): CONSOL_HOME)
"""
import datetime as dt
import glob
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys

sys.dont_write_bytecode = True
HERE = os.path.dirname(os.path.abspath(__file__))
SKILL = os.path.dirname(HERE)
sys.path.insert(0, HERE)
import consol_paths  # noqa: E402
import consol_recalc  # noqa: E402

WORKROOT = consol_paths.home()
GW = consol_paths.gates_dir()
BAN_CO = consol_paths.ban_company()             # 개발 전용
BAN_SRC = consol_paths.ban_source()             # 개발 전용
SRC_DIR = consol_paths.source_dir()             # 개발 전용
LOCAL_CASES = consol_paths.local_cases()        # 개발 전용. 스킬 밖 실사례 목록 {이름: {input: 경로}}
BASELINE = os.path.join(SKILL, 'cases', 'baseline.json')
BASELINE_LOCAL = consol_paths.baseline_local()  # 개발 전용
CASE = os.path.join(SKILL, 'cases', '합성_P_S1_S2')
ENV = consol_paths.child_env(PYTHONDONTWRITEBYTECODE='1')
ALLOWED_TOP = {'SKILL.md', 'scripts', 'cases', 'references'}
FORBIDDEN_FIELDS = ('source', 'sources', 'file', 'line', 'line_start', 'line_end', 'page', 'locs')

R = []          # (gate, name, status, detail) status: PASS FAIL SKIP TODO LOCK


def add(g, name, st, detail='', dev=False):
    r = dict(gate=g, name=name, status=st, detail=str(detail)[:400])
    if dev:
        r['dev'] = True             # 개발 전용 자원 없음: exit 에 넣지 않는다
    R.append(r)


def sh(cmd, cwd=None, timeout=900):
    p = subprocess.run(cmd, cwd=cwd, env=ENV, capture_output=True, text=True, encoding='utf-8', errors='replace', timeout=timeout)
    return p.returncode, (p.stdout or '') + (p.stderr or '')


def sha(path):
    h = hashlib.sha256()
    with open(path, 'rb') as f:
        for b in iter(lambda: f.read(1 << 20), b''):
            h.update(b)
    return h.hexdigest()


def result_hash(rj):
    d = json.load(open(rj, encoding='utf-8'))
    return hashlib.sha256(json.dumps(d, sort_keys=True, ensure_ascii=False).encode()).hexdigest()


def words(path):
    if not os.path.exists(path):
        return []
    return [w.strip() for w in open(path, encoding='utf-8') if w.strip() and not w.startswith('#')]


def text_files(root):
    for dp, dn, fn in os.walk(root):
        dn[:] = [d for d in dn if d != '__pycache__']
        for f in fn:
            if f.endswith(('.py', '.md', '.json', '.jsonl', '.txt', '.csv')):
                yield os.path.join(dp, f)


# ------------------------------------------------------------------ G0
def g0():
    try:
        import openpyxl  # noqa: F401
        add('G0', 'openpyxl', 'PASS', sys.executable)
    except ImportError:
        add('G0', 'openpyxl', 'SKIP', f'{sys.executable} 에 openpyxl 없음. {consol_paths.venv_python()} 으로 실행(없으면 scripts/setup_env.py)')
    rb, _ = consol_recalc.backend()
    add('G0', '재계산 엔진', 'PASS' if rb else 'SKIP', consol_recalc.describe())
    man = os.path.join(GW, 'source_manifest.json')
    files = sorted(glob.glob(os.path.join(SRC_DIR, '*.md')))
    if not files:
        add('G0', '로컬 원천', 'SKIP', '개발 전용 자원 없음(원천 폴더)', dev=True)
        return
    cur = {os.path.basename(f): dict(size=os.path.getsize(f), sha=sha(f)) for f in files}
    zero = [k for k, v in cur.items() if v['size'] == 0]
    add('G0', '로컬 원천 크기 0 초과', 'FAIL' if zero else 'PASS', f'{len(cur)}개' + (f', 0바이트 {len(zero)}개' if zero else ''))
    if not os.path.exists(man):
        os.makedirs(GW, exist_ok=True)
        json.dump(cur, open(man, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
        add('G0', '원천 매니페스트', 'PASS', '최초 기록')
    else:
        old = json.load(open(man, encoding='utf-8'))
        ch = [k for k in old if k in cur and old[k]['sha'] != cur[k]['sha']]
        gone = [k for k in old if k not in cur]
        add('G0', '원천 불변(읽기 전용)', 'FAIL' if ch or gone else 'PASS', f'변경 {len(ch)}, 사라짐 {len(gone)}')


# ------------------------------------------------------------------ G1
def g1():
    bad = []
    for f in glob.glob(os.path.join(SKILL, '**', '*.py'), recursive=True):
        if '__pycache__' in f:
            continue
        try:
            compile(open(f, encoding='utf-8').read(), f, 'exec')
        except SyntaxError as e:
            bad.append(f'{os.path.relpath(f, SKILL)}: {e}'[:120])
    add('G1', '구문 컴파일', 'FAIL' if bad else 'PASS', '; '.join(bad))
    top = set(os.listdir(SKILL)) - {'.DS_Store'}
    extra = top - ALLOWED_TOP
    add('G1', '스킬 폴더 허용 구조', 'FAIL' if extra else 'PASS', ', '.join(sorted(extra)))
    caches = [os.path.relpath(d, SKILL) for d, _, _ in os.walk(SKILL) if os.path.basename(d) == '__pycache__']
    for d in caches:
        shutil.rmtree(os.path.join(SKILL, d), ignore_errors=True)
    add('G1', '캐시 폴더 없음', 'PASS', f'정리 {len(caches)}개' if caches else '')
    hits = []
    for f in glob.glob(os.path.join(SKILL, 'references', 'cards', '*.jsonl')):
        for i, line in enumerate(open(f, encoding='utf-8'), 1):
            if not line.strip():
                continue
            try:
                o = json.loads(line)
            except json.JSONDecodeError:
                hits.append(f'{os.path.basename(f)}:{i} JSON 오류')
                continue
            ks = [k for k in o if k in FORBIDDEN_FIELDS]
            if ks:
                hits.append(f'{os.path.basename(f)}:{i} {ks}')
    for f in glob.glob(os.path.join(SKILL, 'cases', '*', 'case.json')):
        o = json.load(open(f, encoding='utf-8'))
        ks = [k for k in o if k in FORBIDDEN_FIELDS]
        if ks:
            hits.append(f'{os.path.relpath(f, SKILL)} {ks}')
    add('G1', '카드·사례 메타 금지 필드 없음', 'FAIL' if hits else 'PASS', '; '.join(hits[:10]))


# ------------------------------------------------------------------ G2
def g2():
    tests = sorted(glob.glob(os.path.join(HERE, 'tests', 'test_*.py')))
    if not tests:
        add('G2', '단위 테스트', 'TODO', '미구현')
        return
    for t in tests:
        rc, out = sh([sys.executable, t])
        add('G2', os.path.basename(t), 'PASS' if rc == 0 else 'FAIL', out.strip().splitlines()[-1] if out.strip() else '')


# ------------------------------------------------------------------ G3, G5
def run_case(inp, work, out_xlsx, recalc=False):
    os.makedirs(work, exist_ok=True)
    rc, out = sh([sys.executable, os.path.join(HERE, 'run_consol.py'), 'run', inp, out_xlsx, '--work', work] + ([] if recalc else ['--no-recalc']))
    return rc, out


def g3(full, lock):
    base = json.load(open(BASELINE, encoding='utf-8')) if os.path.exists(BASELINE) else {}
    base_l = json.load(open(BASELINE_LOCAL, encoding='utf-8')) if os.path.exists(BASELINE_LOCAL) else {}
    run_dir = os.path.join(GW, 'run')
    # 합성 2개년
    inp = os.path.join(run_dir, 'syn_in')
    rc, out = sh([sys.executable, os.path.join(CASE, 'build_case.py'), inp])
    if rc:
        add('G3', '합성 입력 생성', 'FAIL', out[-300:])
        return
    w2 = os.path.join(run_dir, 'syn_full')
    rc, out = run_case(inp, w2, os.path.join(run_dir, 'out', '합성_2개년.xlsx'))
    add('G3', '합성 2개년 run(verify 포함)', 'PASS' if rc == 0 else 'FAIL', out.strip().splitlines()[-1] if out.strip() else rc)
    if rc:
        return
    ans = os.path.join(run_dir, '정답.json')
    sh([sys.executable, os.path.join(CASE, '정답_손계산.py'), ans])
    rc, out = sh([sys.executable, os.path.join(CASE, '대조.py'), os.path.join(w2, 'result.json'), ans])
    add('G3', '합성 독립 손계산 대조', 'PASS' if rc == 0 else 'FAIL', out.strip().splitlines()[-1] if out.strip() else rc)
    # 이월 단독연도
    inp1 = os.path.join(run_dir, 'syn_in_y2')
    carry = sorted(glob.glob(os.path.join(w2, '연결이월_*.json')))
    rc, out = sh([sys.executable, os.path.join(CASE, 'make_single_year.py'), inp, inp1, carry[0]]) if carry else (1, '이월 파일 없음')
    if rc == 0:
        w1 = os.path.join(run_dir, 'syn_y2')
        rc, out = run_case(inp1, w1, os.path.join(run_dir, 'out', '합성_단독.xlsx'))
        if rc == 0:
            a = json.load(open(os.path.join(w2, 'result.json'), encoding='utf-8'))['periods'][-1]
            b = json.load(open(os.path.join(w1, 'result.json'), encoding='utf-8'))['periods'][-1]
            dif = [k for k in set(a['cons']) | set(b['cons']) if round(a['cons'].get(k, 0) - b['cons'].get(k, 0))]
            dni = a['fs']['ni'] - b['fs']['ni']
            dcf = a['cf']['closing'] - b['cf']['closing']
            ok = not dif and not dni and not dcf
            add('G3', '이월 단독연도 = 2개년 결과', 'PASS' if ok else 'FAIL', f'시산 차이 계정 {len(dif)}, NI {dni}, CF기말 {dcf}')
        else:
            add('G3', '이월 단독연도 run', 'FAIL', out[-300:])
    else:
        add('G3', '이월 단독 입력 생성', 'FAIL', out[-300:])
    # 기준선 해시
    hs = {'합성_2개년': result_hash(os.path.join(w2, 'result.json'))}
    if os.path.exists(os.path.join(run_dir, 'syn_y2', 'result.json')):
        hs['합성_이월단독'] = result_hash(os.path.join(run_dir, 'syn_y2', 'result.json'))
    # 작업 폴더 실사례(스킬 밖)
    hl = {}
    if os.path.exists(LOCAL_CASES):
        for name, c in json.load(open(LOCAL_CASES, encoding='utf-8')).items():
            wl = os.path.join(run_dir, 'local_' + name)
            rc, out = run_case(c['input'], wl, os.path.join(run_dir, 'out', f'local_{name}.xlsx'))
            add('G3', f'실사례 {name} run', 'PASS' if rc == 0 else 'FAIL', out.strip().splitlines()[-1] if out.strip() else rc)
            if rc == 0:
                hl[name] = result_hash(os.path.join(wl, 'result.json'))
    if lock:
        json.dump(hs, open(BASELINE, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
        os.makedirs(GW, exist_ok=True)
        json.dump(hl, open(BASELINE_LOCAL, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
        add('G3', '기준선 잠금', 'PASS', f'합성 {len(hs)}, 실사례 {len(hl)}')
        return
    for nm, h in list(hs.items()) + list(hl.items()):
        ref = base.get(nm) or base_l.get(nm)
        if ref is None:
            add('G3', f'기준선 {nm}', 'LOCK', '기준선 없음(--lock 필요)')
        else:
            add('G3', f'기준선 {nm} 해시 동일', 'PASS' if ref == h else 'FAIL', '' if ref == h else '결과가 기준선과 다름')


def g3_cases():
    """사례 라이브러리 회귀: consol_cases.py run --all. exit 0 PASS, 4(XPASS·잠금 미등록) LOCK, 그 밖 FAIL."""
    if not any(d.startswith('C-') for d in os.listdir(os.path.join(SKILL, 'cases'))):
        add('G3', '사례 라이브러리', 'SKIP', '사례 없음')
        return
    rc, out = sh([sys.executable, os.path.join(HERE, 'consol_cases.py'), 'run', '--all', '--quiet', '--jobs', '6'],
                 timeout=3600)
    last = out.strip().splitlines()[-1] if out.strip() else rc
    add('G3', '사례 라이브러리 run --all', {0: 'PASS', 4: 'LOCK'}.get(rc, 'FAIL'), last)


def g5():
    import importlib
    sys.path.insert(0, HERE)
    xl = os.path.join(GW, 'run', 'out', '합성_2개년.xlsx')
    ex = os.path.join(GW, 'run', 'syn_full', 'render_expect.json')
    if not (os.path.exists(xl) and os.path.exists(ex)):
        add('G5', '렌더 대조', 'SKIP', 'G3 산출 없음')
        return
    rc, out = sh([sys.executable, os.path.join(HERE, 'render_check.py'), xl, ex, os.path.join(GW, 'run', 'syn_full')])
    st = {0: 'PASS', 3: 'SKIP'}.get(rc, 'FAIL')
    add('G5', '합성 렌더 재계산 대조', st, out.strip().splitlines()[-1] if out.strip() else rc)


def g5_big():
    """full 전용: 대규모 합성 2건(K-IFRS 다단계, 일반기업회계기준 단계취득·건별 처분손익)을 정식 명령 그대로 돈다.
    synth_big 입력 생성, run(계산·verify·렌더·render_check), verify_consol 단독 재실행, render_check 단독 재실행, 블록 25개 이상."""
    import openpyxl
    root = os.path.join(GW, 'run', 'big')
    if os.path.isdir(root):
        shutil.rmtree(root)
    os.makedirs(os.path.join(GW, 'run', 'out'), exist_ok=True)
    for g, label in (('kifrs', 'K-IFRS'), ('kgaap', '일반기업회계기준')):
        inp, work = os.path.join(root, f'in_{g}'), os.path.join(root, f'w_{g}')
        xl = os.path.join(GW, 'run', 'out', f'대규모_{label}.xlsx')
        rc, out = sh([sys.executable, os.path.join(HERE, 'synth_big.py'), inp, g])
        if rc:
            add('G5', f'대규모 {label} 입력 생성', 'FAIL', out[-300:])
            continue
        rc, out = sh([sys.executable, os.path.join(HERE, 'run_consol.py'), 'run', inp, xl, '--work', work], timeout=1800)
        key = [x for x in out.splitlines() if x.startswith(('검증 ', 'render_check exit', '검증 FAIL'))]
        add('G5', f'대규모 {label} run(계산, verify, 렌더, render_check)', {0: 'PASS'}.get(rc, 'FAIL'), ' / '.join(key) or rc)
        if rc:
            continue
        rc, out = sh([sys.executable, os.path.join(HERE, 'verify_consol.py'), os.path.join(work, 'result.json'), '--input', inp])
        tail = [x for x in out.splitlines() if x.startswith('검증 ')]
        add('G5', f'대규모 {label} verify_consol 단독', 'PASS' if rc == 0 else 'FAIL', tail[-1] if tail else rc)
        rc, out = sh([sys.executable, os.path.join(HERE, 'render_check.py'), xl, os.path.join(work, 'render_expect.json'), work], timeout=1800)
        add('G5', f'대규모 {label} render_check 단독', {0: 'PASS', 3: 'SKIP'}.get(rc, 'FAIL'),
            out.strip().splitlines()[-1] if out.strip() else rc)
        wb = openpyxl.load_workbook(xl)
        ws = [w for w in wb.worksheets if '연결조정분개' in w.title][0]
        heads = {c.value.split(' ')[0] for c in ws['A'] if isinstance(c.value, str) and re.match(r'^[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩIVXLC]+\. ', c.value)}
        add('G5', f'대규모 {label} 블록 번호 25개 이상', 'PASS' if len(heads) >= 25 else 'FAIL', f'{len(heads)}개')


# ------------------------------------------------------------------ G4, G8
def g4(full):
    n = 500 if full else 50
    rc, out = sh([sys.executable, os.path.join(HERE, 'invariants.py'), '--n', str(n), '--quiet'], timeout=5400)
    last = out.strip().splitlines()[-1] if out.strip() else f'exit {rc}'
    add('G4', f'불변식 합성 {n}건(verify, 대차, 귀속, 롤포워드, 순서, 배율, 퇴화, 이월)', 'PASS' if rc == 0 else 'FAIL', last)
    if rc:
        try:
            d = json.load(open(os.path.join(GW, 'g4', 'g4.json'), encoding='utf-8'))
            for mn in d.get('minimal', [])[:3]:
                add('G4', f"최소 재현 시드 {mn['seed']}", 'FAIL', f"기능 {','.join(mn['features']) or '-'}, {mn['years']}개년: "
                    + ('; '.join(mn['fails'][:1])) + f" (입력 _work/gates/g4/fail_{mn['seed']}/min_spec.json)")
        except (OSError, ValueError, KeyError):
            pass


def g8(full):
    rc, out = sh([sys.executable, os.path.join(HERE, 'mutate.py'), '--full' if full else '--fast', '--quiet'], timeout=3600)
    last = out.strip().splitlines()[-1] if out.strip() else f'exit {rc}'
    add('G8', '민감도 고의 오류 주입 ' + ('전체' if full else '대표 12종'), {0: 'PASS', 3: 'SKIP'}.get(rc, 'FAIL'), last)


# ------------------------------------------------------------------ G6, G9
def excel_strings(path):
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=False)
    yield ' '.join(ws.title for ws in wb.worksheets)
    yield ' '.join(str(x) for x in (wb.properties.creator, wb.properties.lastModifiedBy, wb.properties.title) if x)
    for ws in wb.worksheets:
        for row in ws.iter_rows(values_only=True):
            for v in row:
                if isinstance(v, str):
                    yield v


def ban_check(g, label, path):
    ws = words(path)
    if not ws:
        add(g, f'{label} 목록', 'SKIP', f'개발 전용 자원 없음({os.path.basename(path)})', dev=True)
        return
    hits = []
    for f in text_files(SKILL):
        t = open(f, encoding='utf-8', errors='ignore').read()
        for i, w in enumerate(ws, 1):
            if w in t:
                hits.append(f'{os.path.relpath(f, SKILL)} 목록{i}행')
    add(g, f'{label} 스킬 폴더 0건', 'FAIL' if hits else 'PASS', '; '.join(hits[:10]))
    xs = glob.glob(os.path.join(GW, 'run', 'out', '*.xlsx'))
    xs = [x for x in xs if 'local_' not in os.path.basename(x)]
    eh = 0
    try:
        for x in xs:
            for s in excel_strings(x):
                eh += sum(1 for w in ws if w in s)
        add(g, f'{label} 합성 산출 엑셀 0건', 'FAIL' if eh else 'PASS', f'{len(xs)}개 파일, {eh}건')
    except ImportError:
        add(g, f'{label} 산출 엑셀', 'SKIP', 'openpyxl 없음')


# ------------------------------------------------------------------ G7
STD_FILE = {'1110': '제1110호_연결재무제표.md', '1103': '제1103호_사업결합.md', '1021': '제1021호_환율변동효과.md',
            '1012': '제1012호_법인세.md', '1007': '제1007호_현금흐름표.md'}
RE_IFRS = re.compile(r'제\s?(1\d{3})호(?:(?!제\s?\d|")[^\n]){0,40}?문단\s*((?:[A-Z]{0,2}\d+(?:\.\d+)*[A-Z]?(?:\s*[,·]\s*)?)+)')
RE_KG = re.compile(r'일반기업회계기준\s*제\s?(\d+)장(?:(?!제\s?\d|")[^\n]){0,30}?문단\s*((?:실?\d+\.\d+(?:의\d+)?(?:\s*[,·]\s*)?)+)')


def para_in_md(md, p):
    t = open(md, encoding='utf-8').read()
    return re.search(r'(^|\n)\s*(#+\s*)?(\*\*)?' + re.escape(p) + r'(\*\*)?(\s|\.|$)', t) is not None


def g7():
    verified = set()
    cv = os.path.join(SKILL, 'references', 'cite_verified.json')
    if os.path.exists(cv):
        for x in json.load(open(cv, encoding='utf-8')):
            verified.add(x if isinstance(x, str) else x.get('cite'))
    miss, n = [], 0
    for f in text_files(SKILL):
        t = open(f, encoding='utf-8', errors='ignore').read()
        for m in RE_IFRS.finditer(t):
            for p in re.split(r'\s*[,·]\s*', m.group(2).strip()):
                if not p:
                    continue
                n += 1
                key = f'K-IFRS {m.group(1)} {p}'
                md = os.path.join(SRC_DIR, STD_FILE.get(m.group(1), '-'))
                if key in verified or (os.path.exists(md) and para_in_md(md, p)):
                    continue
                miss.append(f'{os.path.relpath(f, SKILL)}: {key}')
        for m in RE_KG.finditer(t):
            for p in re.split(r'\s*[,·]\s*', m.group(2).strip()):
                if not p:
                    continue
                n += 1
                key = f'K-GAAP {m.group(1)} {p}'
                md = os.path.join(SRC_DIR, f'제{int(m.group(1)):02d}장_연결재무제표.md') if m.group(1) in ('4', '04') else ''
                if key in verified or (md and os.path.exists(md) and para_in_md(md, p)):
                    continue
                miss.append(f'{os.path.relpath(f, SKILL)}: {key}')
    miss = sorted(set(miss))
    if miss and not os.path.isdir(SRC_DIR):
        add('G7', f'기준서 문단 표기 {n}건 중 검증목록 밖 {len(miss)}건 원문 대조', 'SKIP', '개발 전용 자원 없음(원천 폴더)', dev=True)
        return
    add('G7', f'기준서 문단 표기 {n}건 원문·검증목록 확인', 'FAIL' if miss else 'PASS', '; '.join(miss[:12]) + (f' 외 {len(miss) - 12}' if len(miss) > 12 else ''))


# ------------------------------------------------------------------ main
def main(argv):
    full = '--full' in argv
    lock = '--lock' in argv
    only = None
    if '--only' in argv:
        only = set(argv[argv.index('--only') + 1].split(','))
    steps = [('G0', g0), ('G1', g1), ('G2', g2), ('G3', lambda: (g3(full, lock), g3_cases())), ('G4', lambda: g4(full)), ('G5', lambda: (g5(), g5_big() if full else None)),
             ('G6', lambda: ban_check('G6', '회사명 금칙어', BAN_CO)), ('G7', g7), ('G8', lambda: g8(full)),
             ('G9', lambda: ban_check('G9', '출처 금칙어', BAN_SRC))]
    for g, fn in steps:
        if only and g not in only:
            continue
        if fn is None:
            add(g, '미구현', 'TODO')
            continue
        try:
            fn()
        except Exception as e:  # 게이트 자체 오류도 실패로 본다
            add(g, '게이트 실행 오류', 'FAIL', repr(e))
        if g in ('G0', 'G1') and any(r['gate'] == g and r['status'] == 'FAIL' for r in R):
            break
        if '--fail-fast' in argv and any(r['status'] == 'FAIL' for r in R):
            break
    sts = {r['status'] for r in R}
    hard = {r['status'] for r in R if not r.get('dev')}
    code = 1 if 'FAIL' in sts else 3 if ('SKIP' in hard or 'TODO' in hard) else 4 if 'LOCK' in sts else 0
    for r in R:
        print(f"[{r['status']:<4}] {r['gate']} {r['name']}" + (f"  {r['detail']}" if r['detail'] else ''))
    cnt = {s: sum(1 for r in R if r['status'] == s) for s in ('PASS', 'FAIL', 'SKIP', 'TODO', 'LOCK')}
    print(f'gates {"full" if full else "fast"}: ' + ', '.join(f'{k} {v}' for k, v in cnt.items()) + f'  exit {code}')
    stamp = dt.datetime.now().strftime('%Y%m%d_%H%M%S')
    os.makedirs(os.path.join(GW, stamp), exist_ok=True)
    rep = dict(ts=stamp, mode='full' if full else 'fast', exit=code, counts=cnt, results=R)
    for p in (os.path.join(GW, stamp, 'gates.json'), os.path.join(GW, 'latest.json')):
        json.dump(rep, open(p, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    return code


if __name__ == '__main__':
    consol_paths.utf8_console()
    if any(a in ('-h', '--help') for a in sys.argv[1:]):
        print(__doc__)
        sys.exit(2)
    sys.exit(main(sys.argv[1:]))
