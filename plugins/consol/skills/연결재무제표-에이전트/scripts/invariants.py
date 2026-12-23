# -*- coding: utf-8 -*-
"""G4 불변식 러너: 시드 고정 무작위 합성(synth_random)마다 엔진 + verify 를 돌리고 변환 불변식을 검사한다.

usage
  python invariants.py [--n 50] [--start 1] [--seeds 3,17] [--jobs 6] [--out <폴더>] [--no-shrink] [--quiet]

시드마다 실행(입력 폴더 생성, 엔진, verify 순. 엑셀 렌더 없음)
  base     생성 입력 그대로
  order    모든 목록 시트 행 순서 섞기(회사 시트 포함)                       연결 결과 동일
  scale    금액 칸 전부 k 배(지분율·환율·비율 제외)                          연결 결과 k 배(끝전 허용)
  carry    다년이면 마지막 연도만 + 직전 연도 연결이월 JSON                 마지막 연도 결과 동일
  full_own 지분율 전부 100%(같은 시드, 지분변동 없음)                        비지배지분·비지배 귀속 0
  one_ccy  전부 원화(같은 시드)                                              해외사업환산손익·환율변동효과 0
  no_ic    내부거래·내부배당 없음(같은 시드)                                 내부거래 상계·미실현·배당 분개 0
실행마다 공통 검사
  verify   exit 0, FAIL 0, REVIEW 는 허용 목록(REVIEW_OK)만
  대차     회사별(기능·표시통화), 조정 블록별(블록 x 구간), 연결 시산, 공시 재무상태표
  귀속     지배 + 비지배 = 연결순이익, 총포괄손익 귀속 합계, 총포괄 = 순이익 + 기타포괄, 공시 손익 = 연결 순이익
  롤포워드 비지배지분(흐름, 기말 = 시산, 기초 = 전기말), 이연법인세 범주(흐름, 기초 = 전기말), 영업권·지분법 투자·비지배지분
           (전기말 연결 = 당기 회사 장부 + 개시분개), 자본변동표 기초 = 전기말 재무상태표(환산차이 포함)
실패 시 <out>/fail_<시드>/ 에 실패 변형 입력(spec.json), 증상(fail.json), 기능을 줄인 최소 재현(min_spec.json, min.json).
결과 요약 <out>/g4.json. exit 0 통과, 1 실패.
"""
import concurrent.futures as cf
import contextlib
import copy
import io
import json
import os
import re
import shutil
import sys
import time

sys.dont_write_bytecode = True
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import consol_paths  # noqa: E402

GW = consol_paths.gates_dir()

# REVIEW 허용 목록(생성기가 만드는 정상 입력에서 엔진이 남기는 검토 메시지). 이 밖의 REVIEW 는 불변식 실패로 본다.
REVIEW_OK = [
    ('P', r'^정책\(일반기업회계기준\) '),                                     # 일반기업회계기준 정책 필드 미반영·점검 안내
    ('R', r'지분변동과 투자 일시적차이 이연법인세'),                           # 지분거래 세효과 자본 배분 미반영(KC-DTX-024)
    ('R', r'일부처분 영업권: 해외 종속기업은 비지배 영업권 대체'),             # 일반기준 해외 일부처분 영업권 처분비율 제거
    ('R', r'조건부대가\(부채\) 공정가치 변동을 당기손익으로 계산\. 일반기업회계기준'),  # 일반기준 조건부대가 분류(12.38) 확인 안내
]
IC_KINDS = ('내부거래', '미실현재고', '미실현유형자산', '배당')
CTA_DEFAULT = '해외사업환산손익'


# ------------------------------------------------------------------ 실행
def run_spec(spec, work):
    """입력 폴더 생성, 엔진, result.json, verify, 연결이월 JSON 순으로 실행. 반환 dict(R, rows, code, carry{날짜: 경로}, err)."""
    import consol_cases
    import consol_engine
    import consol_io
    import consol_model
    import verify_consol
    from run_consol import meta_of
    out = dict(R=None, rows=[], code=None, carry={}, err='')
    try:
        if os.path.exists(work):
            shutil.rmtree(work)
        os.makedirs(work)
        with contextlib.redirect_stdout(io.StringIO()):
            inp = consol_cases.materialize(spec, os.path.join(work, 'input'))
            raw = consol_io.read_folder(inp)
            raw0 = copy.deepcopy(raw)       # verify 입력 대사(V32~V35)용 원시 입력(엔진이 고치기 전)
            m = consol_model.build(raw)
            if m.errors and not m.dates:
                out['err'] = '입력 결함: ' + '; '.join(m.errors)[:300]
                return out
            results, states = consol_engine.compute(m)
            R = dict(meta=meta_of(m), periods=results, errors=m.errors, assumptions=m.assumptions,
                     requests=list(dict.fromkeys(tuple(x) for x in m.requests)))
            rj = os.path.join(work, 'result.json')
            with open(rj, 'w', encoding='utf-8') as fh:
                fh.write(consol_engine.dumps(R))
            out['code'] = verify_consol.main(rj, os.path.join(work, 'verify.json'), raw0)
            for d, st in states.items():
                p = os.path.join(work, f'연결이월_{d.isoformat()}.json')
                with open(p, 'w', encoding='utf-8') as fh:
                    fh.write(consol_engine.dumps(consol_engine.carry_json(m, st)))
                out['carry'][d.isoformat()] = p
        out['R'] = json.load(open(rj, encoding='utf-8'))
        out['rows'] = json.load(open(os.path.join(work, 'verify.json'), encoding='utf-8'))['rows']
    except Exception as e:      # noqa: BLE001  엔진 예외도 실패로 기록
        import traceback
        out['err'] = f'예외 {e!r} ' + traceback.format_exc(limit=3).strip().splitlines()[-1][:200]
    return out


# ------------------------------------------------------------------ 한 실행 공통 검사
def check_run(tag, res, F):
    """F: 실패 목록(dict(inv, variant, msg)). 반환 True 면 결과 사용 가능."""
    def bad(inv, msg):
        F.append(dict(inv=inv, variant=tag, msg=str(msg)[:300]))
    if res['err'] or res['R'] is None:
        bad('실행', res['err'] or '결과 없음')
        return False
    fails = [r for r in res['rows'] if r['result'] == 'FAIL']
    if res['code'] != 0 or fails:
        bad('verify', '; '.join(f"{r['code']} {r['name']} = {r['value']}" for r in fails[:3]) or f"exit {res['code']}")
    for r in res['rows']:
        if r['result'] == 'REVIEW' and not any(r['code'] == c and re.search(p, r['name']) for c, p in REVIEW_OK):
            bad('REVIEW 허용 목록 밖', f"{r['code']} {r['name']}")
    R = res['R']
    A = R['meta']['A']
    prev = None
    for P in R['periods']:
        lab = P['label']
        # 대차
        for c, t in P['tr'].items():
            for cur in ('fc', 'krw'):
                if abs(sum(t[cur].values())) >= 0.5:
                    bad('대차', f'{lab} {c} 회사 시산({cur}) {sum(t[cur].values())}')
        blk = {}
        for e in P['entries']:
            blk[(e['blk'], e['sec'])] = blk.get((e['blk'], e['sec']), 0) + e['amt']
        for b, v in blk.items():
            if v != 0:
                bad('대차', f'{lab} 블록 {b} {v}')
        if abs(sum(P['cons'].values())) >= 0.5:
            bad('대차', f'{lab} 연결 시산 {sum(P["cons"].values())}')
        bt = P['fs']['bs_tot']
        if abs(bt['자산'] - bt['부채'] - bt['자본']) >= 0.5:
            bad('대차', f'{lab} 공시 재무상태표 {bt}')
        # 귀속
        f = P['fs']
        ci = f['ci']
        if f['own_ni'] + f['nci_ni'] != f['ni']:
            bad('귀속합계', f'{lab} 지배 {f["own_ni"]} + 비지배 {f["nci_ni"]} != 순이익 {f["ni"]}')
        if abs(ci['own_tci'] + ci['nci_tci'] - ci['tci']) >= 0.5:
            bad('귀속합계', f'{lab} 총포괄 귀속 {ci["own_tci"]} + {ci["nci_tci"]} != {ci["tci"]}')
        if abs(ci['tci'] - ci['ni'] - ci['oci_total']) >= 0.5 or ci['ni'] != f['ni'] or f['pl_sub']['ni'] != f['ni']:
            bad('귀속합계', f'{lab} 총포괄 = 순이익 + 기타포괄, 공시 손익 순이익')
        # 롤포워드(기간 안)
        n = f['nci']
        roll = n['open'] + n['acq'] + n['ni'] + n['oci'] + n['div'] + n['disp'] + n.get('other', 0) + n.get('eqtx', 0)
        if abs(roll - n['close']) >= 0.5:
            bad('롤포워드', f'{lab} 비지배지분 흐름 {roll} != 기말 {n["close"]}')
        if abs(n['close'] + P['cons'].get(A['NCI'], 0)) >= 0.5:
            bad('롤포워드', f'{lab} 비지배지분 기말 {n["close"]} != 시산 {-P["cons"].get(A["NCI"], 0)}')
        for x in P['dt_rf']:
            r_ = x['open'] + x['acq'] + x['pl'] + x['oci'] + x['fx'] + x['disp']
            if abs(r_ - x['close']) >= 0.5:
                bad('롤포워드', f'{lab} 이연법인세 {x["cat"]} 흐름 {r_} != 기말 {x["close"]}')
        # 롤포워드(기간 사이): 같은 실행의 연속 기간
        if prev is not None and P['state_src'].startswith('이월'):
            if n['open'] != prev['fs']['nci']['close']:
                bad('롤포워드', f'{lab} 비지배지분 기초 {n["open"]} != 전기말 {prev["fs"]["nci"]["close"]}')
            pc = {x['cat']: x['close'] for x in prev['dt_rf']}
            for x in P['dt_rf']:
                if x['cat'] in pc and abs(x['open'] - pc[x['cat']]) >= 0.5:
                    bad('롤포워드', f'{lab} 이연법인세 {x["cat"]} 기초 {x["open"]} != 전기말 {pc[x["cat"]]}')
            for a in (A['GW'], A['NCI'], '관계기업투자'):
                if a not in prev['cons']:
                    continue
                book = sum(t['krw'].get(a, 0) for t in P['tr'].values())
                op = sum(e['amt'] for e in P['entries'] if e['acct'] == a and e['sec'] == '개시')
                if abs(book + op - prev['cons'][a]) >= 0.5:
                    bad('롤포워드', f'{lab} {a} 기초(회사 장부 {book} + 개시 {op}) != 전기말 연결 {prev["cons"][a]}')
            ce = f['ce']
            pbs = {}
            for x in prev['fs']['bs']:
                if x['sec'] == '자본' and not x.get('nci'):
                    pbs[x['disc']] = pbs.get(x['disc'], 0) + x['amt']
            for d, v in ce['open'].items():
                if d in pbs and abs(v - pbs[d]) >= 0.5:
                    bad('롤포워드', f'{lab} 자본변동표 기초 {d} {v} != 전기말 {pbs[d]}')
        if P['fy_start'] <= P['date']:
            prev = P
    return True


# ------------------------------------------------------------------ 결과 비교
def key_vals(P, A):
    f = P['fs']
    cf_ = P['cf']
    v = {'순이익': f['ni'], '지배순이익': f['own_ni'], '비지배순이익': f['nci_ni'], '비지배지분': f['nci']['close'],
         '총포괄손익': f['ci']['tci'], '자산총계': f['bs_tot']['자산'], '부채총계': f['bs_tot']['부채'], '자본총계': f['bs_tot']['자본']}
    if not cf_.get('omitted'):
        v['기말현금'] = cf_['closing']
        v['환율변동효과'] = cf_['fx']
        for a, x in (cf_.get('acts') or {}).items():
            v[f'CF {a}'] = x
    for a, x in P['cons'].items():
        v[f'시산 {a}'] = x
    return v


def compare(tag, inv, base_P, other_P, A, F, k=1, tol=0.5, tol_fn=None):
    a, b = key_vals(base_P, A), key_vals(other_P, A)
    diffs = []
    for key in sorted(set(a) | set(b)):
        x, y = a.get(key, 0) * k, b.get(key, 0)
        t = tol_fn(key) if tol_fn else tol
        if abs(x - y) > t:
            diffs.append(f'{key}: 기준 {x:,.0f} 변형 {y:,.0f} (차 {y - x:,.0f}, 허용 {t:,.0f})')
    if diffs:
        F.append(dict(inv=inv, variant=tag, msg=f'{base_P["label"]} 차이 {len(diffs)}건: ' + '; '.join(diffs[:4])))
    return not diffs


# ------------------------------------------------------------------ 시드 하나
def one_seed(seed, root, variants=None, force=None, save=True):
    import synth_random as sr
    t0 = time.time()
    F = []
    work = os.path.join(root, 'run', str(seed))
    spec, meta = sr.gen(seed, force)
    specs = {'base': spec}
    want = variants or ('base', 'order', 'scale', 'carry', 'full_own', 'one_ccy', 'no_ic')
    base = run_spec(spec, os.path.join(work, 'base'))
    ok = check_run('base', base, F)
    if ok:
        R = base['R']
        A = R['meta']['A']
        nper = len(R['periods'])
        if 'order' in want:
            s2 = sr.shuffle(spec, seed)
            specs['order'] = s2
            r2 = run_spec(s2, os.path.join(work, 'order'))
            if check_run('order', r2, F):
                for k in range(nper):
                    compare('order', '순서 불변', R['periods'][k], r2['R']['periods'][k], A, F)
        if 'scale' in want:
            kk = (3, 7, 10)[seed % 3]
            s3 = sr.scale(spec, kk)
            specs['scale'] = s3
            r3 = run_spec(s3, os.path.join(work, 'scale'))
            if check_run('scale', r3, F):
                for k in range(nper):
                    ne = len(R['periods'][k]['entries'])
                    cnt = {}
                    for e in R['periods'][k]['entries']:
                        cnt[e['acct']] = cnt.get(e['acct'], 0) + 1
                    nco = len(R['periods'][k]['tr'])

                    def tol_fn(key, cnt=cnt, ne=ne, nco=nco, kk=kk):
                        # 끝전 허용: 원 단위 반올림이 k 배로 커지는 줄 수만큼(계정은 그 계정 분개 줄 + 회사 수, 합계 지표는 전체 줄)
                        if key.startswith('시산 '):
                            return kk * (cnt.get(key[3:], 0) + nco) * 0.5 + 1
                        return kk * (ne + nco) * 0.5 + 1
                    compare('scale', '배율', R['periods'][k], r3['R']['periods'][k], A, F, k=kk, tol_fn=tol_fn)
        if 'carry' in want and nper >= 2:
            d_prev = R['periods'][nper - 2]['date'][:10]
            cp = base['carry'].get(d_prev)
            if not cp:
                F.append(dict(inv='이월', variant='carry', msg=f'{d_prev} 연결이월 JSON 없음'))
            else:
                s4 = sr.single_year(spec, nper)
                s4['연결이월'] = [json.load(open(cp, encoding='utf-8'))]
                specs['carry'] = s4
                r4 = run_spec(s4, os.path.join(work, 'carry'))
                if check_run('carry', r4, F):
                    compare('carry', '이월', R['periods'][-1], r4['R']['periods'][-1], A, F)
        for vname, fk in (('full_own', 'full_own'), ('one_ccy', 'one_ccy'), ('no_ic', 'no_ic')):
            if vname not in want:
                continue
            fo = dict(force or {})
            fo[fk] = True
            s5, _ = sr.gen(seed, fo)
            specs[vname] = s5
            r5 = run_spec(s5, os.path.join(work, vname))
            if not check_run(vname, r5, F):
                continue
            for P in r5['R']['periods']:
                lab = P['label']
                if vname == 'full_own':
                    f = P['fs']
                    if f['nci']['close'] or f['nci_ni'] or f['ci']['oci_nci'] or P['cons'].get(A['NCI'], 0):
                        F.append(dict(inv='퇴화', variant=vname, msg=f'{lab} 지분율 100% 인데 비지배 {f["nci"]["close"]}, 순이익 {f["nci_ni"]}, OCI {f["ci"]["oci_nci"]}'))
                elif vname == 'one_ccy':
                    cta = P['cons'].get(A['CTA'], 0)
                    fx = 0 if P['cf'].get('omitted') else P['cf']['fx']
                    if cta or fx or any(t['cta'] for t in P['tr'].values()):
                        F.append(dict(inv='퇴화', variant=vname, msg=f'{lab} 전부 원화인데 환산차이 {cta}, 환율변동효과 {fx}'))
                else:
                    ic = [e for e in P['entries'] if e['kind'] in IC_KINDS and e['amt']]
                    if ic:
                        F.append(dict(inv='퇴화', variant=vname, msg=f'{lab} 내부거래 없는데 상계 분개 {len(ic)}줄({ic[0]["kind"]} {ic[0]["acct"]} {ic[0]["amt"]})'))
    out = dict(seed=seed, ok=not F, fails=F, ran=sorted(specs), features={k: v for k, v in meta['features'].items() if v}, years=meta['years'],
               cos=len(meta['cos']), sec=round(time.time() - t0, 2))
    if F and save:
        d = os.path.join(root, f'fail_{seed}')
        os.makedirs(d, exist_ok=True)
        bad_vars = sorted({x['variant'] for x in F})
        for v in bad_vars:
            if v in specs:
                with open(os.path.join(d, f'spec_{v}.json'), 'w', encoding='utf-8') as fh:
                    json.dump(specs[v], fh, ensure_ascii=False, indent=1)
        with open(os.path.join(d, 'fail.json'), 'w', encoding='utf-8') as fh:
            json.dump(out, fh, ensure_ascii=False, indent=1)
    shutil.rmtree(work, ignore_errors=True)
    return out


def shrink(seed, root, fails):
    """기능을 하나씩 끄고 연도·회사 수를 줄여도 같은 불변식이 실패하면 끈 채로 둔다. 반환 최소 재현 dict."""
    import synth_random as sr
    sig = {(x['inv'], x['variant']) for x in fails}
    _, meta = sr.gen(seed)
    force = {'features': {}}
    variants = sorted({v for _, v in sig})

    def still(fo):
        r = one_seed(seed, os.path.join(root, 'shrink'), variants=['base'] + [v for v in variants if v != 'base'], force=fo, save=False)
        return bool({(x['inv'], x['variant']) for x in r['fails']} & sig), r
    cur = None
    for f in [k for k, v in meta['features'].items() if v]:
        fo = json.loads(json.dumps(force))
        fo['features'][f] = False
        hit, r = still(fo)
        if hit:
            force, cur = fo, r
    for key, vals in (('years', (1, 2)), ('n_cos', (2, 3, 4))):
        for v in vals:
            fo = json.loads(json.dumps(force))
            fo[key] = v
            hit, r = still(fo)
            if hit:
                force, cur = fo, r
                break
    spec, meta2 = sr.gen(seed, force)
    d = os.path.join(root, f'fail_{seed}')
    os.makedirs(d, exist_ok=True)
    with open(os.path.join(d, 'min_spec.json'), 'w', encoding='utf-8') as fh:
        json.dump(spec, fh, ensure_ascii=False, indent=1)
    mn = dict(seed=seed, force=force, features={k: v for k, v in meta2['features'].items() if v}, years=meta2['years'],
              cos=meta2['cos'], fails=(cur or {}).get('fails', fails))
    with open(os.path.join(d, 'min.json'), 'w', encoding='utf-8') as fh:
        json.dump(mn, fh, ensure_ascii=False, indent=1)
    shutil.rmtree(os.path.join(root, 'shrink'), ignore_errors=True)
    return mn


def _job(args):
    seed, root = args
    return one_seed(seed, root)


def main(argv):
    def opt(name, default=None):
        return argv[argv.index(name) + 1] if name in argv else default
    n = int(opt('--n', 50))
    start = int(opt('--start', 1))
    seeds = [int(x) for x in opt('--seeds').split(',')] if opt('--seeds') else list(range(start, start + n))
    jobs = int(opt('--jobs', max(1, min(8, (os.cpu_count() or 2) - 1))))
    root = opt('--out', os.path.join(GW, 'g4'))
    os.makedirs(root, exist_ok=True)
    for d in os.listdir(root):          # 지난 실행의 실패 폴더는 새 실행 전에 비운다(결과는 g4.json 에 남는다)
        if d.startswith('fail_') or d in ('run', 'shrink'):
            shutil.rmtree(os.path.join(root, d), ignore_errors=True)
    t0 = time.time()
    with cf.ProcessPoolExecutor(max_workers=jobs) as ex:
        res = list(ex.map(_job, [(s, root) for s in seeds]))
    bad = [r for r in res if not r['ok']]
    mins = []
    if bad and '--no-shrink' not in argv:
        for r in bad[:10]:
            mins.append(shrink(r['seed'], root, r['fails']))
    by_inv = {}
    for r in res:
        for x in r['fails']:
            by_inv.setdefault(x['inv'], set()).add(r['seed'])
    feats = {}
    for r in res:
        for f_ in r['features']:
            feats[f_] = feats.get(f_, 0) + 1
    ran = {}
    for r in res:
        for v in r['ran']:
            ran[v] = ran.get(v, 0) + 1
    summ = dict(n=len(res), ok=len(res) - len(bad), fail_seeds=[r['seed'] for r in bad], runs=ran,
                by_inv={k: sorted(v) for k, v in by_inv.items()}, features=feats,
                years={y: sum(1 for r in res if r['years'] == y) for y in (1, 2, 3)},
                cos={c: sum(1 for r in res if r['cos'] == c) for c in (2, 3, 4, 5)}, sec=round(time.time() - t0, 1),
                minimal=[dict(seed=m['seed'], force=m['force'], features=m['features'], years=m['years'],
                              fails=[f"{x['variant']} {x['inv']}: {x['msg'][:160]}" for x in m['fails'][:3]]) for m in mins],
                results=res)
    with open(os.path.join(root, 'g4.json'), 'w', encoding='utf-8') as fh:
        json.dump(summ, fh, ensure_ascii=False, indent=1)
    if '--quiet' not in argv:
        for r in bad:
            for x in r['fails'][:3]:
                print(f"  [FAIL] 시드 {r['seed']} {x['variant']} {x['inv']}: {x['msg'][:200]}")
    print(f"G4 합성 {len(res)}건: 통과 {len(res) - len(bad)}, 실패 {len(bad)}"
          + (f" (불변식별 " + ', '.join(f'{k} {len(v)}' for k, v in by_inv.items()) + f", 시드 {','.join(map(str, summ['fail_seeds'][:12]))})" if bad else '')
          + f" | 실행 " + ', '.join(f'{k} {v}' for k, v in sorted(ran.items())) + f" | {summ['sec']}초 | {os.path.join(root, 'g4.json')}  exit {1 if bad else 0}")
    return 1 if bad else 0


if __name__ == '__main__':
    consol_paths.utf8_console()
    if any(a in ('-h', '--help') for a in sys.argv[1:]):
        print(__doc__)
        sys.exit(2)
    sys.exit(main(sys.argv[1:]))
