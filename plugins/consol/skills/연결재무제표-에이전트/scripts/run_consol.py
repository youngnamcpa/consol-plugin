# -*- coding: utf-8 -*-
"""연결재무제표 에이전트 실행기.

usage
  python run_consol.py template <새 입력 폴더>
  python run_consol.py run <입력 폴더> <산출 엑셀.xlsx> [--work <작업 폴더, 기본 <작업 루트>/_work/run/<산출명>(consol_paths)>] [--no-recalc]
  (작업 JSON 은 고객 폴더에 두지 않는다)

run 순서 (어느 단계든 실패하면 엑셀을 만들지 않는다)
  1. 입력 읽기·정규화 (consol_io, consol_model)
  2. 엔진 계산 (consol_engine), 결과 <작업>/result.json
  3. 검증 게이트 verify_consol.py (별도 프로세스), exit 0 이어야 다음 단계
  4. 엑셀 렌더 (consol_render) + 문서 속성 제거
  5. 렌더 게이트: LibreOffice 또는 Windows Excel(consol_recalc)로 재계산한 수식 값이 엔진 값과 같은지 대조 (render_check).
     실패하면 원인별 건수(값 불일치, 수식 오류, 원천 밖 상수와 범주, 열 너비, 재계산 미실시)를 낸다
  6. 다음 연도 개시용 연결이월 JSON 을 <작업>/연결이월_<회계연도말>.json 으로 저장
"""
import os
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

import consol_io  # noqa: E402
import consol_assoc  # noqa: E402
import consol_structure  # noqa: E402
import consol_model  # noqa: E402
import consol_engine  # noqa: E402
import consol_pref  # noqa: E402
import consol_policy  # noqa: E402
import consol_paths  # noqa: E402


def meta_of(m):
    meta = dict(name=m.name, parent=m.parent, subs=m.subs, order=m.order, dates=[d.isoformat() for d in m.dates], labels=m.labels,
                A=m.A, tol=m.tol, pres=m.pres, cash_disc=m.cash_disc,
                acc={a: m.acc[a] for a in m.acc_order}, acc_order=m.acc_order,
                co={c: {k: (v.isoformat() if hasattr(v, 'isoformat') else v) for k, v in m.co[c].items()} for c in m.order},
                disc_cls=m.disc_cls, ppa={s: m.ppa[s] for s in m.subs})
    if m.am_unit != '월':
        meta['amort_unit'] = m.am_unit
    if m.tax_k:
        meta['tax_k'] = {f'{s}|{k}': v for (s, k), v in m.tax_k.items()}
    if any(m.peq):
        meta['peq'] = m.peq
    if m.net.get('dt') or m.net.get('cta') or m.net.get('ctl'):
        meta['tax_net'] = m.net
    pol = getattr(m, 'policy', None)
    if pol is not None and pol.explicit:
        # 적용기준 공란(K-IFRS)이고 덮어쓰기가 없으면 싣지 않는다: 기준선 결과 JSON 해시 유지
        meta['policy'] = pol.to_json()
    stx = consol_structure.meta(m)
    if stx:
        meta['structure'] = stx          # 다단계 지배구조(소유관계 시트)가 있는 실행만
    if consol_assoc.active(m):
        # 관계기업·공동기업(지분법 한 줄 연결): 렌더 블록 이름용. 관계기업이 있는 실행만
        meta['assoc'] = {a: dict(name=x['name'], kind=x['kind'], holder=x['holder'], share=x['share'], inv_acct=x['inv_acct'])
                         for a, x in m.assoc.items()}
    if consol_pref.active(m):
        # 우선주·기타 자본요소(U19) 입력 사본: V41 독립 재계산용. 우선주 시트가 있는 실행만
        meta['pref'] = dict(half=m.half, fvq=consol_policy.pref_nonqual_fair_value(m.policy), denom=consol_policy.pref_denominator(m.policy),
                            subs={s: dict(pref=x['pref'], others=x['others']) for s, x in m.pref.items() if x['pref'] or x['others']},
                            per={f'{s}|{k}': v for (s, k), v in m.pref_per.items()})
    if getattr(m, 'confirmed', None):
        # 확정연결 시트(V44 대사 원천). 시트가 있는 실행만
        meta['confirmed'] = dict(rows=m.confirmed, mat=(m.conf_mat if m.conf_mat is not None else m.tol), mat_src='설정' if m.conf_mat is not None else '허용오차')
    return meta


def run(inp, out, work, recalc=True):
    os.makedirs(work, exist_ok=True)
    raw = consol_io.read_folder(inp)
    m = consol_model.build(raw)
    if m.errors and not m.dates:
        print('입력 결함으로 중단:', *m.errors, sep='\n  ')
        return 2
    results, states = consol_engine.compute(m)
    R = dict(meta=meta_of(m), periods=results, errors=m.errors, assumptions=m.assumptions,
             requests=list(dict.fromkeys(tuple(x) for x in m.requests)))
    rj = os.path.join(work, 'result.json')
    with open(rj, 'w', encoding='utf-8') as fh:
        fh.write(consol_engine.dumps(R))
    print('엔진 결과', rj)
    vr = os.path.join(work, 'verify.json')
    code = subprocess.call([sys.executable, os.path.join(HERE, 'verify_consol.py'), rj, '--report', vr, '--input', inp], env=consol_paths.child_env())
    print('verify_consol exit', code)
    if code != 0:
        print('검증 FAIL: 엑셀을 만들지 않는다. verify.json 의 FAIL 항목을 해결할 것')
        return 1
    import consol_render
    os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
    consol_render.render(rj, vr, out, expect_out=os.path.join(work, 'render_expect.json'), inp=inp)
    print('엑셀', out)
    if recalc:
        import render_check
        rc = render_check.check(out, os.path.join(work, 'render_expect.json'), work)
        print('render_check exit', rc)
        if rc != 0:
            print(f'렌더 게이트 FAIL: {render_check.fail_text()}. 산출 엑셀을 쓰지 말 것')
            return 1
    for d, st in states.items():
        p = os.path.join(work, f'연결이월_{d.isoformat()}.json')
        with open(p, 'w', encoding='utf-8') as fh:
            fh.write(consol_engine.dumps(consol_engine.carry_json(m, st)))
        print('다음 연도 개시용', p)
    return 0


if __name__ == '__main__':
    consol_paths.utf8_console()
    if len(sys.argv) >= 3 and sys.argv[1] == 'template':
        consol_io.make_template(sys.argv[2])
        print('입력 템플릿', sys.argv[2])
        sys.exit(0)
    if len(sys.argv) >= 4 and sys.argv[1] == 'run':
        stem = os.path.splitext(os.path.basename(sys.argv[3]))[0]
        work = sys.argv[sys.argv.index('--work') + 1] if '--work' in sys.argv else consol_paths.run_work(stem)
        sys.exit(run(sys.argv[2], sys.argv[3], work, recalc='--no-recalc' not in sys.argv))
    print(__doc__)
    sys.exit(2)
