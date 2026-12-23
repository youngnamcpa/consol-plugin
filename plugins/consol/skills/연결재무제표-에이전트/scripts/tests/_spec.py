# -*- coding: utf-8 -*-
"""테스트 공용: 시트 행 사전(spec)으로 입력 폴더를 만들어 엔진·검증을 돌린다(consol_cases.materialize 와 같은 규약).

엔진 예외는 잡아서 (None, None, 예외 문자열) 로 돌려준다(구 엔진 결함 재현용).
"""
import contextlib
import io
import json
import os
import sys
import traceback

sys.dont_write_bytecode = True
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))

GAAP_KEY = '적용기준(K-IFRS/일반기업회계기준, 공란 = K-IFRS)'


def co(code, kind, share=1, inv=None, acq=None, cost=None, tax=0, disp=None, disp_amt=None, ob='N', ob_base=None, ob_rate=None,
       gw_life=None, basis=None):
    """회사 시트 한 행(21칸)."""
    return [code, code, kind, 'KRW', tax, share, inv, acq, cost, None, disp, disp_amt, None, None, ob, ob_base, ob_rate, '', None,
            gw_life, basis]


def run_spec(spec, work):
    """반환 (result dict 또는 None, verify rows 또는 None, verify exit 또는 예외 문자열)."""
    import consol_cases
    try:
        with contextlib.redirect_stdout(io.StringIO()):
            rj, code, msg = consol_cases.run_engine(spec, work)
    except Exception as e:      # noqa: BLE001
        return None, None, f'예외 {e!r} ' + traceback.format_exc(limit=1).strip().splitlines()[-1]
    if not rj:
        return None, None, code
    R = json.load(open(rj, encoding='utf-8'))
    rows = json.load(open(os.path.join(work, 'verify.json'), encoding='utf-8'))['rows']
    return R, rows, code


def key(R, k):
    import expected_keys
    return expected_keys.get(R, k) if R else None
