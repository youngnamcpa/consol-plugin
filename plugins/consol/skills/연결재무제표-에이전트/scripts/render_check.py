# -*- coding: utf-8 -*-
"""렌더 게이트: 산출 엑셀을 재계산(LibreOffice 또는 Windows Excel, consol_recalc)해, 수식 셀 값이 엔진 기대값과 같은지 대조한다.

consol_render 가 남긴 render_expect.json = [(시트, 셀, 엔진 값)] 목록을 하나도 빠짐없이 본다.
재계산 엔진이 없으면 exit 3 (렌더 게이트 미실시, 엑셀을 쓰기 전에 Excel 에서 재계산 확인 필요). 재계산 실패는 exit 2.
실패 문구는 원인별 건수로 낸다(FAILS, fail_text): 값 불일치, 수식 오류, 원천 밖 상수(범주), 열 너비, 문서 흔적, 금지 글자, 재계산 미실시.

산출 엑셀 서식 점검(같은 게이트, 하나라도 있으면 exit 1)
  - 글자 셀의 화살표(->, =>, 유니코드 화살표), em-dash·en-dash, 이모지 0
  - 문서 속성의 작성 프로그램 흔적(openpyxl, docProps/app.xml Application·AppVersion, core.xml creator) 0
  - #### 위험: 재계산 값의 표시 길이(천 단위 쉼표, 음수 괄호, 소수 서식 자릿수) + 1 이 열 너비보다 큰 숫자 셀 0
원천 밖 숫자 상수(키인) 점검(같은 게이트)
  - 원천 시트(회사별 잔액, 환율, 입력 시트 사본) 밖의 숫자 상수 셀을 모두 센다. 렌더가 남긴 render_const.json(작업 폴더)의
    범주가 허용 목록(CONST_ALLOWED: 엔진 독립 재계산, 가정 칸(노랑). 검증 시트의 건수·검토 메모 금액은 엔진 독립 재계산 기록으로 분류)에 없으면 exit 1
  - 금액 미완('미완 분개·working·공시', '첫 기간 개시': 수식 근거를 못 찾아 엔진 값을 숫자로 둔 금액 셀)은 허용 목록 밖이라 1건이라도 exit 1
  - 범주별 셀 수를 출력한다
  출처·회사명 금칙어는 여기서 보지 않는다(사용자 실제 회사명은 정상 입력). 합성 산출물 금칙어는 gates G6·G9

usage: python render_check.py <산출.xlsx> <render_expect.json> <작업 폴더>
"""
import json
import os
import re
import sys
import zipfile

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import consol_recalc  # noqa: E402

ERR_VALUES = ('#REF', '#VALUE', '#NAME', '#DIV', '#N/A', '#NUM', '#NULL', '#SPILL', '#CALC')


FAILS = []          # 마지막 check 의 실패 원인 [문구]. 비어 있으면 통과


def fail_text():
    """마지막 check 실패 원인 한 줄. 통과면 빈 문자열."""
    return ', '.join(FAILS)


def check(xlsx, expect_json, work):
    del FAILS[:]
    work = os.path.abspath(work)
    try:
        calc = consol_recalc.recalc(xlsx, os.path.join(work, 'recalc'), profile_dir=os.path.join(work, 'lo_profile'))
    except consol_recalc.RecalcError as e:
        FAILS.append(f'재계산 미실시(재계산 실패: {consol_recalc.LAST.get("backend")})')
        print(f'재계산 실패({consol_recalc.LAST.get("backend")}): {e}')
        return 2
    if calc is None:
        FAILS.append('재계산 미실시(재계산 엔진 없음)')
        print(f'재계산 엔진 없음({consol_recalc.backend()[1]}): 렌더 게이트 미실시')
        return 3
    wb = openpyxl.load_workbook(calc, data_only=True)
    exp = json.load(open(expect_json, encoding='utf-8'))
    bad = 0
    for sheet, cell, v in exp:
        got = wb[sheet][cell].value
        g = got if isinstance(got, (int, float)) else None
        if g is None or abs(g - v) > 0.5:
            bad += 1
            if bad <= 30:
                print(f'  [FAIL] {sheet}!{cell} 엑셀 {got} / 엔진 {v}')
    # 수식 오류값 탐지
    errs = 0
    for ws in wb.worksheets:
        for row in ws.iter_rows(values_only=True):
            for x in row:
                if isinstance(x, str) and ((x.startswith('#') and x.rstrip('!?0/').upper() in ERR_VALUES)
                                           or x.startswith('Err:')):       # LibreOffice 오류(Err:522 순환 참조 등)
                    errs += 1
    for c in consol_recalc.LAST.get('circular') or []:     # Excel 순환 참조(오류값 없이 0 으로 남는다)
        errs += 1
        print(f'  [FAIL] 순환 참조 {c}')
    sty = style_check(xlsx, wb)
    cst = const_check(xlsx, expect_json)
    print(f'렌더 게이트: 기대값 {len(exp)}셀 대조, 불일치 {bad}, 수식 오류 {errs}, '
          f'화살표·대시·이모지 {sty["glyph"]}, 작성 프로그램 흔적 {sty["trace"]}, #### 위험 {sty["hash"]}, '
          f'원천 밖 숫자 상수 {cst["total"]}(금액 미완 {cst["amount"]}, 기록 {cst["record"]}), 허용 목록 밖 {cst["bad"]}')
    out_cat = ', '.join(f'{k} {n}' for k, n in sorted((cst.get('by') or {}).items(), key=lambda x: -x[1]) if not k.startswith(CONST_ALLOWED))
    for n, msg in ((bad, f'값 불일치 {bad}건(엔진 값과 다름)'), (errs, f'수식 오류 {errs}건'), (cst['bad'], f'원천 밖 상수 {cst["bad"]}건({out_cat})'),
                   (sty['hash'], f'열 너비 {sty["hash"]}건(#### 표시 위험)'), (sty['trace'], f'작성 프로그램 흔적 {sty["trace"]}건'),
                   (sty['glyph'], f'화살표·대시·이모지 {sty["glyph"]}건')):
        if n:
            FAILS.append(msg)
    return 1 if FAILS else 0


CONST_ALLOWED = ('엔진 독립 재계산: ', '가정 칸: ')
CONST_AMOUNT = ('미완 분개: ', '미완 working: ', '미완 공시: ', '첫 기간 개시: ')


def const_check(xlsx, expect_json):
    """원천 시트 밖 숫자 상수 셀 수와 범주. render_const.json 이 없으면(구 렌더) 모든 숫자 상수를 허용 목록 밖으로 센다."""
    path = os.path.join(os.path.dirname(os.path.abspath(expect_json)), 'render_const.json')
    d = json.load(open(path, encoding='utf-8')) if os.path.exists(path) else dict(source=[], cells=[])
    src = set(d['source'])
    cat = {(a, b): c for a, b, c in d['cells']}
    out = dict(total=0, amount=0, record=0, bad=0, by={})
    wb = openpyxl.load_workbook(xlsx)
    for ws in wb.worksheets:
        if ws.title in src:
            continue
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if not isinstance(v, (int, float)) or isinstance(v, bool):
                    continue
                k = cat.get((ws.title, c.coordinate), '미분류')
                out['total'] += 1
                out['by'][k] = out['by'].get(k, 0) + 1
                if k.startswith(CONST_AMOUNT):
                    out['amount'] += 1
                if not k.startswith(CONST_ALLOWED):
                    out['bad'] += 1
                    if out['bad'] <= 5:
                        print(f'  [CONST] {ws.title}!{c.coordinate} 숫자 상수 {v} (범주 {k})')
                else:
                    out['record'] += 1
    for k, n in sorted(out['by'].items(), key=lambda x: -x[1]):
        print(f'  [상수] {n:6d} {k}')
    return out


GLYPH = re.compile('[\u2012-\u2015\u2190-\u21ff\u27a1\u2b05-\u2b07\U0001F000-\U0001FAFF\u2600-\u27bf]|->|=>|<-')


def _shown_len(v, fmt):
    """숫자 셀 표시 길이(엑셀 서식 근사): 소수 자릿수는 서식의 0 개수, 음수는 괄호, 백분율은 x100 과 %."""
    import math
    if '%' in fmt:
        dec = fmt.split('.')[1].count('0') if '.' in fmt else 0
        return len(f'{abs(v) * 100:,.{dec}f}') + 1 + (1 if v < 0 else 0)
    dec = 0
    head = fmt.split(';')[0]
    if '.' in head:
        dec = head.split('.')[1].count('0')
    if not math.isfinite(v):
        return 0
    return len(f'{abs(v):,.{dec}f}') + (2 if v < 0 else 0)


def style_check(xlsx, wb_calc):
    """서식 점검: 화살표·대시·이모지, 작성 프로그램 흔적, #### 위험 열 너비. 반환 {glyph, trace, hash} 건수(앞 5건 출력)."""
    src = openpyxl.load_workbook(xlsx)
    out = dict(glyph=0, trace=0, hash=0)
    shown = {k: 0 for k in out}

    def hit(k, msg):
        out[k] += 1
        if shown[k] < 5:
            shown[k] += 1
            print(f'  [STYLE] {msg}')
    for ws in src.worksheets:
        wv = wb_calc[ws.title]
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, str) and not v.startswith('='):
                    if GLYPH.search(v):
                        hit('glyph', f'{ws.title}!{c.coordinate} 화살표·대시·이모지: {v[:40]}')
                    continue
                if v is None or isinstance(v, bool):
                    continue
                cv = wv[c.coordinate].value
                if isinstance(cv, (int, float)) and not isinstance(cv, bool) and not ws.column_dimensions[c.column_letter].hidden:
                    width = ws.column_dimensions[c.column_letter].width or 8.43
                    n = _shown_len(cv, c.number_format or 'General')
                    if n + 1 > width:
                        hit('hash', f'{ws.title}!{c.coordinate} 값 {cv:,.2f} 표시 {n}자, 열 너비 {width}')
    with zipfile.ZipFile(xlsx) as z:
        names = z.namelist()
        app = z.read('docProps/app.xml').decode('utf-8', 'ignore') if 'docProps/app.xml' in names else ''
        core = z.read('docProps/core.xml').decode('utf-8', 'ignore') if 'docProps/core.xml' in names else ''
    if 'openpyxl' in (app + core).lower():
        hit('trace', '문서 속성에 openpyxl 문자열')
    for tag in ('Application', 'AppVersion', 'Company', 'Manager'):
        m_ = re.search(f'<{tag}>([^<]+)</{tag}>', app)
        if m_ and m_.group(1).strip():
            hit('trace', f'docProps/app.xml {tag} = {m_.group(1)[:40]}')
    for tag in ('dc:creator', 'cp:lastModifiedBy'):
        m_ = re.search(f'<{tag}[^>]*>([^<]+)</{tag}>', core)
        if m_ and m_.group(1).strip():
            hit('trace', f'docProps/core.xml {tag} = {m_.group(1)[:40]}')
    return out


if __name__ == '__main__':
    import consol_paths
    consol_paths.utf8_console()
    sys.exit(check(sys.argv[1], sys.argv[2], sys.argv[3]))
