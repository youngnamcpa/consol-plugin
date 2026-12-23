# -*- coding: utf-8 -*-
"""재계산 엔진 선택과 Excel(COM) 경로. 가짜 win32com 으로 호출 순서와 Quit 보장을 본다(실제 Excel 은 쓰지 않음).

  가 CONSOL_RECALC=none: recalc None, render_check exit 3(함수, 명령), 원천 변환은 ConvertError
  나 선택 순서: soffice 우선, Windows 이고 soffice 없으면 excel, 둘 다 없으면 None, 강제 지정, 잘못된 값
  다 Excel 호출 순서, 읽기 전용, 저장 형식 51, 원본 불변, 긴 이름도 짧은 임시 경로로 처리
  라 열기·계산·저장 중 오류가 나도 Close·Quit, RecalcError, render_check exit 2
  마 Excel 오류값(#REF! 등)과 순환 참조를 수식 오류로 잡음
  바 작업 경로: CONSOL_HOME, 개발 폴백 끄기, --work 기본
"""
import contextlib
import hashlib
import io
import json
import os
import subprocess
import sys
import types

sys.dont_write_bytecode = True
HERE = os.path.dirname(os.path.abspath(__file__))
SCRIPTS = os.path.dirname(HERE)
sys.path.insert(0, HERE)
sys.path.insert(0, SCRIPTS)

import openpyxl  # noqa: E402

from _util import tmpdir, Check  # noqa: E402
import consol_paths  # noqa: E402
import consol_recalc as RC  # noqa: E402
import render_check  # noqa: E402
from ledger import fileio  # noqa: E402

ERRS = ('#REF!', '#VALUE!', '#NAME?', '#DIV/0!', '#N/A', '#NUM!', '#NULL!')


class Fake:
    """win32com.client 대역. log 에 호출을 순서대로 남긴다. fail 단계에서 예외, value 는 재계산된 A1, circ 는 순환 참조 주소."""

    def __init__(self, fail=None, value=3, circ=None):
        self.log, self.fail, self.value, self.circ, self.opened = [], fail, value, circ, []

    def hit(self, name, *a):
        self.log.append((name,) + a)
        if self.fail == name:
            raise RuntimeError(f'COM 오류 {name}')

    def module(self):
        me = self

        class Book:
            @property
            def Worksheets(self):
                c = types.SimpleNamespace(Address=me.circ) if me.circ else None
                return [types.SimpleNamespace(Name='표', CircularReference=c)]

            def SaveAs(self, path, FileFormat=None):
                me.hit('SaveAs', FileFormat)
                wb = openpyxl.Workbook()
                wb.active.title = '표'
                wb.active['A1'] = me.value
                wb.save(path)

            def Close(self, SaveChanges=None):
                me.hit('Close', SaveChanges)

        class App:
            def __setattr__(self, k, v):
                me.log.append(('set', k, v))

            @property
            def Workbooks(self):
                def opn(path, UpdateLinks=None, ReadOnly=None, Password=None):
                    me.opened.append(path)
                    me.hit('Open', UpdateLinks, ReadOnly)
                    return Book()
                return types.SimpleNamespace(Open=opn)

            def CalculateFull(self):
                me.hit('CalculateFull')

            def Quit(self):
                me.hit('Quit')

        wc = types.ModuleType('win32com.client')

        def ex(prog):
            me.hit('DispatchEx', prog)
            return App()
        wc.DispatchEx = ex
        return wc


@contextlib.contextmanager
def setup(force=None, fake=None, win=False, so=None):
    """환경변수·가짜 모듈·플랫폼·soffice 탐색을 바꾸고 원복한다. so: None 은 soffice 없음."""
    keep_env = {k: os.environ.get(k) for k in ('CONSOL_RECALC',)}
    keep_mod = {k: sys.modules.get(k) for k in ('win32com', 'win32com.client', 'pythoncom')}
    keep = (RC._is_windows, RC.find_soffice, RC._excel_installed)
    os.environ.pop('CONSOL_RECALC', None)
    if force is not None:
        os.environ['CONSOL_RECALC'] = force
    for k in keep_mod:
        sys.modules[k] = None                     # import 실패로 만든다
    if fake is not None:
        pkg = types.ModuleType('win32com')
        pkg.client = fake.module()
        sys.modules.update({'win32com': pkg, 'win32com.client': pkg.client})
    RC._is_windows, RC.find_soffice, RC._excel_installed = (lambda: win), (lambda: so), (lambda: True)
    try:
        yield
    finally:
        RC._is_windows, RC.find_soffice, RC._excel_installed = keep
        for src, dst in ((keep_env, os.environ), (keep_mod, sys.modules)):
            for k, v in src.items():
                if v is None:
                    dst.pop(k, None)
                else:
                    dst[k] = v


def sha(p):
    with open(p, 'rb') as fh:
        return hashlib.sha256(fh.read()).hexdigest()


def gate(x, ex, work):
    """서식·상수 점검은 끄고 재계산 대조만 본다. 반환 (exit, 출력)."""
    keep = render_check.style_check, render_check.const_check
    render_check.style_check = lambda *a: dict(glyph=0, trace=0, hash=0)
    render_check.const_check = lambda *a: dict(total=0, amount=0, record=0, bad=0)
    buf = io.StringIO()
    try:
        with contextlib.redirect_stdout(buf):
            return render_check.check(x, ex, work), buf.getvalue()
    finally:
        render_check.style_check, render_check.const_check = keep


def main():
    C = Check('재계산 엔진')
    with tmpdir() as T:
        x = os.path.join(T, '산출_' + '가' * 60 + '.xlsx')
        wb = openpyxl.Workbook()
        wb.active.title = '표'
        wb.active['A1'] = '=1+2'
        wb.save(x)
        h0 = sha(x)
        ex = os.path.join(T, 'render_expect.json')
        with open(ex, 'w', encoding='utf-8') as fh:
            json.dump([['표', 'A1', 3]], fh, ensure_ascii=False)
        xls = os.path.join(T, '원장.xls')
        with open(xls, 'wb') as fh:
            fh.write(b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1' + b'0' * 64)

        # 가
        with setup(force='none', fake=Fake(), win=True, so='/x/soffice'):
            C.true('가 recalc None', RC.recalc(x, os.path.join(T, 'a')) is None)
            C.true('가 render_check exit 3', gate(x, ex, os.path.join(T, 'a'))[0] == 3)
            try:
                fileio.convert(xls, os.path.join(T, 'a_tmp'))
                C.true('가 변환 ConvertError', False)
            except fileio.ConvertError:
                C.true('가 변환 ConvertError', True)
        p = subprocess.run([sys.executable, os.path.join(SCRIPTS, 'render_check.py'), x, ex, os.path.join(T, 'a2')], capture_output=True,
                           text=True, encoding='utf-8', errors='replace', env=consol_paths.child_env(CONSOL_RECALC='none'))
        C.true('가 명령 exit 3', p.returncode == 3 and '미실시' in p.stdout, f'{p.returncode} {p.stdout}{p.stderr}'[-200:])

        # 나
        for lab, kw, want in (('soffice 우선', dict(fake=Fake(), win=True, so='/x/soffice'), 'soffice'),
                              ('Windows Excel', dict(fake=Fake(), win=True), 'excel'),
                              ('Windows 둘 다 없음', dict(win=True), None),
                              ('맥 soffice 없음', dict(fake=Fake()), None),
                              ('excel 강제', dict(force='excel', fake=Fake(), win=True, so='/x/soffice'), 'excel'),
                              ('excel 강제인데 pywin32 없음', dict(force='excel', win=True, so='/x/soffice'), None),
                              ('soffice 강제인데 없음', dict(force='soffice', fake=Fake(), win=True), None),
                              ('잘못된 값', dict(force='abc', fake=Fake(), win=True, so='/x/soffice'), None)):
            with setup(**kw):
                C.true(f'나 {lab}', RC.backend()[0] == want, str(RC.backend()))
        with setup(fake=Fake(), win=True):
            RC._excel_installed = lambda: False
            C.true('나 pywin32 만 있고 Excel 없음', RC.backend()[0] is None)

        # 다
        F = Fake()
        with setup(fake=F, win=True):
            rc, out = gate(x, ex, os.path.join(T, 'c'))
            C.true('다 render_check exit 0', rc == 0, out[-300:])
        calls = [c for c in F.log if c[0] != 'set']
        C.true('다 호출 순서', calls == [('DispatchEx', 'Excel.Application'), ('Open', 0, True), ('CalculateFull',), ('SaveAs', 51),
                                     ('Close', False), ('Quit',)], str(calls))
        iopen = F.log.index(('Open', 0, True))
        C.true('다 열기 전에 화면·경고 끔', all(('set', k, False) in F.log[:iopen] for k in ('Visible', 'DisplayAlerts')), str(F.log[:iopen]))
        C.true('다 매크로 차단', ('set', 'AutomationSecurity', 3) in F.log[:iopen])
        C.true('다 원본 불변·원본을 열지 않음', sha(x) == h0 and x not in F.opened and os.path.basename(F.opened[0]) == 'in.xlsx')
        C.true('다 임시 폴더 정리', not os.path.exists(os.path.dirname(F.opened[0])))
        F = Fake()
        with setup(fake=F, win=True):
            got = fileio.convert(xls, os.path.join(T, 'c_tmp'))
            C.true('다 xls 변환', os.path.basename(got) == '원장.xlsx' and os.path.exists(got))
            C.true('다 xls 변환은 재계산 없이 저장', [c[0] for c in F.log if c[0] != 'set'] == ['DispatchEx', 'Open', 'SaveAs', 'Close', 'Quit'])

        # 라
        for step in ('Open', 'CalculateFull', 'SaveAs', 'Close'):
            F = Fake(fail=step)
            with setup(fake=F, win=True):
                rc, out = gate(x, ex, os.path.join(T, 'd_' + step))
            names = [c[0] for c in F.log]
            C.true(f'라 {step} 오류에도 Quit', names[-1] == 'Quit' and (step == 'Open' or 'Close' in names), str(names))
            C.true(f'라 {step} 오류 exit', rc == (0 if step == 'Close' else 2), f'{rc} {out}')
        C.true('라 원본 불변', sha(x) == h0)

        # 마
        for e in ERRS:
            with setup(fake=Fake(value=e), win=True):
                rc, out = gate(x, ex, os.path.join(T, 'e'))
            C.true(f'마 {e} 수식 오류', rc == 1 and '수식 오류 1,' in out, out[-200:])
        with setup(fake=Fake(circ='$A$1'), win=True):
            rc, out = gate(x, ex, os.path.join(T, 'e'))
        C.true('마 순환 참조', rc == 1 and '순환 참조 표!$A$1' in out, out[-200:])

        # 바
        keep = {k: os.environ.get(k) for k in ('CONSOL_HOME', 'CONSOL_DEV_FALLBACK')}
        try:
            os.environ['CONSOL_HOME'] = T
            C.true('바 CONSOL_HOME', consol_paths.home() == os.path.abspath(T) and consol_paths.run_work('가').startswith(os.path.abspath(T)))
            os.environ.pop('CONSOL_HOME')
            os.environ['CONSOL_DEV_FALLBACK'] = '0'
            dflt = os.path.join(os.path.expanduser('~'), '.consol')
            C.true('바 기본 홈의 .consol', consol_paths.home() == dflt and consol_paths.run_work('가').startswith(dflt + os.sep))
        finally:
            for k, v in keep.items():
                if v is None:
                    os.environ.pop(k, None)
                else:
                    os.environ[k] = v
    return C.done()


if __name__ == '__main__':
    consol_paths.utf8_console()
    sys.exit(main())
