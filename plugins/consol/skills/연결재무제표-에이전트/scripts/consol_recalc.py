# -*- coding: utf-8 -*-
"""엑셀 재계산·변환 백엔드. LibreOffice(soffice) 또는 Windows Excel(COM).

  backend()                     -> ('soffice', 경로) | ('excel', 'COM') | (None, 사유)
  recalc(xlsx_in, out_dir, profile_dir=None) -> 재계산된 xlsx 경로. 백엔드 없으면 None, 실패하면 RecalcError
  convert_to_xlsx(src, out_dir, profile_dir=None) -> out_dir/<이름>.xlsx (xls·xlsb·html). 백엔드 없거나 실패하면 RecalcError
  LAST                          마지막 recalc 진단 dict(backend, circular=[시트!셀...]). Excel 순환 참조는 오류값이 없어 여기로 잡는다

선택 순서
  CONSOL_RECALC=soffice|excel|none 이면 그 백엔드만(없으면 None)
  기본: soffice 가 있으면 soffice, 없고 Windows 이며 pywin32(win32com) 가 있으면 Excel, 둘 다 없으면 None
원본은 바꾸지 않는다: soffice 는 사본을 변환하고, Excel 은 읽기 전용으로 열어 다른 이름으로 저장한 뒤 닫는다(finally Quit).
"""
import os
import pathlib
import shutil
import subprocess
import sys
import tempfile

MAC_SOFFICE = '/Applications/LibreOffice.app/Contents/MacOS/soffice'
XL_OPENXML = 51                        # xlOpenXMLWorkbook

# 불러올 때 항상 재계산 (OOXML 기본값은 재계산 안 함)
XCU = '''<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="OOXMLRecalcMode" oor:op="fuse"><value>0</value></prop></item>
<item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="ODFRecalcMode" oor:op="fuse"><value>0</value></prop></item>
</oor:items>
'''

LAST = dict(backend=None, circular=[])


class RecalcError(Exception):
    pass


def _is_windows():
    return sys.platform == 'win32'


def find_soffice():
    for name in ('soffice', 'soffice.exe'):
        p = shutil.which(name)
        if p:
            return p
    cands = [MAC_SOFFICE]
    for env in ('ProgramFiles', 'ProgramW6432', 'ProgramFiles(x86)'):
        base = os.environ.get(env)
        if base:
            cands.append(os.path.join(base, 'LibreOffice', 'program', 'soffice.exe'))
    cands += [os.path.join('C:' + os.sep, 'Program Files', 'LibreOffice', 'program', 'soffice.exe'),
              os.path.join('C:' + os.sep, 'Program Files (x86)', 'LibreOffice', 'program', 'soffice.exe')]
    for p in cands:
        if os.path.exists(p):
            return p
    return None


def _win32com():
    try:
        import win32com.client as wc  # noqa: F401
        return wc
    except Exception:
        return None


def _excel_installed():
    """Windows 레지스트리에 Excel 자동화 개체가 등록돼 있는지. 레지스트리가 없는 환경(시험)은 True."""
    try:
        import winreg
    except ImportError:
        return True
    try:
        winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, 'Excel.Application'))
        return True
    except OSError:
        return False


def backend():
    force = os.environ.get('CONSOL_RECALC', '').strip().lower()
    if force == 'none':
        return None, 'CONSOL_RECALC=none'
    if force in ('', 'soffice', 'libreoffice'):
        so = find_soffice()
        if so:
            return 'soffice', so
        if force:
            return None, 'CONSOL_RECALC=soffice 인데 LibreOffice 없음'
    if force == 'excel' or (not force and _is_windows()):
        if _win32com() is not None:
            return ('excel', 'COM') if _excel_installed() else (None, 'LibreOffice 와 Excel 이 모두 설치되어 있지 않음' if not force else 'CONSOL_RECALC=excel 인데 Excel 없음')
        return None, ('CONSOL_RECALC=excel 인데 pywin32(win32com) 없음' if force else 'LibreOffice 없음, pywin32(win32com) 없음')
    if force and force not in ('soffice', 'libreoffice', 'excel'):
        return None, f'CONSOL_RECALC={force} 는 soffice, excel, none 중 하나'
    return None, 'LibreOffice 없음' + ('' if _is_windows() else ', Excel 재계산은 Windows 전용')


def describe():
    b, d = backend()
    if b == 'soffice':
        return f'LibreOffice ({d})'
    if b == 'excel':
        return 'Excel (COM, pywin32)'
    return f'없음: {d}'


# ------------------------------------------------------------------ LibreOffice
def _profile_url(prof_dir):
    if _is_windows():
        return pathlib.Path(os.path.abspath(prof_dir)).as_uri()
    return 'file://' + prof_dir


def _soffice_recalc(so, xlsx_in, out_dir, profile_dir):
    out_dir = os.path.abspath(out_dir)
    os.makedirs(out_dir, exist_ok=True)
    src = os.path.join(out_dir, 'src_' + os.path.basename(xlsx_in))
    shutil.copy(xlsx_in, src)
    prof_dir = os.path.abspath(profile_dir or os.path.join(os.path.dirname(out_dir), 'lo_profile'))
    os.makedirs(os.path.join(prof_dir, 'user'), exist_ok=True)
    with open(os.path.join(prof_dir, 'user', 'registrymodifications.xcu'), 'w', encoding='utf-8') as fh:
        fh.write(XCU)
    dst = os.path.join(out_dir, 'calc')
    os.makedirs(dst, exist_ok=True)
    calc = os.path.join(dst, os.path.basename(src))
    if os.path.exists(calc):
        os.remove(calc)
    cmd = [so, f'-env:UserInstallation={_profile_url(prof_dir)}', '--headless', '--calc', '--convert-to', 'xlsx', '--outdir', dst, src]
    subprocess.run(cmd, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=300)
    if not os.path.exists(calc):
        raise RecalcError('LibreOffice 변환 실패')
    return calc


def _soffice_convert(so, src_path, out_dir, profile_dir):
    os.makedirs(out_dir, exist_ok=True)
    src = os.path.join(out_dir, 'src' + os.path.splitext(src_path)[1])
    shutil.copyfile(src_path, src)
    prof = profile_dir or os.path.join(os.path.dirname(os.path.abspath(out_dir)), 'lo_profile')
    cmd = [so, f'-env:UserInstallation={_profile_url(prof)}', '--headless', '--convert-to', 'xlsx', '--outdir', out_dir, src]
    p = subprocess.run(cmd, capture_output=True, text=True, encoding='utf-8', errors='replace', timeout=600)
    made = os.path.join(out_dir, 'src.xlsx')
    if p.returncode != 0 or not os.path.exists(made):
        raise RecalcError((p.stderr or p.stdout or '').strip()[:200] or 'LibreOffice 변환 실패')
    os.remove(src)
    return made


# ------------------------------------------------------------------ Excel (COM)
def _excel_app(wc):
    try:
        import pythoncom
        pythoncom.CoInitialize()
    except Exception:
        pass
    disp = getattr(wc, 'DispatchEx', None) or wc.Dispatch       # 새 인스턴스: 사용자가 열어 둔 Excel 을 건드리지 않는다
    xl = disp('Excel.Application')
    return xl


def _excel_quiet(xl):
    xl.Visible = False
    xl.DisplayAlerts = False
    for k, v in (('AskToUpdateLinks', False), ('EnableEvents', False), ('AutomationSecurity', 3)):   # 3 = 받은 파일의 매크로 실행 안 함
        try:
            setattr(xl, k, v)
        except Exception:
            pass


def _excel_save(src, target, calc):
    """src 사본을 읽기 전용으로 열어(calc 면 CalculateFull) target(xlsx)으로 저장. 순환 참조 셀 목록을 돌려준다.
    Excel 은 경로가 218자를 넘으면 저장하지 못하므로 임시 폴더의 짧은 이름으로 처리하고 옮긴다."""
    try:
        with tempfile.TemporaryDirectory(prefix='consol_xl_', ignore_cleanup_errors=True) as td:
            s, t = os.path.join(td, 'in' + os.path.splitext(src)[1]), os.path.join(td, 'out.xlsx')
            shutil.copyfile(src, s)
            circ = _excel_com(s, t, calc)
            if os.path.exists(target):
                os.remove(target)
            shutil.move(t, target)
        return circ
    except OSError as e:
        raise RecalcError(f'파일 처리 실패: {e}'[:300])


def _excel_com(src, target, calc):
    wc = _win32com()
    if wc is None:
        raise RecalcError('pywin32(win32com) 없음')
    circ = []
    xl = wb = None
    try:
        xl = _excel_app(wc)
        _excel_quiet(xl)
        # 암호가 걸린 파일은 보이지 않는 암호 창에서 멈추지 않고 바로 오류가 나도록 빈 값이 아닌 암호를 준다(암호 없는 파일에는 영향 없음)
        wb = xl.Workbooks.Open(src, UpdateLinks=0, ReadOnly=True, Password='-')
        if calc:
            xl.CalculateFull()
            for ws in wb.Worksheets:
                try:
                    c = ws.CircularReference
                except Exception:
                    c = None
                if c is not None:
                    circ.append(f'{ws.Name}!{c.Address}')
        wb.SaveAs(target, FileFormat=XL_OPENXML)
    except Exception as e:
        raise RecalcError(f'Excel 처리 실패: {e!r}'[:300])
    finally:
        if wb is not None:
            try:
                wb.Close(SaveChanges=False)
            except Exception:
                pass
        if xl is not None:
            try:
                xl.Quit()
            except Exception:
                pass
    if not os.path.exists(target):
        raise RecalcError('Excel 저장본 없음')
    return circ


def _excel_recalc(xlsx_in, out_dir):
    out_dir = os.path.abspath(out_dir)
    dst = os.path.join(out_dir, 'calc')
    os.makedirs(dst, exist_ok=True)
    calc = os.path.join(dst, 'src_' + os.path.basename(xlsx_in))
    LAST['circular'] = _excel_save(xlsx_in, calc, calc=True)
    return calc


def _excel_convert(src_path, out_dir):
    os.makedirs(out_dir, exist_ok=True)
    made = os.path.join(out_dir, 'src.xlsx')
    _excel_save(src_path, made, calc=False)
    return made


# ------------------------------------------------------------------ 공개
def recalc(xlsx_in, out_dir, profile_dir=None):
    """xlsx_in 을 재계산한 사본 경로(out_dir/calc/src_<이름>). 백엔드 없으면 None. 실패는 RecalcError."""
    b, d = backend()
    LAST.update(backend=b, circular=[])
    if b == 'soffice':
        return _soffice_recalc(d, xlsx_in, out_dir, profile_dir)
    if b == 'excel':
        return _excel_recalc(xlsx_in, out_dir)
    return None


def convert_to_xlsx(src, out_dir, profile_dir=None):
    """xls·xlsb·html 을 xlsx 로. 반환 out_dir/src.xlsx(호출자가 이름을 바꾼다). 백엔드 없거나 실패하면 RecalcError."""
    b, d = backend()
    if b == 'soffice':
        return _soffice_convert(d, src, out_dir, profile_dir)
    if b == 'excel':
        return _excel_convert(src, out_dir)
    raise RecalcError(f'변환 엔진 없음({d})')


if __name__ == '__main__':
    try:
        sys.stdout.reconfigure(encoding='utf-8', errors='replace')
    except Exception:
        pass
    print('재계산 엔진:', describe())
