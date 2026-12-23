# -*- coding: utf-8 -*-
"""연결재무제표 스킬 실행 환경 준비(표준 라이브러리만 사용).

usage
  python setup_env.py [--check] [--upgrade]
    작업 루트(consol_paths.home(): 환경변수 CONSOL_HOME, 없으면 ~/.consol)에 .venv 를 만들고 requirements.txt 를 설치한 뒤
    openpyxl 과 재계산 엔진(LibreOffice 또는 Windows Excel)을 확인해 알려 준다. 이미 준비된 PC 에서는 확인만 한다.
  --check    만들거나 설치하지 않고 확인만 한다
  --upgrade  이미 있는 .venv 에도 requirements.txt 를 다시 설치한다

마지막 줄: 파이썬: <쓸 파이썬 경로> | 재계산 엔진: <이름 또는 없음과 사유>
exit: 0 준비 완료, 1 준비 실패, 2 사용법, 3 준비는 됐으나 재계산 엔진 없음(렌더 게이트 미실시)
"""
import os
import subprocess
import sys

sys.dont_write_bytecode = True
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import consol_paths  # noqa: E402

REQ = os.path.join(HERE, 'requirements.txt')
MIN_PY = (3, 10)
PROBE = ('import sys; sys.dont_write_bytecode = True; sys.path.insert(0, sys.argv[1]); import openpyxl, consol_recalc; '
         'print(openpyxl.__version__); print(consol_recalc.backend()[0] or "-"); print(consol_recalc.describe())')


def _run(cmd):
    p = subprocess.run(cmd, capture_output=True, text=True, encoding='utf-8', errors='replace', env=consol_paths.child_env())
    return p.returncode, (p.stdout or ''), (p.stderr or '')


def _tail(text, n=8):
    print('\n'.join('  ' + x for x in text.strip().splitlines()[-n:]))


def _install(py):
    print('패키지를 설치합니다(requirements.txt)')
    rc, out, err = _run([py, '-m', 'pip', 'install', '--disable-pip-version-check', '-r', REQ])
    if rc:
        print('패키지 설치에 실패했습니다. 회사 네트워크의 프록시나 인증서 설정 때문일 수 있습니다.')
        _tail(out + err)
    return rc == 0


def main(argv):
    consol_paths.utf8_console()
    if any(a not in ('--check', '--upgrade') for a in argv):
        print(__doc__)
        return 2
    if sys.version_info < MIN_PY:
        print(f'파이썬 {sys.version.split()[0]} 입니다. 3.10 이상으로 실행해 주세요.')
        return 1
    check = '--check' in argv
    root = consol_paths.home()
    py = consol_paths.venv_python(root)
    print(f'작업 폴더: {root}')
    if not os.path.exists(py):
        if check:
            print(f'가상환경이 없습니다: {py}')
            return 1
        print('가상환경을 만듭니다')
        try:
            import venv
            os.makedirs(root, exist_ok=True)
            venv.EnvBuilder(with_pip=True).create(os.path.join(root, '.venv'))
        except (Exception, SystemExit) as e:
            print(f'가상환경을 만들지 못했습니다: {e!r}')
            return 1
        if not _install(py):
            return 1
    elif '--upgrade' in argv and not check:
        if not _install(py):
            return 1
    rc, out, err = _run([py, '-c', PROBE, HERE])
    if rc and not check:                      # 지난 설치가 중간에 끊긴 가상환경
        if not _install(py):
            return 1
        rc, out, err = _run([py, '-c', PROBE, HERE])
    if rc:
        print('openpyxl 을 불러오지 못했습니다.')
        _tail(err or out)
        return 1
    ver, be, desc = out.strip().splitlines()[-3:]
    print(f'openpyxl: {ver}')
    if be == '-':
        print('재계산 엔진이 없어 엑셀 재계산 대조(렌더 게이트)를 할 수 없습니다. Excel(Windows) 또는 LibreOffice 를 설치해 주세요.')
    print(f'파이썬: {py} | 재계산 엔진: {desc}')
    return 3 if be == '-' else 0


if __name__ == '__main__':
    sys.exit(main(sys.argv[1:]))
