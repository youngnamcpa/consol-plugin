# -*- coding: utf-8 -*-
"""작업 경로와 콘솔·자식 프로세스 공통 설정. 스킬 스크립트는 경로를 여기서만 얻는다.

작업 루트(home)
  1. 환경변수 CONSOL_HOME 이 있으면 그 폴더
  2. 개발 PC 폴백: 홈 아래 DEV_DIRNAME 폴더가 있으면 그 폴더(기존 기준선·_work 경로 유지).
     CONSOL_DEV_FALLBACK=0 이면 쓰지 않는다(팀원 PC 흉내 시험용)
  3. 기본 ~/.consol (Windows 는 %USERPROFILE%\\.consol)

개발 전용 자원(금칙어.txt, 출처금칙어.txt, 자료/, _work/gates/local_cases.json, baseline_local.json)은 작업 루트에 있을 때만 쓴다.
팀원 PC 에는 없으므로 gates 는 해당 항목을 SKIP(개발 전용)으로 둔다.
"""
import os
import sys

DEV_DIRNAME = '연결스킬_작업'          # 개발 PC 폴백(홈 기준 상대)


def is_windows():
    return sys.platform == 'win32'


def _dev_root():
    if os.environ.get('CONSOL_DEV_FALLBACK', '1').strip() in ('0', 'no', 'false', 'off'):
        return None
    p = os.path.join(os.path.expanduser('~'), DEV_DIRNAME)
    return p if os.path.isdir(p) else None


def home():
    env = os.environ.get('CONSOL_HOME', '').strip()
    if env:
        return os.path.abspath(os.path.expanduser(env))
    return _dev_root() or os.path.join(os.path.expanduser('~'), '.consol')


def is_dev():
    """개발 PC 폴백을 쓰는 중인지(CONSOL_HOME 미지정 + 개발 폴더 있음)."""
    return not os.environ.get('CONSOL_HOME', '').strip() and _dev_root() is not None


def work_dir():
    return os.path.join(home(), '_work')


def gates_dir():
    return os.path.join(work_dir(), 'gates')


def regress_dir():
    return os.path.join(work_dir(), 'regress')


def run_work(stem):
    """run_consol --work 기본: <작업 루트>/_work/run/<산출명>. 개발 PC 폴백이면 종전대로 ~/.consol_work/<산출명>."""
    if is_dev():
        return os.path.join(os.path.expanduser('~'), '.consol_work', stem)
    return os.path.join(work_dir(), 'run', stem)


# 개발 전용 자원
def ban_company():
    return os.path.join(home(), '금칙어.txt')


def ban_source():
    return os.path.join(home(), '출처금칙어.txt')


def source_dir():
    return os.path.join(home(), '자료')


def local_cases():
    return os.path.join(gates_dir(), 'local_cases.json')


def baseline_local():
    return os.path.join(gates_dir(), 'baseline_local.json')


def venv_python(root=None):
    root = root or home()
    if is_windows():
        return os.path.join(root, '.venv', 'Scripts', 'python.exe')
    return os.path.join(root, '.venv', 'bin', 'python')


# 콘솔·자식 프로세스
def utf8_console():
    """한글 출력이 cp949 콘솔에서 예외로 멈추지 않게 stdout·stderr 를 utf-8(대체 문자)로 맞춘다."""
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding='utf-8', errors='replace')
        except (AttributeError, ValueError):
            pass


def child_env(base=None, **extra):
    """파이썬 자식 프로세스 환경: 입출력 utf-8 고정."""
    env = dict(os.environ if base is None else base)
    env.update(PYTHONIOENCODING='utf-8', PYTHONUTF8='1')
    env.update({k: str(v) for k, v in extra.items()})
    return env
