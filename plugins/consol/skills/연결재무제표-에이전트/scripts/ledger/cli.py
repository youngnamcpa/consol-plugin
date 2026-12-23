# -*- coding: utf-8 -*-
"""consol_ledger.py 하위 명령 등록소.

새 하위 명령은 scripts/ledger/cmd_<이름>.py 에 아래처럼 두면 자동으로 붙는다(2~4단계 확장용).

    from .cli import command

    @command('ic', '내부 채권채무·수익비용 초안과 양사 대사')
    def setup(p):                       # argparse 하위 파서에 인자를 더한다
        p.add_argument('work')
    def run(args):                      # 종료 코드를 돌려준다(0 정상, 1 검증 실패, 3 여쭐 질문 있음)
        ...
    setup.run = run

종료 코드 약속: 0 정상, 1 검증 실패(FAIL), 2 사용법·입력 오류, 3 여쭐 질문이 남음(계산하지 않은 원천 있음).
"""
import argparse
import importlib
import os
import pkgutil
import sys

COMMANDS = {}


def command(name, help_text):
    def deco(setup):
        COMMANDS[name] = dict(help=help_text, setup=setup)
        return setup
    return deco


def _discover():
    here = os.path.dirname(os.path.abspath(__file__))
    for m in sorted(pkgutil.iter_modules([here]), key=lambda x: x.name):
        if m.name.startswith('cmd_'):
            importlib.import_module(f'{__package__}.{m.name}')


def main(argv=None):
    sys.dont_write_bytecode = True
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding='utf-8', errors='replace')
        except Exception:
            pass
    _discover()
    ap = argparse.ArgumentParser(prog='consol_ledger.py', description='원천 자료 스캔(분개장·원장·시산표·거래처 잔액)')
    sub = ap.add_subparsers(dest='cmd')
    for name in COMMANDS:
        sp = sub.add_parser(name, help=COMMANDS[name]['help'])
        COMMANDS[name]['setup'](sp)
    args = ap.parse_args(argv)
    if not args.cmd:
        ap.print_help()
        return 2
    return COMMANDS[args.cmd]['setup'].run(args)
