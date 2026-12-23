# -*- coding: utf-8 -*-
"""apply: 초안 JSON 에서 회계사가 확인한 행만 입력 폴더 시트 끝에 붙인다. --yes 가 없으면 옮길 행만 보여 준다."""
import json

from .cli import command
from .common import emit
from .draft import apply_draft
from .xlsx import read_marks


@command('apply', '초안에서 확인 표시한 행만 입력 폴더 시트로 옮긴다(--yes 일 때만 씀)')
def setup(p):
    p.add_argument('draft', help='초안 JSON(원천스캔/초안/<이름>.json)')
    p.add_argument('input', help='입력 폴더')
    p.add_argument('--marks', help='확인 칸(O)을 채운 확인용 엑셀. 시트 첫 열 머리 초안번호')
    p.add_argument('--sheet', default=None, help='확인용 엑셀 시트 이름(공란 = 첫 시트)')
    p.add_argument('--yes', action='store_true', help='실제로 옮긴다')


def run(args):
    marks = None
    if args.marks:
        import openpyxl
        sh = args.sheet or openpyxl.load_workbook(args.marks, read_only=True).sheetnames[0]
        marks = {str(r.get('초안번호')): str(r.get('확인')).strip().upper() in ('O', 'Y', '예') for r in read_marks(args.marks, sh, ['초안번호'])}
    rep = apply_draft(args.draft, args.input, marks, args.yes)
    rep['실행'] = '옮김' if args.yes else '미리 보기(아직 옮기지 않음)'
    emit(rep)
    return 0


setup.run = run
