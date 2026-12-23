# -*- coding: utf-8 -*-
"""accounts: 회사별 계정을 내부거래 범주로 매핑한다(사전 + 회사별 덮어쓰기). parse 뒤에 돌린다."""
import json
import shutil

from .cli import command
from . import draft as D
from .accounts import AccountMap, account_table, CATEGORIES, PAIRS
from .common import emit
from .xlsx import write_book


def make(work, override=None):
    P = D.paths(work)
    if override and override != P['acct_ov']:
        shutil.copyfile(override, P['acct_ov'])
    amap = AccountMap.load(P['acct_ov'])
    J, B = D.load_std(work)
    tab = account_table(J, B, amap)
    D.jdump(P['accounts'], dict(계정=tab, 범주=CATEGORIES, 상대범주=PAIRS))
    rows = [[a['회사'], a['계정코드'], a['계정명'], a['범주'], a['구분'], a['근거'], a['규칙'], a['줄수'], a['차변'], a['대변'], a['잔액'], None]
            for a in tab]
    cats = [[k, v[0], '차변' if v[1] == 'D' else '대변', v[2], ', '.join(PAIRS.get(k, ()))] for k, v in CATEGORIES.items()]
    write_book(P['x_accounts'], [
        dict(name='계정 범주', head=['회사', '계정코드', '계정명', '범주', '구분', '근거', '사전 낱말', '줄수', '차변', '대변', '잔액', '확인'], rows=rows,
             money=(7, 8, 9, 10), keyin=(11,), review_col=5, review_values=('미분류',)),
        dict(name='범주 사전', head=['범주', '구분', '정상잔액', '묶음', '상대 회사 범주'], rows=cats)])
    un = [f"{a['회사']} {a['계정명']}" for a in tab if not a['범주']]
    return dict(계정수=len(tab), 미분류=len(un), 미분류목록=un[:30], 범주표=P['accounts'], 확인엑셀=P['x_accounts'])


@command('accounts', '회사별 계정을 내부거래 범주로 매핑하고 확인용 엑셀을 만든다')
def setup(p):
    p.add_argument('work', help='작업 폴더(parse 산출이 있는 곳)')
    p.add_argument('--override', help='계정범주_덮어쓰기.json({"*": {계정: 범주}, "회사코드": {...}})')


def run(args):
    emit(make(args.work, args.override))
    return 0


setup.run = run
