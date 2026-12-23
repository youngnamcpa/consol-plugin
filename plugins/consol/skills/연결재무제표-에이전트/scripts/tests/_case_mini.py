# -*- coding: utf-8 -*-
"""테스트 공용: 시트별 행 목록으로 입력 폴더를 만든다(빈 양식 위에 채움). 금액은 호출하는 테스트가 정한다."""
import os
import shutil

import openpyxl

from _util import fill, set_settings, consol_io


def make(folder, settings, companies, acq_equity, discs, balances, sheets02=None, rates=None, carry=None, open_equity=None):
    """settings: 설정 항목 dict, companies: 회사 시트 행, acq_equity: 취득시 자본 행, discs: 공시계정 행,
    balances: 잔액 행, sheets02: {'배당': [...], '미실현_재고': [...], ...}, rates: 환율 행,
    carry: 연결이월 JSON 파일 경로(04_전기연결 로 복사), open_equity: 개시자본 행."""
    consol_io.make_template(folder)
    pth = lambda n: os.path.join(folder, n)
    st = {'연결실체명': 'P 연결(테스트)', '지배기업 회사코드': 'P', '이익잉여금 계정': '이익잉여금'}
    st.update(settings)
    set_settings(pth('00_연결구조.xlsx'), st)
    wb = openpyxl.load_workbook(pth('00_연결구조.xlsx'))
    fill(wb['회사'], companies)
    fill(wb['취득시 자본'], acq_equity)
    fill(wb['공시계정'], discs)
    wb.save(pth('00_연결구조.xlsx'))
    wb = openpyxl.load_workbook(pth('01_회사별.xlsx'))
    fill(wb['잔액'], balances)
    wb.save(pth('01_회사별.xlsx'))
    if sheets02:
        wb = openpyxl.load_workbook(pth('02_내부거래.xlsx'))
        for sh, rows in sheets02.items():
            fill(wb[sh], rows)
        wb.save(pth('02_내부거래.xlsx'))
    if rates:
        wb = openpyxl.load_workbook(pth('05_환율.xlsx'))
        fill(wb['환율'], rates)
        wb.save(pth('05_환율.xlsx'))
    if carry:
        shutil.copy(carry, os.path.join(folder, '04_전기연결', os.path.basename(carry)))
    if open_equity:
        p = pth(os.path.join('04_전기연결', '개시자본.xlsx'))
        wb = openpyxl.load_workbook(p)
        fill(wb['개시자본'], open_equity)
        wb.save(p)
    return folder


def entries(R, k, kind=None, acct=None, sec=None):
    return [e for e in R['periods'][k]['entries'] if (kind is None or e['kind'] == kind) and (acct is None or e['acct'] == acct)
            and (sec is None or e['sec'] == sec)]


def net(R, k, kind=None, acct=None, sec=None):
    return sum(e['amt'] for e in entries(R, k, kind, acct, sec))


def bs(R, k, disc):
    return sum(x['amt'] for x in R['periods'][k]['fs']['bs'] if x['disc'] == disc and not x.get('nci'))


def pl(R, k, disc):
    return sum(x['amt'] for x in R['periods'][k]['fs']['pl'] if x['disc'] == disc)


def vfail(rows, code):
    return [f"{r['name']} = {r['value']}" for r in rows if r['code'] == code and r['result'] == 'FAIL']
