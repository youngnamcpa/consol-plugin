# -*- coding: utf-8 -*-
"""원천 목록 항목(src) 하나를 열어 시트를 고르고 머리글을 정한다.

src(dict, 스캔대상목록.json 의 자료 항목)
  번호   원천 번호(표시용 라벨 '원천 n')         회사  연결구조 회사코드
  종류   분개장 / 계정별원장 / 시산표 / 거래처잔액 / 거래처마스터 / 투자주식 / 주주명부 / 재고명세 / 유형자산명세 (공란 = 자동 판정)
  파일   원천 파일 경로(읽기 전용)               시트  시트 이름(공란 = 자동)
  계정   거래처잔액 표의 계정(파일 안에 계정이 없을 때)
  열     확정 매핑 {표준 필드: 열 문자}, 머리행  확정 머리글 행(1부터)
  기준일 잔액 자료의 기준일(공란 = 스캔대상목록 기준일)
"""
import os
import re

from . import header as H
from .fileio import Book

KIND_KR = {'분개장': 'journal', '전표': 'journal', '계정별원장': 'ledger', '총계정원장': 'ledger', '원장': 'ledger',
           '시산표': 'tb', '합계잔액시산표': 'tb', '계정잔액표': 'tb', '거래처잔액': 'party_balance', '거래처별잔액': 'party_balance',
           '잔액명세': 'party_balance', '거래처마스터': 'party_master', '거래처목록': 'party_master', '투자주식': 'table',
           '주주명부': 'table', '표': 'table', '재고명세': 'table', '재고': 'table', '유형자산명세': 'table', '무형자산명세': 'table',
           '자산명세': 'table'}
KIND_LABEL = {'journal': '분개장', 'ledger': '계정별원장', 'tb': '시산표', 'party_balance': '거래처별 잔액표', 'party_master': '거래처 목록',
              'table': '표'}
SHEET_HINT = {'journal': ('분개', '전표', 'journal', '凭证'), 'ledger': ('원장', 'ledger', '明细'), 'tb': ('시산', '잔액', 'tb', 'trial', '余额'),
              'party_balance': (), 'party_master': ('거래처', '마스터', 'master'), 'table': ()}
SHEET_BAD = ('피벗', 'pivot', '요약', '집계', 'summary', '검토', '작업')


def kind_of(src):
    k = str(src.get('종류') or '').replace(' ', '')
    return KIND_KR.get(k, k if k in KIND_LABEL else None)


def label(src):
    no = src.get('번호')
    co = src.get('회사') or ''
    return f'원천 {no}' + (f'({co})' if co else '') if no is not None else (co or '원천')


class Prepared:
    def __init__(self, book, sheet, hdr, kind, head_rows):
        self.book, self.sheet, self.header, self.kind, self.head_rows = book, sheet, hdr, kind, head_rows

    @property
    def data_start(self):
        return self.header.row + 1 if self.header.row is not None else 0

    def sample(self):
        return self.head_rows[self.data_start:]


def _sheet_score(name, hdr, kind):
    n = name.lower()
    sc = hdr.score
    if any(w in n for w in SHEET_HINT.get(kind or '', ())):
        sc += 2
    if any(w in n for w in SHEET_BAD):
        sc -= 5
    return sc


def prepare(src, tmp=None, specs=None, head_n=240):
    """반환 (Book, [Prepared]). 거래처잔액은 머리글이 잡히는 시트 전부, 그 밖은 점수가 가장 높은 시트 하나."""
    book = Book(src['파일'], tmp)
    kind = kind_of(src)
    names = book.sheets()
    if src.get('시트'):
        names = [s for s in names if s == src['시트']] or names[:0]
    cands = []
    for sh in names:
        rows = book.head(sh, head_n)
        h = H.detect(rows, generic=(kind == 'table'))
        spec = src if (src.get('열') or src.get('머리행')) else (specs or {}).get(h.fingerprint)
        if spec:
            H.apply_spec(h, spec, rows)
        if h.row is None:
            continue
        H.validate(h, rows[h.row + h.rows_used:])
        k = kind or H.guess_kind(h)
        cands.append(Prepared(book, sh, h, k, rows))
    if not cands:
        return book, []
    if kind == 'party_balance' and not src.get('시트'):
        keep = [p for p in cands if ('party_name' in p.header.cols or 'party_code' in p.header.cols)
                and any(f in p.header.cols for f in ('balance', 'amount_signed', 'close_dr', 'debit'))]
        return book, keep or [max(cands, key=lambda p: _sheet_score(p.sheet, p.header, kind))]
    best = max(cands, key=lambda p: _sheet_score(p.sheet, p.header, p.kind))
    return book, [best]


def file_id(src):
    return str(src.get('번호') if src.get('번호') is not None else os.path.basename(str(src.get('파일'))))


TOTAL_RE = re.compile(r'^(합계|총계|소계|누계|월계|일계|당월계|당월누계|월누계|분기계|전체합계|총합계|합|계|合计|总计|小计|本月合计|本年累计|'
                      r'total|subtotal|grandtotal)(\(?건수:?\d+\)?)?$', re.I)
GRAND_RE = re.compile(r'^(합계|총계|전체합계|총합계|合计|总计|total|grandtotal)(\(?건수:?\d+\)?)?$', re.I)
OPEN_RE = re.compile(r'^(전기이월|전월이월|전년이월|기초잔액|이월잔액|期初余额|上年结转|openingbalance|broughtforward)$', re.I)
CARRY_RE = re.compile(r'^(차기이월|차월이월|이월|carriedforward)$', re.I)


def cell_key(v):
    """합계·이월 판정용: 공백·대괄호·중괄호 제거."""
    return re.sub(r'[\s\[\]{}<>〈〉《》【】]', '', str(v or ''))


def bracketed(v):
    s = str(v or '').strip()
    return bool(re.match(r'^[\[〈<《【].*[\]〉>》】]$', s))
