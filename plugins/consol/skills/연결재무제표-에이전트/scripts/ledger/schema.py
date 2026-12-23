# -*- coding: utf-8 -*-
"""표준 전표 줄(JournalLine)과 표준 잔액 줄(BalanceLine), csv 저장·읽기.

금액: 원화는 int, 소수가 있으면 Decimal. 차변·대변은 둘 다 0 이상(단일 부호 열은 양수 차변, 음수 대변).
날짜: datetime.date. flags: 문자열 집합
  filled(위 줄 값으로 채움), opening(전기이월), closing(손익대체·결산), cancelled(취소·정정 표시),
  fx_from_memo(적요에서 외화 추출), party_from_sub(보조계정에서 거래처 추출), unit(천원·백만원 단위 곱함), dc_mismatch
"""
import csv
import datetime as dt
import json
import os

from .common import to_num


class JournalLine:
    __slots__ = ('company', 'src_id', 'src_sheet', 'src_row', 'src_kind', 'date', 'voucher_no', 'voucher_key', 'voucher_type',
                 'line_no', 'acct_code', 'acct_name', 'acct_norm', 'sub_acct', 'debit', 'credit', 'currency', 'fx_rate', 'fc_amount',
                 'party_code', 'party_name', 'party_norm', 'party_brn', 'memo', 'memo2', 'dept', 'project', 'mgmt', 'flags')

    def __init__(self, **kw):
        for k in self.__slots__:
            setattr(self, k, kw.get(k))
        if self.flags is None:
            self.flags = set()
        if self.mgmt is None:
            self.mgmt = {}
        for k in ('debit', 'credit'):
            if getattr(self, k) is None:
                setattr(self, k, 0)

    @property
    def period(self):
        return self.date.strftime('%Y-%m') if self.date else ''

    @property
    def net(self):
        """차변 - 대변."""
        return self.debit - self.credit

    def ref(self):
        """근거 표기: 전표키가 있으면 전표키, 없으면 원천 행."""
        return self.voucher_key or f'{self.src_id}:{self.src_sheet}:{self.src_row}'

    def as_dict(self):
        return {k: getattr(self, k) for k in self.__slots__}


class BalanceLine:
    __slots__ = ('company', 'src_id', 'src_sheet', 'src_row', 'src_kind', 'as_of', 'acct_code', 'acct_name', 'acct_norm', 'level',
                 'is_leaf', 'party_code', 'party_name', 'party_norm', 'party_brn', 'open_dr', 'open_cr', 'period_dr', 'period_cr',
                 'sum_dr', 'sum_cr', 'close_dr', 'close_cr', 'close_signed', 'open_signed', 'fc_amount', 'currency', 'flags')

    def __init__(self, **kw):
        for k in self.__slots__:
            setattr(self, k, kw.get(k))
        if self.flags is None:
            self.flags = set()
        if self.is_leaf is None:
            self.is_leaf = True

    def as_dict(self):
        return {k: getattr(self, k) for k in self.__slots__}


J_FIELDS = list(JournalLine.__slots__)
B_FIELDS = list(BalanceLine.__slots__)
_NUMS_J = {'debit', 'credit', 'fx_rate', 'fc_amount', 'src_row', 'line_no'}
_NUMS_B = {'open_dr', 'open_cr', 'period_dr', 'period_cr', 'sum_dr', 'sum_cr', 'close_dr', 'close_cr', 'close_signed', 'open_signed',
           'fc_amount', 'src_row', 'level'}


def _out(v):
    if v is None:
        return ''
    if isinstance(v, (set, frozenset)):
        return '|'.join(sorted(v))
    if isinstance(v, dict):
        return json.dumps(v, ensure_ascii=False, default=str) if v else ''
    if isinstance(v, (dt.date, dt.datetime)):
        return v.isoformat()
    if isinstance(v, bool):
        return 'Y' if v else 'N'
    return str(v)


def write_csv(path, objs, fields):
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    with open(path, 'w', encoding='utf-8-sig', newline='') as fh:
        w = csv.writer(fh)
        w.writerow(fields)
        for o in objs:
            w.writerow([_out(getattr(o, f)) for f in fields])


def _in(f, v, nums):
    if f in ('date', 'as_of'):
        return dt.date.fromisoformat(v) if v else None
    if f == 'flags':
        return set(v.split('|')) if v else set()
    if f == 'mgmt':
        return json.loads(v) if v else {}
    if f == 'is_leaf':
        return v != 'N'
    if f in nums:
        if v == '':
            return None if f not in ('debit', 'credit') else 0
        return to_num(v)[0]
    return v


def read_csv(path, cls):
    nums = _NUMS_J if cls is JournalLine else _NUMS_B
    out = []
    with open(path, encoding='utf-8-sig', newline='') as fh:
        r = csv.reader(fh)
        head = next(r)
        for row in r:
            out.append(cls(**{f: _in(f, v, nums) for f, v in zip(head, row)}))
    return out
