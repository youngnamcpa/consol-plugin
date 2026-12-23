# -*- coding: utf-8 -*-
"""지분변동 이벤트 테스트용 작은 합성 입력. 지배 P(KRW), 종속 S(국내 KRW 또는 해외 USD), 2024~2025, 세율 0, 부채 없음.

  S 취득일(2024-01-01) 자본: 자본금 100u, 이익잉여금 200u (순자산 300u). 자산은 현금 150u + 유형자산 150u
  S 순이익: 2024 50u, 2025 40u (매출 - 매출원가). 배당 없음
  P 영업 순이익: 2024 50M, 2025 40M. P 자본금 600M, 기초 이익잉여금 100M
  u = 국내 1M, 해외 1천 USD(환율로 원화 M 단위)
spec
  std              적용기준(None = K-IFRS)
  p, cost          취득 지분율, 취득대가(원)
  usd              None 이면 국내. dict(acq=취득일 환율, 1=(기말, 평균), 2=(기말, 평균))
  events           지분변동 시트 행(HEAD 순서)
  p_inv[y]         P 장부 투자주식 변동(원, 증가 +)
  p_gain[y]        P 장부 처분손익(원, 이익 +, 계정 종속기업투자처분이익)
  s_cap[y]         S 자본 변동(기능통화 금액, {계정: 정상잔액 변동}). 자기주식은 음수(차변)
  years            (1, 2) 두 기준일 또는 (2,) 2025 단독(04_전기연결 이월 JSON 필요)
  carry            years=(2,) 일 때 넣을 연결이월 JSON 경로
  gw_life          영업권 내용연수(년, 일반기업회계기준)
  policy           정책 덮어쓰기 {필드: 값} (예 goodwill_on_partial_disposal: pro_rata)
"""
import datetime as dt
import os
import shutil

import openpyxl

from _util import M, fill, set_settings, set_company, consol_io

D = dt.date
GAIN = '종속기업투자처분이익'
INV = '종속기업투자'


def build(folder, spec):
    consol_io.make_template(folder)
    pth = lambda n: os.path.join(folder, n)
    years = spec.get('years', (1, 2))
    dates = {1: D(2024, 12, 31), 2: D(2025, 12, 31)}
    usd = spec.get('usd')
    u = 1000 if usd else M
    p, cost = spec['p'], spec['cost']
    st = {'연결실체명': 'P 연결(지분변동 합성)', '지배기업 회사코드': 'P', '이익잉여금 계정': '이익잉여금'}
    for i, y in enumerate(years, 1):
        st[f'기준일{i}'] = dates[y]
    if spec.get('std'):
        st['적용기준(K-IFRS/일반기업회계기준, 공란 = K-IFRS)'] = spec['std']
    set_settings(pth('00_연결구조.xlsx'), st)
    kno = {y: i for i, y in enumerate(years, 1)}
    wb = openpyxl.load_workbook(pth('00_연결구조.xlsx'))
    fill(wb['회사'], [
        ('P', '지배 P', '지배', 'KRW', 0, 1, None, None, None, None, None, None, None, None, 'N', None, None, ''),
        ('S', '종속 S', '종속', 'USD' if usd else 'KRW', 0, p, INV, D(2024, 1, 1), cost, usd['acq'] if usd else None,
         None, None, None, None, 'N', None, None, ''),
    ])
    fill(wb['취득시 자본'], [('S', '자본금', 100 * u, ''), ('S', '이익잉여금', 200 * u, '')])
    fill(wb['공시계정'], [
        ('현금및현금성자산', '유동자산', 1, ''), ('유형자산', '비유동자산', 3, ''), ('영업권', '비유동자산', 4, ''),
        ('종속기업투자', '비유동자산', 5, ''), ('자본금', '자본금', 6, ''), ('자본잉여금', '자본잉여금', 7, ''),
        ('자본조정', '자본조정', 8, ''), ('기타포괄손익누계액', '기타포괄손익누계액', 9, '재분류'), ('이익잉여금', '이익잉여금', 10, ''),
        ('매출액', '매출액', 11, ''), ('매출원가', '매출원가', 12, ''), ('기타수익', '기타수익', 13, '')])
    fill(wb['지분변동'], spec.get('events', []))
    wb.save(pth('00_연결구조.xlsx'))
    if spec.get('gw_life'):
        set_company(pth('00_연결구조.xlsx'), 'S', 20, spec['gw_life'])
    if spec.get('policy'):
        wb = openpyxl.load_workbook(pth('00_연결구조.xlsx'))
        ws = wb['정책']
        for r in range(2, ws.max_row + 1):
            if ws.cell(r, 1).value in spec['policy']:
                ws.cell(r, 6).value = spec['policy'][ws.cell(r, 1).value]
        wb.save(pth('00_연결구조.xlsx'))

    s_ni = {1: 50 * u, 2: 40 * u}
    s_cogs = {1: 50 * u, 2: 40 * u}
    p_ni = {1: 50 * M, 2: 40 * M}
    p_inv = spec.get('p_inv', {})
    p_gain = spec.get('p_gain', {})
    s_cap = spec.get('s_cap', {})
    cap_accts = ['자본금', '주식발행초과금', '자기주식']
    disc_of = {'자본금': '자본금', '주식발행초과금': '자본잉여금', '자기주식': '자본조정'}
    # S 연도말 잔액
    S = {}
    cash, re_pre, cap = 150 * u, 200 * u, {'자본금': 100 * u, '주식발행초과금': 0, '자기주식': 0}
    for y in (1, 2):
        fin = sum(s_cap.get(y, {}).values())
        for a, v in s_cap.get(y, {}).items():
            cap[a] += v
        cash += s_ni[y] + fin
        S[y] = dict(cash=cash, cap=dict(cap), re=re_pre, sales=s_ni[y] + s_cogs[y], cogs=s_cogs[y], fin=fin)
        re_pre += s_ni[y]
    # P 연도말 잔액
    Pb = {}
    re_p, inv = 100 * M, cost
    for y in (1, 2):
        inv += p_inv.get(y, 0)
        ni = p_ni[y] + p_gain.get(y, 0)
        cash_p = 600 * M + re_p + ni - inv
        Pb[y] = dict(cash=cash_p, inv=inv, re=re_p, sales=p_ni[y] + 100 * M, cogs=100 * M, gain=p_gain.get(y, 0), ni=ni)
        re_p += ni
    bal = []
    col = lambda f: tuple(f(y) for y in years)
    bal.append(('P', '현금', '현금및현금성자산', '자산') + col(lambda y: Pb[y]['cash']))
    bal.append(('P', INV, INV, '자산') + col(lambda y: Pb[y]['inv']))
    bal.append(('P', '자본금', '자본금', '자본-기타') + col(lambda y: 600 * M))
    bal.append(('P', '이익잉여금', '이익잉여금', '자본-이익잉여금') + col(lambda y: Pb[y]['re']))
    bal.append(('P', '매출', '매출액', '수익') + col(lambda y: Pb[y]['sales']))
    bal.append(('P', '매출원가', '매출원가', '비용') + col(lambda y: Pb[y]['cogs']))
    if p_gain:
        bal.append(('P', GAIN, '기타수익', '수익') + col(lambda y: Pb[y]['gain']))
    bal.append(('S', '현금', '현금및현금성자산', '자산') + col(lambda y: S[y]['cash']))
    bal.append(('S', '유형자산', '유형자산', '자산') + col(lambda y: 150 * u))
    for a in cap_accts:
        if a == '자본금' or any(a in s_cap.get(y, {}) for y in (1, 2)):
            bal.append(('S', a, disc_of[a], '자본-기타') + col(lambda y, a=a: S[y]['cap'][a]))
    bal.append(('S', '이익잉여금', '이익잉여금', '자본-이익잉여금') + col(lambda y: S[y]['re']))
    bal.append(('S', '매출', '매출액', '수익') + col(lambda y: S[y]['sales']))
    bal.append(('S', '매출원가', '매출원가', '비용') + col(lambda y: S[y]['cogs']))
    wb = openpyxl.load_workbook(pth('01_회사별.xlsx'))
    fill(wb['잔액'], bal)
    cf = []
    for y in years:
        k = kno[y]
        pc = Pb[y]
        flows = [('영업', '당기순이익', '당기순이익', pc['ni'], '당기순이익', '')]
        if pc['gain']:
            flows.append(('영업', '조정', '종속기업투자처분손익', -pc['gain'], '', ''))
        if y == 1:
            flows.append(('투자', '투자', '종속기업투자의 취득', -cost, '종속취득대가', 'S'))
        ev_cash = pc['gain'] - p_inv.get(y, 0)
        if ev_cash:
            flows.append(('투자', '투자', '종속기업투자 지분 거래', ev_cash, '지분거래', 'S'))
        cf.append(('P', k, '기초현금', '', '기초현금', pc['cash'] - sum(f[3] for f in flows), '', ''))
        cf += [('P', k) + f for f in flows]
        s_open = 150 * u if y == 1 else S[1]['cash']
        cf.append(('S', k, '기초현금', '', '기초현금', s_open, '', ''))
        cf.append(('S', k, '영업', '당기순이익', '당기순이익', s_ni[y], '당기순이익', ''))
        if S[y]['fin']:
            cf.append(('S', k, '재무', '재무', '자본 거래', S[y]['fin'], '지분거래', ''))
    fill(wb['CF'], cf)
    wb.save(pth('01_회사별.xlsx'))
    if usd:
        wb = openpyxl.load_workbook(pth('05_환율.xlsx'))
        fill(wb['환율'], [('USD', kno[y], usd[y][0], usd[y][1], None) for y in years])
        wb.save(pth('05_환율.xlsx'))
    if years == (1, 2):
        wb = openpyxl.load_workbook(pth(os.path.join('04_전기연결', '개시자본.xlsx')))
        fill(wb['개시자본'], [(1, '자본금', 600 * M), (1, '이익잉여금', 100 * M), (1, '비지배지분', 0)])
        wb.save(pth(os.path.join('04_전기연결', '개시자본.xlsx')))
    elif spec.get('carry'):
        shutil.copy(spec['carry'], os.path.join(folder, '04_전기연결', os.path.basename(spec['carry'])))
    return folder
