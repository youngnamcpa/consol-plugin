# -*- coding: utf-8 -*-
"""equity: 지분변동·연결범위 변동 초안(4단계, L30·L31·L33·L34·L37). parse, party 뒤에 돌린다.

산출(작업 폴더 원천스캔/)
  초안/지분변동.json      00_연결구조 지분변동 시트 행(consol_events.HEAD 전 칸)
  초안/회사_신규처분.json  00_연결구조 회사 시트 신규·처분 후보(채움키 1: 같은 회사코드 행이 있으면 빈 칸만 채움)
  초안/취득시자본.json    00_연결구조 취득시 자본 시트 행(당기 신규 종속기업)
  지분스캔.json          후보 전부, 연결범위 징후, 명세 대사, 여쭐 내용
  확인_지분변동.xlsx      회계사 확인용(확인 칸 O 를 적고 apply --marks --sheet 로 옮김)
종료 코드: 0 정상, 2 거래처 사전 없음, 3 여쭐 내용 있음(지분율 전후, 대상 회사, 대가 등).

--history(최초 연결: 취득 이후 지분 변동 이력)
  지배기업 투자주식 원장(여러 연도 분개장 또는 계정별원장)을 취득일부터 훑어 대상 회사별 이력 초안(일자, 대상, 유형, 금액, 누계, 구간)을 만든다.
  지분이력.json, 확인_지분이력.xlsx. 개시일(당기 시작일) 전 행은 지분변동 시트 개시 전 행과 착수 F04 답의 근거로 쓴다(입력 폴더로 옮기지 않음).
"""
import datetime as dt
import json
import os

from .cli import command
from . import draft as D
from .equity import scan, event_head, company_head, acq_head, history, HIST_HEAD
from .common import emit
from .xlsx import write_book

SHEETS = dict(event='지분변동 초안', company='회사 신규·처분', acq='취득시 자본')


def _d(v):
    if isinstance(v, str) and len(v) == 10 and v[4] == '-':
        try:
            return dt.date.fromisoformat(v)
        except ValueError:
            return v
    return v


def make(work, input_folder=None, window=60):
    try:
        R = scan(work, input_folder, window)
    except FileNotFoundError as e:
        return dict(안내=str(e)), 2
    P = D.paths(work)
    man = D.jload(P['manifest'], {}) or {}
    as_of = man.get('기준일')
    ev = [dict(번호=f'E{i:04d}', 값=r['값'], 근거=r['근거'], 비고=r['비고']) for i, r in enumerate(R.rows, 1)]
    co = [dict(번호=f'C{i:04d}', 값=r['값'], 근거=r['근거'], 비고=r['비고']) for i, r in enumerate(R.company_rows, 1)]
    aq = [dict(번호=f'A{i:04d}', 값=r['값'], 근거=r['근거'], 비고=r['비고']) for i, r in enumerate(R.acq_rows, 1)]
    p_ev = D.write_draft(work, '지분변동', '00_연결구조', '지분변동', event_head(), ev, as_of)
    p_co = D.write_draft(work, '회사_신규처분', '00_연결구조', '회사', company_head(), co, as_of)
    d = D.jload(p_co)
    d['채움키'] = 1
    D.jdump(p_co, d)
    p_aq = D.write_draft(work, '취득시자본', '00_연결구조', '취득시 자본', acq_head(), aq, as_of)
    out = dict(지분변동=[dict(번호=e['번호'], 값=e['값'], 근거=e['근거'], 비고=e['비고'], 보유회사=r['보유회사'], 판단=r['판단'],
                         지분율출처=r.get('지분율출처'), 이미있음=bool(r.get('이미있음'))) for e, r in zip(ev, R.rows)],
               회사=[dict(번호=c['번호'], 구분=r['구분'], 값=c['값'], 근거=c['근거'], 비고=c['비고'], 보유회사=r['보유회사'])
                    for c, r in zip(co, R.company_rows)],
               취득시자본=aq, 징후=R.signs, 명세대사=R.recon, 질문=R.questions)
    jp = os.path.join(P['root'], '지분스캔.json')
    D.jdump(jp, out)
    xp = os.path.join(P['root'], '확인_지분변동.xlsx')
    _excel(xp, ev, R, co, aq)
    code = 3 if R.questions else 0
    return dict(지분변동=len(ev), 회사_신규=sum(1 for r in R.company_rows if r['구분'] == '신규'),
                회사_처분=sum(1 for r in R.company_rows if r['구분'] == '처분'), 취득시자본=len(aq), 징후=len(R.signs), 질문=len(R.questions),
                초안=[p_ev, p_co, p_aq], 결과=jp, 확인엑셀=xp, 종료코드=code), code


def _excel(path, ev, R, co, aq):
    erows = []
    for e, r in zip(ev, R.rows):
        v = e['값']
        erows.append([e['번호'], v[0], _name(R, v[0]), _d(v[1]), v[2], v[3], v[4], v[5], v[6], v[7], v[10], v[11], v[32], r['보유회사'],
                      r['판단'], r.get('지분율출처'), e['근거'][:4], e['비고'], None])
    s1 = dict(name=SHEETS['event'], head=['초안번호', '회사코드', '회사명', '이벤트일', '유형', '지분율 전', '지분율 후', '지배기업 대가', '현금 여부',
                                          '순자산 변동', '투자주식 변동', '처분손익 계정', '처분손익', '보유회사', '대상 판단', '지분율 출처', '근거 전표',
                                          '비고', '확인'],
              rows=erows, money=(7, 9, 10, 12), dates=(3,), keyin=(18,), review_col=14, review_values=('적요', '전표 거래처', '후보'))
    crows = []
    for c, r in zip(co, R.company_rows):
        v = c['값']
        new = r['구분'] == '신규'
        crows.append([c['번호'], r['구분'], v[0], v[1] or _name(R, v[0]), _d(v[7] if new else v[10]), v[8] if new else v[11],
                      v[5] if new else None, v[6] if new else None, None if new else v[18], r['보유회사'], c['근거'][:4], c['비고'], None])
    s2 = dict(name=SHEETS['company'], head=['초안번호', '구분', '회사코드', '회사명', '일자', '금액', '지분율', '투자주식 계정', '잔여 지분율', '보유회사',
                                            '근거 전표', '비고', '확인'], rows=crows, money=(5,), dates=(4,), keyin=(12,))
    arows = [[a['번호'], a['값'][0], a['값'][1], a['값'][2], a['비고'], None] for a in aq]
    s3 = dict(name=SHEETS['acq'], head=['초안번호', '회사코드', '계정과목', '취득일 금액', '근거', '확인'], rows=arows, money=(3,), keyin=(5,))
    rrows = []
    for i, x in enumerate(R.recon, 2):
        has = x['명세기초'] is not None
        rrows.append([x['보유회사'], x['대상회사'], x['명세기초'], x['분개증가'], x['분개감소'], f'=C{i}+D{i}-E{i}' if has else None,
                      x['명세기말'], f'=G{i}-F{i}' if (has and x['명세기말'] is not None) else None, x['근거']])
    s4 = dict(name='투자주식 대사', head=['보유회사', '대상회사', '명세 기초', '분개 증가', '분개 감소', '분개 기말', '명세 기말', '차이', '근거 전표'],
              rows=rrows, money=(2, 3, 4, 5, 6, 7), check=dict(label='차이', col=0, sums={7: None}))
    srows = [[s['보유회사'], s['대상회사'], s['이름'], _d(s['일자']), s['내용'], s['금액'], s['판정'], s['근거']] for s in R.signs]
    s5 = dict(name='연결범위 징후', head=['보유회사', '대상회사', '이름', '일자', '내용', '금액', '판정', '근거 전표'], rows=srows, money=(5,), dates=(3,),
              review_col=6, review_values=('후보',))
    lrows = [[x[0], x[1], x[2], x[3], x[4], x[5], x[6], x[7], x[8], x[9]] for x in R.evidence]
    s6 = dict(name='근거 전표', head=['구분', '보유회사', '대상', '전표', '일자', '계정', '차변', '대변', '거래처', '적요'], rows=lrows, money=(6, 7),
              dates=(4,))
    sheets = [s1, s2, s3, s4, s5, s6]
    if R.questions:
        qrows = [[q['번호'], _name(R, q['대상']) if q['대상'] else '', q['문구'], None] for q in R.questions]
        sheets.insert(0, dict(name='여쭐 내용', head=['번호', '대상', '여쭐 내용', '답'], rows=qrows, keyin=(3,), widths=[6, 14, 90, 20]))
    write_book(path, sheets)


def make_history(work, input_folder=None, window=60):
    try:
        H = history(work, input_folder, window)
    except FileNotFoundError as e:
        return dict(안내=str(e)), 2
    P = D.paths(work)
    jp = os.path.join(P['root'], '지분이력.json')
    D.jdump(jp, H)
    nm = H['names']
    lab = lambda c: f'{nm.get(c, c)}({c})' if c and nm.get(c, c) != c else (c or '')  # noqa: E731
    rows = [[_d(r['일자']), lab(r['보유회사']), lab(r['대상회사']), r['유형'], r['변동'], r['누계'], r['대가'], r['순자산'], r['구간'],
             ', '.join(r['근거'][:4]), r['비고'], None] for r in H['이력']]
    sheets = [dict(name='지분 변동 이력', head=HIST_HEAD + ['확인'], rows=rows, money=(4, 5, 6, 7), dates=(0,), keyin=(11,),
                   review_col=8, review_values=('개시일 전',))]
    if H['질문']:
        sheets.insert(0, dict(name='여쭐 내용', head=['번호', '대상', '여쭐 내용', '답'],
                              rows=[[q['번호'], lab(q['대상']), q['문구'], None] for q in H['질문']], keyin=(3,), widths=[6, 14, 90, 20]))
    xp = os.path.join(P['root'], '확인_지분이력.xlsx')
    write_book(xp, sheets)
    code = 3 if H['질문'] else 0
    pre = [r for r in H['이력'] if r['구간'] == '개시일 전']
    return dict(이력=len(H['이력']), 개시일전=len(pre), 대상회사=len({r['대상회사'] for r in H['이력']}), 질문=len(H['질문']),
                결과=jp, 확인엑셀=xp, 종료코드=code), code


def _name(R, code):
    return R.info.get('names', {}).get(code, code)


@command('equity', '지분변동·연결범위 변동 초안(지분변동, 회사 신규·처분, 취득시 자본)과 확인용 엑셀을 만든다')
def setup(p):
    p.add_argument('work', help='작업 폴더(parse, party 산출이 있는 곳)')
    p.add_argument('--input', help='입력 폴더(00 회사·지분변동 시트가 있으면 신규 여부 판단과 같은 행 표시에 쓴다)')
    p.add_argument('--window', type=int, default=60, help='피투자회사 자본 변동과 보유회사 투자주식 변동을 짝지을 일수(기본 60)')
    p.add_argument('--history', action='store_true', help='최초 연결: 여러 연도 투자주식 원장으로 취득 이후 지분 변동 이력 초안(지분이력.json, 확인_지분이력.xlsx)')


def run(args):
    if getattr(args, 'history', False):
        rep, code = make_history(args.work, args.input, args.window)
        emit(rep)
        return code
    rep, code = make(args.work, args.input, args.window)
    emit(rep)
    return code


setup.run = run
