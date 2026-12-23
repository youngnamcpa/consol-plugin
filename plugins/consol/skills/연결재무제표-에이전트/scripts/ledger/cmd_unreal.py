# -*- coding: utf-8 -*-
"""unreal: 기말 내부재고 미실현, 내부 유형·무형자산 매매, 내부 채권 대손충당금 초안(5단계 빈출, L14·L16·L17·L24). parse·party·accounts 뒤에 돌린다.

산출(작업 폴더 원천스캔/)
  초안/미실현_재고.json, 초안/미실현_유형자산.json, 초안/내부충당금.json   02_내부거래 같은 이름 시트 형식(확인 false)
    미실현_유형자산 은 채움키 1(같은 거래번호 행이 입력 시트에 있으면 빈 칸만 채움: 이전 거래의 외부 처분일)
  미실현스캔.json         산정 근거, 재고 명세 판정, 자체 검증, 여쭐 내용
  확인_미실현.xlsx        여쭐 내용(답 칸), 초안 3종(확인 칸), 산정 근거표, 재고 명세 판정, 근거 전표
  미실현_답변.json        --answers 와 확인용 엑셀 답 칸을 모은 것(다음 실행에도 쓴다)
입력 폴더는 바꾸지 않는다. 확인 칸에 O 를 적은 행만 apply --marks --sheet 로 옮긴다.
종료 코드: 0 정상, 1 자체 검증 실패, 2 준비 안 됨(거래처 사전 없음), 3 여쭐 내용 남음(이익률, 재고 잔량, 내용연수, 기초 충당금).
"""
import datetime as dt
import os

from .cli import command
from . import draft as D
from .common import emit, gate_kr, co_label
from .unreal import scan, INV_HEAD, PPE_HEAD, ALLOW_HEAD
from .xlsx import write_book, read_marks

X_NAME = '확인_미실현.xlsx'
SH = dict(q='여쭐 내용', inv='미실현_재고 초안', ppe='미실현_유형자산 초안', allow='내부충당금 초안', inv_b='재고 산정 근거', inv_r='재고 명세 판정',
          ppe_b='자산 매매 산정 근거', allow_b='충당금 산정 근거', ev='근거 전표')
NAMES = ('미실현_재고', '미실현_유형자산', '내부충당금')


def paths(work):
    P = D.paths(work)
    r = P['root']
    return dict(P, scan=os.path.join(r, '미실현스캔.json'), x=os.path.join(r, X_NAME), a=os.path.join(r, '미실현_답변.json'))


def _d(v):
    if isinstance(v, str) and len(v) == 10 and v[4] == '-':
        try:
            return dt.date.fromisoformat(v)
        except ValueError:
            return v
    return v


def make(work, input_folder=None, answers=None, marks=None):
    P = paths(work)
    if not os.path.exists(P['party']):
        return None, '거래처 사전이 아직 없습니다. 거래처 사전을 먼저 만들어 주시겠어요?', 2
    ans = D.jload(P['a'], {}) or {}
    if answers:
        a2 = D.jload(answers, {}) if isinstance(answers, str) else answers
        ans.update(a2 or {})
    if marks:
        for r in read_marks(marks, SH['q'], ['키'], mark_col='답'):
            ans[str(r['키'])] = r['답']
    if ans:
        D.jdump(P['a'], ans)
    R = scan(work, input_folder, ans)
    man = D.jload(P['manifest'], {}) or {}
    as_of = man.get('기준일')
    inv = [dict(번호=f'I{i:04d}', 값=r['값'], 근거=r['근거'], 비고=r['비고']) for i, r in enumerate(R.inv, 1)]
    ppe = [dict(번호=f'T{i:04d}', 값=r['값'], 근거=r['근거'], 비고=r['비고']) for i, r in enumerate(R.ppe, 1)]
    alw = [dict(번호=f'A{i:04d}', 값=r['값'], 근거=r['근거'], 비고=r['비고']) for i, r in enumerate(R.allow, 1)]
    out_paths = {}
    if R.info.get('기준일번호') is not None:
        out_paths['미실현_재고'] = D.write_draft(work, '미실현_재고', '02_내부거래', '미실현_재고', INV_HEAD, inv, as_of)
        out_paths['내부충당금'] = D.write_draft(work, '내부충당금', '02_내부거래', '내부충당금', ALLOW_HEAD, alw, as_of)
    out_paths['미실현_유형자산'] = D.write_draft(work, '미실현_유형자산', '02_내부거래', '미실현_유형자산', PPE_HEAD, ppe, as_of)
    d = D.jload(out_paths['미실현_유형자산'])
    d['채움키'] = 1
    D.jdump(out_paths['미실현_유형자산'], d)
    D.jdump(P['scan'], dict(기간=R.info.get('기간'), 기준일번호=R.info.get('기준일번호'), 미실현_재고=inv, 미실현_유형자산=ppe, 내부충당금=alw,
                            재고근거=R.inv_basis, 재고명세=R.inv_rows, 자산근거=R.ppe_basis, 충당금근거=R.allow_basis, 검증=R.gates, 질문=R.questions))
    _excel(P['x'], R, inv, ppe, alw, work)
    fails = [g for g in R.gates if g['결과'] == 'FAIL']
    code = 1 if fails else (3 if R.questions else 0)
    rep = dict(기준일=as_of, 기준일번호=R.info.get('기준일번호'), 미실현_재고=len(inv), 미실현_유형자산=len(ppe), 내부충당금=len(alw),
               여쭐내용=len(R.questions), 검증=[gate_kr(g) for g in R.gates], 초안=out_paths, 확인엑셀=P['x'], 종료코드=code)
    return rep, None, code


def _excel(path, R, inv, ppe, alw, work):
    from .party import PartyDict
    pdict = PartyDict.load(D.paths(work)['party'])

    def nm(code):
        c = pdict.companies.get(code) or {}
        return co_label(code, (c.get('명칭') or [None])[0]) if code else ''
    sheets = []
    if R.questions:
        sheets.append(dict(name=SH['q'], head=['번호', '대상', '여쭐 내용', '답', '키'],
                           rows=[[q['번호'], nm(q['대상']), q['문구'], None, q['키']] for q in R.questions], keyin=(3,), widths=[6, 16, 100, 16, 24]))
    # 초안(확인 칸)
    irows = [[x['번호'], v[0], v[1], v[2], v[3], v[4], f'=IF(F{i}="","",ROUND(E{i}*F{i},0))', v[5], v[6], x['비고'], x['근거'], None]
             for i, (x, v) in enumerate(((x, x['값']) for x in inv), 2)]
    sheets.append(dict(name=SH['inv'], head=['초안번호', '기준일 번호', '판매회사', '매입회사', '기말 내부매입 재고', '매출총이익률', '미실현이익', '재고 계정',
                                             '매출원가 계정', '비고', '근거', '확인'],
                       rows=irows, money=(4, 6), pct=(5,), keyin=(11,), check=dict(label='합계', col=0, sums={4: None, 6: None}) if irows else None))
    prow = []
    for i, x in enumerate(ppe, 2):
        v = x['값']
        prow.append([x['번호'], v[0], _d(v[1]), v[2], v[3], v[4], v[5], f'=F{i}-G{i}', v[6], v[7], v[8], v[9], v[10], _d(v[12]), x['비고'], x['근거'],
                     None])
    sheets.append(dict(name=SH['ppe'], head=['초안번호', '거래번호', '거래일', '판매회사', '매입회사', '매각대금', '판매회사 장부금액', '미실현이익',
                                             '내용연수(월)', '자산 계정', '감가상각누계액 계정', '감가상각비 계정', '처분이익 계정', '외부 처분일', '비고', '근거 전표',
                                             '확인'], rows=prow, money=(5, 6, 7), dates=(2, 13), keyin=(16,)))
    arow = [[x['번호'], v[0], v[1], v[2], v[3], v[5], f'=E{i}-F{i}' if v[5] is not None else None, v[4], v[6], x['비고'], x['근거'], None]
            for i, (x, v) in enumerate(((x, x['값']) for x in alw), 2)]
    sheets.append(dict(name=SH['allow'], head=['초안번호', '기준일 번호', '채권회사', '채무회사', '충당금 계정', '기초 충당금', '당기 증감', '기말 충당금',
                                               '대손상각비 계정', '비고', '근거', '확인'], rows=arow, money=(5, 6, 7), keyin=(11,)))
    # 산정 근거
    brow = []
    for i, b in enumerate(R.inv_basis, 2):
        brow.append([nm(b['판매회사']), nm(b['매입회사']), b['내부매출'], b['내부매입'], b['기초재고'], b['기말재고'], b['매출'], b['매출원가'],
                     f'=IF(G{i}=0,"",(G{i}-H{i})/G{i})', b['이익률'], f'=IF(OR(F{i}="",J{i}=""),"",ROUND(F{i}*J{i},0))',
                     ', '.join(b['명세행'][:6]), b['비고'], ', '.join(b['근거'][:4])])
    sheets.append(dict(name=SH['inv_b'], head=['판매회사', '매입회사', '당기 내부 매출(판매회사 장부)', '당기 내부 매입(매입회사 장부)', '명세 기초 내부 재고',
                                               '명세 기말 내부 재고', '판매회사 매출(시산표)', '판매회사 매출원가(시산표)', '참고 매출총이익률(시산표)',
                                               '적용 이익률(답변)', '미실현이익', '명세 행', '비고', '근거 전표'],
                       rows=brow, money=(2, 3, 4, 5, 6, 7, 10), pct=(8, 9), widths=[16, 16, 18, 18, 16, 16, 16, 16, 14, 12, 14, 24, 24, 30]))
    rrow = [[nm(r['매입회사']), r['행'], r['품목'], r['매입처'], nm(r['판매회사']) if r['판매회사'] else '', r['기초'], r['기말'], r['계정'], r.get('판정', '')]
            for r in R.inv_rows]
    sheets.append(dict(name=SH['inv_r'], head=['매입회사', '명세 행', '품목', '매입처', '판매회사', '기초', '기말', '계정', '판정'], rows=rrow, money=(5, 6),
                       review_col=8, review_values=tuple(sorted({r.get('판정', '') for r in R.inv_rows if '확인' in r.get('판정', '')}))))
    pb = []
    for i, b in enumerate(R.ppe_basis, 2):
        pb.append([b['거래번호'], b['거래일'], nm(b['판매회사']), nm(b['매입회사']), b['자산'], b['원가'], b['누계'], b['장부'], b['손익'], b['대금'],
                   f'=IF(OR(H{i}="",I{i}=""),"",J{i}-H{i}-I{i})', b['취득가'], b['취득일'], b['명세'], b['내용연수'], b['상각시작'], b['외부처분'], b['비고']])
    sheets.append(dict(name=SH['ppe_b'], head=['거래번호', '거래일', '판매회사', '매입회사', '자산', '판매회사 취득원가', '상각누계액', '장부금액', '처분손익',
                                               '매각대금', '차이(대금 - 장부금액 - 처분손익)', '매입회사 취득가', '매입회사 취득일', '명세 행', '내용연수(월)',
                                               '상각 시작일', '외부 처분일', '적요'],
                       rows=pb, money=(5, 6, 7, 8, 9, 10, 11), dates=(1, 12, 15, 16),
                       check=dict(label='차이', col=0, sums={10: None}) if pb else None))
    ab = [[nm(b['채권회사']), nm(b['채무회사']), b['내부채권'], b['기초'], b['증감'], b['기말'], b['대손상각비'], b['기초출처'], b['명세기말'], b['비고']]
          for b in R.allow_basis]
    sheets.append(dict(name=SH['allow_b'], head=['채권회사', '채무회사', '내부 채권 잔액', '기초 충당금', '당기 증감', '기말 충당금', '대손상각비', '기초 출처',
                                                 '명세 기말', '적요'], rows=ab, money=(2, 3, 4, 5, 6, 8)))
    sheets.append(dict(name=SH['ev'], head=['구분', '회사', '상대', '전표', '일자', '계정', '차변', '대변', '거래처', '적요'],
                       rows=[[x[0], x[1], x[2], x[3], x[4], x[5], x[6], x[7], x[8], x[9]] for x in R.evidence], money=(6, 7), dates=(4,)))
    write_book(path, sheets)


@command('unreal', '기말 내부재고 미실현, 내부 유형·무형자산 매매, 내부 채권 대손충당금 초안과 확인용 엑셀을 만든다')
def setup(p):
    p.add_argument('work', help='작업 폴더(parse, party, accounts 산출이 있는 곳)')
    p.add_argument('--input', help='입력 폴더(기준일 번호, 잔액 계정, 미실현_유형자산 기존 행)')
    p.add_argument('--answers', help='답변 JSON {키: 값}(키는 여쭐 내용의 키 칸, 예 "이익률|P|S1": 0.25)')
    p.add_argument('--marks', help='여쭐 내용 시트 답 칸을 채운 확인_미실현.xlsx')


def run(args):
    rep, err, code = make(args.work, args.input, args.answers, args.marks)
    if err:
        print(err)
        return code
    emit(rep)
    return code


setup.run = run
