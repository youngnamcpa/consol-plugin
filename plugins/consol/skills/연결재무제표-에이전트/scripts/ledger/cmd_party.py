# -*- coding: utf-8 -*-
"""party: 관계사 거래처 사전(L00)을 만든다. parse 뒤에 돌린다.

연결회사 목록은 입력 폴더 회사 시트(회사코드, 회사명, 구분), 착수 답변(Q06·Q07), 별칭 파일 순서로 합친다.
별칭 파일(JSON): {"S1": {"명칭": ["옛 이름", "영문명"], "사업자번호": ["123-45-67890"]}}
--confirm-from: 확인_거래처사전.xlsx 의 확인 칸(O 맞음 / X 외부 / 회사코드 바꿈)을 거래처확정.json 에 더한 뒤 다시 만든다.
"""
import json

from .cli import command
from . import draft as D
from .common import brn_mask, emit
from .party import build, load_companies, confirmations_from_rows
from .xlsx import write_book, read_marks

SHEET = '관계사 거래처'
HEAD = ['장부회사', '거래처코드', '거래처명', '다른 이름', '사업자번호', '대상회사', '판정', '근거', '유사도', '줄수', '차변', '대변', '근거 전표',
        '출처', '정규화명', '확인']


def make(work, input_folder=None, answers=None, alias=None, confirm_from=None):
    P = D.paths(work)
    ok = D.jload(P['party_ok'], {})
    if confirm_from:
        marks = read_marks(confirm_from, SHEET, ['장부회사', '거래처코드', '정규화명'])
        ok.update(confirmations_from_rows(marks))
        D.jdump(P['party_ok'], ok)
    cos = load_companies(input_folder, answers, alias)
    if not cos:
        return None, '연결회사 목록을 찾지 못했습니다. 입력 폴더나 착수 답변을 함께 알려 주시겠어요?'
    J, B = D.load_std(work)
    data = build(cos, J, B, ok)
    D.jdump(P['party'], data)
    rows = []
    for e in data['거래처']:
        if e['판정'] not in ('확정', '후보', '자기'):
            continue
        rows.append([e['장부회사'], e['거래처코드'], e['거래처명'], e['다른이름'], ', '.join(brn_mask(b) for b in e['사업자번호']), e['대상회사'],
                     e['판정'], e['근거'], e['유사도'], e['줄수'], e['차변'], e['대변'], e['근거전표'][:3], e['출처'], e['정규화명'], None])
    rows.sort(key=lambda r: (r[0], {'후보': 0, '확정': 1, '자기': 2}[r[6]], r[5] or '', r[2]))
    ext = sorted([e for e in data['거래처'] if e['판정'] == '외부'], key=lambda e: (e['장부회사'], -e['줄수']))
    erows = [[e['장부회사'], e['거래처코드'], e['거래처명'], ', '.join(brn_mask(b) for b in e['사업자번호']), e['줄수'], e['차변'], e['대변'],
              e['정규화명'], None] for e in ext]
    srows = [[x['장부회사'], x['대상회사'], x['구분'], x['판정'], x['확정'], x['후보']] for x in data['식별현황']]
    sheets = [dict(name=SHEET, head=HEAD, rows=rows, money=(9, 10, 11), keyin=(15,), review_col=6, review_values=('후보',)),
              dict(name='연결회사별 식별', head=['장부회사', '대상회사', '구분', '판정', '확정 거래처 수', '후보 수'], rows=srows, money=(4, 5),
                   review_col=3, review_values=('후보만', '없음')),
              dict(name='교차 확인', head=['장부회사', '대상회사', '내용'], rows=[[x['장부회사'], x['대상회사'], x['내용']] for x in data['교차확인']]),
              dict(name='외부 거래처', head=['장부회사', '거래처코드', '거래처명', '사업자번호', '줄수', '차변', '대변', '정규화명', '확인'], rows=erows,
                   money=(4, 5, 6), keyin=(8,))]
    write_book(P['x_party'], sheets)
    cnt = {}
    for e in data['거래처']:
        cnt[e['판정']] = cnt.get(e['판정'], 0) + 1
    return dict(연결회사=[c['코드'] for c in cos], 판정별=cnt, 식별없음=[f"{x['장부회사']} 장부의 {x['대상회사']}" for x in data['식별현황'] if x['판정'] == '없음'],
                후보만=[f"{x['장부회사']} 장부의 {x['대상회사']}" for x in data['식별현황'] if x['판정'] == '후보만'], 적요장부=data['적요장부'],
                사전=P['party'], 확인엑셀=P['x_party']), None


@command('party', '관계사 거래처 사전(확정, 후보, 외부)과 확인용 엑셀을 만든다')
def setup(p):
    p.add_argument('work', help='작업 폴더(parse 산출이 있는 곳)')
    p.add_argument('--input', help='입력 폴더(00_연결구조 회사 시트)')
    p.add_argument('--answers', help='착수 답변 JSON')
    p.add_argument('--alias', help='연결회사 별칭 JSON')
    p.add_argument('--confirm-from', help='확인 칸을 채운 확인_거래처사전.xlsx')


def run(args):
    rep, err = make(args.work, args.input, args.answers, args.alias, args.confirm_from)
    if err:
        print(err)
        return 2
    emit(rep)
    return 0


setup.run = run
