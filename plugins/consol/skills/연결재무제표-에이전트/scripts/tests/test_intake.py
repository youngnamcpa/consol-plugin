# -*- coding: utf-8 -*-
"""연결 착수 단계(consol_intake): 질문, 자료요청목록, 받은 자료 점검.

시나리오
  가 K-IFRS 최초 연결, 국내 종속 S1(당기 취득) + 해외 종속 S2(USD, 당기 취득), 연결현금흐름표 작성
     기대: 취득 원천 자료(주식매매계약, 취득일 재무상태표, PPA, 취득일 환율 S2만), 환율 요청, 전기 연결 자료 없음
           check: 빈 입력 폴더는 exit 1(잔액, 취득시 자본, 환율 없음)
  나 일반기업회계기준 계속 연결(전기 최종 연결정산표 있음), 종속 S1(전기 이전 취득) 당기 일부 처분
     기대: 첫 항목 전기 최종 연결정산표(우선), 지분 변동 명세·처분손익 내역, 취득 원천 자료 없음, 잔여지분 평가 없음
           2차 질문 C08(일부 처분 영업권), 전기 정산표로 확인할 질문(Q06, Q08, Q10)은 묻지 않고 대기·확인 문구로 처리
           check: 영업권 내용연수 칸을 비우면 K10, 이월·개시자본 없으면 K12 로 exit 1
  다 관계기업만 있는 지배기업(종속기업 없음)
     기대: 관계기업 재무제표·지분법 평가 명세 요청, 종속기업 질문(Q08, Q09, Q13, Q14) 없음, 취득·지분 변동 항목 없음
  라 기존 합성 사례(cases/합성_P_S1_S2/build_case.py) 입력 폴더 + 맞는 답변: check exit 0. 환율 행을 지우면 K07 exit 1,
     답변 종속기업을 하나 빼면 K04 exit 1
  마 사용자에게 보이는 문구(질문 JSON 질문·선택지·확인문구, 자료요청목록 엑셀 전 열)에 금지 표현 0건, 엑셀 하우스 스타일
     (누락, 재요청, 임의값, FAIL, 내부 코드, 경로 포함)
  바 K-IFRS 최초 연결, 연결범위 판단 묶음(S01~S08) 답에 따라 근거 자료 요청(주주간 계약, 의결권 위임 약정, SPC 약정 등),
     매각예정·관계기업 공정가치 측정은 정중한 안내(아직 자동 처리하지 않음, 수기조정으로 반영)
  사 전기 정산표 있음: 범위는 정산표에서 읽고 S00(바뀐 점)만 여쭘. 바뀐 점 있음일 때만 S01~S07
  아 최초 연결, 설립형 종속기업만: 설립·인수 구분 질문(F01) 뒤 취득 질문(F02, C06, C07)과 취득 원천 자료 없음, 설립 등기·출자 내역과
     전기말 시산표 요청, 입력 폴더 회사 시트 취득일 = 설립일·취득대가 = 출자액·비고 설립 출자, 취득시 자본 자본금 = 출자액, 비교 전기 예면 기준일 2개
  자 전기 연결은 했으나 정산표 없음, 오래전 인수(PPA 없음): 처리 판단(F03)을 여쭘, 답 전 check 는 처리 판단 요청(exit 1),
     장부금액으로 보면 가정 목록에 정중한 문구, 사후 평가면 사후 평가 결과 요청. 개시 전 지분 변동 잘 모름이면 투자주식 원장 요청
  차 해외 종속기업 포함: 환율 이력 질문(F06), 자본 항목별 환율 이력 요청, 없음이면 근사 환산 가정 문구, check 미답이면 환율 이력 요청
  카 일반기업회계기준 영업권: 설립 종속기업은 영업권 내용연수를 여쭙지 않고 인수 종속기업만(대상 표시), 정책초안·입력 폴더도 인수 종속기업만
  타 비교 전기 연결 아니요면 기준일 1개, 이미 답한 최초 연결 질문은 다시 여쭙지 않음, 최초 연결 문구 금지 표현 0건

usage: python test_intake.py [--keep <폴더>]   (--keep 이면 시나리오 답변·산출을 그 폴더에 남긴다)
"""
import json
import os
import re
import shutil
import subprocess
import sys

sys.dont_write_bytecode = True
HERE = os.path.dirname(os.path.abspath(__file__))
SCRIPTS = os.path.dirname(HERE)
SKILL = os.path.dirname(SCRIPTS)
sys.path.insert(0, HERE)
sys.path.insert(0, SCRIPTS)

import openpyxl  # noqa: E402

from _util import tmpdir, Check  # noqa: E402
import consol_intake as CI  # noqa: E402

PY = sys.executable
INTAKE = os.path.join(SCRIPTS, 'consol_intake.py')
BAN = [r'필수 입력', r'누락', r'FAIL', r'치명', r'결함', r'임의값', r'재요청', r'V\d{2}', r'0 이어야', r'\.xlsx', r'\.json',
       r'[a-z]+_[a-z_]+', r'[—→←⇒]', r'[\U0001F300-\U0001FAFF☀-➿]', r'입니다\.?$', r'중대', r'exit',
       r'경로', r'(?<![A-Za-z])[QCSKV]\d{2}(?!\d)', r'[/\\][^ ]+[/\\]']

SC_A = {
    'Q01': '이번이 최초 연결', 'Q02': 'K-IFRS', 'Q03': '연간', 'Q04': '2026-12-31', 'Q05': '전기 1개',
    'Q06': {'연결실체명': '연결실체', '표시통화': 'KRW', '지배기업': {'코드': 'P', '기능통화': 'KRW', '법인세율': 0.22, '회계연도 시작월': 1},
            '종속기업': [{'코드': 'S1', '지분율': 0.8, '취득일': '2026-03-01', '기능통화': 'KRW', '법인세율': 0.22},
                     {'코드': 'S2', '지분율': 0.6, '취득일': '2026-07-01', '기능통화': 'USD', '법인세율': 0.21}]},
    'Q07': '없음', 'Q08': '원가법', 'Q09': '비례지분', 'Q11': ['신규 취득'], 'Q12': ['없음'],
    'Q13': '모두 같음', 'Q14': '모두 같음', 'Q15': '작성',
    'C01': '서울외국환중개 매매기준율', 'C02': '월평균의 단순평균', 'C03': ['매출·매입', '채권채무'], 'C04': ['배당'],
    'C06': '있음', 'C07': ['현금만'], 'C14': '인식하지 않음', 'C15': '없음', 'C16': '없음', 'C17': '없음', 'C21': ['없음'], 'C18': '회사 재무제표대로',
    'S01': '해당 없음', 'S02': '없음', 'S03': '없음', 'S04': '없음', 'S05': '없음', 'S06': '없음', 'S07': '없음',
    'F01': {'S1': '인수', 'S2': '인수'}, 'F02': {'S1': {'취득대가': 400_000_000, 'PPA': '있음'}, 'S2': {'취득대가': 650_000_000, 'PPA': '있음'}}, 'F04': '없음', 'F05': '예(기본)', 'F06': '있음',
}
SC_B = {
    'Q01': '있음(보내 드림)', 'Q02': '일반기업회계기준', 'Q03': '연간', 'Q04': '2026-12-31', 'Q05': '전기 1개',
    'Q06': {'표시통화': 'KRW', '지배기업': {'코드': 'P', '기능통화': 'KRW', '법인세율': 0.2, '회계연도 시작월': 1},
            '종속기업': [{'코드': 'S1', '지분율': 0.8, '취득일': '2022-01-01', '기능통화': 'KRW', '법인세율': 0.2}]},
    'Q07': '없음', 'Q08': '원가법', 'Q10': {'S1': 10},
    'Q11': {'유형': ['일부 처분'], '내역': [{'코드': 'S1', '유형': '일부처분', '이벤트일': '2026-09-30'}]}, 'Q12': ['없음'],
    'Q13': '모두 같음', 'Q14': '모두 같음', 'Q15': '작성하지 않음',
    'C03': ['매출·매입'], 'C04': ['배당'], 'C08': '비지배지분으로 대체', 'C12': '없음', 'C13': '보내 드림',
    'C14': '인식하지 않음', 'C17': '없음', 'C21': ['없음'], 'C20': '적용하지 않음', 'S00': '바뀐 점 없음',
    '_전기정산표': {'읽은 질문': ['Q06', 'Q08', 'Q10'], '확인된 질문': ['Q06']},
}
SC_C = {
    'Q01': '이번이 최초 연결', 'Q02': 'K-IFRS', 'Q03': '연간', 'Q04': '2026-12-31', 'Q05': '전기 1개',
    'Q06': {'표시통화': 'KRW', '지배기업': {'코드': 'P', '기능통화': 'KRW', '법인세율': 0.22, '회계연도 시작월': 1}, '종속기업': []},
    'Q07': {'여부': '있음', '목록': [{'코드': 'A1', '구분': '관계기업', '보유회사': 'P', '지분율': 0.3, '취득일': '2026-04-01', '기능통화': 'KRW'}]},
    'Q11': ['없음'], 'Q12': ['없음'], 'Q15': '작성하지 않음', 'C03': [], 'C04': ['배당'],
}
SYN = {
    'Q01': '이번이 최초 연결', 'Q02': 'K-IFRS', 'Q03': '연간', 'Q04': '2026-12-31', 'Q05': '전기 1개',
    'Q06': {'표시통화': 'KRW', '지배기업': {'코드': 'P', '기능통화': 'KRW', '법인세율': 0.22, '회계연도 시작월': 1},
            '종속기업': [{'코드': 'S1', '지분율': 0.8, '취득일': '2025-01-01', '기능통화': 'KRW', '법인세율': 0.22},
                     {'코드': 'S2', '지분율': 0.6, '취득일': '2025-07-01', '기능통화': 'USD', '법인세율': 0.21}]},
    'Q07': '없음', 'Q08': '원가법', 'Q09': '비례지분', 'Q11': ['없음'], 'Q12': ['없음'],
    'Q13': '모두 같음', 'Q14': '모두 같음', 'Q15': '작성',
    'C01': '서울외국환중개 매매기준율', 'C02': '월평균의 단순평균', 'C03': ['채권채무', '매출·매입', '기말 내부 재고', '유형자산 거래'],
    'C04': ['배당', '대여금·이자'], 'C05': '판매회사 매출총이익률', 'C06': '있음', 'C07': ['현금만'], 'C14': '인식함',
    'C15': '없음', 'C16': '없음', 'C17': '없음', 'C21': ['없음'], 'C18': '회사 재무제표대로',
    'S01': '해당 없음', 'S02': '없음', 'S03': '없음', 'S04': '없음', 'S05': '없음', 'S06': '없음', 'S07': '없음',
}
# 바 K-IFRS 최초 연결, 연결범위 판단 답이 여럿 있음(과반 미달 지배, 잠재적 의결권, SPC, 매각 예정, 중요성 제외, 관계기업 예외)
SC_F = json.loads(json.dumps(SC_A))
SC_F.update({'Q07': {'여부': '있음', '목록': [{'코드': 'A1', '구분': '관계기업', '보유회사': 'P', '지분율': 0.25, '취득일': '2024-04-01',
                                            '기능통화': 'KRW'}]},
             'S01': '해당하지만 작성', 'S02': '있음', 'S03': '있음', 'S04': '없음', 'S05': 'SPC 있음', 'S06': '매각 예정', 'S07': '있음',
             'S08': '둘 다 있음'})


def dump(path, obj):
    with open(path, 'w', encoding='utf-8') as fh:
        json.dump(obj, fh, ensure_ascii=False, indent=1)


def sh(args):
    p = subprocess.run([PY] + args, capture_output=True, text=True, encoding='utf-8', env=dict(os.environ, PYTHONDONTWRITEBYTECODE='1'))
    return p.returncode, p.stdout + p.stderr


def run_plan(ans, d, name):
    ap = os.path.join(d, f'답변_{name}.json')
    dump(ap, ans)
    out = os.path.join(d, f'plan_{name}')
    rc, log = sh([INTAKE, 'plan', ap, out])
    xs = [f for f in os.listdir(out) if f.startswith('자료요청목록_')] if os.path.isdir(out) else []
    return rc, log, ap, out, (os.path.join(out, xs[0]) if xs else None)


def read_rows(xp):
    """1. RFI 시트 데이터 행 [(D 요청, L 대상, M 구분)] 과 시트."""
    wb = openpyxl.load_workbook(xp)
    ws = wb['1. RFI']
    rows = []
    for r in range(7, ws.max_row + 1):
        if ws.cell(r, 4).value:
            rows.append((ws.cell(r, 4).value, ws.cell(r, 12).value, ws.cell(r, 13).value))
    return rows, ws, wb


def has(rows, text, who=None):
    return any(text in a and (who is None or b == who) for a, b, _ in rows)


def banned(texts):
    hits = []
    for t in texts:
        if str(t).startswith('='):          # 셀 수식(검증행)은 사용자 문구가 아님
            continue
        for b in BAN:
            if re.search(b, str(t)):
                hits.append(f'{b} in {str(t)[:40]}')
    return hits


def style_issues(ws):
    bad = []
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row):
        for c in row:
            if c.value is None:
                continue
            if c.font.name != '나눔바른고딕' or int(c.font.sz or 0) != 11:
                bad.append(f'{c.coordinate} 폰트')
    for j in range(1, 15):
        h = ws.cell(5, j)
        if h.fill.fgColor.rgb != 'FF000000' or h.font.color.rgb != 'FFFFFFFF' or not h.font.b:
            bad.append(f'{h.coordinate} 머리행')
    if ws.sheet_view.showGridLines:
        bad.append('눈금선')
    for r in range(7, ws.max_row + 1):
        if ws.cell(r, 6).value is not None and ws.cell(r, 6).number_format != 'yyyy-mm-dd':
            bad.append(f'F{r} 날짜형식')
    labels = [ws.cell(r, 10).value for r in range(7, ws.max_row + 1)]
    if '차이' not in labels:
        bad.append('검증행 없음')
    return bad


def main():
    keep = sys.argv[sys.argv.index('--keep') + 1] if '--keep' in sys.argv else None
    C = Check('test_intake')
    with tmpdir() as td:
        d = keep or td
        os.makedirs(d, exist_ok=True)
        # ------------------------------------------------------------ 질문 JSON
        rc, out = sh([INTAKE, 'questions'])
        C.true('questions exit 0', rc == 0, out[-200:])
        qs = json.loads(out)['질문']
        first = [q for q in qs if q['층'] == '1차']
        C.true('1차 질문 첫 번째 = 전기 최종 연결정산표', first and first[0]['id'] == 'Q01' and '전기 최종 연결정산표' in first[0]['질문'])
        C.true('1차 질문 30개(연결범위 판단 9개, 최초 연결 6개 포함)', len(first) == 30, str(len(first)))
        C.true('최초 연결 질문 F01~F06', [q['id'] for q in first if q['id'][0] == 'F'] == [f'F0{i}' for i in range(1, 7)])
        C.true('연결범위 판단 질문 S00~S08', [q['id'] for q in first if q['id'][0] == 'S'] == [f'S0{i}' for i in range(9)])
        C.true('선택형 묶음 4개 이내', all(sum(1 for q in qs if q['묶음'] == b) <= 4 for b in {q['묶음'] for q in qs if q['묶음']}))
        C.true('선택지 4개 이내', all(len(q['선택지']) <= 4 for q in qs))
        user_txt = [q['질문'] for q in qs] + [o for q in qs for o in q['선택지']] + [q.get('확인문구', '') for q in qs] + [q['주제'] for q in qs]
        hits = banned(user_txt)
        C.true('질문 문구 금지 표현 0건', not hits, '; '.join(hits[:5]))
        C.true('질문은 존댓말', all(re.search(r'(요\?|까\?)', q['질문']) for q in qs), '')
        # ------------------------------------------------------------ 가
        rc, log, ap, outa, xa = run_plan(SC_A, d, '가_KIFRS_최초_해외')
        C.true('가 plan exit 0', rc == 0 and xa, log[-300:])
        ra, ws, _ = read_rows(xa)
        C.true('가 주식매매계약 S1, S2', has(ra, '주식매매계약', 'S1') and has(ra, '주식매매계약', 'S2'))
        C.true('가 취득일 재무상태표', has(ra, '취득일 재무상태표', 'S2'))
        C.true('가 PPA 보고서', has(ra, '공정가치 평가(PPA) 보고서', 'S1'))
        C.true('가 취득일 환율 S2 만', has(ra, '취득일 환율', 'S2') and not has(ra, '취득일 환율', 'S1'))
        C.true('가 통화별 환율 USD', has(ra, '기말환율', 'USD'))
        C.true('가 시산표 회사별 3행', sum(1 for a, b, _ in ra if '합계잔액시산표' in a) == 3)
        C.true('가 현금흐름 정산표', has(ra, '현금흐름 정산표'))
        C.true('가 전기 연결 자료 없음', not has(ra, '전기 최종 연결정산표') and not has(ra, '전기 연결감사보고서'))
        C.true('가 재고 미실현 없음(답변 제외)', not has(ra, '기말 내부 매입 재고'))
        C.true('가 지분 변동 없음', not has(ra, '지분 변동 명세'))
        hits = banned([c for row in ws.iter_rows(min_row=1, values_only=True) for c in row if isinstance(c, str)])
        C.true('가 엑셀 문구 금지 표현 0건', not hits, '; '.join(hits[:5]))
        C.true('가 하우스 스타일', not style_issues(ws), '; '.join(style_issues(ws)[:5]))
        draft = json.load(open(os.path.join(outa, '_작업', '정책초안.json'), encoding='utf-8'))
        C.true('가 정책초안 nci proportionate', draft['필드']['nci_measurement']['값'] == 'proportionate')
        C.true('가 정책초안 기준일 2개', draft['기준일'] == ['2025-12-31', '2026-12-31'], str(draft['기준일']))
        C.true('가 재질문 없음', draft['재질문'] == [], str(draft['재질문']))
        mp = json.load(open(os.path.join(outa, '_작업', '자료요청_매핑.json'), encoding='utf-8'))
        C.true('가 매핑 행 수 = 목록 행 수', len(mp) == len(ra))
        wb0 = openpyxl.load_workbook(os.path.join(outa, '입력폴더', '00_연결구조.xlsx'))
        codes = [wb0['회사'].cell(r, 1).value for r in range(2, 6)]
        C.true('가 입력 폴더 회사 시트 미리 채움', codes[:3] == ['P', 'S1', 'S2'], str(codes))
        rc, log = sh([INTAKE, 'check', os.path.join(outa, '입력폴더'), ap, '--out', os.path.join(outa, 'check')])
        C.true('가 check 빈 입력 exit 1', rc == 1, log[-300:])
        C.true('가 check 잔액·취득시 자본·환율', all(k in log for k in ('K15', 'K08', 'K07')), log[-400:])
        xs = [f for f in os.listdir(os.path.join(outa, 'check')) if f.startswith('추가자료요청_')]
        C.true('가 추가자료요청 엑셀', bool(xs))
        if xs:
            r2, ws2, _ = read_rows(os.path.join(outa, 'check', xs[0]))
            hits = banned([c for row in ws2.iter_rows(min_row=1, values_only=True) for c in row if isinstance(c, str)])
            C.true('가 추가자료요청 금지 표현 0건', not hits, '; '.join(hits[:5]))
            C.true('가 추가자료요청 하우스 스타일', not style_issues(ws2), '; '.join(style_issues(ws2)[:5]))
        # ------------------------------------------------------------ 나
        rc, log, apb, outb, xb = run_plan(SC_B, d, '나_일반기준_계속_일부처분')
        C.true('나 plan exit 0', rc == 0 and xb, log[-300:])
        rb, wsb, _ = read_rows(xb)
        C.true('나 첫 항목 전기 최종 연결정산표(우선)', rb and '전기 최종 연결정산표' in rb[0][0] and rb[0][2] == '우선', str(rb[:1]))
        C.true('나 전기 연결감사보고서', has(rb, '전기 연결감사보고서'))
        C.true('나 지분 변동 명세 S1', has(rb, '지분 변동 명세', 'S1 일부처분'))
        C.true('나 처분손익 내역', has(rb, '처분손익과 투자주식 변동'))
        C.true('나 잔여지분 평가 없음', not has(rb, '남은 지분의 공정가치'))
        C.true('나 취득 원천 자료 없음', not has(rb, '주식매매계약') and not has(rb, '공정가치 평가(PPA)'))
        C.true('나 현금흐름 자료 없음', not has(rb, '현금흐름'))
        C.true('나 환율 없음', not has(rb, '기말환율'))
        C.true('나 전기말 환율 없음(해외 없음)', not has(rb, '전기말 환율'))
        C.true('나 하우스 스타일', not style_issues(wsb), '; '.join(style_issues(wsb)[:5]))
        nq = CI.next_questions(SC_B)
        C.true('나 Q08, Q10 은 확인 문구로', {x['id'] for x in nq['전기정산표_확인']} == {'Q08', 'Q10'}, str(nq['전기정산표_확인']))
        C.true('나 다음 묶음 없음(답변 완료)', not nq['다음_묶음'], str([q['id'] for q in nq['다음_묶음']]))
        nb = dict(SC_B)
        nb.pop('C08')
        nb['_전기정산표'] = {'읽은 질문': [], '확인된 질문': []}
        nb.pop('Q08')
        nq = CI.next_questions(nb)
        ids = [q['id'] for q in nq['다음_묶음']]
        C.true('나 C08 을 여쭘', 'C08' in ids or 'C08' in [q['id'] for q in nq['대화로_여쭐_질문']], str(ids))
        C.true('나 전기 정산표 받기 전 Q08 은 대기', 'Q08' in nq['앞_답변_대기'] and 'Q08' not in ids, str(nq))
        dr = json.load(open(os.path.join(outb, '_작업', '정책초안.json'), encoding='utf-8'))
        C.true('나 정책 goodwill_on_partial_disposal nci_transfer', dr['필드']['goodwill_on_partial_disposal']['값'] == 'nci_transfer')
        C.true('나 정책 영업권 내용연수 S1 10', dr['파라미터'].get('goodwill_useful_life_years') == {'S1': 10})
        C.true('나 정책 investment_basis 확인 대기 표시', '확인 대기' in dr['필드']['investment_basis']['출처'], dr['필드']['investment_basis']['출처'])
        nb2 = dict(SC_B)
        nb2.pop('C08')
        dr2 = CI.policy_draft(nb2)
        C.true('나 C08 미답이면 null 과 재질문', dr2['필드']['goodwill_on_partial_disposal']['값'] is None and 'C08' in dr2['재질문'])
        nb3 = dict(SC_B)
        nb3['Q10'] = {}
        dr3 = CI.policy_draft(nb3)
        C.true('나 영업권 내용연수 기본값 없음(null)', dr3['파라미터']['goodwill_useful_life_years'] == {'S1': None} and 'Q10' in dr3['재질문'])
        # 나 check: 미리 채운 입력 폴더에서 영업권 내용연수를 지우면 K10, 이월 없으면 K12
        inpb = os.path.join(outb, '입력폴더')
        wb = openpyxl.load_workbook(os.path.join(inpb, '00_연결구조.xlsx'))
        wb['회사'].cell(3, 20).value = None
        wb.save(os.path.join(inpb, '00_연결구조.xlsx'))
        rc, log = sh([INTAKE, 'check', inpb, apb])
        C.true('나 check exit 1', rc == 1, log[-300:])
        C.true('나 check K10 K12 K13', all(k in log for k in ('K10', 'K12', 'K13')), log[-500:])
        # ------------------------------------------------------------ 다
        rc, log, apc, outc, xc = run_plan(SC_C, d, '다_관계기업만')
        C.true('다 plan exit 0', rc == 0 and xc, log[-300:])
        rcw, wsc, _ = read_rows(xc)
        C.true('다 관계기업 재무제표 A1', has(rcw, '관계기업 재무제표', 'A1'))
        C.true('다 지분법 평가 명세', has(rcw, '지분법 평가 명세', 'A1'))
        C.true('다 관계기업 취득 내역', has(rcw, '관계기업 취득 내역', 'A1'))
        C.true('다 취득·지분 변동·주주명부 없음', not has(rcw, '주식매매계약') and not has(rcw, '지분 변동') and not has(rcw, '주주명부'))
        C.true('다 시산표는 지배기업만', [b for a, b, _ in rcw if '합계잔액시산표' in a] == ['P'])
        nqc = CI.next_questions({k: v for k, v in SC_C.items()})
        allq = [q['id'] for q in nqc['다음_묶음'] + nqc['대화로_여쭐_질문']] + nqc['앞_답변_대기']
        C.true('다 종속기업 질문 없음', not set(allq) & {'Q08', 'Q09', 'Q13', 'Q14', 'C14', 'C15', 'C16'}, str(allq))
        C.true('다 하우스 스타일', not style_issues(wsc), '; '.join(style_issues(wsc)[:5]))
        rc, log = sh([INTAKE, 'check', os.path.join(outc, '입력폴더'), apc])
        C.true('다 check 빈 입력 exit 1(관계기업 시트, 잔액)', rc == 1 and 'K06' in log and 'K15' in log, log[-300:])
        # ------------------------------------------------------------ 라 기존 합성 사례
        syn_in = os.path.join(d, '라_합성사례_입력')
        if os.path.exists(syn_in):
            shutil.rmtree(syn_in)
        rc, log = sh([os.path.join(SKILL, 'cases', '합성_P_S1_S2', 'build_case.py'), syn_in])
        C.true('라 합성 입력 생성', rc == 0, log[-200:])
        aps = os.path.join(d, '답변_라_합성사례.json')
        dump(aps, SYN)
        rc, log = sh([INTAKE, 'check', syn_in, aps])
        C.true('라 합성 사례 check exit 0', rc == 0, log[-600:])
        C.true('라 중대 0', '중대 0' in log, log[-200:])
        # 환율 행 삭제
        p5 = os.path.join(syn_in, '05_환율.xlsx')
        wb = openpyxl.load_workbook(p5)
        ws5 = wb['환율']
        for r in range(2, ws5.max_row + 1):
            for j in range(1, 6):
                ws5.cell(r, j).value = None
        wb.save(p5)
        rc, log = sh([INTAKE, 'check', syn_in, aps])
        C.true('라 환율 없으면 K07 exit 1', rc == 1 and 'K07' in log, log[-300:])
        s2 = json.loads(json.dumps(SYN))
        s2['Q06']['종속기업'] = s2['Q06']['종속기업'][:1]
        aps2 = os.path.join(d, '답변_라_종속1개.json')
        dump(aps2, s2)
        rc, log = sh([INTAKE, 'check', syn_in, aps2])
        C.true('라 종속기업 수 다르면 K04 exit 1', rc == 1 and 'K04' in log, log[-300:])
        # 사용자 문구: next_questions 확인 문구
        conf = [x['확인문구'] for x in CI.next_questions(SC_B)['전기정산표_확인']]
        hits = banned(conf)
        C.true('확인 문구 금지 표현 0건', not hits, '; '.join(hits))
        # ------------------------------------------------------------ 바 연결범위 판단(최초 연결)
        pre = {k: v for k, v in SC_F.items() if k[0] != 'S'}
        nq = CI.next_questions(pre)
        ids = [q['id'] for q in nq['다음_묶음']]
        C.true('바 범위 답 전 다음 묶음 = S01~S04', ids == ['S01', 'S02', 'S03', 'S04'], str(ids))
        C.true('바 최초 연결이면 S00 은 여쭙지 않음', 'S00' not in ids + nq['앞_답변_대기'], str(nq['앞_답변_대기']))
        pre.update({k: SC_F[k] for k in ('S01', 'S02', 'S03', 'S04')})
        ids = [q['id'] for q in CI.next_questions(pre)['다음_묶음']]
        C.true('바 다음 묶음 = S05~S08(관계기업 있음)', ids == ['S05', 'S06', 'S07', 'S08'], str(ids))
        rc, log, apf, outf, xf = run_plan(SC_F, d, '바_연결범위판단')
        C.true('바 plan exit 0', rc == 0 and xf, log[-300:])
        rf, wsf, _ = read_rows(xf)
        C.true('바 주주간 계약·의결권 위임 약정', has(rf, '주주간 계약') and has(rf, '의결권 위임 약정'))
        C.true('바 잠재적 의결권 발행 조건', has(rf, '의결권이 생기는 권리의 발행 조건'))
        C.true('바 SPC 설립 약정', has(rf, 'SPC·펀드·조합의 설립 약정'))
        C.true('바 매각 결의 자료 종속기업별', has(rf, '청산 또는 매각 결의', 'S1') and has(rf, '청산 또는 매각 결의', 'S2'))
        C.true('바 중요성 제외 회사 재무제표', has(rf, '연결에서 제외하려는 회사의 재무제표'))
        C.true('바 면제 요건 확인 자료', has(rf, '연결 작성 면제 요건'))
        C.true('바 관계기업 예외 자료 A1', has(rf, '관계기업 매각 계약', 'A1'))
        C.true('바 운용 계약은 없음(답 없음)', not has(rf, '자산운용·업무위탁 계약'))
        C.true('바 연결범위 항목 구분 기본', all(g == '기본' for a, b, g in rf if a.startswith(('주주간', 'SPC'))))
        hits = banned([c for row in wsf.iter_rows(min_row=1, values_only=True) for c in row if isinstance(c, str)])
        C.true('바 엑셀 문구 금지 표현 0건', not hits, '; '.join(hits[:5]))
        C.true('바 하우스 스타일', not style_issues(wsf), '; '.join(style_issues(wsf)[:5]))
        drf = json.load(open(os.path.join(outf, '_작업', '정책초안.json'), encoding='utf-8'))
        C.true('바 재질문 없음', drf['재질문'] == [], str(drf['재질문']))
        C.true('바 범위판단 기록', drf['범위판단'].get('S02') == '있음' and drf['범위판단'].get('S08') == '둘 다 있음', str(drf['범위판단']))
        nt = drf['안내']
        C.true('바 미지원 거래 정중한 안내 3건', len(nt) == 3 and all('아직 자동 처리하지 않습니다' in x and '수기조정으로 넣어 주시면 반영됩니다' in x
                                                         for x in nt), str(nt))
        C.true('바 안내 문구 금지 표현 0건', not banned(nt), '; '.join(banned(nt)))
        C.true('바 plan 출력에 안내', '아직 자동 처리하지 않습니다' in log)
        nt2 = CI.notices(dict(SC_F, S01='해당함(면제 검토)', S06='청산 예정', S08='없음'))
        C.true('바 면제 해당 안내, 청산 예정은 안내 없음', len(nt2) == 1 and '면제' in nt2[0], str(nt2))
        # ------------------------------------------------------------ 사 연결범위 판단(전기 정산표 있음): 바뀐 점만 여쭘
        sb = {k: v for k, v in SC_B.items() if k != 'S00'}
        nq = CI.next_questions(sb)
        ids = [q['id'] for q in nq['다음_묶음']]
        C.true('사 전기 정산표 있으면 S00 만 여쭘', ids == ['S00'], str(ids))
        C.true('사 S01~S07 은 S00 답 대기', all(f'S0{i}' in nq['앞_답변_대기'] for i in range(1, 8)), str(nq['앞_답변_대기']))
        nq = CI.next_questions(SC_B)
        allq = [q['id'] for q in nq['다음_묶음'] + nq['대화로_여쭐_질문']] + nq['앞_답변_대기']
        C.true('사 바뀐 점 없음이면 범위 질문 없음', not [x for x in allq if x[0] == 'S'], str(allq))
        C.true('사 바뀐 점 없음이면 연결범위 자료 없음', not [r for r in CI.build_items(SC_B) if r['분류'] == '연결범위'])
        sc = dict(SC_B, S00='바뀐 점 있음')
        ids = [q['id'] for q in CI.next_questions(sc)['다음_묶음']]
        C.true('사 바뀐 점 있음이면 S01~S04 를 여쭘', ids == ['S01', 'S02', 'S03', 'S04'], str(ids))
        sc.update({'S01': '해당 없음', 'S02': '있음', 'S03': '없음', 'S04': '없음', 'S05': '펀드·조합 있음', 'S06': '없음', 'S07': '없음'})
        nq = CI.next_questions(sc)
        C.true('사 범위 답 완료 후 다음 묶음 없음', not nq['다음_묶음'], str([q['id'] for q in nq['다음_묶음']]))
        C.true('사 S08 은 관계기업 없어 여쭙지 않음', 'S08' not in nq['앞_답변_대기'])
        items = [r['요청'] for r in CI.build_items(sc)]
        C.true('사 바뀐 회사 근거 자료(주주간 계약, 펀드 약정)', any('주주간 계약' in x for x in items) and any('SPC·펀드·조합' in x for x in items))
        C.true('사 범위 질문 문구 존댓말', all(re.search(r'(요\?|까\?)$', CI.QBY[f'S0{i}']['질문']) for i in range(9)))
        initial_scenarios(C, d)
    return C.done()


# ---------------------------------------------------------------- 최초 연결 시나리오(아~타)
BASE_INIT = {
    'Q01': '이번이 최초 연결', 'Q02': 'K-IFRS', 'Q03': '연간', 'Q04': '2026-12-31', 'Q05': '전기 1개',
    'Q07': '없음', 'Q08': '원가법', 'Q09': '비례지분', 'Q11': ['없음'], 'Q12': ['없음'], 'Q13': '모두 같음', 'Q14': '모두 같음',
    'Q15': '작성하지 않음', 'C03': ['채권채무', '기말 내부 재고'], 'C04': ['배당'], 'C05': '판매회사 매출총이익률', 'C14': '인식하지 않음',
    'C15': '없음', 'C16': '없음', 'C17': '없음', 'C21': ['없음'],
    'S01': '해당 없음', 'S02': '없음', 'S03': '없음', 'S04': '없음', 'S05': '없음', 'S06': '없음', 'S07': '없음',
}


def _scope(subs, rate=0.22):
    return {'연결실체명': '연결실체', '표시통화': 'KRW', '지배기업': {'코드': 'P', '회사명': '한울지주', '기능통화': 'KRW', '법인세율': rate, '회계연도 시작월': 1},
            '종속기업': subs}


def _ids(nq):
    return [q['id'] for q in nq['다음_묶음']], [q['id'] for q in nq['대화로_여쭐_질문']], nq['앞_답변_대기']


def _sheet_rows(path, sheet):
    wb = openpyxl.load_workbook(path)
    ws = wb[sheet]
    return [[c.value for c in r] for r in ws.iter_rows(min_row=2) if r[0].value not in (None, '')]


def initial_scenarios(C, d):
    # ------------------------------------------------------------ 아 설립형만
    A = dict(BASE_INIT, Q06=_scope([{'코드': 'S1', '회사명': '가온소재', '지분율': 1.0, '취득일': None, '기능통화': 'KRW', '법인세율': 0.22},
                                    {'코드': 'S2', '회사명': '나린정밀', '지분율': 0.7, '취득일': None, '기능통화': 'KRW', '법인세율': 0.22}]))
    _, free, wait = _ids(CI.next_questions(A))
    C.true('아 설립·인수 구분(F01)을 대화로 여쭘, 대상 두 회사', 'F01' in free and
           next(q for q in CI.next_questions(A)['대화로_여쭐_질문'] if q['id'] == 'F01')['대상'] == ['가온소재(S1)', '나린정밀(S2)'])
    C.true('아 구분 답 전 취득 질문은 대기', {'F02', 'C06', 'C07'} <= set(wait), str(wait))
    A['F01'] = {'S1': {'구분': '설립', '설립일': '2019-03-04', '출자액': 300_000_000},
                'S2': {'구분': '설립', '설립일': '2021-08-17', '출자액': 140_000_000}}
    nq = CI.next_questions(A)
    batch, free, wait = _ids(nq)
    allq = batch + free + wait
    C.true('아 설립형만이면 F02·F03·C06·C07 을 여쭙지 않음', not {'F02', 'F03', 'C06', 'C07'} & set(allq), str(allq))
    C.true('아 다음 묶음 = F04, F05(4개 이내)', batch == ['F04', 'F05'], str(batch))
    A.update({'F04': '없음', 'F05': '예(기본)'})
    nq = CI.next_questions(A)
    C.true('아 답 후 착수 완료', nq['착수_완료'], str(_ids(nq)))
    rc, log, apa, outa, xa = run_plan(A, d, '아_설립형')
    C.true('아 plan exit 0', rc == 0 and xa, log[-300:])
    ra, ws, _ = read_rows(xa)
    C.true('아 취득 원천 자료 없음', not has(ra, '주식매매계약') and not has(ra, '취득일 재무상태표') and not has(ra, '공정가치 평가(PPA)'))
    C.true('아 설립 등기·출자 내역 S1, S2', has(ra, '법인 등기사항증명서', 'S1') and has(ra, '법인 등기사항증명서', 'S2'))
    ws_rows = [(ws.cell(r, 4).value, ws.cell(r, 5).value, ws.cell(r, 12).value) for r in range(7, ws.max_row + 1) if ws.cell(r, 4).value]
    C.true('아 설립 등기 기준일 = 설립일', ('2019-03-04' in [b for a, b, c in ws_rows if c == 'S1' and '등기사항' in str(a)]), str(ws_rows[:3]))
    C.true('아 전기말 시산표 P, S1, S2', all(has(ra, '전기말 시산표', k) for k in ('P', 'S1', 'S2')))
    C.true('아 전기말 내부거래·내부 재고', has(ra, '전기말 기준 연결회사 간 채권채무') and has(ra, '내부 매입 재고와 판매회사'))
    C.true('아 지분 변동 이력 요청 없음(없음 답)', not has(ra, '취득 이후 전기말까지의 지분 변동'))
    hits = banned([c for row in ws.iter_rows(min_row=1, values_only=True) for c in row if isinstance(c, str)])
    C.true('아 엑셀 문구 금지 표현 0건', not hits, '; '.join(hits[:5]))
    C.true('아 하우스 스타일', not style_issues(ws), '; '.join(style_issues(ws)[:5]))
    p00 = os.path.join(outa, '입력폴더', '00_연결구조.xlsx')
    co = {r[0]: r for r in _sheet_rows(p00, '회사')}
    C.true('아 회사 시트 S1 취득일 = 설립일, 취득대가 = 출자액, 비고 설립 출자',
           str(co['S1'][7])[:10] == '2019-03-04' and co['S1'][8] == 300_000_000 and co['S1'][17] == '설립 출자', str(co['S1'][:18]))
    C.true('아 회사 시트 S2', str(co['S2'][7])[:10] == '2021-08-17' and co['S2'][8] == 140_000_000 and co['S2'][17] == '설립 출자')
    eq = {(r[0], r[1]): r[2] for r in _sheet_rows(p00, '취득시 자본')}
    C.true('아 취득시 자본 자본금 = 출자액', eq.get(('S1', '자본금')) == 300_000_000 and eq.get(('S2', '자본금')) == 140_000_000, str(eq))
    st = {r[0]: r[1] for r in _sheet_rows(p00, '설정')}
    C.true('아 비교 전기 예면 기준일 2개', str(st.get('기준일1'))[:10] == '2025-12-31' and str(st.get('기준일2'))[:10] == '2026-12-31'
           and st.get('기준일3') in (None, ''), str([st.get(f'기준일{i}') for i in (1, 2, 3)]))
    dr = json.load(open(os.path.join(outa, '_작업', '정책초안.json'), encoding='utf-8'))
    C.true('아 정책초안 최초연결 구분 기록', dr['최초연결']['구분']['S1']['구분'] == '설립' and dr['최초연결']['구분']['S1']['출자액'] == 300_000_000)
    C.true('아 정책초안 재질문 없음, 가정 없음', dr['재질문'] == [] and dr['가정'] == [], f"{dr['재질문']} {dr['가정']}")
    rc, log = sh([INTAKE, 'check', os.path.join(outa, '입력폴더'), apa, '--out', os.path.join(outa, 'check')])
    C.true('아 check 빈 입력 exit 1, 전기말 시산표(K23) 요청', rc == 1 and 'K23' in log, log[-400:])
    C.true('아 check 설립형은 취득시 자본(K08) 없음', 'K08' not in log, log[-400:])
    # ------------------------------------------------------------ 자 오래전 인수, PPA 없음
    B = dict(BASE_INIT, Q01='전기 연결은 했으나 정산표 없음',
             Q06=_scope([{'코드': 'S1', '회사명': '다올산업', '지분율': 0.65, '취득일': '2012-05-31', '기능통화': 'KRW', '법인세율': 0.22,
                          '취득대가': 870_000_000}]),
             F01={'S1': '인수'}, F04='잘 모름(원장으로 찾아 주기를 원함)', F05='예(기본)', C07=['현금만'], C13='아직 없음')
    nq = CI.next_questions(B)
    batch, free, wait = _ids(nq)
    C.true('자 취득일·취득대가는 Q06 에 있어 PPA 유무만 남음(F02 대상 S1)', 'F02' in free and
           next(q for q in nq['대화로_여쭐_질문'] if q['id'] == 'F02')['대상'] == ['다올산업(S1)'], str(free))
    C.true('자 F02 답 전 C06·F03 대기', {'C06', 'F03'} <= set(wait), str(wait))
    B['F02'] = {'S1': {'PPA': '없음'}}
    batch, free, wait = _ids(CI.next_questions(B))
    C.true('자 PPA 없음이면 처리 판단(F03)을 여쭘, C06 은 여쭙지 않음', 'F03' in batch and 'C06' not in batch + free + wait, str(batch))
    q3 = CI.QBY['F03']
    C.true('자 처리 판단 선택지 = 장부금액, 사후 평가', q3['선택지'] == ['취득일 장부금액을 공정가치로 봄', '사후에 공정가치 평가를 받음'])
    rc, log, apb, outb, xb = run_plan(B, d, '자_오래전인수_판단전')
    rb, wsb, _ = read_rows(xb)
    C.true('자 판단 전 PPA 보고서 요청 없음', not has(rb, '공정가치 평가(PPA) 보고서'))
    C.true('자 주식매매계약·취득일 재무상태표 요청', has(rb, '주식매매계약', 'S1') and has(rb, '취득일 재무상태표', 'S1'))
    C.true('자 투자주식 계정별 원장 요청(잘 모름)', has(rb, '종속기업투자 계정의 계정별 원장', 'P'))
    C.true('자 지분 변동 명세 요청(잘 모름)', has(rb, '취득 이후 전기말까지의 지분 변동', 'S1'))
    rc, log = sh([INTAKE, 'check', os.path.join(outb, '입력폴더'), apb, '--out', os.path.join(outb, 'check')])
    C.true('자 판단 전 check exit 1, 처리 판단(K24)', rc == 1 and 'K24' in log, log[-500:])
    xs = [f for f in os.listdir(os.path.join(outb, 'check')) if f.startswith('추가자료요청_')]
    r2, ws2, _ = read_rows(os.path.join(outb, 'check', xs[0]))
    C.true('자 추가로 부탁드릴 자료에 처리 방법', has(r2, '공정가치 차액 처리 방법', 'S1'), str(r2[:5]))
    C.true('자 추가로 부탁드릴 자료에 지분 변동 원장', has(r2, '계정별 원장'), str(r2))
    hits = banned([c for row in ws2.iter_rows(min_row=1, values_only=True) for c in row if isinstance(c, str)])
    C.true('자 추가자료요청 금지 표현 0건', not hits, '; '.join(hits[:5]))
    B1 = dict(B, F03='취득일 장부금액을 공정가치로 봄')
    rc, log, apb1, outb1, xb1 = run_plan(B1, d, '자_장부금액')
    dr = json.load(open(os.path.join(outb1, '_작업', '정책초안.json'), encoding='utf-8'))
    C.true('자 장부금액 판단은 가정 목록에 정중한 문구', len(dr['가정']) == 1 and '다올산업(S1)' in dr['가정'][0] and '장부금액을 공정가치로' in dr['가정'][0],
           str(dr['가정']))
    C.true('자 가정 문구 금지 표현 0건', not banned(dr['가정']), str(banned(dr['가정'])))
    C.true('자 plan 출력에 가정', '장부금액을 공정가치로' in log)
    co = {r[0]: r for r in _sheet_rows(os.path.join(outb1, '입력폴더', '00_연결구조.xlsx'), '회사')}
    C.true('자 회사 시트 취득일·취득대가(Q06), 비고 판단', str(co['S1'][7])[:10] == '2012-05-31' and co['S1'][8] == 870_000_000
           and '장부금액' in str(co['S1'][17]))
    rc, log = sh([INTAKE, 'check', os.path.join(outb1, '입력폴더'), apb1])
    C.true('자 장부금액 판단이면 K24·K09 없음, K28 검토', 'K24' not in log and 'K09' not in log and 'K28' in log, log[-500:])
    B2 = dict(B, F03='사후에 공정가치 평가를 받음')
    rb2 = CI.build_items(B2)
    C.true('자 사후 평가면 사후 평가 결과 요청', any('사후 공정가치 평가 결과' in r['요청'] and r['대상'] == 'S1' for r in rb2))
    # ------------------------------------------------------------ 차 해외 종속 포함
    X = dict(BASE_INIT, Q06=_scope([{'코드': 'S1', '회사명': '라온테크', '지분율': 1.0, '기능통화': 'KRW', '법인세율': 0.22},
                                    {'코드': 'S2', '회사명': '마루상사', '지분율': 0.6, '취득일': '2016-02-29', '기능통화': 'USD', '법인세율': 0.21,
                                     '취득대가': 2_300_000_000}]),
             F01={'S1': {'구분': '설립', '설립일': '2020-01-15', '출자액': 50_000_000}, 'S2': '인수'}, F02={'S2': {'PPA': '있음'}},
             F04='없음', F05='예(기본)', C01='서울외국환중개 매매기준율', C02='월평균의 단순평균', C07=['현금만'])
    batch, free, wait = _ids(CI.next_questions(X))
    C.true('차 환율 이력(F06)을 여쭘', batch == ['F06'], str(batch))
    ri = CI.build_items(X)
    C.true('차 자본 항목별 환율 이력 S2 만', [r['대상'] for r in ri if '환율 이력' in r['요청']] == ['S2'])
    C.true('차 환율 이력 기준일 = 취득일 ~ 전기말', any(r['기준일'] == '2016-02-29 ~ 2025-12-31' for r in ri if '환율 이력' in r['요청']),
           str([r['기준일'] for r in ri if '환율 이력' in r['요청']]))
    C.true('차 취득일 환율 S2, 설립 S1 은 취득 원천 없음', any(r['요청'] == '취득일 환율' and r['대상'] == 'S2' for r in ri)
           and not any(r['코드'][0] == 'A' and r['대상'] == 'S1' for r in ri))
    C.true('차 설립 S1 전기말 시산표 대상', any('전기말 시산표' in r['요청'] and r['대상'] == 'S1' for r in ri))
    rc, log, apx, outx, xx = run_plan(X, d, '차_해외')
    rc, log = sh([INTAKE, 'check', os.path.join(outx, '입력폴더'), apx, '--out', os.path.join(outx, 'check')])
    C.true('차 환율 이력 미답이면 K25 요청', 'K25' in log and '환율 이력' in log, log[-500:])
    p05 = os.path.join(outx, '입력폴더', '05_환율.xlsx')
    wb = openpyxl.load_workbook(p05)
    if '자본환율' in wb.sheetnames:
        wh = wb['자본환율']
        wh.append(['S2', '취득일 환율', None, '2016-02-29', None, 1201.5, None])
        wh.append(['S2', '자본 증감', '이익잉여금', '2017', 120_000, 1130.4, None])
        wb.save(p05)
        rc, log = sh([INTAKE, 'check', os.path.join(outx, '입력폴더'), apx])
        C.true('차 자본환율 시트에 이력이 있으면 환율 이력·취득일 환율(K25) 요청 없음', 'K25' not in log, log[-500:])
    else:
        C.true('차 입력 폴더에 자본환율 시트', False, str(wb.sheetnames))
    X2 = dict(X, F06='없음')
    dr = CI.policy_draft(X2)
    C.true('차 환율 이력 없음이면 근사 환산 가정 문구', any('마루상사(S2)' in g and '근사' in g for g in dr['가정']), str(dr['가정']))
    C.true('차 가정 문구 금지 표현 0건', not banned(dr['가정']))
    X3 = json.loads(json.dumps(X2))
    X3['Q06']['종속기업'][0]['기능통화'] = 'VND'
    rc, log, ap3, out3, _ = run_plan(X3, d, '차_해외설립')
    eq = _sheet_rows(os.path.join(out3, '입력폴더', '00_연결구조.xlsx'), '취득시 자본')
    C.true('차 해외 설립: 기능통화 출자액 없으면 취득시 자본 미리 채우지 않음', not [r for r in eq if r[0] == 'S1'], str(eq))
    X3['F01']['S1']['출자액(기능통화)'] = 1_150_000_000
    rc, log, ap3, out3, _ = run_plan(X3, d, '차_해외설립2')
    eq = _sheet_rows(os.path.join(out3, '입력폴더', '00_연결구조.xlsx'), '취득시 자본')
    C.true('차 해외 설립: 기능통화 출자액을 주시면 자본금으로', [r[2] for r in eq if r[0] == 'S1'] == [1_150_000_000], str(eq))
    # ------------------------------------------------------------ 카 일반기업회계기준 영업권
    G = dict(BASE_INIT, Q02='일반기업회계기준', Q06=_scope([{'코드': 'S1', '회사명': '바름식품', '지분율': 1.0, '기능통화': 'KRW', '법인세율': 0.2},
                                                    {'코드': 'S2', '회사명': '사랑물류', '지분율': 0.75, '취득일': '2018-10-01', '기능통화': 'KRW',
                                                     '법인세율': 0.2, '취득대가': 410_000_000}], 0.2),
             F01={'S1': {'구분': '설립', '설립일': '2017-06-01', '출자액': 80_000_000}, 'S2': '인수'}, F02={'S2': {'PPA': '있음'}},
             F04='없음', F05='예(기본)', C07=['현금만'], C20='적용하지 않음')
    G.pop('Q09')
    nq = CI.next_questions(G)
    q10 = next((q for q in nq['대화로_여쭐_질문'] if q['id'] == 'Q10'), None)
    C.true('카 영업권 내용연수는 인수 종속기업만 여쭘', q10 is not None and q10['대상'] == ['사랑물류(S2)'], str(q10 and q10.get('대상')))
    C.true('카 내용연수 질문에 누적 상각 안내', '누적 상각' in CI.QBY['Q10']['질문'])
    G['Q10'] = {'S2': 8}
    nq = CI.next_questions(G)
    C.true('카 인수 종속기업 내용연수를 받으면 다시 여쭙지 않음', 'Q10' not in [q['id'] for q in nq['대화로_여쭐_질문']] and nq['착수_완료'],
           str(_ids(nq)))
    dr = CI.policy_draft(G)
    C.true('카 정책초안 영업권 내용연수 인수 종속기업만', dr['파라미터']['goodwill_useful_life_years'] == {'S2': 8}, str(dr['파라미터']))
    rc, log, apg, outg, xg = run_plan(G, d, '카_일반기준')
    co = {r[0]: r for r in _sheet_rows(os.path.join(outg, '입력폴더', '00_연결구조.xlsx'), '회사')}
    C.true('카 회사 시트 내용연수 S2 = 8, S1 공란', co['S2'][19] == 8 and co['S1'][19] in (None, ''), f"{co['S2'][19]} {co['S1'][19]}")
    rc, log = sh([INTAKE, 'check', os.path.join(outg, '입력폴더'), apg])
    C.true('카 check 설립 S1 은 영업권 내용연수(K10) 없음', 'K10 S1' not in log, log[-400:])
    # ------------------------------------------------------------ 타 비교 전기 아니요, 다시 묻지 않음, 문구
    T = dict(A, F05='아니요')
    C.true('타 비교 전기 연결 아니요면 기준일 1개', CI.policy_draft(T)['기준일'] == ['2026-12-31'])
    C.true('타 비교 없음이면 비교 전기 질문 없음', 'F05' not in sum(map(list, _ids(CI.next_questions(dict(A, Q05='비교 없음', F05=None)))), []))
    T2 = dict(A)
    T2.pop('F05')
    dr = CI.policy_draft(T2)
    C.true('타 비교 전기 답 전에는 기본 예와 가정 문구', dr['기준일'] == ['2025-12-31', '2026-12-31'] and any('비교 전기' in g for g in dr['가정']),
           str(dr['가정']))
    C.true('타 계속 연결(정산표 있음)이면 최초 연결 질문 없음', not [x for x in sum(map(list, _ids(CI.next_questions(SC_B))), []) if x[0] == 'F'])
    fq = [q for q in CI.Q if q['id'][0] == 'F']
    txt = [q['질문'] for q in fq] + [o for q in fq for o in q['선택지']] + [q['주제'] for q in fq]
    C.true('타 최초 연결 질문 문구 금지 표현 0건', not banned(txt), str(banned(txt)))
    C.true('타 최초 연결 질문 존댓말', all(re.search(r'(요\?|까\?)', q['질문']) for q in fq))
    items = [r['요청'] for r in CI.build_items(B) + CI.build_items(X) + CI.build_items(A)]
    C.true('타 최초 연결 자료요청 문구 금지 표현 0건', not banned(items), str(banned(items)[:3]))


if __name__ == '__main__':
    sys.exit(main())
