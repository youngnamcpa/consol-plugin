# -*- coding: utf-8 -*-
"""원천 스캔 1단계: 관계사 거래처 사전(L00), 계정 범주 매핑, 착수 자료요청의 원천 자료 항목.

  가 5개 회사 합성 원천(거래처명 변형: ㈜·주식회사·(주)·괄호 뒤 (주)·법인 형태어 없음·영문명·지점 코드)
     기대: 확정 = 정답 연결회사 거래처 전부(사업자번호, 명칭, 배운 사업자번호), 비슷한 이름 외부 거래처는 후보만,
           적요에만 거래처가 있는 장부는 적요 일치 후보만(확정 없음), 자기 회사는 자기
  나 PartyDict.resolve: 새 명칭 변형, 사업자번호만 있는 거래처, 외부 거래처
  다 확인 칸(X 외부, O 맞음) -> 거래처확정.json 반영 후 다시 만들면 판정이 바뀜
  라 입력 폴더 회사 시트(회사명 = 코드)만 있을 때: 별칭 파일(명칭, 사업자번호)로 확정
  마 계정 범주: 합성 원천 계정 전부 정답 범주, 미분류 0, 사전 판정 표본, 회사별 덮어쓰기
  바 CLI party·accounts exit 0, 확인용 엑셀 확인 칸 키인 색
  사 착수 자료요청목록: 종속기업이 있으면 원천 자료(거래처 마스터, 분개장, 거래처별 잔액명세, 투자주식 명세)와 주주명부를
     신호목록 B절 문구로 넣고, 관계기업도 종속기업도 없으면 넣지 않음. 문구 금지 표현 0건
"""
import json
import os
import re
import subprocess
import sys

sys.dont_write_bytecode = True
HERE = os.path.dirname(os.path.abspath(__file__))
SCRIPTS = os.path.dirname(HERE)
sys.path.insert(0, HERE)
sys.path.insert(0, SCRIPTS)

import openpyxl  # noqa: E402

from _util import tmpdir, Check  # noqa: E402
import _ledger_synth as G  # noqa: E402
import synth_random as SR  # noqa: E402
from ledger import draft as D, accounts as A  # noqa: E402
from ledger.cmd_parse import scan  # noqa: E402
from ledger import cmd_party, cmd_accounts  # noqa: E402
from ledger.party import PartyDict  # noqa: E402

PY = sys.executable
CLI = os.path.join(SCRIPTS, 'consol_ledger.py')
SYN_FORCE = dict(one_ccy=True, features=dict(ic_bal=True, ic_loan=True, div=True, ic_inv=True, ic_ppe=True, events=True, multi=False,
                                             assoc=False, pref=False, cc=False))
BAN = [r'필수 입력', r'누락', r'FAIL', r'치명', r'결함', r'임의값', r'재요청', r'V\d{2}', r'0 이어야', r'\.xlsx', r'\.json',
       r'[a-z]+_[a-z_]+', r'[—→←⇒]', r'입니다\.?$', r'중대', r'exit', r'경로', r'(?<![A-Za-z])[QCSKV]\d{2}(?!\d)', r'[/\\][^ ]+[/\\]']
B_TEXT = {'거래처 마스터': '거래처 목록(거래처 코드, 거래처명, 사업자등록번호)을 보내 주시겠어요?',
          '분개장': '분개장 대신 계정별 원장으로 주셔도 됩니다.',
          '거래처별 잔액명세': '기말 기준 거래처별 채권·채무 잔액명세를 부탁드립니다.',
          '투자주식 명세': '출자금, 수익증권, 조합 출자도 함께 넣어 주시면 됩니다.',
          '주주명부': '기중 변동이 있었다면 변동일 기준 명부를 부탁드립니다.'}


def answers(truth):
    cos = truth['companies']
    par = next(c for c, v in cos.items() if v['구분'] == '지배')
    return {'Q06': {'지배기업': {'코드': par, '회사명': cos[par]['이름']},
                    '종속기업': [{'코드': c, '회사명': v['이름']} for c, v in cos.items() if c != par]}}


def main():
    C = Check('test_ledger_party')
    with tmpdir() as T:
        sp, _ = SR.gen(11, SYN_FORCE)
        mp, truth = G.build(sp, os.path.join(T, 'src'), seed=1)
        W = os.path.join(T, 'work')
        C.true('준비 parse 종료 코드 0', scan(mp, W)['종료코드'] == 0)
        # ------------------------------------------------ 가
        rep, err = cmd_party.make(W, answers=answers(truth))
        C.true('가 사전 만들기', rep is not None, err or '')
        data = D.jload(D.paths(W)['party'])
        ent = data['거래처']
        conf = {(e['장부회사'], e['거래처코드']): e['대상회사'] for e in ent if e['판정'] == '확정' and e['거래처코드']}
        exp = {(b, k): t for b, m in truth['ic_party'].items() for k, t in m.items()}
        C.true('가 확정 = 정답 연결회사 거래처', conf == exp, f'빠짐 {set(exp.items()) - set(conf.items())}, 더 있음 {set(conf.items()) - set(exp.items())}')
        par = next(c for c, v in truth['companies'].items() if v['구분'] == '지배')
        last = list(truth['companies'])[-1]
        en = [e for e in ent if e['장부회사'] == par and e['대상회사'] == last and 'Co., Ltd.' in e['거래처명']]
        C.true('가 영문명 거래처는 배운 사업자번호로 확정', len(en) == 1 and en[0]['판정'] == '확정' and en[0]['근거'] == '사업자번호', str(en))
        why = {e['근거'] for e in ent if e['판정'] == '확정'}
        C.true('가 확정 근거에 사업자번호와 명칭이 모두 있음', {'사업자번호', '명칭'} <= why, str(why))
        sim = {(b, k) for b, ks in truth['similar'].items() for k in ks}
        sim_e = [e for e in ent if (e['장부회사'], e['거래처코드']) in sim]
        C.true('가 비슷한 이름 외부 거래처는 확정되지 않음', sim_e and all(e['판정'] != '확정' for e in sim_e), str([(e['거래처명'], e['판정']) for e in sim_e]))
        C.true('가 비슷한 이름은 후보(확인 요청)', all(e['판정'] == '후보' and e['근거'] == '명칭 포함' for e in sim_e))
        mb = truth['memo_books']
        C.true('가 적요 장부 표시', data['적요장부'] == mb, str(data['적요장부']))
        for b in mb:
            me = [e for e in ent if e['장부회사'] == b and e.get('출처') == ['적요']]
            C.true(f'가 {b} 적요 일치는 후보만', me and all(e['판정'] == '후보' for e in me))
            C.true(f'가 {b} 적요 후보 대상 = 정답', sorted({e['대상회사'] for e in me}) == truth['memo_targets'][b],
                   f"{sorted({e['대상회사'] for e in me})} vs {truth['memo_targets'][b]}")
        pdict = PartyDict.load(D.paths(W)['party'])
        J, _ = D.load_std(W)
        for b in mb:
            res = [pdict.resolve_line(ln) for ln in J[b]]
            C.true(f'가 {b} 적요 장부 전표 줄은 확정되지 않음', all(st != '확정' for _, st in res))
            C.true(f'가 {b} 적요 장부 전표 줄에 후보가 있음', {t for t, st in res if st == '후보'} == set(truth['memo_targets'][b]))
        # 거래처 칸 장부: 내부거래 줄은 모두 정답 상대방으로 확정
        bad = 0
        for b, lines in J.items():
            if b in mb:
                continue
            for ln in lines:
                t, st = pdict.resolve_line(ln)
                want = truth['ic_party'].get(b, {}).get(ln.party_code) if ln.party_code else None
                if ln.party_code and (t if st == '확정' else None) != want:
                    bad += 1
        C.true('가 거래처 코드 장부 전표 줄 판정 = 정답', bad == 0, str(bad))
        st = {(x['장부회사'], x['대상회사']): x['판정'] for x in data['식별현황']}
        C.true('가 식별 현황: 정답 거래 상대는 확정', all(st.get((b, t)) == '확정' for (b, _k), t in exp.items()))
        # ------------------------------------------------ 나
        nm = truth['companies'][par]['이름']
        oth = [c for c in truth['companies'] if c != par][0]
        C.true('나 새 명칭 변형 확정', pdict.resolve(oth, '', f'{nm} 주식회사') == (par, '확정'))
        C.true('나 자기 회사는 자기', pdict.resolve(par, '', f'㈜{nm}') == (par, '자기'))
        C.true('나 사업자번호만 있는 거래처', pdict.resolve(oth, '', '새 거래처명', truth['companies'][par]['사업자번호']) == (par, '확정'))
        C.true('나 외부 거래처', pdict.resolve(oth, '', '서진상사') == (None, '외부'))
        C.true('나 연결회사 코드 목록', sorted(pdict.ic_codes()) == sorted(truth['companies']))
        # ------------------------------------------------ 다
        x = D.paths(W)['x_party']
        wb = openpyxl.load_workbook(x)
        ws = wb['관계사 거래처']
        head = [c.value for c in ws[1]]
        ci = {h: i + 1 for i, h in enumerate(head)}
        cand = [r for r in range(2, ws.max_row + 1) if ws.cell(r, ci['판정']).value == '후보' and ws.cell(r, ci['거래처코드']).value]
        r_x, r_o = cand[0], cand[1]
        kx = (ws.cell(r_x, ci['장부회사']).value, ws.cell(r_x, ci['거래처코드']).value)
        ko = (ws.cell(r_o, ci['장부회사']).value, ws.cell(r_o, ci['거래처코드']).value)
        ws.cell(r_x, ci['확인']).value = 'X'
        ws.cell(r_o, ci['확인']).value = 'O'
        marked = os.path.join(T, '확인_표시.xlsx')
        wb.save(marked)
        cmd_party.make(W, answers=answers(truth), confirm_from=marked)
        d2 = {(e['장부회사'], e['거래처코드']): e for e in D.jload(D.paths(W)['party'])['거래처']}
        C.true('다 X 표시 -> 외부', d2[kx]['판정'] == '외부', str(d2[kx]['판정']))
        C.true('다 O 표시 -> 확정(회계사 확정)', d2[ko]['판정'] == '확정' and d2[ko]['근거'] == '회계사 확정')
        C.true('다 확정표 2건 저장', len(D.jload(D.paths(W)['party_ok'])) == 2)
        os.remove(D.paths(W)['party_ok'])
        # ------------------------------------------------ 라
        import consol_cases
        inp = os.path.join(T, 'input')
        consol_cases.materialize(sp, inp)
        cmd_party.make(W, input_folder=inp)
        d3 = D.jload(D.paths(W)['party'])['거래처']
        C.true('라 회사명 = 코드뿐이면 확정 없음', not [e for e in d3 if e['판정'] == '확정'])
        alias = {c: {'명칭': [v['이름']], '사업자번호': [v['사업자번호']]} for c, v in truth['companies'].items()}
        rep4, _ = cmd_party.make(W, input_folder=inp, alias=alias)
        d4 = D.jload(D.paths(W)['party'])['거래처']
        conf4 = {(e['장부회사'], e['거래처코드']): e['대상회사'] for e in d4 if e['판정'] == '확정' and e['거래처코드']}
        C.true('라 별칭 파일(명칭, 사업자번호)로 확정 = 정답', conf4 == exp, str(set(conf4.items()) ^ set(exp.items()))[:200])
        # ------------------------------------------------ 마
        r5 = cmd_accounts.make(W)
        tab = D.jload(D.paths(W)['accounts'])['계정']
        C.true('마 미분류 0', r5['미분류'] == 0, str(r5['미분류목록']))
        wrong = [(a['계정명'], a['범주'], truth['acct_cat'].get(a['계정명'])) for a in tab
                 if truth['acct_cat'].get(a['계정명']) and a['범주'] != truth['acct_cat'][a['계정명']]]
        C.true('마 합성 원천 계정 범주 = 정답', not wrong, str(wrong))
        samples = {'감가상각누계액': '감가상각누계액', '이월이익잉여금': '이익잉여금', '외상매출금': '매출채권', '미지급비용': '미지급비용',
                   '미수수익': '미수수익', '단기대여금': '대여금', '유동성장기차입금': '차입금', '지급수수료': '용역비', '배당금수익': '배당금수익',
                   '미지급배당금': '미지급배당금', '중간배당금': '배당 지급', '종속기업투자주식': '투자주식', '유형자산처분이익': '유형자산처분이익',
                   '임차보증금': '보증금자산', '임대보증금': '보증금부채', '판매비와관리비': '판매관리비', '대손충당금': '대손충당금',
                   '선수수익': '선수수익', '이자수익': '이자수익', '상품매출': '매출', '매출원가': '매출원가', '상품': '재고자산',
                   '금융자산평가이익': '기타포괄손익누계액', '보통예금': '현금', '용역매출': '용역수익', '지급임차료': '임차료', '임대료수익': '임대료수익',
                   '외 상 매 입 금': '매입채무', '미지급금': '미지급금', '미수금': '미수금', '선급금': '선급금', '선수금': '선수금', '받을어음': '매출채권',
                   '자본금': '자본금', '관계사대여금': '대여금'}
        bad = {k: A.classify(k)[0] for k, v in samples.items() if A.classify(k)[0] != v}
        C.true('마 사전 판정 표본', not bad, str(bad))
        C.true('마 상대 범주(채권채무 짝)', all(A.PAIRS[k][0] == v for k, v in (('매출채권', '매입채무'), ('대여금', '차입금'), ('미수수익', '미지급비용'),
                                                                     ('이자수익', '이자비용'), ('배당금수익', '배당 지급'))))
        ovp = os.path.join(T, '덮어쓰기.json')
        with open(ovp, 'w', encoding='utf-8') as fh:
            json.dump({'*': {'판매관리비': '용역비'}, par: {'10800': '미수금'}}, fh, ensure_ascii=False)
        cmd_accounts.make(W, ovp)
        tab2 = {(a['회사'], a['계정명']): a for a in D.jload(D.paths(W)['accounts'])['계정']}
        C.true('마 공통 덮어쓰기', all(a['범주'] == '용역비' and a['근거'] == '덮어쓰기' for k, a in tab2.items() if k[1] == '판매관리비'))
        p_ar = [a for k, a in tab2.items() if k[0] == par and a['계정코드'] == '10800']
        o_ar = [a for k, a in tab2.items() if k[0] != par and a['계정코드'] == '10800']
        C.true('마 회사별 코드 덮어쓰기는 그 회사만', p_ar and all(a['범주'] == '미수금' for a in p_ar) and all(a['범주'] == '매출채권' for a in o_ar))
        # ------------------------------------------------ 바
        ap = os.path.join(T, '답변.json')
        with open(ap, 'w', encoding='utf-8') as fh:
            json.dump(answers(truth), fh, ensure_ascii=False)
        env = dict(os.environ, PYTHONDONTWRITEBYTECODE='1')
        p = subprocess.run([PY, CLI, 'party', W, '--answers', ap], capture_output=True, text=True, encoding='utf-8', errors='replace', env=env)
        C.true('바 CLI party exit 0', p.returncode == 0, (p.stderr or p.stdout)[-300:])
        p2 = subprocess.run([PY, CLI, 'accounts', W], capture_output=True, text=True, encoding='utf-8', errors='replace', env=env)
        C.true('바 CLI accounts exit 0', p2.returncode == 0, (p2.stderr or p2.stdout)[-300:])
        p3 = subprocess.run([PY, CLI, 'party', os.path.join(T, '빈작업')], capture_output=True, text=True, encoding='utf-8', errors='replace', env=env)
        C.true('바 연결회사 목록이 없으면 정중히 여쭘(exit 2)', p3.returncode == 2 and '알려 주시겠어요' in p3.stdout)
        wb = openpyxl.load_workbook(D.paths(W)['x_party'])
        ws = wb['관계사 거래처']
        hc = [c.value for c in ws[1]]
        kc = hc.index('확인') + 1
        C.true('바 확인 칸 키인 노랑', ws.max_row < 2 or ws.cell(2, kc).fill.fgColor.rgb == 'FFFFF2CC')
        C.true('바 시트 순서', wb.sheetnames[:2] == ['관계사 거래처', '연결회사별 식별'])
        vals = ' '.join(str(c.value) for s in wb.worksheets for row in s.iter_rows() for c in row if isinstance(c.value, str))
        C.true('바 사업자번호 원문 숫자 10자리 노출 없음', not re.search(r'\d{3}-\d{2}-\d{5}', vals))
        # ------------------------------------------------ 사
        import consol_intake as CI
        sc = {'Q01': '이번이 최초 연결', 'Q02': 'K-IFRS', 'Q03': '연간', 'Q04': '2026-12-31', 'Q05': '전기 1개',
              'Q06': {'표시통화': 'KRW', '지배기업': {'코드': 'P', '기능통화': 'KRW', '법인세율': 0.22, '회계연도 시작월': 1},
                      '종속기업': [{'코드': 'S1', '지분율': 0.8, '취득일': '2025-01-01', '기능통화': 'KRW', '법인세율': 0.22}]},
              'Q07': '없음', 'Q11': ['없음'], 'Q12': ['없음'], 'Q15': '작성', 'C03': ['채권채무'], 'C04': ['배당'], 'C15': '없음'}
        rows = CI.build_items(sc)
        src = [r for r in rows if r['분류'] == '원천 자료']
        C.true('사 원천 자료 4종(회사별 3종 x 2사 + 투자주식 명세 지배기업)', len(src) == 7 and
               sorted({r['대상'] for r in src if r['코드'] == 'W4'}) == ['P'], str([(r['코드'], r['대상']) for r in src]))
        texts = [r['요청'] for r in rows]
        C.true('사 신호목록 B절 문구', all(any(v in t for t in texts) for v in B_TEXT.values()), str([k for k, v in B_TEXT.items() if not any(v in t for t in texts)]))
        hits = [(t, b) for t in [r['요청'] for r in src] + [r['사유'] for r in src] for b in BAN if re.search(b, t)]
        C.true('사 원천 자료 문구 금지 표현 0건', not hits, str(hits[:3]))
        sc2 = json.loads(json.dumps(sc))
        sc2['Q06']['종속기업'] = []
        C.true('사 종속·관계기업 없으면 원천 자료 없음', not [r for r in CI.build_items(sc2) if r['분류'] == '원천 자료'])
        sc3 = json.loads(json.dumps(sc))
        sc3['C15'] = '있음'
        C.true('사 간접 보유면 투자주식 명세를 종속기업에도', sorted(r['대상'] for r in CI.build_items(sc3) if r['코드'] == 'W4') == ['P', 'S1'])
        md = CI.questions_md()
        C.true('사 착수질문.md 원천 자료 절', '## 원천 자료 요청' in md and all(v in md for v in B_TEXT.values()))
        ref = open(os.path.join(SCRIPTS, '..', 'references', '착수질문.md'), encoding='utf-8').read()
        C.true('사 착수질문.md = questions --md 출력', ref.strip() == md.strip())
    return C.done()


if __name__ == '__main__':
    sys.exit(main())
