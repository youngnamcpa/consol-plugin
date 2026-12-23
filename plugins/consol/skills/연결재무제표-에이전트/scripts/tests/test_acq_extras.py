# -*- coding: utf-8 -*-
"""취득 회계 보강(U15, consol_acq): 이전대가 구성, 자본화 취득관련원가, 조건부대가, 측정기간 조정, 취득 전 결의 배당.
정답은 아래 손계산 식(엔진 import 없음).

자료(국내, 세율 0, 마감전, 원). P 가 2025-01-01 S 80% 취득. S 취득일 자본 자본금 1,000,000, 이익잉여금 500,000(순자산 1,500,000).
  이전대가 1,400,000 = 현금 1,300,000 + 조건부대가 취득일 공정가치 100,000. 지배기업 장부 투자주식 1,450,000(취득관련원가 50,000 자본화),
  지배기업 장부 조건부대가부채 100,000(재측정 안 함). S 순이익 2025 300,000, 2026 100,000

손계산
  가 K-IFRS, 조건부대가 부채, 2025 기말 공정가치 130,000, 2026 120,000
     영업권 = 1,400,000 - 0.8 x 1,500,000 = 200,000(제1103호 문단 39). 취득관련원가 50,000 비용(문단 53)
     2025 조건부대가 평가손실 30,000(문단 58(2)(가)), 연결 부채 130,000, 연결순이익 = 300,000 - 50,000 - 30,000 = 220,000
     비지배순이익 60,000, 지배 귀속 160,000, 비지배지분 360,000
     현금흐름: 영업 = 220,000 + 30,000(평가손실 가산) = 250,000, 투자 = -1,350,000 + 50,000 + 취득 현금 1,500,000 = 200,000
     2026 평가이익 10,000(누적 차이 30,000 에서 20,000 으로), 연결 부채 120,000, 연결순이익 110,000, 개시 이익잉여금 차감 30,000
     2026 단독(이월) 실행 = 2개년
  나 K-IFRS, 조건부대가 자본 분류: 재측정 없음, 연결순이익 = 300,000 - 50,000 = 250,000, 영업권 200,000
  다 일반기업회계기준, 조건부대가 부채: 같은 금액, 제12장 문단 12.38 분류 REVIEW
  라 측정기간 조정(취득일 2025-07-01, 확정일 2026-03-31, 토지 잠정 100,000, 확정 200,000, 세율 0)
     잠정 영업권 = 1,400,000 - 0.8 x 1,600,000 = 120,000, 확정 영업권 = 1,400,000 - 0.8 x 1,700,000 = 40,000(문단 45, 49)
     2025 기준일(확정일 전) 비교표시는 확정 금액으로 재작성: 영업권 40,000, 비지배지분(취득일) 340,000
  마 전기 이월이 잠정 금액(라 의 2025 를 측정기간조정 시트 없이 잠정 PPA 로 실행), 2026 단독: 개시 재작성 영업권 -80,000,
     토지 +100,000, 비지배지분 -20,000. 기말 영업권 40,000
  바 취득 전 결의 배당 100,000(이전 소유주 몫, 2025 지급): 영업권 = 1,400,000 - 0.8 x (1,500,000 - 100,000) = 280,000
     취득일 비지배지분 = 0.2 x 1,500,000 + 0.8 x 100,000 = 380,000, 기말 = 380,000 + 60,000 - 100,000 = 340,000
  사 입력 결함 V01: 구성 합계 != 회사 시트 취득대가, 확정일이 취득일부터 1년 밖, 취득전 배당 행인데 취득대가 시트 행 없음
"""
import json
import os
import sys

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from _util import tmpdir, fails, Check  # noqa: E402
from _spec import co, run_spec, key, GAAP_KEY  # noqa: E402

KG = '일반기업회계기준'
CCL = '조건부대가부채'


def spec(gaap=None, cls='부채', fvs=(130_000, 120_000), two=False, acq='2025-01-01', cf=True, cc=True, ac=50_000, ppa=None, mpa=None,
         d0=0, parts_total=None, s_ni=(300_000, 100_000)):
    st = {'연결실체명': 'P 연결', '지배기업 회사코드': 'P', '기준일1': '2025-12-31', '잔액 기준(마감전/마감후)': '마감전', '이익잉여금 계정': '이익잉여금'}
    if gaap:
        st[GAAP_KEY] = gaap
    if two:
        st['기준일2'] = '2026-12-31'
    col = (lambda a, b: [a, b]) if two else (lambda a, b: [a])
    ccv = 100_000 if cc else 0
    cash_paid = 1_300_000 if cc else 1_400_000
    p_cash = 2_000_000 - cash_paid - ac
    ni1, ni2 = s_ni
    s_cash1 = 1_500_000 + ni1 - d0
    bal = [['P', '현금', '현금및현금성자산', '자산'] + col(p_cash, p_cash),
           ['P', '종속기업투자', '종속기업투자', '자산'] + col(1_400_000 + ac, 1_400_000 + ac),
           ['P', '자본금', '자본금', '자본-기타'] + col(2_000_000, 2_000_000),
           ['S', '현금', '현금및현금성자산', '자산'] + col(s_cash1, s_cash1 + ni2),
           ['S', '자본금', '자본금', '자본-기타'] + col(1_000_000, 1_000_000),
           ['S', '이익잉여금', '이익잉여금', '자본-이익잉여금'] + col(500_000 - d0, 500_000 - d0 + ni1),
           ['S', '매출', '매출액', '수익'] + col(ni1, ni2)]
    if cc:
        bal.append(['P', CCL if cls == '부채' else '조건부대가(자본)', '기타부채' if cls == '부채' else '자본금',
                    '부채' if cls == '부채' else '자본-기타'] + col(ccv, ccv))
    disc = [['현금및현금성자산', '유동자산', 1, ''], ['토지', '비유동자산', 2, ''], ['종속기업투자', '비유동자산', 3, ''], ['기타부채', '부채', 4, ''],
            ['자본금', '자본금', 5, ''], ['이익잉여금', '이익잉여금', 6, ''], ['매출액', '매출액', 7, ''], ['판매비와관리비', '판매비와관리비', 8, ''],
            ['기타비용', '기타비용', 9, '']]
    c_s = co('S', '종속', share=0.8, inv='종속기업투자', acq=acq, cost=parts_total or 1_400_000)
    sp = {'설정': st, '회사': [co('P', '지배'), c_s],
          '취득시 자본': [['S', '자본금', 1_000_000, ''], ['S', '이익잉여금', 500_000, '']], '공시계정': disc, '잔액': bal}
    rows = [['S', '현금', cash_paid, None, None, None, '']]
    if cc:
        rows.append(['S', '조건부대가', ccv, cls, CCL if cls == '부채' else '조건부대가(자본)', None, ''])
    if ac:
        rows.append(['S', '취득관련원가', ac, None, None, None, '자본화분'])
    if d0:
        rows.append(['S', '취득전배당', d0, None, None, None, '취득일 전 결의'])
        sp['배당'] = [[1, 'S', '외부', d0, 0, '', '취득 전 결의 배당', '취득전']]
    sp['취득대가'] = rows
    if cc and cls == '부채':
        sp['조건부대가'] = [['S', i + 1, v, ccv, ''] for i, v in enumerate(fvs[:2 if two else 1])]
    if ppa:
        sp['PPA'] = ppa
        bal.append(['S', '토지', '토지', '자산'] + col(0, 0))
    if mpa:
        sp['측정기간조정'] = mpa
    if cf:
        f = [['P', 1, '기초현금', '', '기초현금', 2_000_000, '', ''],
             ['P', 1, '투자', '투자', '종속기업투자의 취득', -(cash_paid + ac), '종속취득대가', 'S'],
             ['S', 1, '기초현금', '', '기초현금', 1_500_000, '', ''],
             ['S', 1, '영업', '당기순이익', '당기순이익', ni1, '당기순이익', '']]
        if d0:
            f.append(['S', 1, '재무', '배당', '배당금의 지급', -d0, '', ''])
        if two:
            f += [['P', 2, '기초현금', '', '기초현금', p_cash, '', ''],
                  ['S', 2, '기초현금', '', '기초현금', s_cash1, '', ''],
                  ['S', 2, '영업', '당기순이익', '당기순이익', ni2, '당기순이익', '']]
        sp['CF'] = f
    return sp


def ppa_rows(fvd):
    return [['S', '토지', '토지', fvd, '비상각', None, None, None, 0]]


def main():
    ck = Check('취득 회계 보강')
    import consol_cases
    from _util import run_engine
    with tmpdir() as td:
        w = lambda n: os.path.join(td, n)
        # 가 K-IFRS 부채 분류 2개년
        consol_cases.materialize(spec(two=True), w('ga_in'))
        R, rows, code = run_engine(w('ga_in'), w('ga'))
        ck.true('가 verify exit 0', code == 0, str(fails(rows)[:3]))
        ck.eq('가 영업권 200,000', key(R, 'BS.영업권@1'), 200_000)
        ck.eq('가 취득관련원가 비용 50,000', key(R, 'ENTRY.취득관련원가.취득관련원가@1'), 50_000)
        ck.eq('가 조건부대가 평가손실 30,000', key(R, 'ENTRY.조건부대가.조건부대가평가손익@1'), 30_000)
        ck.eq('가 연결 조건부대가부채 130,000', -(R['periods'][0]['cons'].get(CCL, 0)), 130_000)
        ck.eq('가 연결순이익 220,000', key(R, 'PL.연결순이익@1'), 220_000)
        ck.eq('가 비지배순이익 60,000', key(R, 'PL.비지배귀속@1'), 60_000)
        ck.eq('가 비지배지분 360,000', key(R, 'BS.비지배지분@1'), 360_000)
        ck.eq('가 투자주식 상계 후 0', R['periods'][0]['cons'].get('종속기업투자', 0), 0)
        ck.eq('가 영업활동 250,000', key(R, 'CF.영업@1'), 250_000)
        ck.eq('가 투자활동 200,000', key(R, 'CF.투자@1'), 200_000)
        ck.true('가 V05 확장 PASS', any(r['code'] == 'V05' and '취득관련원가' in r['name'] and r['result'] == 'PASS' for r in rows))
        ck.true('가 V43 PASS', any(r['code'] == 'V43' and r['result'] == 'PASS' for r in rows))
        ck.eq('가 2026 조건부대가 평가이익 10,000', key(R, 'ENTRY.조건부대가:당기.조건부대가평가손익@2'), -10_000)
        ck.eq('가 2026 개시 이익잉여금 30,000 차감', key(R, 'ENTRY.조건부대가:개시.이익잉여금@2'), 30_000)
        ck.eq('가 2026 연결 부채 120,000', -(R['periods'][1]['cons'].get(CCL, 0)), 120_000)
        ck.eq('가 2026 연결순이익 110,000', key(R, 'PL.연결순이익@2'), 110_000)
        cj = os.path.join(w('ga'), '연결이월_2025-12-31.json')
        sp = spec(two=True, cf=False)
        sp['설정'] = dict(sp['설정'], 기준일1='2026-12-31')
        sp['설정'].pop('기준일2')
        sp['잔액'] = [r[:4] + [r[5]] for r in sp['잔액']]
        sp['조건부대가'] = [['S', 1, 120_000, 100_000, '']]
        sp['연결이월'] = [json.load(open(cj, encoding='utf-8'))] if os.path.exists(cj) else []
        R1, rows1, code1 = run_spec(sp, w('ga1'))
        ck.true('가 이월 단독 verify exit 0', code1 == 0, str(fails(rows1)[:3]) if rows1 else str(code1))
        ck.eq('가 이월 단독 연결순이익 = 2개년', key(R1, 'PL.연결순이익@1'), 110_000)
        ck.eq('가 이월 단독 개시 이익잉여금 = 2개년', key(R1, 'ENTRY.조건부대가:개시.이익잉여금@1'), 30_000)
        # 나 자본 분류
        R, rows, code = run_spec(spec(cls='자본', cf=False), w('na'))
        ck.true('나 verify exit 0', code == 0, str(fails(rows)[:3]) if rows else str(code))
        ck.eq('나 영업권 200,000', key(R, 'BS.영업권@1'), 200_000)
        ck.eq('나 연결순이익 250,000', key(R, 'PL.연결순이익@1'), 250_000)
        ck.true('나 V43 재측정 손익 0 PASS', bool(rows) and any(r['code'] == 'V43' and r['result'] == 'PASS' for r in rows))
        # 다 일반기업회계기준
        R, rows, code = run_spec(spec(gaap=KG, cf=False), w('da'))
        ck.true('다 verify exit 0', code == 0, str(fails(rows)[:3]) if rows else str(code))
        ck.eq('다 연결순이익 220,000', key(R, 'PL.연결순이익@1'), 220_000)
        ck.true('다 12.38 분류 REVIEW', bool(rows) and any(r['result'] == 'REVIEW' and '12.38' in r['name'] for r in rows))
        # 라 측정기간 조정(2개년, 첫 기준일은 확정일 전)
        mp = [['S', '토지', 100_000, '2026-03-31', '']]
        sp = spec(two=True, acq='2025-07-01', cc=False, ac=0, cf=False, ppa=ppa_rows(200_000), mpa=mp)
        R, rows, code = run_spec(sp, w('ra'))
        ck.true('라 verify exit 0', code == 0, str(fails(rows)[:3]) if rows else str(code))
        ck.eq('라 2025 영업권(확정 금액 재작성) 40,000', key(R, 'BS.영업권@1'), 40_000)
        ck.eq('라 2026 영업권 40,000', key(R, 'BS.영업권@2'), 40_000)
        mi = R['periods'][0]['info']['S'].get('mpa') if R else {}
        ck.eq('라 잠정 영업권 120,000', (mi or {}).get('gw_prov'), 120_000)
        ck.eq('라 확정 비지배지분(취득일) 340,000', (mi or {}).get('nci_final'), 340_000)
        ck.true('라 V42 PASS', bool(rows) and any(r['code'] == 'V42' and r['result'] == 'PASS' for r in rows))
        ck.true('라 비교표시 재작성 INFO', bool(rows) and any(r['code'] == 'V42' and r['result'] == 'INFO' and '재작성' in r['name'] for r in rows))
        # 마 전기 이월이 잠정 금액
        sp0 = spec(acq='2025-07-01', cc=False, ac=0, cf=False, ppa=ppa_rows(100_000))
        consol_cases.materialize(sp0, w('ma_in'))
        run_engine(w('ma_in'), w('ma0'))
        cj = os.path.join(w('ma0'), '연결이월_2025-12-31.json')
        sp = spec(two=True, acq='2025-07-01', cc=False, ac=0, cf=False, ppa=ppa_rows(200_000), mpa=mp)
        sp['설정'] = dict(sp['설정'], 기준일1='2026-12-31')
        sp['설정'].pop('기준일2')
        sp['잔액'] = [r[:4] + [r[5]] for r in sp['잔액']]
        sp['연결이월'] = [json.load(open(cj, encoding='utf-8'))] if os.path.exists(cj) else []
        R, rows, code = run_spec(sp, w('ma'))
        ck.true('마 verify exit 0', code == 0, str(fails(rows)[:3]) if rows else str(code))
        ck.eq('마 개시 재작성 영업권 -80,000', key(R, 'ENTRY.측정기간조정:개시.영업권@1'), -80_000)
        ck.eq('마 개시 재작성 토지 100,000', key(R, 'ENTRY.측정기간조정:개시.토지@1'), 100_000)
        ck.eq('마 개시 재작성 비지배지분 -20,000', key(R, 'ENTRY.측정기간조정:개시.비지배지분@1'), -20_000)
        ck.eq('마 기말 영업권 40,000', key(R, 'BS.영업권@1'), 40_000)
        # 비지배지분 = 0.2 x (1,500,000 + 300,000 + 100,000 + 200,000) = 420,000
        ck.eq('마 기말 비지배지분 420,000', key(R, 'BS.비지배지분@1'), 420_000)
        # 바 취득 전 결의 배당
        R, rows, code = run_spec(spec(cc=False, ac=0, d0=100_000), w('ba'))
        ck.true('바 verify exit 0', code == 0, str(fails(rows)[:3]) if rows else str(code))
        ck.eq('바 영업권 280,000', key(R, 'BS.영업권@1'), 280_000)
        ck.eq('바 취득일 비지배지분 380,000', key(R, 'NCI.취득@1'), 380_000)
        ck.eq('바 기말 비지배지분 340,000', key(R, 'BS.비지배지분@1'), 340_000)
        # 사 입력 결함
        sp1 = spec(cf=False, parts_total=1_500_000)
        sp2 = spec(two=True, acq='2025-01-01', cc=False, ac=0, cf=False, ppa=ppa_rows(200_000), mpa=[['S', '토지', 100_000, '2026-03-31', '']])
        sp3 = spec(cc=False, ac=0, cf=False)
        sp3['배당'] = [[1, 'S', '외부', 10_000, 0, '', '', '취득전']]
        for lab, sp in (('구성 합계 불일치', sp1), ('확정일 1년 밖', sp2), ('취득전 배당 행만', sp3)):
            R, rows, code = run_spec(sp, w('sa' + str(abs(hash(lab)) % 997)))
            ck.true(f'사 {lab} V01', code == 1 and bool(rows) and any(r['code'] == 'V01' and r['result'] == 'FAIL' for r in rows), str(code))
    return ck.done()


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    sys.exit(main())
