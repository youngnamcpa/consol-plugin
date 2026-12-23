# -*- coding: utf-8 -*-
"""종속기업 우선주와 보통주 외 비지배 요소(U19, consol_pref). 정답은 아래 손계산 식(엔진 import 없음).

자료(국내, 세율 0, 마감전, 금액 원). P 가 2025-01-01 S 보통주 80% 를 1,400,000 에 취득(장부 = 공정가치).
  S 취득일 자본: 보통주자본금 1,000,000, 우선주자본금 1,000,000(배당률 5%), 이익잉여금 500,000. 순자산 NA0 = 2,500,000
  S 2025 당기순이익 300,000. 우선주는 외부 보유(연결실체 보유 0), 보통주 비지배 n_c = 0.2, 우선주 비지배 n_p = 1
  일반기업회계기준 제4장 문단 실4.15 ⑷ 사례 수치(20X3 순이익 300,000, 보통주 배당 4%, 과거 미달 우선주 배당 50,000)

손계산 (일반기업회계기준, 분모 = 순자산 - 우선주주지분)
  취득일 우선주주지분 Q0 = 1,000,000. 비지배지분 = 0.2 x 1,500,000 + 1,000,000 = 1,300,000, 영업권 = 1,400,000 - 0.8 x 1,500,000 = 200,000
  가 비누적·비참가, 우선주 결의 50,000: NIp = 50,000, 비지배순이익 = 0.2 x 250,000 + 50,000 = 100,000, 비지배지분 1,400,000
  나 누적·비참가, 과거 미달 50,000: NIp = 50,000 + 50,000 = 100,000, 비지배순이익 = 0.2 x 200,000 + 100,000 = 140,000, 기말 1,440,000
     (사례: 우선주주지분 1,100,000, 보통주주지분 1,700,000 이므로 비지배 = 0.2 x 1,700,000 + 1,100,000 = 1,440,000)
  다 누적·참가(자본금 비율 0.5), 과거 미달 50,000, 보통주 결의 40,000: NIp = 100,000 + (300,000 - 100,000 - 40,000) x 0.5 = 180,000
     비지배순이익 = 0.2 x 120,000 + 180,000 = 204,000, 기말 1,504,000
  라 비누적·참가, 우선주 결의 50,000, 보통주 결의 40,000: NIp = 50,000 + 210,000 x 0.5 = 155,000, 비지배순이익 = 0.2 x 145,000 + 155,000 = 184,000
  마 누적·비참가, 지배기업이 우선주 40% 를 500,000 에 취득, 우선주 배당 지급 50,000(지배 수취 20,000):
     n_p = 0.6, 비지배지분(취득) = 0.2 x 1,500,000 + 0.6 x 1,000,000 = 900,000, 우선주 지배 몫 Ep = 400,000
     실4.13 ⑵ 취득원가 - Ep = 100,000 연결이익잉여금 차감, 영업권 = 200,000
     NIp = 50,000, 비지배순이익 = 0.2 x 250,000 + 0.6 x 50,000 = 80,000, 비지배 배당 = 30,000
     기말 Q = 1,000,000 + 50,000 - 50,000 = 1,000,000, 비지배지분 = 0.2 x (2,750,000 - 1,000,000) + 0.6 x 1,000,000 = 950,000
  K-IFRS(바): 나 와 같은 우선주(누적·비참가, 과거 미달 없음), 취득일 공정가치 1,200,000(제1103호 문단 19 후단), 분모 gross
     비지배지분(취득) = 0.2 x 2,500,000 + 1,200,000 = 1,700,000, 영업권 = 1,400,000 + 1,700,000 - 2,500,000 = 600,000
     NIp = 50,000(제1110호 문단 B95), 비지배순이익 = 0.2 x 250,000 + 50,000 = 100,000, 기말 1,800,000
  K-IFRS(사): 마 와 같은 지배기업 우선주 취득, 공정가치(비지배 보유분) 700,000: 비지배지분(취득) = 500,000 + 700,000 = 1,200,000
     영업권 = 1,400,000 + 500,000 + 1,200,000 - 2,500,000 = 600,000(우선주 대가도 이전대가)
  아 잔여재산 참가 우선주(분배 비율 0.5, 비누적·비참가, 결의 없음): Q0 = 0.5 x 2,500,000 = 1,250,000
     비지배지분(취득) = 0.2 x 1,250,000 + 1,250,000 = 1,500,000, 영업권 = 1,400,000 - 0.8 x 1,250,000 = 400,000
     NIp = 0, 비지배순이익 = 0.2 x 300,000 = 60,000
  자 2개년(2025 나 조건, 2026 순이익 100,000, 과거 미달 없음): NIp 2026 = 50,000, 비지배순이익 = 0.2 x 50,000 + 50,000 = 60,000,
     기말 1,500,000. 2개년 실행 = 2026 단독(이월) 실행
  차 금융부채 분류(상환우선주, 종속 장부 부채): 우선주 배분 제외, 비지배 = 0.2 x 순자산
  카 입력 결함 V01: 금융부채 Y 인데 종속 장부 자본 계정, 해외 종속기업, 우선주 행 2개, 기타 요소 측정액 공란
  타 이월 없는 재구성(2024-01-01 취득, 2025 단독): 기초 우선주 몫 = 1,000,000 + 50,000(누적 약정) REVIEW
  파 관계기업 누적적 우선주(K-IFRS 제1028호 문단 37): 30% 를 300,000 에 취득, 순자산 1,000,000(타인 보유 우선주 자본금 100,000, 10% 누적),
     순이익 50,000. 투자차액 = 300,000 - 0.3 x 900,000 = 30,000, 지분법손익 = 0.3 x (50,000 - 10,000) = 12,000, 투자주식 312,000
"""
import os
import sys

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from _util import tmpdir, fails, Check  # noqa: E402
from _spec import co, run_spec, key, GAAP_KEY  # noqa: E402

KG = '일반기업회계기준'


def spec(pref_row, per_rows=None, gaap=KG, ni=300_000, pref_inv=0, div=None, two=False, acq='2025-01-01', ccy='KRW', extra_pref=None,
         re0=500_000):
    st = {'연결실체명': 'P 연결', '지배기업 회사코드': 'P', '기준일1': '2025-12-31', '잔액 기준(마감전/마감후)': '마감전', '이익잉여금 계정': '이익잉여금'}
    if gaap:
        st[GAAP_KEY] = gaap
    if two:
        st['기준일2'] = '2026-12-31'
    paid = sum(d[3] for d in (div or []) if d[0] == 1)
    paid_p = sum(d[4] for d in (div or []) if d[0] == 1)
    col = (lambda a, b: [a, b]) if two else (lambda a, b: [a])
    s_re1 = re0 - paid
    s_cash1 = 2_000_000 + re0 + ni - paid
    bal = [['P', '현금', '현금및현금성자산', '자산'] + col(1_000_000 + paid_p, 1_000_000 + paid_p),
           ['P', '종속기업투자', '종속기업투자', '자산'] + col(1_400_000, 1_400_000),
           ['P', '자본금', '자본금', '자본-기타'] + col(2_400_000 + pref_inv, 2_400_000 + pref_inv),
           ['P', '이익잉여금', '이익잉여금', '자본-이익잉여금'] + col(0, paid_p),
           ['P', '배당금수익', '기타수익', '수익'] + col(paid_p, 0),
           ['S', '현금', '현금및현금성자산', '자산'] + col(s_cash1, s_cash1 + 100_000),
           ['S', '보통주자본금', '자본금', '자본-기타'] + col(1_000_000, 1_000_000),
           ['S', '우선주자본금', '자본금', '자본-기타'] + col(1_000_000, 1_000_000),
           ['S', '이익잉여금', '이익잉여금', '자본-이익잉여금'] + col(s_re1, s_re1 + ni),
           ['S', '매출', '매출액', '수익'] + col(ni, 100_000)]
    if pref_inv:
        bal.append(['P', '종속기업우선주', '종속기업투자', '자산'] + col(pref_inv, pref_inv))
    disc = [['현금및현금성자산', '유동자산', 1, ''], ['종속기업투자', '비유동자산', 2, ''], ['자본금', '자본금', 3, ''],
            ['이익잉여금', '이익잉여금', 4, ''], ['매출액', '매출액', 5, ''], ['기타수익', '기타수익', 6, '']]
    c_s = co('S', '종속', share=0.8, inv='종속기업투자', acq=acq, cost=1_400_000, gw_life=None)
    c_s[3] = ccy
    sp = {'설정': st, '회사': [co('P', '지배'), c_s],
          '취득시 자본': [['S', '보통주자본금', 1_000_000, ''], ['S', '우선주자본금', 1_000_000, ''], ['S', '이익잉여금', re0, '']],
          '공시계정': disc, '잔액': bal, '우선주': [pref_row] + (extra_pref or []), '우선주기간': per_rows or []}
    if div:
        sp['배당'] = [list(d) for d in div]
    if ccy != 'KRW':
        sp['환율'] = [[ccy, 1, 1.0, 1.0, None]]
    return sp


def prow(cum, part, rate=0.05, par=1_000_000, common=1_000_000, resid='N', h=0, acct=None, cost=None, meas=None, liab='N', cap=None,
         ratio=None, arrears0=None):
    return ['S', '우선주', '우선주', '누적' if cum else '비누적', '참가' if part else '비참가', ratio, resid, rate, par, None, common, arrears0,
            h, acct, cost, meas, liab, cap, '']


def nci(R, k=1):
    return key(R, f'BS.비지배지분@{k}')


def main():
    ck = Check('우선주와 비지배 배분')
    with tmpdir() as td:
        w = lambda n: os.path.join(td, n)
        # 가 비누적·비참가
        R, rows, code = run_spec(spec(prow(False, False), [['S', 1, 50_000, 0, 0, None, '']]), w('ga'))
        ck.true('가 verify exit 0', code == 0, str(fails(rows)[:3]) if rows else str(code))
        ck.eq('가 영업권 200,000', key(R, 'BS.영업권@1'), 200_000)
        ck.eq('가 비지배순이익 100,000', key(R, 'PL.비지배귀속@1'), 100_000)
        ck.eq('가 비지배지분 1,400,000', nci(R), 1_400_000)
        # 나 누적·비참가, 과거 미달 50,000
        R, rows, code = run_spec(spec(prow(True, False), [['S', 1, 0, 0, 50_000, None, '']]), w('na'))
        ck.true('나 verify exit 0', code == 0, str(fails(rows)[:3]) if rows else str(code))
        ck.eq('나 비지배순이익 140,000', key(R, 'PL.비지배귀속@1'), 140_000)
        ck.eq('나 비지배지분 1,440,000(보통주주지분 1,700,000, 우선주주지분 1,100,000)', nci(R), 1_440_000)
        ck.eq('나 지배귀속 = 300,000 - 140,000', key(R, 'PL.지배귀속@1'), 160_000)
        pr = (R['periods'][0]['info']['S'].get('pref') or {}) if R else {}
        ck.eq('나 우선주 몫 기말 1,100,000', pr.get('q_close'), 1_100_000)
        ck.true('나 V41 PASS 존재', bool(rows) and any(r['code'] == 'V41' and r['result'] == 'PASS' for r in rows))
        # 다 누적·참가
        R, rows, code = run_spec(spec(prow(True, True), [['S', 1, 0, 40_000, 50_000, None, '']]), w('da'))
        ck.true('다 verify exit 0', code == 0, str(fails(rows)[:3]) if rows else str(code))
        ck.eq('다 비지배순이익 204,000(NIp 180,000)', key(R, 'PL.비지배귀속@1'), 204_000)
        ck.eq('다 비지배지분 1,504,000', nci(R), 1_504_000)
        # 라 비누적·참가
        R, rows, code = run_spec(spec(prow(False, True), [['S', 1, 50_000, 40_000, 0, None, '']]), w('ra'))
        ck.true('라 verify exit 0', code == 0, str(fails(rows)[:3]) if rows else str(code))
        ck.eq('라 비지배순이익 184,000(NIp 155,000)', key(R, 'PL.비지배귀속@1'), 184_000)
        # 마 지배기업 우선주 40% 보유, 우선주 배당 지급
        div = [(1, 'S', '외부', 50_000, 20_000, '배당금수익', '우선주 배당', '우선주')]
        R, rows, code = run_spec(spec(prow(True, False, h=0.4, acct='종속기업우선주', cost=500_000), pref_inv=500_000, div=div), w('ma'))
        ck.true('마 verify exit 0', code == 0, str(fails(rows)[:3]) if rows else str(code))
        ck.eq('마 영업권 200,000', key(R, 'BS.영업권@1'), 200_000)
        ck.eq('마 이익잉여금 = 취득일 500,000 제거 + 실4.13 차감 100,000', key(R, 'ENTRY.투자자본상계.이익잉여금@1'), 600_000)
        ck.eq('마 비지배순이익 80,000', key(R, 'PL.비지배귀속@1'), 80_000)
        ck.eq('마 비지배지분 950,000', nci(R), 950_000)
        ck.eq('마 우선주 투자 상계 후 0', (R['periods'][0]['cons'].get('종속기업우선주', 0) if R else None), 0)
        # 마-2 Ep > Cp: 취득원가 300,000 이면 연결자본잉여금 100,000
        R, rows, code = run_spec(spec(prow(True, False, h=0.4, acct='종속기업우선주', cost=300_000), pref_inv=300_000), w('ma2'))
        ck.true('마2 verify exit 0', code == 0, str(fails(rows)[:3]) if rows else str(code))
        ck.eq('마2 연결자본잉여금(우선주) 100,000', -(R['periods'][0]['cons'].get('연결자본잉여금(우선주)', 0) if R else 0), 100_000)
        ck.eq('마2 영업권 200,000', key(R, 'BS.영업권@1'), 200_000)
        # 바 K-IFRS 공정가치 측정
        R, rows, code = run_spec(spec(prow(True, False, meas=1_200_000), gaap=None), w('ba'))
        ck.true('바 verify exit 0', code == 0, str(fails(rows)[:3]) if rows else str(code))
        ck.eq('바 영업권 600,000', key(R, 'BS.영업권@1'), 600_000)
        ck.eq('바 비지배순이익 100,000', key(R, 'PL.비지배귀속@1'), 100_000)
        ck.eq('바 비지배지분 1,800,000', nci(R), 1_800_000)
        # 사 K-IFRS 지배기업 우선주 취득
        R, rows, code = run_spec(spec(prow(True, False, h=0.4, acct='종속기업우선주', cost=500_000, meas=700_000), gaap=None, pref_inv=500_000),
                                 w('sa'))
        ck.true('사 verify exit 0', code == 0, str(fails(rows)[:3]) if rows else str(code))
        ck.eq('사 영업권 600,000(우선주 대가 포함)', key(R, 'BS.영업권@1'), 600_000)
        ck.eq('사 취득일 비지배지분 1,200,000', key(R, 'ENTRY.투자자본상계.비지배지분@1'), -1_200_000)
        # 아 잔여재산 참가
        R, rows, code = run_spec(spec(prow(False, False, resid='Y', ratio=0.5), [['S', 1, 0, 0, 0, None, '']]), w('a'))
        ck.true('아 verify exit 0', code == 0, str(fails(rows)[:3]) if rows else str(code))
        ck.eq('아 영업권 400,000', key(R, 'BS.영업권@1'), 400_000)
        ck.eq('아 비지배순이익 60,000', key(R, 'PL.비지배귀속@1'), 60_000)
        ck.eq('아 비지배지분 1,560,000', nci(R), 1_560_000)
        # 자 2개년과 이월 단독
        import consol_cases
        from _util import run_engine
        consol_cases.materialize(spec(prow(True, False), [['S', 1, 0, 0, 50_000, None, '']], two=True), w('ja_in'))
        R2, rows2, code2 = run_engine(w('ja_in'), w('ja'))
        ck.true('자 2개년 verify exit 0', code2 == 0, str(fails(rows2)[:3]) if rows2 else str(code2))
        ck.eq('자 2026 비지배순이익 60,000', key(R2, 'PL.비지배귀속@2'), 60_000)
        ck.eq('자 2026 비지배지분 1,500,000', nci(R2, 2), 1_500_000)
        carry = os.path.join(w('ja'), '연결이월_2025-12-31.json')
        if os.path.exists(carry):
            import json
            sp = spec(prow(True, False), [['S', 2, 0, 0, 0, None, '']], two=True)
            sp['우선주기간'] = [['S', 1, 0, 0, 0, None, '']]
            sp['설정'] = dict(sp['설정'], 기준일1='2026-12-31')
            sp['설정'].pop('기준일2')
            sp['잔액'] = [r[:4] + [r[5]] for r in sp['잔액']]
            sp['연결이월'] = [json.load(open(carry, encoding='utf-8'))]
            R1, rows1, code1 = run_spec(sp, w('ja1'))
            ck.true('자 이월 단독 verify exit 0', code1 == 0, str(fails(rows1)[:3]) if rows1 else str(code1))
            ck.eq('자 이월 단독 비지배지분 = 2개년', nci(R1, 1), nci(R2, 2))
            ck.eq('자 이월 단독 비지배순이익 = 2개년', key(R1, 'PL.비지배귀속@1'), key(R2, 'PL.비지배귀속@2'))
        else:
            ck.true('자 이월 JSON 생성', False)
        # 차 금융부채 분류
        R, rows, code = run_spec(spec(prow(True, False, liab='Y')), w('cha'))
        ck.true('차 verify exit 0', code == 0, str(fails(rows)[:3]) if rows else str(code))
        ck.eq('차 비지배순이익 = 0.2 x 300,000', key(R, 'PL.비지배귀속@1'), 60_000)
        # 카 입력 결함
        for lab, sp in (('금융부채 + 자본 계정', spec(prow(True, False, liab='Y', cap='우선주자본금'))),
                        ('해외 종속기업', spec(prow(True, False), ccy='USD')),
                        ('우선주 행 2개', spec(prow(True, False), extra_pref=[prow(False, False)])),
                        ('기타 요소 측정액 공란', spec(prow(True, False), extra_pref=[['S', '기타', '전환권', None, None, None, 'N', None, None, None,
                                                                                    None, None, 0, None, None, None, 'N', None, '']]))):
            R, rows, code = run_spec(sp, w('ka' + str(hash(lab) % 997)))
            ck.true(f'카 {lab} V01', code == 1 and bool(rows) and any(r['code'] == 'V01' and r['result'] == 'FAIL' for r in rows), str(code))
        # 타 이월 없는 재구성
        sp = spec(prow(True, False), acq='2024-01-01')
        sp['취득시 자본'] = [['S', '보통주자본금', 1_000_000, ''], ['S', '우선주자본금', 1_000_000, ''], ['S', '이익잉여금', 400_000, '']]
        R, rows, code = run_spec(sp, w('ta'))
        ck.true('타 verify exit 0', code == 0, str(fails(rows)[:3]) if rows else str(code))
        ck.true('타 재구성 REVIEW', bool(rows) and any(r['result'] == 'REVIEW' and '우선주' in r['name'] and '재구성' in r['name'] for r in rows))
        # 기초 Q = 1,050,000, 2025 NIp 50,000 더해 Q 1,100,000. 비지배 = 0.2 x (2,800,000 - 1,100,000) + 1,100,000 = 1,440,000
        ck.eq('타 비지배지분 1,440,000', nci(R), 1_440_000)
        # 파 관계기업 누적적 우선주
        from test_equity_method import co as eco, DISC as EDISC, INV as EINV, info as einfo
        sp = {'설정': {'연결실체명': 'P 연결', '지배기업 회사코드': 'P', '기준일1': '2025-12-31', '잔액 기준(마감전/마감후)': '마감전',
                     '이익잉여금 계정': '이익잉여금'},
              '회사': [eco('P', '지배'), eco('A', '관계기업', 0.3, EINV, '2025-01-01', 300_000)],
              '취득시 자본': [['A', '자본금', 1_000_000, '']], '공시계정': EDISC,
              '잔액': [['P', EINV, EINV, '자산', 300_000], ['P', '현금', '현금및현금성자산', '자산', 0], ['P', '자본금', '자본금', '자본-기타', 300_000]],
              '관계기업': [einfo('A', 1, 1_050_000, 50_000) + [10_000, None, 100_000]],
              '개시자본': [[1, '자본금', 300_000], [1, '이익잉여금', 0], [1, '비지배지분', 0]]}
        R, rows, code = run_spec(sp, w('pa'))
        ck.true('파 verify exit 0', code == 0, str(fails(rows)[:3]) if rows else str(code))
        ck.eq('파 지분법손익 12,000', key(R, 'PL.지분법손익@1'), 12_000)
        ck.eq('파 관계기업투자 312,000', key(R, 'BS.관계기업투자@1'), 312_000)
    return ck.done()


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    sys.exit(main())
