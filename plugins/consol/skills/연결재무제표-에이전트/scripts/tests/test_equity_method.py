# -*- coding: utf-8 -*-
"""관계기업·공동기업 지분법(U20, 한 줄 연결) 손계산 대조. 정답은 이 파일의 손계산 식(엔진 계산 함수 import 없음).

기본 자료(원, 국내, 세율 0, 마감전): P 가 A(관계기업)를 2024-01-01 에 30% 400,000 에 취득(원가 장부). A 취득일 순자산 1,000,000.
  투자차액(영업권 상당액) G0 = 400,000 - 0.3 x 1,000,000 = 100,000
  2024 A 순이익 250,000, 지급 배당 50,000(P 수취 15,000), 기말 순자산 1,200,000
  2025 A 순이익 100,000, 기타포괄이익(재분류 대상) 20,000, 기말 순자산 1,320,000
  1 기본 2개년 K-IFRS: 지분법손익 75,000 / 30,000, 투자주식 460,000 / 496,000, 지분법 기타포괄손익 6,000
  2 공정가치 차액(건물 100,000, 5년): 상각 지분 6,000/년. 일반기업회계기준 투자차액 10년 내용연수 아님, 5년:
      G0 = 400,000 - 0.3 x 1,100,000 = 70,000, 상각 14,000/년. 지분법손익 55,000 / 10,000, 투자주식 440,000 / 456,000
      K-IFRS 같은 자료: 지분법손익 69,000 / 24,000, 투자주식 454,000 / 484,000
  3 하향(P 가 A 에 판매, A 기말 재고 100,000, 이익률 20%) + 상향(A 가 P 에 판매, P 기말 재고 50,000, 이익률 40%), 2025 실현
      미실현 지분 = 0.3 x 20,000 + 0.3 x 20,000 = 12,000. 지분법손익 63,000 / 42,000, 투자주식 448,000 / 496,000
  4 지분법 중지(K-IFRS): 원가 30,000, 취득일 순자산 100,000. 2024 순손실 200,000(지분 60,000): 투자주식 30,000 에서 0,
      장기대여금 20,000 에 20,000 배분, 미인식 10,000, 인식 손실 50,000. 2025 순이익 150,000(지분 45,000): 미인식 10,000 상계,
      장기대여금 20,000 환원, 투자주식 15,000, 인식 35,000
  5 손상: K-IFRS 2024 손상 50,000(투자 전체), 2025 환입 20,000, 투자주식 410,000 / 466,000.
      일반기업회계기준(투자차액 10년): 2024 지분법손익 65,000, 손상 50,000 전부 투자차액, 투자주식 400,000. 2025 환입 입력은 V01(투자차액분 환입 불가).
      환입 없이: 투자차액 잔액 40,000 을 남은 108개월 상각 4,444, 지분법손익 25,556, 투자주식 431,556
  6 해외 관계기업(USD, 지분 20%): 원가 220,000 원(취득일 환율 1,100 = USD 200), 취득일 순자산 USD 500, G0 = USD 100.
      2024 순이익 USD 100, 평균 1,150, 기말 1,200. 지분법손익 0.2 x 100 x 1,150 = 23,000,
      투자주식 (0.2 x 600 + 100) x 1,200 = 264,000, 환산차이 264,000 - 220,000 - 23,000 = 21,000
  7 영향력 상실(원가 300,000 으로 바꾼 기본 자료, 2025-12-31 에 20% 를 400,000 에 처분, 잔여 10% FVOCI 공정가치 170,000):
      처분 직전 투자주식 = 300,000 + 60,000 + 30,000 + 6,000 = 396,000
      K-IFRS: 처분손익 = 400,000 + 170,000 - 396,000 + 6,000(기타포괄손익 전액 재분류) = 180,000
      일반기업회계기준: 잔여 = 396,000 x 1/3 = 132,000(장부금액 승계), 재분류 6,000 x 2/3 = 4,000, 처분손익 = 400,000 - 264,000 + 4,000 = 140,000
  8 종속기업 S(80%)가 보유한 관계기업: 비지배 순이익 0.2 x 75,000 = 15,000 / 0.2 x 30,000 = 6,000, 비지배 기타포괄 1,200,
      비지배지분 0.2 x (415,000 + 60,000) = 95,000 / 0.2 x (415,000 + 96,000) = 102,200
  9 지배력 상실 잔여지분 지분법 이어가기: test_loss_of_control B(K-IFRS 잔여 50% 관계기업 공정가치 1,000, 상실일 순자산 1,300).
      2026 S1 순이익 100: 투자차액 = 1,000 - 0.5 x 1,300 = 350, 지분법손익 50, 투자주식 1,050
  10 2개년 결과 = 이월 단독연도(기본 자료 2025)
"""
import json
import os
import sys

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from _util import tmpdir, fails, Check, run_engine  # noqa: E402
from _spec import run_spec, key, GAAP_KEY  # noqa: E402

GAAP = '일반기업회계기준'
INV = '관계기업투자'
DIVI = '배당금수익'
GAIN = '관계기업투자처분손익'
DISC = [['현금및현금성자산', '유동자산', 1, ''], ['재고자산', '유동자산', 2, ''], [INV, '비유동자산', 3, ''], ['장기대여금', '비유동자산', 4, ''],
        ['종속기업투자', '비유동자산', 5, ''], ['기타포괄손익-공정가치측정금융자산', '비유동자산', 6, ''], ['매도가능증권', '비유동자산', 7, ''],
        ['자본금', '자본금', 8, ''], ['이익잉여금', '이익잉여금', 9, ''], [DIVI, '기타수익', 10, ''], [GAIN, '기타수익', 11, ''],
        ['지분법손익', '지분법손익', 12, '']]


def co(code, kind, share=1.0, inv=None, acq=None, cost=None, ccy='KRW', acq_rate=None, disp=None, proceeds=None, retained=None, life=None,
       basis=None):
    return [code, code, kind, ccy, 0, share, inv, acq, cost, acq_rate, disp, proceeds, None, None, 'N', None, None, '', retained, life, basis]


def info(code, k, na, ni, R=None, imp=None, rev=None, lti=None, cls=None, fv=None, gain=None):
    lt = lti or ('', None)
    return [code, k, na, ni, R, None, None, imp, rev, lt[0], lt[1], None, None, cls, fv, None, None, None, None, gain, None, '']


def base(gaap=None, cost=400000, life=None, years=2, p_bal=None, extra=None, info_rows=None, basis=None, disp=None):
    st = {'연결실체명': 'P 연결', '지배기업 회사코드': 'P', '기준일1': '2024-12-31', '기준일2': '2025-12-31',
          '잔액 기준(마감전/마감후)': '마감전', '이익잉여금 계정': '이익잉여금'}
    if years == 1:
        del st['기준일2']
    if gaap:
        st[GAAP_KEY] = gaap
    pa = co('A', '관계기업', 0.3, INV, '2024-01-01', cost, life=life, basis=basis)
    if disp:
        pa[10], pa[11], pa[18] = disp
    bal = p_bal or [['P', INV, INV, '자산', cost, cost], ['P', '현금', '현금및현금성자산', '자산', 15000, 15000],
                    ['P', '자본금', '자본금', '자본-기타', cost, cost], ['P', DIVI, DIVI, '수익', 15000, 0],
                    ['P', '이익잉여금', '이익잉여금', '자본-이익잉여금', 0, 15000]]
    spec = {'설정': st, '회사': [co('P', '지배'), pa], '취득시 자본': [['A', '자본금', 1000000, '']], '공시계정': DISC, '잔액': bal,
            '배당': [[1, 'A', 'P', 50000, 15000, DIVI, '']],
            '관계기업': info_rows or [info('A', 1, 1200000, 250000), info('A', 2, 1320000, 100000, R=20000)],
            '개시자본': [[1, '자본금', cost], [1, '이익잉여금', 0], [1, '비지배지분', 0]]}
    for k_, v in (extra or {}).items():
        spec[k_] = v
    return spec


def v22(rows):
    v = [r for r in rows or [] if r['code'] == 'V22']
    return bool(v) and all(r['result'] in ('PASS', 'REVIEW') for r in v) and any(r['result'] == 'PASS' for r in v), len(v)


def main():
    C = Check('관계기업·공동기업 지분법')
    with tmpdir() as T:
        w = lambda n: os.path.join(T, n)  # noqa: E731
        # ---------------- 1 기본 2개년
        R1, rows, code = run_spec(base(), w('1'))
        C.true('1 verify exit 0', code == 0, '; '.join(fails(rows or []))[:300])
        C.eq('1 지분법손익 2024', key(R1, 'PL.지분법손익@1'), 75000)
        C.eq('1 지분법손익 2025', key(R1, 'PL.지분법손익@2'), 30000)
        C.eq('1 투자주식 2024', key(R1, 'BS.관계기업투자@1'), 460000)
        C.eq('1 투자주식 2025', key(R1, 'BS.관계기업투자@2'), 496000)
        C.eq('1 지분법 기타포괄손익 2025', key(R1, 'OCI.기타포괄손익@2'), 6000)
        C.true('1 배당금수익 연결 0', abs(R1['periods'][0]['cons'].get(DIVI, 0)) < 0.5)
        C.true('1 V22 흐름·순자산 분석 PASS', v22(rows)[0], str(v22(rows)))
        C.true('1 분개 종류 지분법(블록 A)', any(e['kind'] == '지분법' and e['blk'] == 'A' for e in R1['periods'][1]['entries']))
        C.true('1 영업 CF 없음에도 지분법손익 줄 cf 표시', all(e.get('cf') for e in R1['periods'][0]['entries']
                                                       if e['kind'] == '지분법' and e['acct'] == '지분법손익'))
        # ---------------- 2 공정가치 차액 상각, 투자차액 상각(일반기업회계기준)
        ppa = {'PPA': [['A', '건물', '건물', 100000, '상각', 60, '', '', 0]]}
        R2, rows, code = run_spec(base(GAAP, life=5, extra=ppa), w('2g'))
        C.true('2 일반기준 verify exit 0', code == 0, '; '.join(fails(rows or []))[:300])
        C.eq('2 일반기준 지분법손익 2024', key(R2, 'PL.지분법손익@1'), 55000)
        C.eq('2 일반기준 지분법손익 2025', key(R2, 'PL.지분법손익@2'), 10000)
        C.eq('2 일반기준 투자주식 2025', key(R2, 'BS.관계기업투자@2'), 456000)
        C.true('2 일반기준 V22', v22(rows)[0], str(v22(rows)))
        R2i, rows, code = run_spec(base(extra=ppa), w('2i'))
        C.true('2 K-IFRS verify exit 0', code == 0, '; '.join(fails(rows or []))[:300])
        C.eq('2 K-IFRS 지분법손익 2024(투자차액 상각 없음)', key(R2i, 'PL.지분법손익@1'), 69000)
        C.eq('2 K-IFRS 투자주식 2025', key(R2i, 'BS.관계기업투자@2'), 484000)
        R2n, rows, code = run_spec(base(GAAP), w('2n'))
        C.true('2 일반기준 투자차액 내용연수 공란 REVIEW', any(r['result'] == 'REVIEW' and '내용연수 미입력' in r['name'] for r in rows or []))
        # ---------------- 3 하향·상향 미실현
        un = {'미실현_재고': [[1, 'P', 'A', 100000, 0.2, '재고자산', '매출원가', None, ''],
                          [1, 'A', 'P', 50000, 0.4, '재고자산', '매출원가', None, '']]}
        R3, rows, code = run_spec(base(extra=un), w('3'))
        C.true('3 verify exit 0', code == 0, '; '.join(fails(rows or []))[:300])
        C.eq('3 지분법손익 2024', key(R3, 'PL.지분법손익@1'), 63000)
        C.eq('3 지분법손익 2025(실현)', key(R3, 'PL.지분법손익@2'), 42000)
        C.eq('3 투자주식 2024', key(R3, 'BS.관계기업투자@1'), 448000)
        C.eq('3 투자주식 2025', key(R3, 'BS.관계기업투자@2'), 496000)
        C.true('3 V22', v22(rows)[0], str(v22(rows)))
        # ---------------- 4 지분법 중지와 재개(장기대여금)
        b4 = [['P', INV, INV, '자산', 30000, 30000], ['P', '장기대여금', '장기대여금', '자산', 20000, 20000],
              ['P', '자본금', '자본금', '자본-기타', 50000, 50000], ['P', '이익잉여금', '이익잉여금', '자본-이익잉여금', 0, 0]]
        s4 = base(cost=30000, p_bal=b4, info_rows=[info('A', 1, -100000, -200000, lti=('장기대여금', 20000)),
                                                    info('A', 2, 50000, 150000, lti=('장기대여금', 20000))])
        s4['취득시 자본'] = [['A', '자본금', 100000, '']]
        s4['배당'] = []
        s4['개시자본'] = [[1, '자본금', 50000], [1, '이익잉여금', 0], [1, '비지배지분', 0]]
        R4, rows, code = run_spec(s4, w('4'))
        C.true('4 verify exit 0', code == 0, '; '.join(fails(rows or []))[:300])
        C.eq('4 지분법손익 2024(인식 한도)', key(R4, 'PL.지분법손익@1'), -50000)
        C.eq('4 투자주식 2024', key(R4, 'BS.관계기업투자@1'), 0)
        C.eq('4 장기대여금 2024(손실 배분)', key(R4, 'BS.장기대여금@1'), 0)
        C.eq('4 지분법손익 2025(미인식 상계 후)', key(R4, 'PL.지분법손익@2'), 35000)
        C.eq('4 장기대여금 2025(환원)', key(R4, 'BS.장기대여금@2'), 20000)
        C.eq('4 투자주식 2025', key(R4, 'BS.관계기업투자@2'), 15000)
        C.true('4 V22(장기투자지분·미인식 손실 포함)', v22(rows)[0], str(v22(rows)))
        # ---------------- 5 손상과 환입
        i5 = [info('A', 1, 1200000, 250000, imp=50000), info('A', 2, 1320000, 100000, R=20000, rev=20000)]
        R5, rows, code = run_spec(base(info_rows=i5), w('5i'))
        C.true('5 K-IFRS verify exit 0', code == 0, '; '.join(fails(rows or []))[:300])
        C.eq('5 K-IFRS 투자주식 2024', key(R5, 'BS.관계기업투자@1'), 410000)
        C.eq('5 K-IFRS 투자주식 2025(환입)', key(R5, 'BS.관계기업투자@2'), 466000)
        C.eq('5 K-IFRS 손상차손 2024', abs(key(R5, 'PL.관계기업투자손상차손@1') or 0), 50000)
        C.true('5 K-IFRS V22', v22(rows)[0], str(v22(rows)))
        R5g, rows, code = run_spec(base(GAAP, life=10, info_rows=i5), w('5g'))
        C.true('5 일반기준 투자차액분 환입 V01', code == 1 and any('환입 불가' in e for e in (R5g or {}).get('errors', [])),
               str((R5g or {}).get('errors'))[:200])
        i5b = [info('A', 1, 1200000, 250000, imp=50000), info('A', 2, 1320000, 100000, R=20000)]
        R5b, rows, code = run_spec(base(GAAP, life=10, info_rows=i5b), w('5b'))
        C.true('5 일반기준 verify exit 0', code == 0, '; '.join(fails(rows or []))[:300])
        C.eq('5 일반기준 지분법손익 2024', key(R5b, 'PL.지분법손익@1'), 65000)
        C.eq('5 일반기준 투자주식 2024', key(R5b, 'BS.관계기업투자@1'), 400000)
        C.eq('5 일반기준 지분법손익 2025(손상 후 잔액 상각)', key(R5b, 'PL.지분법손익@2'), 25556)
        C.eq('5 일반기준 투자주식 2025', key(R5b, 'BS.관계기업투자@2'), 431556)
        # ---------------- 6 해외 관계기업
        b6 = [['P', INV, INV, '자산', 220000], ['P', '자본금', '자본금', '자본-기타', 220000], ['P', '이익잉여금', '이익잉여금', '자본-이익잉여금', 0]]
        s6 = base(cost=220000, years=1, p_bal=b6, info_rows=[[*info('A', 1, 600, 100)]])
        s6['회사'][1] = co('A', '관계기업', 0.2, INV, '2024-01-01', 220000, ccy='USD', acq_rate=1100)
        s6['취득시 자본'] = [['A', '자본금', 500, '']]
        s6['배당'] = []
        s6['환율'] = [['USD', 1, 1200, 1150, None]]
        s6['개시자본'] = [[1, '자본금', 220000], [1, '이익잉여금', 0], [1, '비지배지분', 0]]
        R6, rows, code = run_spec(s6, w('6'))
        C.true('6 verify exit 0', code == 0, '; '.join(fails(rows or []))[:300])
        C.eq('6 지분법손익(평균환율)', key(R6, 'PL.지분법손익@1'), 23000)
        C.eq('6 투자주식(기말환율)', key(R6, 'BS.관계기업투자@1'), 264000)
        C.eq('6 환산차이 기타포괄손익', key(R6, 'OCI.기타포괄손익@1'), 21000)
        # ---------------- 7 영향력 상실
        b7 = [['P', INV, INV, '자산', 300000, 100000], ['P', '현금', '현금및현금성자산', '자산', 15000, 415000],
              ['P', '자본금', '자본금', '자본-기타', 300000, 300000], ['P', DIVI, DIVI, '수익', 15000, 0],
              ['P', '이익잉여금', '이익잉여금', '자본-이익잉여금', 0, 15000], ['P', GAIN, GAIN, '수익', 0, 200000]]
        for gaap, cls, acct, gain, ret in ((None, 'FVOCI', '기타포괄손익-공정가치측정금융자산', 180000, 170000), (GAAP, 'FVOCI', '매도가능증권', 140000, 132000)):
            i7 = [info('A', 1, 1200000, 250000), info('A', 2, 1320000, 100000, R=20000, cls=cls, fv=170000, gain=GAIN)]
            s7 = base(gaap, cost=300000, p_bal=b7, info_rows=i7, disp=('2025-12-31', 400000, 0.1))
            s7['개시자본'] = [[1, '자본금', 300000], [1, '이익잉여금', 0], [1, '비지배지분', 0]]
            R7, rows, code = run_spec(s7, w('7' + (gaap or 'i')))
            lab = '일반기준' if gaap else 'K-IFRS'
            C.true(f'7 {lab} verify exit 0', code == 0, '; '.join(fails(rows or []))[:300])
            C.eq(f'7 {lab} 처분손익', key(R7, f'PL.{GAIN}@2'), gain)
            C.eq(f'7 {lab} 잔여지분 {acct}', key(R7, f'BS.{acct}@2'), ret)
            C.eq(f'7 {lab} 관계기업투자 0', key(R7, 'BS.관계기업투자@2') or 0, 0)
            C.eq(f'7 {lab} 지분법손익 2025(상실일까지)', key(R7, 'PL.지분법손익@2'), 30000)
            C.true(f'7 {lab} V22 처분손익 식', v22(rows)[0], str(v22(rows)))
        # ---------------- 8 종속기업 보유 관계기업
        b8 = [['P', '종속기업투자', '종속기업투자', '자산', 320000, 320000], ['P', '현금', '현금및현금성자산', '자산', 80000, 80000],
              ['P', '자본금', '자본금', '자본-기타', 400000, 400000], ['P', '이익잉여금', '이익잉여금', '자본-이익잉여금', 0, 0],
              ['S', INV, INV, '자산', 400000, 400000], ['S', '현금', '현금및현금성자산', '자산', 15000, 15000],
              ['S', '자본금', '자본금', '자본-기타', 400000, 400000], ['S', DIVI, DIVI, '수익', 15000, 0],
              ['S', '이익잉여금', '이익잉여금', '자본-이익잉여금', 0, 15000]]
        s8 = base(p_bal=b8)
        s8['회사'] = [co('P', '지배'), co('S', '종속', 0.8, '종속기업투자', '2024-01-01', 320000), co('A', '관계기업', 0.3, INV, '2024-01-01', 400000)]
        s8['취득시 자본'] = [['S', '자본금', 400000, ''], ['A', '자본금', 1000000, '']]
        s8['소유관계'] = [['S', 'A', 0.3, '2024-01-01', None, None, INV, None]]
        s8['배당'] = [[1, 'A', 'S', 50000, 15000, DIVI, '']]
        s8['개시자본'] = [[1, '자본금', 400000], [1, '이익잉여금', 0], [1, '비지배지분', 0]]
        R8, rows, code = run_spec(s8, w('8'))
        C.true('8 verify exit 0', code == 0, '; '.join(fails(rows or []))[:300])
        C.eq('8 투자주식 2025', key(R8, 'BS.관계기업투자@2'), 496000)
        C.eq('8 비지배 순이익 2024', key(R8, 'PL.비지배귀속@1'), 15000)
        C.eq('8 비지배 순이익 2025', key(R8, 'PL.비지배귀속@2'), 6000)
        C.eq('8 비지배 기타포괄손익 2025', key(R8, 'OCI.비지배귀속@2'), 1200)
        C.eq('8 비지배지분 2024', key(R8, 'BS.비지배지분@1'), 95000)
        C.eq('8 비지배지분 2025', key(R8, 'BS.비지배지분@2'), 102200)
        # ---------------- 9 지배력 상실 잔여지분(U08) 지분법 이어가기
        import test_loss_of_control as L
        lB = L.loss_row('S1', '2025-07-01', L.p, L.B_r, L.B_C, cls='관계기업', fv=L.B_FV, gain=L.GAIN)
        s9 = L.base_spec(k3=True, loss=lB, p_cash2=500 + L.B_C, p_inv2=L.B_BR, p_gain2=L.B_Gsep)
        s9['관계기업'] = [info('S1', 3, 1400, 100)]
        import consol_cases
        consol_cases.materialize(s9, w('9_in'))
        R9, rows, code = run_engine(w('9_in'), w('9'))
        C.true('9 verify exit 0', code == 0, '; '.join(fails(rows))[:300])
        C.eq('9 2026 지분법손익(잔여 50%)', key(R9, 'PL.지분법손익@3'), 50)
        C.eq('9 2026 관계기업투자', key(R9, 'BS.관계기업투자@3'), 1050)
        C.true('9 상실 후 지분법 범위 밖 REVIEW 없음', not any(r['result'] == 'REVIEW' and '엔진 범위 밖' in r['name'] and r['k'] == 2 for r in rows))
        C.true('9 V22', v22([r for r in rows if r['k'] == 2])[0])
        # ---------------- 10 2개년 = 이월 단독연도
        consol_cases.materialize(base(), w('10_in'))
        Ra, rows_a, code_a = run_engine(w('10_in'), w('10a'))
        cj = json.load(open(os.path.join(w('10a'), '연결이월_2024-12-31.json'), encoding='utf-8'))
        s10 = base(years=1, p_bal=[['P', INV, INV, '자산', 400000], ['P', '현금', '현금및현금성자산', '자산', 15000],
                                   ['P', '자본금', '자본금', '자본-기타', 400000], ['P', '이익잉여금', '이익잉여금', '자본-이익잉여금', 15000]],
                   info_rows=[info('A', 1, 1320000, 100000, R=20000)])
        s10['설정']['기준일1'] = '2025-12-31'
        s10['배당'] = []
        s10['개시자본'] = []
        s10['연결이월'] = [cj]
        Rb, rows_b, code_b = run_spec(s10, w('10b'))
        C.true('10 verify exit 0(2개년, 단독)', code_a == 0 and code_b == 0, '; '.join(fails(rows_b or []))[:300])
        C.true('10 이월 JSON 에 관계기업 상태', 'A' in (cj['state'].get('assoc') or {}))
        for k2 in ('PL.지분법손익', 'BS.관계기업투자', 'OCI.기타포괄손익', 'PL.연결순이익', 'BS.이익잉여금'):
            C.eq(f'10 {k2} 2개년 = 단독', key(Rb, f'{k2}@1'), key(Ra, f'{k2}@2'))
        C.true('10 단독 시산 = 2개년 시산', Ra and Rb and all(abs(Ra['periods'][1]['cons'].get(a, 0) - Rb['periods'][0]['cons'].get(a, 0)) < 0.5
                                                    for a in set(Ra['periods'][1]['cons']) | set(Rb['periods'][0]['cons'])))
        # ---------------- 11 지분법 장부 보유회사 대사
        b11 = [['P', INV, INV, '자산', 460000, 496000], ['P', '현금', '현금및현금성자산', '자산', 15000, 15000],
               ['P', '자본금', '자본금', '자본-기타', 400000, 400000], ['P', '지분법손익', '지분법손익', '수익', 75000, 30000],
               ['P', '지분법자본변동', '지분법자본변동', '자본-OCI누계', 0, 6000], ['P', '이익잉여금', '이익잉여금', '자본-이익잉여금', 0, 75000]]
        s11 = base(p_bal=b11, basis='지분법')
        s11['배당'] = [[1, 'A', 'P', 50000, 15000, '', '']]
        R11, rows, code = run_spec(s11, w('11'))
        C.true('11 verify exit 0', code == 0, '; '.join(fails(rows or []))[:300])
        C.true('11 지분법 장부: 지분법 분개 없음', not any(e['kind'] == '지분법' for P_ in R11['periods'] for e in P_['entries']))
        C.true('11 장부 = 엔진이면 대사 REVIEW 없음', not any('엔진 지분법 재계산' in r['name'] for r in rows))
        b11[0] = ['P', INV, INV, '자산', 460000, 490000]
        b11[1] = ['P', '현금', '현금및현금성자산', '자산', 15000, 21000]
        R11b, rows, code = run_spec(s11, w('11b'))
        C.true('11 장부 차이 REVIEW', any(r['result'] == 'REVIEW' and '엔진 지분법 재계산' in r['name'] for r in rows or []))
    return C.done()


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    sys.exit(main())
