# -*- coding: utf-8 -*-
"""비상각 자산(토지 등) 내부거래 미실현이익: 내용연수 0 또는 공란 = 비상각, 실현은 연결실체 밖 처분 때.

종전 엔진은 미실현_유형자산 내용연수 0(공란)에서 0 으로 나누기 예외로 멈췄다. 음수·소수 내용연수는 입력 결함(V01).

자료(K-IFRS, 세율 0, 마감전). 금액 원. P 가 2024-01-01 S1 100% 를 100 에 취득(S1 자본금 100).
  2024-03-31 P 가 장부금액 100 토지를 S1 에 150 에 매각(P 처분이익 50). S1 은 차입금 150 으로 매입.
  2025-06-30 S1 이 토지를 외부에 200 에 매각(S1 처분이익 50).
  손계산: 2024 연결순이익 = 50 - 50 = 0, 연결 토지 = 100(P 원가)
          2025 연결순이익 = S1 처분이익 50 + 실현 50 = 100(연결 관점 200 - 100), 연결 토지 0
  A 외부 처분일 입력: 위 2개년
  B 외부 처분일 공란(보유): 2024 만, 토지 100, 순이익 0
  C 내용연수 -5: V01(verify exit 1), 예외 없음
"""
import os
import sys

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from _util import tmpdir, fails, Check  # noqa: E402
from _spec import co, run_spec, key  # noqa: E402

GAIN = '유형자산처분이익'


def spec(two=True, ext='2025-06-30', life=None):
    st = {'연결실체명': 'P 연결', '지배기업 회사코드': 'P', '기준일1': '2024-12-31', '잔액 기준(마감전/마감후)': '마감전',
          '이익잉여금 계정': '이익잉여금'}
    if two:
        st['기준일2'] = '2025-12-31'
    col = (lambda a, b: [a, b]) if two else (lambda a, b: [a])
    bal = [['P', '현금', '현금및현금성자산', '자산'] + col(450, 450), ['P', '종속기업투자', '종속기업투자', '자산'] + col(100, 100),
           ['P', '자본금', '자본금', '자본-기타'] + col(500, 500), ['P', '이익잉여금', '이익잉여금', '자본-이익잉여금'] + col(0, 50),
           ['P', GAIN, '기타수익', '수익'] + col(50, 0),
           ['S1', '현금', '현금및현금성자산', '자산'] + col(100, 300), ['S1', '토지', '유형자산', '자산'] + col(150, 0),
           ['S1', '차입금', '차입금', '부채'] + col(150, 150), ['S1', '자본금', '자본금', '자본-기타'] + col(100, 100),
           ['S1', '이익잉여금', '이익잉여금', '자본-이익잉여금'] + col(0, 0), ['S1', GAIN, '기타수익', '수익'] + col(0, 50)]
    disc = [['현금및현금성자산', '유동자산', 1, ''], ['유형자산', '비유동자산', 2, ''], ['종속기업투자', '비유동자산', 3, ''],
            ['차입금', '유동부채', 4, ''], ['자본금', '자본금', 5, ''], ['이익잉여금', '이익잉여금', 6, ''], ['기타수익', '기타수익', 7, '']]
    up = [[1, '2024-03-31', 'P', 'S1', 150, 100, life, '토지', None, None, GAIN, '토지 하향', ext if two else None]]
    return {'설정': st, '회사': [co('P', '지배'), co('S1', '종속', inv='종속기업투자', acq='2024-01-01', cost=100)],
            '취득시 자본': [['S1', '자본금', 100, '']], '공시계정': disc, '잔액': bal, '미실현_유형자산': up}


def main():
    ck = Check('비상각 자산 내부거래 미실현')
    with tmpdir() as td:
        R, rows, code = run_spec(spec(), os.path.join(td, 'A'))
        ck.true('A 예외 없음, verify exit 0', code == 0, str(fails(rows)[:3]) if rows else str(code))
        ck.eq('A 2024 연결순이익 0', key(R, 'PL.연결순이익@1'), 0)
        ck.eq('A 2024 연결 유형자산 100', key(R, 'BS.유형자산@1'), 100)
        ck.eq('A 2024 처분이익 제거', key(R, 'ENTRY.미실현유형자산.유형자산처분이익@1'), 50)
        ck.eq('A 2025 연결순이익 100', key(R, 'PL.연결순이익@2'), 100)
        ck.eq('A 2025 연결 유형자산 0', key(R, 'BS.유형자산@2') or 0, 0)
        ck.eq('A 2025 이익잉여금 = 0 + 100', key(R, 'BS.이익잉여금@2'), 100)
        R, rows, code = run_spec(spec(two=False, life=0), os.path.join(td, 'B'))
        ck.true('B 보유 verify exit 0', code == 0, str(fails(rows)[:3]) if rows else str(code))
        ck.eq('B 연결 유형자산 100', key(R, 'BS.유형자산@1'), 100)
        ck.eq('B 연결순이익 0', key(R, 'PL.연결순이익@1'), 0)
        R, rows, code = run_spec(spec(two=False, life=-5), os.path.join(td, 'C'))
        ck.true('C 음수 내용연수 V01', code == 1 and rows and any(r['code'] == 'V01' and r['result'] == 'FAIL' for r in rows), str(code))
    return ck.done()


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    sys.exit(main())
