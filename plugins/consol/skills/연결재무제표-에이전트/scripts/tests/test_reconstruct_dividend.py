# -*- coding: utf-8 -*-
"""전기 이전에 취득한 종속기업(이월 자료 없음, 개시 재구성)이 당기에 배당할 때 개시 비지배지분.

종전 결함: 재구성(consol_entries.reconstruct)이 기초 이익잉여금을 '기준일 마감전 이익잉여금 + 배당' 대신 배당만큼 반대 부호로
잡아 기초 이익잉여금이 배당의 두 배만큼 낮았다. 그 결과 개시 비지배지분이 그만큼 작고, 같은 금액이 당기 '이익잉여금 직접 변동'
비지배 몫(nci TR)으로 반대로 생겨 배당이 이중으로 빠지는 분개 경로가 됐다(기말 잔액은 우연히 같음).
사례(단위 M, 국내, 세율 0, 기준일 2024-12-31 하나, 이월 자료 없음)
  P 가 S 를 2023-01-01 에 180 에 60% 취득. S 취득일 자본 자본금 100, 이익잉여금 200 (비지배 120, 영업권 0)
  2023 S 순이익 30 (기초 이익잉여금 230). 2024 S 순이익 50, 배당 20 (P 수취 12)
손계산(n = 0.4)
  개시 비지배지분 = 120 + n x 30 = 132, 당기 순이익 몫 20, 배당 -8, 기말 144 = n x 360
  당기 이익잉여금 직접 변동 = 0 (비지배 TR 분개 없음), 연결순이익 50, 연결 이익잉여금 = 0.6 x 30 + 지배 순이익 30 = 48
"""
import datetime as dt
import os
import sys

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _util import M, Check, fails, run_engine, tmpdir  # noqa: E402
from _case_mini import make, net, bs, entries  # noqa: E402

D = dt.date


def main():
    C = Check('개시 재구성 기초 이익잉여금과 당기 배당')
    with tmpdir() as T:
        inp = make(os.path.join(T, 'in'), {'기준일1': D(2024, 12, 31)},
                   [('P', 'P', '지배', 'KRW', 0, 1, None, None, None, None, None, None, None, None, 'N', None, None, ''),
                    ('S', 'S', '종속', 'KRW', 0, 0.6, '종속기업투자', D(2023, 1, 1), 180 * M, None, None, None, None, None, 'N', None, None, '')],
                   [('S', '자본금', 100 * M, ''), ('S', '이익잉여금', 200 * M, '')],
                   [('현금및현금성자산', '유동자산', 1, ''), ('종속기업투자', '비유동자산', 2, ''), ('자본금', '자본금', 3, ''),
                    ('이익잉여금', '이익잉여금', 4, ''), ('매출액', '매출액', 5, ''), ('배당금수익', '금융수익', 6, '')],
                   [('P', '현금', '현금및현금성자산', '자산', 32 * M), ('P', '종속기업투자', '종속기업투자', '자산', 180 * M),
                    ('P', '자본금', '자본금', '자본-기타', 200 * M), ('P', '이익잉여금', '이익잉여금', '자본-이익잉여금', 0),
                    ('P', '배당금수익', '배당금수익', '수익', 12 * M),
                    ('S', '현금', '현금및현금성자산', '자산', 360 * M), ('S', '자본금', '자본금', '자본-기타', 100 * M),
                    ('S', '이익잉여금', '이익잉여금', '자본-이익잉여금', 210 * M), ('S', '매출', '매출액', '수익', 50 * M)],
                   {'배당': [(1, 'S', 'P', 20 * M, 12 * M, '배당금수익', '')]})
        R, rows, code = run_engine(inp, os.path.join(T, 'w'))
        C.true('verify exit 0', code == 0, '; '.join(fails(rows))[:400])
        f = R['periods'][0]['fs']
        C.eq('개시 비지배지분 = 120 + n x 30', f['nci']['open'], 132 * M)
        C.eq('개시(재구성) 비지배 이익잉여금 몫', -net(R, 0, '비지배지분', '비지배지분', '개시'), 12 * M)
        C.true('당기 이익잉여금 직접 변동 비지배 분개 없음', not [e for e in entries(R, 0, acct='비지배지분') if e.get('nci') == 'TR'])
        C.true('비지배 그 밖 변동 없음', 'other' not in f['nci'])
        C.true('직접 변동 기록 없음', 'dre' not in R['periods'][0]['info']['S'])
        C.eq('비지배 순이익', f['nci_ni'], 20 * M)
        C.eq('비지배 배당', f['nci']['div'], -8 * M)
        C.eq('비지배지분 기말', f['nci']['close'], 144 * M)
        C.eq('연결순이익', f['ni'], 50 * M)
        C.eq('연결 이익잉여금', bs(R, 0, '이익잉여금'), 48 * M)
        C.eq('자본변동표 비지배 그 밖 0', f['ce']['mv']['other']['NCI'], 0)
    return C.done()


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    sys.exit(main())
