# -*- coding: utf-8 -*-
"""현금흐름 이자·배당 분류 정책(U05): 정책 cf_interest_dividend(K-IFRS 선택, 일반기업회계기준 kgaap_fixed 고정)과 V20 확장.

자료(국내, 세율 0, 마감전, 2024). P 가 2023-01-01 S1 100% 를 100 에 취득(S1 자본금 100). 첫 기준일 전 취득(개시 재구성).
  S1 2024: 이자수익 10, 이자비용 4, 순이익 6, P 에 배당 6. 현금 기초 100, 기말 100.
    CF 입력(회사 선택): 영업 당기순이익 6, 이자수익 -10, 이자비용 4 / 투자 이자 회수 10(연결태그 이자수취) / 재무 이자지급 -4, 배당금의 지급 -6.
  P 2024: 배당금수익 6. CF 입력: 영업 당기순이익 6, 배당금수익 -6, 배당금의 수취 6. 현금 기초 400, 기말 406.
  연결: 순이익 6(이자 순액), 내부 배당 제거. 외부 현금흐름은 이자 수취 10, 이자 지급 4, 현금 기초 500, 기말 506.
  A company_input(K-IFRS 기본): 영업 0, 투자 10, 재무 -4. V20 이자·배당 행 없음(결과 불변).
  B kgaap_fixed(K-IFRS 에서 선택): 이자 수취·지급 영업. 영업 6, 투자 0, 재무 0. 연결 줄 영업/이자 회수 = 10.
  C investing_financing: 이자 수취 투자, 이자·배당 지급 재무. 영업 0, 투자 10, 재무 -4. P 배당금의 수취 줄은 투자(내부 제거 후 0).
  D 일반기업회계기준(고정 kgaap_fixed): B 와 같은 활동 합계.
  E 일반기업회계기준에서 investing_financing 입력: V01(허용 안 됨).
"""
import os
import sys

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from _util import tmpdir, fails, Check  # noqa: E402
from _spec import co, run_spec, key, GAAP_KEY  # noqa: E402


def spec(pol=None, gaap=False):
    st = {'연결실체명': 'P 연결', '지배기업 회사코드': 'P', '잔액 기준(마감전/마감후)': '마감전', '이익잉여금 계정': '이익잉여금',
          '기준일1': '2024-12-31'}
    if gaap:
        st[GAAP_KEY] = '일반기업회계기준'
    bal = [['P', '현금', '현금및현금성자산', '자산', 406], ['P', '종속기업투자', '종속기업투자', '자산', 100],
           ['P', '자본금', '자본금', '자본-기타', 500], ['P', '이익잉여금', '이익잉여금', '자본-이익잉여금', 0],
           ['P', '배당금수익', '금융수익', '수익', 6],
           ['S1', '현금', '현금및현금성자산', '자산', 100], ['S1', '자본금', '자본금', '자본-기타', 100],
           ['S1', '이익잉여금', '이익잉여금', '자본-이익잉여금', -6], ['S1', '이자수익', '금융수익', '수익', 10],
           ['S1', '이자비용', '금융비용', '비용', 4]]
    disc = [['현금및현금성자산', '유동자산', 1, ''], ['종속기업투자', '비유동자산', 2, ''], ['자본금', '자본금', 3, ''],
            ['이익잉여금', '이익잉여금', 4, ''], ['금융수익', '금융수익', 5, ''], ['금융비용', '금융비용', 6, '']]
    cf = [['P', 1, '기초현금', '', '기초현금', 400, '', ''], ['P', 1, '영업', '당기순이익', '당기순이익', 6, '당기순이익', ''],
          ['P', 1, '영업', '조정', '배당금수익', -6, '', ''], ['P', 1, '영업', '배당', '배당금의 수취', 6, '', ''],
          ['S1', 1, '기초현금', '', '기초현금', 100, '', ''], ['S1', 1, '영업', '당기순이익', '당기순이익', 6, '당기순이익', ''],
          ['S1', 1, '영업', '조정', '이자수익', -10, '', ''], ['S1', 1, '영업', '조정', '이자비용', 4, '', ''],
          ['S1', 1, '투자', '이자', '이자 회수', 10, '이자수취', ''], ['S1', 1, '재무', '이자', '이자지급', -4, '', ''],
          ['S1', 1, '재무', '배당', '배당금의 지급', -6, '', '']]
    div = [[1, 'S1', 'P', 6, 6, '배당금수익', '']]
    out = {'설정': st, '회사': [co('P', '지배'), co('S1', '종속', inv='종속기업투자', acq='2023-01-01', cost=100)],
           '취득시 자본': [['S1', '자본금', 100, '']], '공시계정': disc, '잔액': bal, 'CF': cf, '배당': div}
    if pol:
        out['정책'] = [['cf_interest_dividend', pol]]
    return out


def acts(R):
    return tuple(key(R, f'CF.{a}@1') for a in ('영업', '투자', '재무'))


def main():
    ck = Check('현금흐름 이자·배당 분류 정책(U05)')
    with tmpdir() as td:
        R, rows, code = run_spec(spec(), os.path.join(td, 'A'))
        ck.true('A verify exit 0', code == 0, str(fails(rows)[:3]) if rows else str(code))
        ck.true('A 활동 합계(영업, 투자, 재무) = (0, 10, -4)', acts(R) == (0, 10, -4), str(acts(R)))
        ck.eq('A 기말현금 506', key(R, 'CF.기말현금@1'), 506)
        ck.true('A V20 이자·배당 행 없음', not any(r['code'] == 'V20' for r in rows), '')
        R, rows, code = run_spec(spec('kgaap_fixed'), os.path.join(td, 'B'))
        ck.true('B verify exit 0', code == 0, str(fails(rows)[:3]) if rows else str(code))
        ck.true('B 활동 합계 = (6, 0, 0)', acts(R) == (6, 0, 0), str(acts(R)))
        ck.eq('B 영업/이자 회수(태그) 10', key(R, 'CFL.영업/이자 회수@1'), 10)
        ck.eq('B 영업/이자지급 -4', key(R, 'CFL.영업/이자지급@1'), -4)
        ck.eq('B 기말현금 506', key(R, 'CF.기말현금@1'), 506)
        v20 = [r for r in rows if r['code'] == 'V20']
        ck.true('B V20 정책 표 + 이자·배당 줄 PASS', len(v20) >= 4 and all(r['result'] == 'PASS' for r in v20), str(len(v20)))
        R, rows, code = run_spec(spec('investing_financing'), os.path.join(td, 'C'))
        ck.true('C verify exit 0', code == 0, str(fails(rows)[:3]) if rows else str(code))
        ck.true('C 활동 합계 = (0, 10, -4)', acts(R) == (0, 10, -4), str(acts(R)))
        ck.eq('C 투자/배당금의 수취 0(내부 제거)', key(R, 'CFL.투자/배당금의 수취@1'), 0)
        R, rows, code = run_spec(spec(gaap=True), os.path.join(td, 'D'))
        ck.true('D 일반기준 verify exit 0', code == 0, str(fails(rows)[:3]) if rows else str(code))
        ck.true('D 활동 합계 = (6, 0, 0)', acts(R) == (6, 0, 0), str(acts(R)))
        R, rows, code = run_spec(spec('investing_financing', gaap=True), os.path.join(td, 'E'))
        ck.true('E 일반기준 선택값 V01', code == 1 and rows and any(r['code'] == 'V01' and r['result'] == 'FAIL' for r in rows), str(code))
    return ck.done()


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    sys.exit(main())
