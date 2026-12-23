# -*- coding: utf-8 -*-
"""처분(지배력 상실) 합성 사례: OCI 항목별 처리(D1), 외부차이 이연법인세 소멸(D2), 처분 후 자본 구성 이월(D3), 잔여지분 가드(D4).

사례 (원, 국내, 세율 22%)
  P 가 S 를 2025-01-01 에 1,000M 에 80% 취득. 취득일 자본 자본금 500M, 이익잉여금 300M. PPA 없음
  S 2025: 순이익 100M, OCI 발생 재평가잉여금 50M(비재분류), 위험회피적립금 30M(재분류), 기타OCI 20M(재분류 칸 공란)
  투자 일시적차이 이연법인세 인식 Y, 세무기준액 = 취득대가, 세율 10%
  2025 수기조정(블록 S): 차 이익잉여금 10M / 대 자본잉여금 10M (지분거래 차액이 자본에 남은 상황을 흉내)
  S 를 2026-06-30 에 1,100M 현금으로 전부 처분. 처분일까지 순이익 40M, 처분일 현금 230M
  2027: 처분 후 연도 (S 없음, 처분 블록 이월만)
정답은 아래 손계산 식으로 낸다. 엔진 값과 원 단위로 대조한다.
"""
import datetime as dt
import os
import shutil
import sys

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _util import M, Check, fill, fails, run_engine, set_company, set_settings, tmpdir, consol_io  # noqa: E402

import openpyxl  # noqa: E402

D = dt.date
# ---------------------------------------------------------------- 가정값 (손계산 입력)
p = 0.8
cost = 1000 * M
eq_acq = {'자본금': 500 * M, '미처분이익잉여금': 300 * M}
NA_acq = sum(eq_acq.values())
NI1, NI2 = 100 * M, 40 * M
OCI = {'재평가잉여금': 50 * M, '위험회피적립금': 30 * M, '기타OCI': 20 * M}
t_ob = 0.10
proceeds = 1100 * M
cash_disp = 230 * M
cap_sur = 10 * M
P_NI = {1: 200 * M, 2: 300 * M, 3: 200 * M}

# ---------------------------------------------------------------- 손계산
GW = cost - p * NA_acq                                     # 영업권 = 대가 - 지배 몫 순자산
NA1 = NA_acq + NI1 + sum(OCI.values())                     # 2025 말 S 순자산
NA_disp = NA1 + NI2                                        # 처분일 순자산 (처분 연도 OCI 변동 없음)
DTL1 = t_ob * (p * NA1 + GW - cost)                        # 2025 말 외부차이 이연법인세부채
DTL_disp = t_ob * (p * NA_disp + GW - cost)                # 처분일 직전 잔액
oci_net = {a: p * v * (1 - t_ob) for a, v in OCI.items()}  # 지배 몫 OCI 누계(외부차이 세효과 차감 후)
G_con = proceeds - (p * NA_disp + GW) + oci_net['위험회피적립금']   # 연결 처분손익(세전): 재분류 대상만 손익
G_sep = proceeds - cost                                    # 지배기업 별도 처분이익
plug = G_sep - G_con                                       # 연결조정 종속기업처분손익(차변 +)
NI_cons2 = P_NI[2] + NI2 - plug + DTL1                     # 법인세: 당기 증가분 비용, 처분 소멸분 전액 환입 = 순 DTL1 이익
NCI_NI2 = (1 - p) * NI2


def build(folder, retained=None):
    consol_io.make_template(folder)
    pth = lambda n: os.path.join(folder, n)
    set_settings(pth('00_연결구조.xlsx'), {'연결실체명': 'P 연결(처분 합성)', '지배기업 회사코드': 'P',
                                          '기준일1': D(2025, 12, 31), '기준일2': D(2026, 12, 31), '기준일3': D(2027, 12, 31)})
    wb = openpyxl.load_workbook(pth('00_연결구조.xlsx'))
    fill(wb['회사'], [
        ('P', '지배 P', '지배', 'KRW', 0.22, 1, None, None, None, None, None, None, None, None, None, None, None, ''),
        ('S', '종속 S', '종속', 'KRW', 0.22, p, '종속기업투자', D(2025, 1, 1), cost, None, D(2026, 6, 30), proceeds, None, cash_disp,
         'Y', None, t_ob, '', retained),
    ])
    fill(wb['취득시 자본'], [('S', a, v, '') for a, v in eq_acq.items()])
    disc = [('현금및현금성자산', '유동자산', 1, ''), ('유형자산', '비유동자산', 2, ''), ('영업권', '비유동자산', 3, ''),
            ('종속기업투자', '비유동자산', 4, ''), ('이연법인세부채', '비유동부채', 5, ''), ('자본금', '자본금', 6, ''),
            ('자본잉여금', '자본잉여금', 7, ''), ('재평가잉여금', '기타포괄손익누계액', 8, '비재분류'),
            ('현금흐름위험회피적립금', '기타포괄손익누계액', 9, '재분류'), ('기타OCI', '기타포괄손익누계액', 10, ''),
            ('이익잉여금', '이익잉여금', 11, ''), ('매출액', '매출액', 20, ''), ('매출원가', '매출원가', 21, ''),
            ('기타수익', '기타수익', 22, ''), ('기타비용', '기타비용', 23, ''), ('법인세비용', '법인세비용', 24, '')]
    fill(wb['공시계정'], disc)
    wb.save(pth('00_연결구조.xlsx'))
    bal = [
        ('P', '현금', '현금및현금성자산', '자산', 2000 * M, 3300 * M, 3500 * M),
        ('P', '종속기업투자', '종속기업투자', '자산', cost, 0, 0),
        ('P', '자본금', '자본금', '자본-기타', 2500 * M, 2500 * M, 2500 * M),
        ('P', '미처분이익잉여금', '이익잉여금', '자본-이익잉여금', 300 * M, 500 * M, 800 * M),
        ('P', '매출', '매출액', '수익', 1000 * M, 1000 * M, 1000 * M),
        ('P', '매출원가', '매출원가', '비용', 800 * M, 800 * M, 800 * M),
        ('P', '종속기업투자처분이익', '기타수익', '수익', 0, G_sep, 0),
        ('S', '현금', '현금및현금성자산', '자산', 200 * M, 0, 0),
        ('S', '유형자산', '유형자산', '자산', NA1 - 200 * M, 0, 0),   # 유형자산 = 순자산 - 현금
        ('S', '자본금', '자본금', '자본-기타', eq_acq['자본금'], 0, 0),
        ('S', '미처분이익잉여금', '이익잉여금', '자본-이익잉여금', eq_acq['미처분이익잉여금'], 0, 0),
        ('S', '재평가잉여금', '재평가잉여금', '자본-OCI누계', OCI['재평가잉여금'], 0, 0),
        ('S', '위험회피적립금', '현금흐름위험회피적립금', '자본-OCI누계', OCI['위험회피적립금'], 0, 0),
        ('S', '기타OCI', '기타OCI', '자본-OCI누계', OCI['기타OCI'], 0, 0),
        ('S', '매출', '매출액', '수익', 300 * M, 120 * M, 0),
        ('S', '매출원가', '매출원가', '비용', 300 * M - NI1, 120 * M - NI2, 0),
    ]
    wb = openpyxl.load_workbook(pth('01_회사별.xlsx'))
    fill(wb['잔액'], bal)
    fill(wb['CF'], [
        ('P', 1, '기초현금', '', '기초현금', 2800 * M, '', ''),
        ('P', 1, '영업', '당기순이익', '당기순이익', P_NI[1], '당기순이익', ''),
        ('P', 1, '투자', '투자', '종속기업투자의 취득', -cost, '종속취득대가', 'S'),
        ('P', 2, '기초현금', '', '기초현금', 2000 * M, '', ''),
        ('P', 2, '영업', '당기순이익', '당기순이익', P_NI[2], '당기순이익', ''),
        ('P', 2, '영업', '조정', '종속기업투자처분이익', -G_sep, '', ''),
        ('P', 2, '투자', '투자', '종속기업투자의 처분', proceeds, '종속처분대가', 'S'),
        ('P', 3, '기초현금', '', '기초현금', 3300 * M, '', ''),
        ('P', 3, '영업', '당기순이익', '당기순이익', P_NI[3], '당기순이익', ''),
        ('S', 1, '기초현금', '', '기초현금', 150 * M, '', ''),
        ('S', 1, '영업', '당기순이익', '당기순이익', NI1, '당기순이익', ''),
        ('S', 1, '영업', '자산부채변동', '기타 자산의 증가', 200 * M - 150 * M - NI1, '', ''),
        ('S', 2, '기초현금', '', '기초현금', 200 * M, '', ''),
        ('S', 2, '영업', '당기순이익', '당기순이익', NI2, '당기순이익', ''),
        ('S', 2, '영업', '자산부채변동', '기타 자산의 증가', cash_disp - 200 * M - NI2, '', ''),
    ])
    wb.save(pth('01_회사별.xlsx'))
    wb = openpyxl.load_workbook(pth('06_수기조정.xlsx'))
    fill(wb['수기조정'], [(1, 'S', '', 'S 자본거래 차액(합성)', '미처분이익잉여금', '', cap_sur, 0, ''),
                       (1, 'S', '', 'S 자본거래 차액(합성)', '자본잉여금', '자본-기타', 0, cap_sur, '')])
    wb.save(pth('06_수기조정.xlsx'))
    wb = openpyxl.load_workbook(pth(os.path.join('04_전기연결', '개시자본.xlsx')))
    fill(wb['개시자본'], [(1, '자본금', 2500 * M), (1, '이익잉여금', 300 * M), (1, '비지배지분', 0)])
    wb.save(pth(os.path.join('04_전기연결', '개시자본.xlsx')))


def main():
    C = Check('처분 OCI·외부차이·자본구성·잔여지분')
    with tmpdir() as T:
        inp = os.path.join(T, 'in')
        build(inp)
        R, rows, code = run_engine(inp, os.path.join(T, 'w'))
        C.true('verify exit 0 (V11 포함)', code == 0, '; '.join(fails(rows))[:400])
        p2 = R['periods'][1]
        cons = p2['cons']
        E = p2['entries']
        # D1 처분 분개
        C.eq('종속기업처분손익 연결조정(plug)', cons.get('종속기업처분손익'), plug)
        C.eq('위험회피적립금 처분 후 잔액', cons.get('위험회피적립금', 0), 0)
        C.eq('재평가잉여금 처분 후 잔액', cons.get('재평가잉여금', 0), 0)
        rec = p2['fs']['ci']['oci']['현금흐름위험회피적립금']['recycle']
        C.eq('포괄손익 재분류조정(위험회피)', rec, -oci_net['위험회피적립금'])
        C.eq('재평가잉여금 재분류조정 없음', p2['fs']['ci']['oci']['재평가잉여금']['recycle'], 0)
        tr = p2['fs']['ce']['mv']['transfer']
        C.eq('자본변동표 재평가잉여금 이익잉여금 대체', tr['재평가잉여금'], -oci_net['재평가잉여금'])
        C.eq('자본변동표 이익잉여금 대체 수령', tr['이익잉여금'], oci_net['재평가잉여금'] + oci_net['기타OCI'])
        C.true('기타OCI 재분류 판별 불가 REVIEW',
               any(r['result'] == 'REVIEW' and '기타OCI' in r['name'] and '판별 불가' in r['name'] for r in rows))
        # D2 외부차이 소멸
        ob = [e for e in E if e['kind'] == '외부차이이연법인세' and e['sec'] == '처분']
        tax = [e for e in ob if e['acct'] == '법인세비용']
        C.eq('처분 소멸 이연법인세 법인세비용 조정', sum(e['amt'] for e in tax), -DTL_disp)
        C.true('소멸분 CF 태그', all(e.get('cf') == '법인세비용' for e in tax) and tax)
        C.true('외부차이 소멸분이 처분손익에 섞이지 않음', not any(e['acct'] == '종속기업처분손익' for e in ob))
        dt_ob = next(x for x in p2['dt_rf'] if x['cat'] == '외부차이')
        C.eq('외부차이 이연법인세 기말 0', dt_ob['close'], 0)
        C.eq('외부차이 이연법인세 처분 소멸 = 기초 + 당기 증가', dt_ob['disp'], DTL_disp)
        C.eq('연결 당기순이익(처분 연도)', p2['fs']['ni'], NI_cons2)
        C.eq('비지배 순이익(처분 연도)', p2['fs']['nci_ni'], NCI_NI2)
        C.eq('CF 당기순이익 = 연결 당기순이익', next(x['cons'] for x in p2['cf']['lines'] if x['item'] == '당기순이익'), NI_cons2)
        C.eq('CF 기말현금 = BS 현금', p2['cf']['closing'], 3300 * M)
        # D3 처분 후 연도 자본 구성
        p3 = R['periods'][2]
        bs3 = {x['disc']: x['amt'] for x in p3['fs']['bs'] if x['sec'] == '자본' and not x.get('nci')}
        bs2 = {x['disc']: x['amt'] for x in p2['fs']['bs'] if x['sec'] == '자본' and not x.get('nci')}
        C.eq('처분 연도 자본잉여금', bs2.get('자본잉여금'), cap_sur)
        C.eq('처분 후 연도 자본잉여금 유지', bs3.get('자본잉여금'), cap_sur)
        C.eq('처분 후 연도 자본 합계 = 지배기업 자본 - 자본잉여금 대체 없음', sum(bs3.values()),
             2500 * M + 800 * M + P_NI[3])
        C.eq('처분 후 연도 이익잉여금', bs3.get('이익잉여금'), 800 * M + P_NI[3] - cap_sur)
        C.true('처분 후 연도 V12 자본잉여금 검사 수행', '자본잉여금' in p3['fs']['ce']['capital_checked'])
        C.true('처분 후 연도 V12 자본잉여금 PASS',
               any(r['code'] == 'V12' and '자본잉여금' in r['name'] and r['result'] == 'PASS' and r['k'] == 2 for r in rows))
        # D4 잔여지분 가드
        inp4 = os.path.join(T, 'in_res')
        shutil.copytree(inp, inp4)
        set_company(os.path.join(inp4, '00_연결구조.xlsx'), 'S', 19, 0.2)
        R4, rows4, code4 = run_engine(inp4, os.path.join(T, 'w4'))
        C.true('잔여지분 입력 시 verify exit 0 (FAIL 아님)', code4 == 0, '; '.join(fails(rows4))[:300])
        C.true('잔여지분 REVIEW 명시', any(r['result'] == 'REVIEW' and '잔여 지분율' in r['name'] for r in rows4))
        C.eq('잔여지분 입력해도 전부 처분 계산 동일(처분손익)', R4['periods'][1]['cons'].get('종속기업처분손익'), plug)
        inp5 = os.path.join(T, 'in_bad')
        shutil.copytree(inp, inp5)
        set_company(os.path.join(inp5, '00_연결구조.xlsx'), 'S', 19, 0.9)
        R5, rows5, code5 = run_engine(inp5, os.path.join(T, 'w5'))
        C.true('잔여 지분율 >= 처분 전 지분율은 입력 결함(V01)', code5 == 1 and any('잔여 지분율' in e for e in R5['errors']))
    return C.done()


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    sys.exit(main())
