# -*- coding: utf-8 -*-
"""세율 변경 연도의 기초 미실현 세효과 환원(D8)과 이월 JSON 하위 호환.

합성 P_S1_S2 사례(cases/합성_P_S1_S2/build_case.py)를 쓴다.
  1. 2개년 입력으로 실행해 2025-12-31 연결이월 JSON 을 얻는다 (P 세율 22%)
  2. make_single_year.py 로 2026 단독 입력 + 이월 JSON 을 만들고, P(매입회사) 세율만 20% 로 바꾼다
  3. 상향 재고(S1 에서 P), 상향 설비(T1, S1 에서 P) 의 이연법인세를 손계산과 대조한다
     기초 환원은 기초 인식 세율 22%, 기말 잔액은 20%, 설비 잔액의 세율 변동분은 별도 재측정 줄
  4. 이월 JSON 에서 세율 키(un_tax)를 지운 구 형식으로도 세율이 같으면 결과가 같아야 한다
"""
import glob
import json
import os
import subprocess
import sys

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _util import M, SKILL, Check, fails, run_engine, set_company, tmpdir  # noqa: E402

CASE = os.path.join(SKILL, 'cases', '합성_P_S1_S2')
ENV = dict(os.environ, PYTHONDONTWRITEBYTECODE='1')
t_old, t_new = 0.22, 0.20
# 상향 재고 S1 에서 P: 2025 말 내부재고 100M x 이익률 20%, 2026 말 60M x 20%
u_inv_o, u_inv_k = 100 * M * 0.20, 60 * M * 0.20
# 상향 설비 T1: 처분이익 G = 120M - 80M, 60개월, 2025-07-01 거래. 월할(15일 기준) 2025 6개월, 2026 12개월
G, life = 120 * M - 80 * M, 60
u_ppe_o = G - G * 6 / life
u_ppe_k = G - G * 18 / life


def r0(x):
    return int(x + 0.5) if x >= 0 else -int(-x + 0.5)


def py(*a):
    return subprocess.run([sys.executable, *a], env=ENV, capture_output=True, text=True, encoding='utf-8', errors='replace')


def main():
    C = Check('세율 변경 연도 미실현 세효과')
    with tmpdir() as T:
        src = os.path.join(T, 'in2')
        py(os.path.join(CASE, 'build_case.py'), src)
        R2, rows2, code2 = run_engine(src, os.path.join(T, 'w2'))
        C.true('2개년 verify exit 0', code2 == 0, '; '.join(fails(rows2))[:300])
        carry = os.path.join(T, 'w2', '연결이월_2025-12-31.json')
        cj = json.load(open(carry, encoding='utf-8'))
        C.true('이월 JSON 에 미실현 세율(un_tax) 기록', 'un_tax' in cj['state'] and cj['state']['un_tax']['ppe'].get('T1') == t_old)
        # 세율 변경 단독 연도
        y2 = os.path.join(T, 'y2')
        py(os.path.join(CASE, 'make_single_year.py'), src, y2, carry)
        set_company(os.path.join(y2, '00_연결구조.xlsx'), 'P', 5, t_new)
        R, rows, code = run_engine(y2, os.path.join(T, 'wy2'))
        C.true('세율 변경 연도 verify exit 0 (V10 미실현 범주 포함)', code == 0, '; '.join(fails(rows))[:400])
        E = R['periods'][0]['entries']
        inv = [e for e in E if e['kind'] == '미실현재고' and e['acct'] == '이연법인세자산' and e['blk'] == 'S1' and e['sec'] == '당기']
        opn = [e for e in inv if '기초' in e['memo'] and 'S1에서 P로' in e['memo']]
        end = [e for e in inv if '기말' in e['memo'] and 'S1에서 P로' in e['memo']]
        C.eq('상향 재고 기초 세효과 환원 = 기초 미실현 x 기초 세율', sum(e['amt'] for e in opn), -r0(u_inv_o * t_old))
        C.eq('상향 재고 기말 세효과 = 기말 미실현 x 당기 세율', sum(e['amt'] for e in end), r0(u_inv_k * t_new))
        ppe = [e for e in E if e['kind'] == '미실현유형자산' and e['acct'] == '이연법인세자산' and e['sec'] == '당기']
        mv = [e for e in ppe if '재측정' not in e['memo']]
        rt = [e for e in ppe if '재측정' in e['memo']]
        C.eq('설비 일시적차이 변동분(기초 세율)', sum(e['amt'] for e in mv), r0(u_ppe_k * t_old) - r0(u_ppe_o * t_old))
        C.eq('설비 세율 변동 재측정(별도 줄)', sum(e['amt'] for e in rt), r0(u_ppe_k * t_new) - r0(u_ppe_k * t_old))
        cats = {x['cat']: x for x in R['periods'][0]['dt_rf']}
        C.eq('미실현재고 이연법인세 기말 잔액', cats['미실현재고']['close'],
             r0(u_inv_k * t_new) + r0(120 * M * 0.25 * t_old))   # 하향(P 에서 S1) 매입회사 S1 세율은 22% 그대로
        C.eq('미실현유형자산 이연법인세 기말 잔액', cats['미실현유형자산']['close'], r0(u_ppe_k * t_new))
        C.eq('미실현재고 롤포워드 차이', cats['미실현재고']['diff'], 0)
        C.eq('미실현유형자산 롤포워드 차이', cats['미실현유형자산']['diff'], 0)
        # 하위 호환: 세율 키 없는 구 이월 JSON, 세율 그대로면 결과 동일
        y2b = os.path.join(T, 'y2b')
        py(os.path.join(CASE, 'make_single_year.py'), src, y2b, carry)
        y2c = os.path.join(T, 'y2c')
        py(os.path.join(CASE, 'make_single_year.py'), src, y2c, carry)
        old = dict(cj)
        old['state'] = {k: v for k, v in cj['state'].items() if k != 'un_tax'}
        cp = glob.glob(os.path.join(y2c, '04_전기연결', '연결이월_*.json'))[0]
        json.dump(old, open(cp, 'w', encoding='utf-8'), ensure_ascii=False)
        Rb, _, cb = run_engine(y2b, os.path.join(T, 'wb'))
        Rc, _, cc = run_engine(y2c, os.path.join(T, 'wc'))
        C.true('구 이월 JSON verify exit 0', cb == 0 and cc == 0)
        a, b = Rb['periods'][0]['cons'], Rc['periods'][0]['cons']
        C.true('구 이월 JSON 결과 = 신 이월 JSON 결과(세율 불변)', all(round(a.get(k, 0) - b.get(k, 0)) == 0 for k in set(a) | set(b)))
        # 세율 인하로 기말 이연법인세자산이 줄어든 만큼 연결순이익 감소 (기초 환원은 세율과 무관하게 같음)
        d_ni = -((r0(u_inv_k * t_old) - r0(u_inv_k * t_new)) + (r0(u_ppe_k * t_old) - r0(u_ppe_k * t_new)))
        C.eq('세율 변경 연도 연결순이익 - 세율 불변 연결순이익', R['periods'][0]['fs']['ni'] - Rb['periods'][0]['fs']['ni'], d_ni)
    return C.done()


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    sys.exit(main())
