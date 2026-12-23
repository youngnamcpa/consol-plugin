# -*- coding: utf-8 -*-
"""엔진 결과(result.json)와 손계산 정답(정답.json) 대조. 차이가 하나라도 있으면 exit 1.

usage: python 대조.py <result.json> <정답.json>
"""
import json
import sys


def pick(P, meta):
    f = P['fs']
    bs = {x['disc']: x['amt'] for x in f['bs'] if not x.get('nci')}
    return {
        '순이익': f['ni'], '비지배순이익': f['nci_ni'], '지배순이익': f['own_ni'],
        '자산총계': f['bs_tot']['자산'], '부채총계': f['bs_tot']['부채'], '자본총계': f['bs_tot']['자본'],
        '비지배지분': f['nci']['close'], '이익잉여금': bs.get('이익잉여금', 0), '해외사업환산손익': bs.get('기타포괄손익누계액', 0),
        '기타포괄손익_지배': f['ci']['oci_own'], '기타포괄손익_비지배': f['ci']['oci_nci'], '총포괄손익': f['ci']['tci'],
        '영업권': bs.get('영업권', 0), '외부차이이연법인세': -sum(x['close'] for x in P['dt_rf'] if x['cat'] == '외부차이'),
        '기말현금': P['cf']['closing'], '환율변동효과': P['cf']['fx'], '현금순증감': P['cf']['flows'],
        'CF_종속취득대가줄': sum(x['cons'] for x in P['cf'].get('lines', []) if x['item'] == '종속기업투자의 취득'),
        'CF_종속취득순현금': sum(x['cons'] for x in P['cf'].get('lines', []) if x['item'] == meta.get('cfname', {}).get('종속기업 취득', '종속기업 취득으로 인한 순현금흐름')),
    }


def main(rj, aj):
    R = json.load(open(rj, encoding='utf-8'))
    ans = json.load(open(aj, encoding='utf-8'))
    bad = n = 0
    print(f'{"연도":6}{"항목":16}{"엔진":>18}{"정답":>18}{"차이":>8}')
    for P in R['periods']:
        y = P['date'][:4]
        if y not in ans:
            continue
        got = pick(P, R['meta'])
        for key, v in ans[y].items():
            if key not in got:
                continue
            d = round(got[key]) - v
            n += 1
            bad += d != 0
            print(f'{y:6}{key:16}{round(got[key]):>18,}{v:>18,}{d:>8,}')
    print(f'대조 {n}건, 차이 {bad}건')
    return 1 if bad else 0


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    sys.exit(main(sys.argv[1], sys.argv[2]))
