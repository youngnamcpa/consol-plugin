# -*- coding: utf-8 -*-
"""이월 검증용: 2개 기준일 입력에서 마지막 기준일만 남긴 입력을 만들고, 전기 실행이 낸 연결이월 JSON 을 04_전기연결에 넣는다.

같은 엔진으로 (1) 2개 연도 한 번에 실행 (2) 마지막 연도만 + 이월 JSON 실행 한 결과가 같아야 개시분개 이월이 맞다.

usage: python make_single_year.py <원 입력 폴더> <새 입력 폴더> <연결이월 JSON>
"""
import os
import shutil
import sys

import openpyxl


def main(src, dst, carry):
    os.makedirs(os.path.join(dst, '04_전기연결'), exist_ok=True)
    K = 2
    for f in os.listdir(src):
        if not f.endswith('.xlsx'):
            continue
        wb = openpyxl.load_workbook(os.path.join(src, f))
        if f.startswith('00_'):
            ws = wb['설정']
            for r in range(2, ws.max_row + 1):
                if ws.cell(r, 1).value == '기준일1':
                    ws.cell(r, 2).value = None
                if ws.cell(r, 1).value == f'기준일{K}':
                    v = ws.cell(r, 2).value
                    ws.cell(r, 2).value = None
            for r in range(2, ws.max_row + 1):
                if ws.cell(r, 1).value == '기준일1':
                    ws.cell(r, 2).value = v
        for ws in wb.worksheets:
            if ws.title == '잔액':
                for r in range(2, ws.max_row + 1):
                    ws.cell(r, 5).value = ws.cell(r, 4 + K).value
                    ws.cell(r, 4 + K).value = None
            col = {'CF': 2, '채권채무': 1, '수익비용': 1, '미실현_재고': 1, '배당': 1, 'CF내부거래': 1, '환율': 2, '수기조정': 1}.get(ws.title)
            if col:
                drop = []
                for r in range(2, ws.max_row + 1):
                    v = ws.cell(r, col).value
                    if v == K:
                        ws.cell(r, col).value = 1
                    elif v not in (None, ''):
                        drop.append(r)
                for r in reversed(drop):
                    ws.delete_rows(r)
        wb.save(os.path.join(dst, f))
    shutil.copy(carry, os.path.join(dst, '04_전기연결', os.path.basename(carry)))
    print('단일 연도 입력', dst)


if __name__ == '__main__':
    main(*sys.argv[1:4])
