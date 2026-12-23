# -*- coding: utf-8 -*-
"""원천 자료 스캔 CLI. 회사별 분개장·계정별원장·시산표·거래처별 잔액·거래처 목록을 읽어 표준 줄로 바꾸고,
관계사 거래처 사전과 계정 범주를 만든다. 산출은 초안이며 엔진 입력 파일에 자동으로 쓰지 않는다.

  python consol_ledger.py parse <스캔대상목록.json> <작업 폴더>        표준 전표·잔액 줄, 계정 대사, 여쭐 질문, 확인_원천읽기.xlsx
  python consol_ledger.py party <작업 폴더> --input <입력 폴더> [--answers 답변.json] [--alias 별칭.json] [--confirm-from 확인_거래처사전.xlsx]
  python consol_ledger.py accounts <작업 폴더> [--override 계정범주_덮어쓰기.json]
  python consol_ledger.py apply <초안.json> <입력 폴더> [--marks 확인.xlsx] [--yes]    확인된 행만 입력 시트로(명시 실행)
  python consol_ledger.py ic <작업 폴더> [--input 입력 폴더] [--k 기준일 번호] [--answers 답.json] [--marks 확인_내부거래.xlsx]
                                                                 내부 채권채무·수익비용·배당·CF내부거래 초안, 양사 대사, 기말 시점차이
  python consol_ledger.py equity <작업 폴더> [--input 입력 폴더] [--window 60]
                                                                 지분변동·회사 신규·처분·취득시 자본 초안, 연결범위 징후
  python consol_ledger.py unreal <작업 폴더> [--input 입력 폴더] [--answers 답.json] [--marks 확인_미실현.xlsx]
                                                                 기말 내부재고 미실현, 내부 유형·무형자산 매매, 내부 채권 대손충당금 초안

종료 코드: 0 정상, 1 검증 실패, 2 사용법·입력 오류, 3 여쭐 질문이 남음.
작업 폴더 구조와 모듈 인터페이스는 references/원천스캔.md 와 scripts/ledger/__init__.py 에 있다.
"""
import os
import sys

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from ledger.cli import main  # noqa: E402
import consol_paths  # noqa: E402

if __name__ == '__main__':
    consol_paths.utf8_console()
    sys.exit(main())
