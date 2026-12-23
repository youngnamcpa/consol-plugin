# -*- coding: utf-8 -*-
"""원천 자료 스캔 패키지(1단계 기반). 자세한 규약은 references/원천스캔.md.

모듈
  common    to_num(v)->(값, ok), parse_date, split_account, norm_account, norm_party, brn_of, brn_mask
  fileio    Book(path, tmp): xlsx 읽기 전용, xls·xlsb·html 은 consol_recalc(LibreOffice 또는 Windows Excel)로 xlsx 변환 후 읽기, csv(utf-8-sig/cp949/euc-kr)
  header    SYN(동의어 사전), FORBID(금지 조합), detect(rows)->Header, validate, guess_kind, questions(여쭙기 문구)
  source    prepare(src, tmp, specs)->(Book, [Prepared]), kind_of, label, TOTAL_RE·OPEN_RE·CARRY_RE
  schema    JournalLine, BalanceLine(__slots__), write_csv/read_csv, J_FIELDS, B_FIELDS
  journal   parse_journal(src, tmp, specs, period)->JournalResult(lines, gates, questions, accounts, voucher_key)
  balance   parse_balance(src, tmp, specs, as_of)->BalanceResult(balances, rows), ledger_balances, reconcile, reconcile_parties
  party     load_companies, build(사전), PartyDict(data).resolve(...)/resolve_line(ln), confirmations_from_rows
  accounts  classify(name), AccountMap(overrides).category(co, code, name), CATEGORIES, PAIRS, account_table
  draft     paths(work)(작업 폴더 구조), load_std(work)->(journals, balances), write_draft, apply_draft, jdump/jload
  xlsx      write_book(path, sheets)(하우스 스타일), read_marks(path, sheet, keys)
  cli       command(name, help) 등록 장식자. cmd_*.py 를 자동으로 붙인다(2~4단계는 cmd_<이름>.py 를 더한다)
  ic        collect, bs_items, pl_items, pair_items, timing, dividends, cash_flows(내부거래 2·3단계, 명령 cmd_ic)
  equity    scan(work, input)->Result(지분변동·회사 신규·처분·취득시 자본 초안, 연결범위 징후), Names, Scanner(지분 4단계, 명령 cmd_equity)
  unreal    scan(work, input, answers)->Result(미실현_재고·미실현_유형자산·내부충당금 초안, 산정 근거, 여쭐 내용)(5단계 빈출, 명령 cmd_unreal)

2~4단계가 쓰는 순서
  J, B = draft.load_std(work)                       # {회사: [JournalLine]}, {회사: [BalanceLine]}
  pdict = party.PartyDict.load(draft.paths(work)['party'])
  amap = accounts.AccountMap.load(draft.paths(work)['acct_ov'])
  for ln in J['P']: tgt, st = pdict.resolve_line(ln); cat, _ = amap.category('P', ln.acct_code, ln.acct_name)
  draft.write_draft(work, '채권채무', '02_내부거래', '채권채무', 머리, 행)   # 확인 후 apply 로만 입력 폴더에 들어간다
"""
