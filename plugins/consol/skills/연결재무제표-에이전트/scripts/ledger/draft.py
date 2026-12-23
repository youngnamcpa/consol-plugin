# -*- coding: utf-8 -*-
"""작업 폴더 구조, 초안 JSON, 확인된 행만 입력 폴더 시트로 옮기는 apply.

원천에서 만든 값은 초안이다. 엔진 입력 파일에 자동으로 쓰지 않는다. 회계사가 확인용 엑셀의 확인 칸에 O 를 적거나
초안 JSON 의 확인을 true 로 바꾼 행만, 사용자가 apply --yes 를 실행할 때 옮긴다.

작업 폴더(<작업>/원천스캔/)
  스캔대상목록.json          parse 에 준 목록 사본            매핑spec.json      양식 지문별 확정 열 매핑(다음부터 묻지 않음)
  파싱결과.json          원천별 머리글·행 분류·검증       여쭐질문.json      확신하지 못한 열·계정 질문
  표준/분개_<회사>.csv    표준 전표 줄(JournalLine)        표준/잔액_<회사>.csv 표준 잔액 줄(BalanceLine)
  표준/표_<원천>.json     투자주식 명세·주주명부 등 일반 표 행
  계정대사.json          회사·계정별 기초 + 분개장 차대 = 잔액 자료 기말
  거래처사전.json        관계사 거래처 사전(L00)          거래처확정.json    회계사 확정표(장부|거래처코드 -> 회사코드 또는 외부)
  계정범주.json          회사·계정별 범주                 계정범주_덮어쓰기.json  회사별 덮어쓰기(회계사 작성)
  초안/<이름>.json        2~4단계 초안(아래 형식)          초안/옮김기록.json  apply 기록
  확인_원천읽기.xlsx, 확인_거래처사전.xlsx, 확인_계정범주.xlsx, 확인_<초안 이름>.xlsx   회계사 확인용

초안 JSON
  {"이름": "채권채무", "기준일": "2026-12-31", "대상": {"파일": "02_내부거래", "시트": "채권채무"},
   "머리": [입력 시트 머리글], "행": [{"번호": "D0001", "값": [...], "확인": false, "근거": ["전표키"...], "비고": ""}]}
  "채움키": n 이 있으면(회사 시트 후보) 앞 n칸이 같은 입력 행의 빈 칸만 채우고, 이미 있는 값과 다르면 다른값으로 보고만 한다.
"""
import datetime as dt
import glob
import json
import os

SUB = '원천스캔'


def paths(work):
    root = os.path.join(work, SUB)
    return dict(root=root, std=os.path.join(root, '표준'), draft=os.path.join(root, '초안'), tmp=os.path.join(root, '_임시'),
                manifest=os.path.join(root, '스캔대상목록.json'), specs=os.path.join(root, '매핑spec.json'),
                parsed=os.path.join(root, '파싱결과.json'), questions=os.path.join(root, '여쭐질문.json'),
                recon=os.path.join(root, '계정대사.json'), party=os.path.join(root, '거래처사전.json'),
                party_ok=os.path.join(root, '거래처확정.json'), accounts=os.path.join(root, '계정범주.json'),
                acct_ov=os.path.join(root, '계정범주_덮어쓰기.json'),
                x_parse=os.path.join(root, '확인_원천읽기.xlsx'), x_party=os.path.join(root, '확인_거래처사전.xlsx'),
                x_accounts=os.path.join(root, '확인_계정범주.xlsx'))


def jdump(path, obj):
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    with open(path, 'w', encoding='utf-8') as fh:
        json.dump(obj, fh, ensure_ascii=False, indent=1, default=_default)


def jload(path, default=None):
    if path and os.path.exists(path):
        return json.load(open(path, encoding='utf-8'))
    return default


def _default(o):
    if isinstance(o, (dt.date, dt.datetime)):
        return o.isoformat()
    if isinstance(o, set):
        return sorted(o)
    try:
        from decimal import Decimal
        if isinstance(o, Decimal):
            return str(o)
    except ImportError:
        pass
    return str(o)


def load_std(work, company=None):
    """표준 전표 줄과 잔액 줄. 반환 (journals {회사: [JournalLine]}, balances {회사: [BalanceLine]})."""
    from .schema import read_csv, JournalLine, BalanceLine
    P = paths(work)
    J, B = {}, {}
    for f in sorted(glob.glob(os.path.join(P['std'], '분개_*.csv'))):
        co = os.path.basename(f)[3:-4]
        if company and co != company:
            continue
        J[co] = read_csv(f, JournalLine)
    for f in sorted(glob.glob(os.path.join(P['std'], '잔액_*.csv'))):
        co = os.path.basename(f)[3:-4]
        if company and co != company:
            continue
        B[co] = read_csv(f, BalanceLine)
    return J, B


def write_draft(work, name, target_file, target_sheet, head, rows, as_of=None):
    """rows: [dict(값=[...], 근거=[...], 비고='', 확인=False)]. 번호를 매겨 초안/<name>.json 으로 쓴다."""
    P = paths(work)
    out = dict(이름=name, 기준일=str(as_of) if as_of else None, 대상=dict(파일=target_file, 시트=target_sheet), 머리=head, 행=[])
    for i, r in enumerate(rows, 1):
        out['행'].append(dict(번호=r.get('번호') or f'D{i:04d}', 값=r['값'], 확인=bool(r.get('확인')), 근거=r.get('근거') or [],
                             비고=r.get('비고') or ''))
    path = os.path.join(P['draft'], f'{name}.json')
    jdump(path, out)
    return path


def apply_draft(draft_path, input_folder, marks=None, yes=False):
    """확인된 행만 입력 폴더 시트 끝에 붙인다. marks: {번호: True} (확인용 엑셀에서 읽은 것). yes=False 면 옮길 행만 보고.
    반환 dict(대상, 옮길행, 옮긴행, 같은행건너뜀)."""
    import openpyxl
    d = json.load(open(draft_path, encoding='utf-8'))
    tgt = d['대상']
    ok = [r for r in d['행'] if r.get('확인') or (marks or {}).get(r['번호'])]
    stem = tgt['파일'].replace('.xlsx', '')
    files = [p for p in glob.glob(os.path.join(input_folder, stem + '*.xlsx')) if not os.path.basename(p).startswith('~$')]
    rep = dict(대상=f"{stem} {tgt['시트']}", 옮길행=[r['번호'] for r in ok], 옮긴행=[], 같은행건너뜀=[])
    if not yes or not ok:
        return rep
    if not files:
        raise SystemExit(f'입력 폴더에 {stem} 파일이 없습니다. 입력 양식을 먼저 만들어 주시겠어요?')
    wb = openpyxl.load_workbook(files[0])
    if tgt['시트'] not in wb.sheetnames:
        raise SystemExit(f"{stem} 파일에 {tgt['시트']} 시트가 없습니다. 입력 양식을 새로 만들어 주시겠어요?")
    ws = wb[tgt['시트']]
    have = set()
    last = 1
    fill = int(d.get('채움키') or 0)       # 채움키 n: 앞 n칸이 같은 행이 있으면 그 행의 빈 칸만 채운다(있는 값은 바꾸지 않음)
    keyed = {}
    for r in range(2, ws.max_row + 1):
        vals = tuple(ws.cell(r, j + 1).value for j in range(len(d['머리'])))
        if any(v not in (None, '') for v in vals):
            last = r
            have.add(tuple(_norm(v) for v in vals))
            if fill:
                keyed.setdefault(tuple(_norm(v) for v in vals[:fill]), r)
    for r in ok:
        key = tuple(_norm(v) for v in r['값'])
        if key in have:
            rep['같은행건너뜀'].append(r['번호'])
            continue
        if fill and tuple(_norm(v) for v in r['값'][:fill]) in keyed:
            row = keyed[tuple(_norm(v) for v in r['값'][:fill])]
            for j, v in enumerate(r['값']):
                cur = ws.cell(row, j + 1).value
                if v in (None, '') or _norm(cur) == _norm(_cell(v)):
                    continue
                if cur in (None, ''):
                    ws.cell(row, j + 1).value = _cell(v)
                else:
                    rep.setdefault('다른값', []).append(dict(번호=r['번호'], 칸=d['머리'][j], 입력=_norm(cur), 초안=v))
            rep.setdefault('빈칸채움', []).append(r['번호'])
            continue
        last += 1
        for j, v in enumerate(r['값']):
            ws.cell(last, j + 1).value = _cell(v)
        have.add(key)
        rep['옮긴행'].append(r['번호'])
    wb.save(files[0])
    log = os.path.join(os.path.dirname(draft_path), '옮김기록.json')
    hist = jload(log, [])
    hist.append(dict(초안=os.path.basename(draft_path), 시각=dt.datetime.now().isoformat(timespec='seconds'), **rep))
    jdump(log, hist)
    return rep


def _cell(v):
    if isinstance(v, str) and len(v) == 10 and v[4] == '-' and v[7] == '-':
        try:
            return dt.date.fromisoformat(v)
        except ValueError:
            pass
    return v


def _norm(v):
    if isinstance(v, (dt.datetime,)):
        return v.date().isoformat()
    if isinstance(v, dt.date):
        return v.isoformat()
    if isinstance(v, float) and v == int(v):
        return int(v)
    return v
