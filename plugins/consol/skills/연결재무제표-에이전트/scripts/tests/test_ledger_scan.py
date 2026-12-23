# -*- coding: utf-8 -*-
"""원천 스캔 1단계: 공통 파서, 잔액 자료 파서, 계정 대사, 확인용 엑셀, apply.

합성 원천(_ledger_synth.build)은 엔진 입력(synth_random 시드, cases 입력 JSON)에서 회사별 분개장·시산표·거래처 잔액을 거꾸로 만든다.
스캔 결과를 정답(truth)과 맞춘다.
  가 5개 회사, 분개 형식 5종(한 줄 완결형, 날마다 번호 재시작, 채움형, 계정별원장, 적요에만 거래처), 시산표 2종
     기대: 줄 수·계정별 차대 합·전표 수·시산표 잔액·거래처별 잔액 = 정답, 계정 대사 차이 0, 합계·이월·반복 머리글·0원 줄 제외,
           감가상각누계액·이월이익잉여금 계정과 '1월 계정사용료' 적요 줄은 남김, 원장 사업자번호 열이 전표번호로 잡히지 않음
  나 다단계 소유 3개 회사에 형식을 바꿔 배치(원장 + 좌우 대칭 시산표, 채움형 + 계정잔액표)
  다 기존 사례 입력 JSON 4건(마감후 포함)에서 만든 원천: 대사 차이 0
  라 잡음: 전표 한 줄 삭제 -> 전표 차대 불일치(L01)와 계정 대사 차이(L04) exit 1, 여쭐 질문 생성
  마 머리글 확신 불가(전표번호 열 없음) -> exit 3, 정중한 질문(금지 표현 0건). 확정 매핑을 주면 읽음
  바 거래처잔액 표에 계정이 없음 -> 계정을 여쭘. 단위 천원 표시 -> 금액 x 1000
  사 xls(LibreOffice 변환) 읽기 = xlsx 읽기, 임시 폴더 정리
  아 CLI parse 종료 코드, 확인용 엑셀 하우스 스타일(폰트, 머리행, 금액 서식, 차이 행)
  자 apply: --yes 없으면 그대로, 확인한 행만 입력 시트에 붙임, 같은 행은 건너뜀
  차 공통 함수: 금액·날짜 변환, 거래처명 정규화, 사업자번호 가림, 머리글 동의어(번호 -> 사업자번호 오매핑 없음)
"""
import datetime as dt
import json
import os
import re
import shutil
import subprocess
import sys

sys.dont_write_bytecode = True
HERE = os.path.dirname(os.path.abspath(__file__))
SCRIPTS = os.path.dirname(HERE)
sys.path.insert(0, HERE)
sys.path.insert(0, SCRIPTS)

import openpyxl  # noqa: E402

from _util import tmpdir, Check  # noqa: E402
import _ledger_synth as G  # noqa: E402
import synth_random as SR  # noqa: E402
from ledger import common as CM, header as H, draft as D  # noqa: E402
from ledger.cmd_parse import scan  # noqa: E402
from ledger.schema import read_csv, JournalLine, BalanceLine  # noqa: E402
import consol_recalc  # noqa: E402

SOFFICE = consol_recalc.find_soffice()

PY = sys.executable
CLI = os.path.join(SCRIPTS, 'consol_ledger.py')
BAN = [r'누락', r'재요청', r'임의값', r'FAIL', r'V\d{2}', r'L\d{2}', r'경로', r'\.xlsx', r'\.json', r'[a-z]+_[a-z_]+', r'[—→]']
SYN_FORCE = dict(one_ccy=True, features=dict(ic_bal=True, ic_loan=True, div=True, ic_inv=True, ic_ppe=True, events=True, multi=False,
                                             assoc=False, pref=False, cc=False))


def nz(s):
    return re.sub(r'\s+', '', str(s))


def check_against(C, tag, work, truth):
    J, B = D.load_std(work)
    for co, fm in truth['formats'].items():
        lines = J.get(co, [])
        C.true(f'{tag} {co}({fm[0]}) 줄 수 = 정답', len(lines) == truth['nlines'][co], f'{len(lines)} vs {truth["nlines"][co]}')
        agg = {}
        for ln in lines:
            a = agg.setdefault(ln.acct_norm, [0, 0])
            a[0] += ln.debit
            a[1] += ln.credit
        exp = truth['jnet'][co]
        C.true(f'{tag} {co} 계정별 차변·대변 합 = 정답', agg == {k: v for k, v in exp.items()}, str(set(agg) ^ set(exp))[:200])
        tb = {b.acct_norm: b.close_signed for b in B.get(co, []) if b.src_kind == 'tb' and b.is_leaf}
        C.true(f'{tag} {co} 시산표 잎 잔액 = 정답', tb == {k: v[1] for k, v in truth['tb'][co].items()},
               str({k: (tb.get(k), v[1]) for k, v in truth['tb'][co].items() if tb.get(k) != v[1]})[:200])
        if fm[0] != 'B1':
            nv = len({ln.voucher_key for ln in lines})
            C.true(f'{tag} {co} 전표 수 = 정답', nv == truth['nvouchers'][co], f'{nv} vs {truth["nvouchers"][co]}')
        pb = {(b.acct_norm, b.party_name): b.close_signed for b in B.get(co, []) if b.src_kind == 'party_balance' and b.party_name != '기타'}
        exp_pb = {tuple(k): v for k, v in truth['party_close'][co].items()}
        C.true(f'{tag} {co} 거래처별 잔액 = 정답', pb == exp_pb, str(set(pb.items()) ^ set(exp_pb.items()))[:200])
    rec = D.jload(D.paths(work)['recon'])
    bad = [x for x in rec['계정대사'] if x['판정'] == '차이']
    C.true(f'{tag} 계정 대사 차이 0', not bad, str(bad[:2]))
    pbad = [x for x in rec['거래처잔액대사'] if x['차이'] not in (0, None)]
    C.true(f'{tag} 거래처 잔액 대사 차이 0', not pbad, str(pbad[:2]))


def main():
    C = Check('test_ledger_scan')
    with tmpdir() as T:
        # ------------------------------------------------ 가
        sp, _ = SR.gen(11, SYN_FORCE)
        mp, truth = G.build(sp, os.path.join(T, 'a_src'), seed=1)
        wa = os.path.join(T, 'a_work')
        rep = scan(mp, wa)
        C.true('가 형식 5종 배치', sorted(f[0] for f in truth['formats'].values()) == sorted(G.FORMATS), str(truth['formats']))
        C.true('가 parse 종료 코드 0', rep['종료코드'] == 0, json.dumps(rep['실패'], ensure_ascii=False)[:300])
        check_against(C, '가', wa, truth)
        parsed = D.jload(D.paths(wa)['parsed'])
        by = {s['회사'] + s['종류']: s for s in parsed['원천']}
        p_a1 = by['Pjournal']
        C.true('가 한 줄 완결형 반복 머리글 1줄 제외', p_a1['행분류']['반복머리글'] == 1)
        C.true('가 한 줄 완결형 0원 줄 1줄 제외', p_a1['행분류']['0원'] == 1)
        C.true('가 한 줄 완결형 하단 합계 줄 제외와 합계 대사', p_a1['행분류']['합계'] == 1 and any(g['코드'] == 'L02' and g['결과'] == 'PASS'
                                                                                 for g in p_a1['검증']))
        C.true('가 한 줄 완결형 머리행 = 4(제목 블록 아래)', p_a1['머리글']['머리행'] == 4)
        s1 = by['S1journal']
        C.true('가 날마다 번호 재시작 전표키 = 일자+번호', s1['전표키'] == '일자+번호', s1['전표키'])
        C.true('가 날마다 번호 재시작 합계 ( 건수 ) 줄 제외', s1['행분류']['합계'] == 1)
        C.true('가 구분 열은 차대 구분으로 매핑', s1['머리글']['열'].get('dc_flag') == 'C')
        s3 = by['S3ledger']
        C.true('가 원장 사업자번호 열이 전표번호로 잡히지 않음', 'voucher_no' not in s3['머리글']['열'] and s3['머리글']['열'].get('party_brn') == 'G',
               str(s3['머리글']['열']))
        C.true('가 원장 코드 열 = 거래처코드(오른쪽이 거래처명)', s3['머리글']['열'].get('party_code') == 'E')
        C.true('가 원장 전기이월 줄은 기초로, 월계·누계 줄은 제외', s3['행분류']['전기이월'] > 0 and s3['행분류']['합계'] > 0)
        C.true('가 원장 잔액 재계산 PASS', any(g['코드'] == 'L03' and g['결과'] == 'PASS' for g in s3['검증']))
        C.true('가 원장 머리글 위 숫자 합계 줄 대사 PASS', any(g['코드'] == 'L02' and g['결과'] == 'PASS' for g in s3['검증']))
        J, B = D.load_std(wa)
        s2 = [ln for ln in J['S2']]
        C.true('가 채움형 번호 빈 줄을 버리지 않고 채움', sum(1 for ln in s2 if 'filled' in ln.flags) > len(s2) // 3)
        C.true('가 채움형 보조계정에서 거래처 추출', any('party_from_sub' in ln.flags and ln.party_name for ln in s2))
        for co in truth['formats']:
            sp_ = truth['specials'][co]
            got = dict(감가상각누계액=sum(1 for ln in J[co] if ln.acct_norm == '감가상각누계액'),
                       이월이익잉여금=sum(1 for ln in J[co] if ln.acct_norm == '이월이익잉여금'),
                       **{'1월 계정사용료': sum(1 for ln in J[co] if ln.memo.endswith('1월 계정사용료'))})
            C.true(f'가 {co} 합계 키워드 포함 계정·적요 줄 유지', all(got[k] == sp_.get(k, 0) for k in got), f'{got} vs {sp_}')
        C.true('가 감가상각누계액 줄 있음', sum(truth['specials'][c].get('감가상각누계액', 0) for c in truth['formats']) > 0)
        C.true('가 이월이익잉여금 줄 있음', sum(truth['specials'][c].get('이월이익잉여금', 0) for c in truth['formats']) > 0)
        tables = [f for f in os.listdir(D.paths(wa)['std']) if f.startswith('표_')]
        C.true('가 투자주식 명세·주주명부 일반 표 저장', len(tables) >= 2)
        t0 = D.jload(os.path.join(D.paths(wa)['std'], sorted(tables)[0]))
        C.true('가 일반 표 행에 머리글 키', bool(t0['행']) and any('지분율' in r or '주식수' in r for r in t0['행']))
        C.true('가 임시 폴더 정리', not os.path.exists(D.paths(wa)['tmp']))
        # ------------------------------------------------ 나
        sp3, _ = SR.gen(3)
        mp3, tr3 = G.build(sp3, os.path.join(T, 'b_src'), seed=5, formats={'P': ('B1', 'D1'), 'S1': ('A2', 'D2'), 'S2': ('A1D', 'D1')})
        wb_ = os.path.join(T, 'b_work')
        rep3 = scan(mp3, wb_)
        C.true('나 parse 종료 코드 0', rep3['종료코드'] == 0, json.dumps(rep3['실패'], ensure_ascii=False)[:300])
        check_against(C, '나', wb_, tr3)
        # ------------------------------------------------ 다
        for case in ('C-GAAP-08', 'C-ICT-01', 'C-STR-07', 'C-ACQ-130'):
            spc = G.spec_from_case(os.path.join(SCRIPTS, '..', 'cases', case))
            n = len([r for r in spc['회사'] if r[2] in ('지배', '종속')])
            fmts = {r[0]: (['M', 'B1', 'A2', 'A1'][i % 4], 'D1' if i % 2 else 'D2') for i, r in enumerate([r for r in spc['회사'] if r[2] in ('지배', '종속')])}
            mpc, trc = G.build(spc, os.path.join(T, f'c_{case}'), seed=7, formats=fmts)
            wc = os.path.join(T, f'c_{case}_w')
            repc = scan(mpc, wc)
            C.true(f'다 {case}({n}개 회사) parse 종료 코드 0', repc['종료코드'] == 0, json.dumps(repc['실패'], ensure_ascii=False)[:300])
            check_against(C, f'다 {case}', wc, trc)
        # ------------------------------------------------ 라
        man = D.jload(mp)
        pj = next(s for s in man['자료'] if s['회사'] == 'P' and s['종류'] == '분개장')['파일']
        wbk = openpyxl.load_workbook(pj)
        ws = wbk.active
        row = next(r for r in range(6, ws.max_row) if ws.cell(r, 6).value and ws.cell(r, 4).value == '매출')   # 손익 계정(기초 0)
        acct = ws.cell(row, 4).value
        ws.delete_rows(row, 1)
        bad_dir = os.path.join(T, 'd_src')
        shutil.copytree(os.path.dirname(pj), bad_dir)
        wbk.save(os.path.join(bad_dir, os.path.basename(pj)))
        man2 = json.loads(json.dumps(man).replace(os.path.dirname(pj), bad_dir))
        man2['자료'] = [s for s in man2['자료'] if s['회사'] == 'P' and s['종류'] in ('분개장', '시산표')]
        rep4 = scan(man2, os.path.join(T, 'd_work'))
        codes = {(f.get('코드'), f.get('결과')) for f in rep4['실패']}
        C.true('라 한 줄 삭제: L01 전표 차대 불일치', ('L01', 'FAIL') in codes, str(codes))
        rc4 = D.jload(D.paths(os.path.join(T, 'd_work'))['recon'])['계정대사']
        C.true('라 한 줄 삭제: 그 계정 대사 차이', any(x['판정'] == '차이' and x['계정명'] == acct for x in rc4), acct)
        C.true('라 종료 코드 1', rep4['종료코드'] == 1)
        q4 = D.jload(D.paths(os.path.join(T, 'd_work'))['questions'])
        C.true('라 불일치 전표 여쭐 문구', any('차변과 대변이 맞지 않는 전표' in q['머리'] for q in q4))
        # ------------------------------------------------ 마
        amb = os.path.join(T, 'e_amb.xlsx')
        wbx = openpyxl.Workbook()
        ws = wbx.active
        ws.append(['일자', '순번', '계정과목', '차변', '대변', '적요'])
        for i in range(12):
            ws.append([dt.date(2026, 1, 1 + i // 2), i // 2 + 1, '현금' if i % 2 == 0 else '매출', 1000 if i % 2 == 0 else None,
                       None if i % 2 == 0 else 1000, '판매'])
        wbx.save(amb)
        rep5 = scan(dict(기준일='2026-12-31', 자료=[dict(번호=1, 회사='P', 종류='분개장', 파일=amb)]), os.path.join(T, 'e_work'))
        q5 = D.jload(D.paths(os.path.join(T, 'e_work'))['questions'])
        C.true('마 전표번호 열 확신 불가 -> 종료 코드 3', rep5['종료코드'] == 3, str(rep5['종료코드']))
        txt = ' '.join([q['머리'] + ' ' + q['끝'] + ' ' + ' '.join(it['문구'] for it in q['항목']) for q in q5])
        C.true('마 전표번호를 여쭘', '전표번호' in txt and '열을 골라 주시겠어요' in txt, txt[:200])
        hits = [b for b in BAN if re.search(b, txt)]
        C.true('마 질문 금지 표현 0건', not hits, str(hits))
        rep5b = scan(dict(기준일='2026-12-31', 자료=[dict(번호=1, 회사='P', 종류='분개장', 파일=amb, 열={'voucher_no': 'B'})]), os.path.join(T, 'e_work2'))
        C.true('마 확정 매핑을 주면 읽음(종료 코드 0)', rep5b['종료코드'] == 0, json.dumps(rep5b, ensure_ascii=False)[:300])
        # ------------------------------------------------ 바
        pbx = os.path.join(T, 'f_pb.xlsx')
        wbx = openpyxl.Workbook()
        ws = wbx.active
        ws.append(['거래처', '전기이월', '차변', '대변', '잔액'])
        ws.append(['㈜알파소재', 0, 5000, 2000, 3000])
        ws.append(['서진상사', 0, 1000, 0, 1000])
        ws.append(['합계', 0, 6000, 2000, 4000])
        wbx.save(pbx)
        rep6 = scan(dict(기준일='2026-12-31', 자료=[dict(번호=1, 회사='S1', 종류='거래처잔액', 파일=pbx)]), os.path.join(T, 'f_work'))
        q6 = D.jload(D.paths(os.path.join(T, 'f_work'))['questions'])
        C.true('바 계정 없는 거래처잔액 -> 계정을 여쭘', rep6['종료코드'] == 3 and any('어느 계정의 명세인지' in it['문구'] for q in q6 for it in q['항목']))
        rep6b = scan(dict(기준일='2026-12-31', 자료=[dict(번호=1, 회사='S1', 종류='거래처잔액', 파일=pbx, 계정='외상매출금')]), os.path.join(T, 'f_work2'))
        _, B6 = D.load_std(os.path.join(T, 'f_work2'))
        C.true('바 계정을 주면 읽고 합계 줄 대사', rep6b['종료코드'] == 0 and len(B6['S1']) == 2 and B6['S1'][0].acct_name == '외상매출금')
        tbk = os.path.join(T, 'f_tb.xlsx')
        wbx = openpyxl.Workbook()
        ws = wbx.active
        ws.append(['합계잔액시산표'])
        ws.append(['(단위 : 천원)'])
        ws.append(['계정코드', '계정과목', '차변잔액', '대변잔액'])
        ws.append(['10300', '보통예금', 1500, None])
        ws.append(['33100', '자본금', None, 1500])
        wbx.save(tbk)
        scan(dict(기준일='2026-12-31', 자료=[dict(번호=1, 회사='P', 종류='시산표', 파일=tbk)]), os.path.join(T, 'f_work3'))
        _, B7 = D.load_std(os.path.join(T, 'f_work3'))
        C.true('바 단위 천원 -> 금액 x 1000', [b.close_signed for b in B7['P']] == [1_500_000, -1_500_000], str([b.close_signed for b in B7['P']]))
        # ------------------------------------------------ 사
        if SOFFICE and consol_recalc.backend()[0] == 'soffice':
            xdir = os.path.join(T, 'g_xls')
            os.makedirs(xdir)
            prof = os.path.join(T, 'g_prof')
            p = subprocess.run([SOFFICE, f'-env:UserInstallation={consol_recalc._profile_url(prof)}', '--headless', '--convert-to', 'xls', '--outdir', xdir, pj],
                               capture_output=True, text=True, encoding='utf-8', errors='replace', timeout=300)
            xls = os.path.join(xdir, os.path.splitext(os.path.basename(pj))[0] + '.xls')
            C.true('사 xls 만들기', os.path.exists(xls), p.stderr[:200])
            if os.path.exists(xls):
                wg = os.path.join(T, 'g_work')
                repg = scan(dict(기준일=truth['기준일'], 자료=[dict(번호=1, 회사='P', 종류='분개장', 파일=xls)]), wg)
                Jg, _ = D.load_std(wg)
                C.true('사 xls 읽기 = xlsx 읽기(줄 수, 차변 합)', len(Jg.get('P', [])) == truth['nlines']['P']
                       and sum(ln.debit for ln in Jg['P']) == sum(v[0] for v in truth['jnet']['P'].values()), str(repg['종료코드']))
                C.true('사 변환 임시 폴더 정리', not os.path.exists(D.paths(wg)['tmp']))
                C.true('사 원천 폴더에 쓰지 않음', sorted(os.listdir(xdir)) == [os.path.basename(xls)])
        else:
            C.true('사 LibreOffice 없음(xls 시험 파일을 만들 수 없어 건너뜀)', True)
        # ------------------------------------------------ 아
        wcli = os.path.join(T, 'h_work')
        p = subprocess.run([PY, CLI, 'parse', mp, wcli], capture_output=True, text=True, encoding='utf-8', errors='replace', env=dict(os.environ, PYTHONDONTWRITEBYTECODE='1'))
        C.true('아 CLI parse exit 0', p.returncode == 0, (p.stderr or p.stdout)[-300:])
        x = D.paths(wcli)['x_parse']
        if os.path.exists(x):
            wbx = openpyxl.load_workbook(x)
            C.true('아 시트 순서(원천 읽기, 계정 대사 먼저)', wbx.sheetnames[:2] == ['원천 읽기', '계정 대사'], str(wbx.sheetnames))
            ws = wbx['계정 대사']
            h1 = ws.cell(1, 1)
            C.true('아 머리행 검은 바탕 흰 굵은 글씨', h1.fill.fgColor.rgb == 'FF000000' and h1.font.bold and h1.font.color.rgb == 'FFFFFFFF')
            C.true('아 폰트 나눔바른고딕 11', all(ws.cell(r, 3).font.name == '나눔바른고딕' and ws.cell(r, 3).font.sz == 11 for r in range(1, 6)))
            C.true('아 금액 서식', ws.cell(2, 4).number_format == '#,##0;[Red](#,##0);-')
            C.true('아 표 아래 차이 행', ws.cell(ws.max_row, 1).value == '차이')
            C.true('아 눈금선 끔', not ws.sheet_view.showGridLines)
            vals = ' '.join(str(c.value) for s in wbx.worksheets for row in s.iter_rows() for c in row if isinstance(c.value, str))
            C.true('아 엑셀 em-dash·화살표 없음', not re.search(r'[—→]', vals))
            C.true('아 작성자 흔적 없음', not (wbx.properties.creator or ''))
        # ------------------------------------------------ 자
        import consol_io
        inp = os.path.join(T, 'i_input')
        consol_io.make_template(inp)
        head = ['기준일 번호', '채권회사', '채권 계정', '채권 금액', '채무회사', '채무 계정', '채무 금액', '적요']
        dp = D.write_draft(wa, '채권채무', '02_내부거래', '채권채무', head,
                           [dict(값=[1, 'P', '매출채권', 1000, 'S1', '매입채무', 1000, '초안'], 근거=['P|00001'], 확인=True),
                            dict(값=[1, 'P', '매출채권', 2000, 'S2', '매입채무', 2000, '초안'], 근거=['P|00002'])])
        icx = [f for f in os.listdir(inp) if f.startswith('02_')][0]

        def ic_rows():
            w = openpyxl.load_workbook(os.path.join(inp, icx))
            s = w['채권채무']
            return [tuple(s.cell(r, j).value for j in range(1, 8)) for r in range(2, s.max_row + 1) if s.cell(r, 2).value]
        before = ic_rows()
        p = subprocess.run([PY, CLI, 'apply', dp, inp], capture_output=True, text=True, encoding='utf-8', errors='replace')
        C.true('자 --yes 없으면 입력 시트 그대로', p.returncode == 0 and ic_rows() == before, p.stdout[-200:])
        p = subprocess.run([PY, CLI, 'apply', dp, inp, '--yes'], capture_output=True, text=True, encoding='utf-8', errors='replace')
        after = ic_rows()
        C.true('자 확인한 행만 붙임', p.returncode == 0 and len(after) == len(before) + 1 and after[-1][1] == 'P' and after[-1][3] == 1000,
               str(after[-2:]) + p.stderr[-200:])
        p = subprocess.run([PY, CLI, 'apply', dp, inp, '--yes'], capture_output=True, text=True, encoding='utf-8', errors='replace')
        C.true('자 같은 행은 다시 붙이지 않음', len(ic_rows()) == len(after) and '"같은행건너뜀"' in p.stdout)
        # ------------------------------------------------ 차
        C.true('차 금액 변환', [CM.to_num(x)[0] for x in ('(1,000)', '△500', '1,234-', '', '-', ' 12,000원 ')] == [-1000, -500, -1234, 0, 0, 12000])
        C.true('차 금액 변환 실패 표시', CM.to_num('abc') == (0, False) and CM.to_num(1.5)[0] == CM.to_num('1.5')[0])
        ds = [CM.parse_date(x) for x in ('2026-03-05', '2026/03/05', '20260305', '2026.3.5', 46086, dt.datetime(2026, 3, 5, 10, 0))]
        C.true('차 날짜 변환 6가지', all(d == dt.date(2026, 3, 5) for d in ds), str(ds))
        names = ['㈜알파소재', '주식회사 알파소재', '알파소재(주)', '(주)알파소재', '알파 소재', '알파소재 (구.옛상호)', '알파소재 110-22-333333']
        C.true('차 거래처명 정규화', {CM.norm_party(n) for n in names} == {'알파소재'}, str({CM.norm_party(n) for n in names}))
        C.true('차 영문 법인 형태어 제거', CM.norm_party('ALPHA MATERIALS CO., LTD.') == CM.norm_party('Alpha Materials Inc') == 'alphamaterials')
        C.true('차 옛 이름 추출', CM.old_names('새이름(구.옛상호)') == ['옛상호'])
        k, v = CM.brn_of('800101-1234567')
        C.true('차 개인 식별번호는 해시로 가림', k == 'personal' and v.startswith('H') and '1234567' not in v and CM.brn_mask(v) == '개인번호(가림)')
        C.true('차 사업자번호 표시 가림', CM.brn_mask('1108112345') == '110-81-*****')
        h = H.detect([['계정코드', '계정명', '날짜', '적요', '코드', '거래처명', '사업자번호', '차변', '대변', '잔액'],
                      ['10800', '외상매출금', '2026/01/02', '매출', 'C01', '가나', '110-81-12345', 100, None, 100]])
        C.true('차 번호 동의어가 사업자번호에 붙지 않음', 'voucher_no' not in h.cols and h.cols.get('party_brn') == 6 and h.cols.get('party_code') == 4)
        C.true('차 계정 셀 분해', CM.split_account('[10800] 외상매출금')[:2] == ('10800', '외상매출금') and CM.split_account('제)원재료비')[2] == '제')
    return C.done()


if __name__ == '__main__':
    sys.exit(main())
