# -*- coding: utf-8 -*-
"""연결 착수 단계: 계산 전에 사용자에게 여쭐 질문, 자료요청목록, 받은 자료 점검.

usage
  python consol_intake.py questions [--answers <답변.json>] [--md]
      착수 질문을 JSON 으로 출력한다. --answers 를 주면 이미 답한 질문과 전기 정산표로 확인할 질문을 빼고
      다음에 여쭐 질문(4개 묶음)과 전기 정산표 값 확인 문구를 낸다. --md 는 references/착수질문.md 본문.
  python consol_intake.py plan <답변.json> <출력 폴더>
      <출력>/자료요청목록_<당기말>.xlsx   사용자에게 보내는 목록(RFI정리 스킬 감사 Data Request 양식 호환)
      <출력>/입력폴더/                    run_consol.py template 으로 만든 입력 폴더(착수 답변 값만 미리 채움)
      <출력>/_작업/정책초안.json           consol_policy 필드명 그대로. 답이 없으면 null 과 재질문 표시
      <출력>/_작업/자료요청_매핑.json      목록 번호별 입력 폴더 파일·시트, 관련 질문(내부용)
  python consol_intake.py check <입력 폴더> <답변.json> [--out <폴더>]
      받은 자료가 착수 답변과 맞는지 계산 전에 점검한다. 사용자에게는 "추가로 부탁드릴 자료"만 보인다.
      내부 등급: 중대(계산하면 틀림, exit 1), 보완(추가 요청, exit 0), 검토(엔진 처리 한계 안내, exit 0).
      --out 이 있으면 <out>/추가자료요청_<당기말>.xlsx 와 <out>/_작업/점검결과.json 을 쓴다.

답변 JSON: 질문 ID 를 키로 한다. 값이 null, "", "모름", "확인 필요" 면 미답변으로 보고 다시 여쭌다.
전기 정산표에서 읽은 값은 "_전기정산표": {"읽은 질문": [...], "확인된 질문": [...]} 로 표시한다.
엔진 계산 파일은 읽기만 한다(consol_io.read_folder, consol_policy.FIELDS, consol_io.SCHEMA).
"""
import datetime as dt
import json
import os
import re
import subprocess
import sys
from collections import defaultdict

sys.dont_write_bytecode = True
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import consol_paths  # noqa: E402

FONT = '나눔바른고딕'
UNKNOWN = (None, '', '모름', '확인 필요', '확인필요', '미정')
IFRS, GAAP = 'K-IFRS', '일반기업회계기준'

# ====================================================================== 질문
# 키: id, 층, 묶음(같은 묶음 = 한 번에 여쭙는 4개 이내), 주제, 질문, 선택지, 복수, 형식, 조건(설명), 전기확인, 확인문구, 매핑
# 형식: 선택(선택지 중), 복수(선택지 여러 개), 날짜, 숫자, 표(대화로 직접 여쭙는 목록)
# 전기확인: 전기 최종 연결정산표를 받으면 그 파일에서 읽고 사용자 확인만 받는 질문
Q = [
    # ------------------------------------------------------------------ 1차
    dict(id='Q01', 층='1차', 묶음=1, 주제='전기 최종 연결정산표',
         질문='전기 최종 연결정산표가 있으시면 먼저 보내 주시겠어요? 연결조정분개와 연결재무제표가 들어 있는 파일이면 됩니다.',
         선택지=['있음(보내 드림)', '이번이 최초 연결', '전기 연결은 했으나 정산표 없음'], 형식='선택',
         조건='항상', 전기확인=False,
         매핑=['04_전기연결 개시 자료(정산표에서 옮김)', '정산표가 있으면 Q06~Q10, C15, C16 은 정산표에서 읽고 확인만 받음']),
    dict(id='Q02', 층='1차', 묶음=1, 주제='적용 회계기준',
         질문='적용하시는 회계기준을 알려 주시겠어요?', 선택지=['K-IFRS', '일반기업회계기준'], 형식='선택',
         조건='항상', 전기확인=False,
         매핑=['00 설정 적용기준', '정책 필드 전체의 기준별 기본값']),
    dict(id='Q03', 층='1차', 묶음=1, 주제='보고기간',
         질문='이번 연결재무제표는 어느 기간 기준인가요?', 선택지=['연간', '반기', '분기'], 형식='선택',
         조건='항상', 전기확인=False, 매핑=['00 설정 기준일1~6 구성']),
    dict(id='Q05', 층='1차', 묶음=1, 주제='비교기간',
         질문='비교 표시할 기간은 몇 개로 할까요?', 선택지=['전기 1개', '전기와 전전기 2개', '비교 없음'], 형식='선택',
         조건='항상', 전기확인=False, 매핑=['00 설정 기준일 개수']),
    dict(id='Q04', 층='1차', 묶음=0, 주제='당기 기준일',
         질문='당기 기준일을 알려 주시겠어요? 예를 들어 2026-12-31 처럼 주시면 됩니다.', 선택지=[], 형식='날짜',
         조건='항상', 전기확인=False, 매핑=['00 설정 마지막 기준일', '00 설정 회계연도 시작월(지배기업 결산월 다음 달)']),
    dict(id='Q06', 층='1차', 묶음=0, 주제='연결범위',
         질문='연결 대상 종속기업을 알려 주시겠어요? 회사별 지분율, 취득일, 기능통화, 법인세율을 함께 주시면 됩니다.',
         선택지=[], 형식='표', 조건='항상', 전기확인=True,
         확인문구='전기 연결정산표 기준으로 종속기업과 지분율, 취득일을 정리했습니다. 당기에도 이대로 보면 될까요?',
         매핑=['00 회사 시트 회사코드·구분·기능통화·법인세율·지배기업 지분율·취득일', '00 설정 지배기업 회사코드·표시통화·연결실체명']),
    dict(id='Q07', 층='1차', 묶음=2, 주제='관계기업·공동기업',
         질문='지분법을 적용하는 관계기업이나 공동기업도 있나요?', 선택지=['없음', '있음'], 형식='선택',
         조건='항상', 전기확인=True,
         확인문구='전기 연결정산표의 관계기업 지분법 내역을 그대로 이어 보면 될까요?',
         매핑=['00 회사 시트 구분 관계기업·공동기업 행', '00 관계기업 시트']),
    dict(id='Q08', 층='1차', 묶음=2, 주제='종속기업투자 처리',
         질문='지배기업 별도재무제표에서 종속기업투자는 어떻게 처리하고 계신가요?', 선택지=['원가법', '지분법'], 형식='선택',
         조건='종속기업 있음', 전기확인=True,
         확인문구='전기 연결정산표를 보면 종속기업투자를 {값}으로 처리하신 것으로 보입니다. 맞을까요?',
         매핑=['00 회사 시트 21열 투자주식 장부 기준', '정책 investment_basis', '지분법이면 00 지분법 시트']),
    dict(id='Q09', 층='1차', 묶음=2, 주제='비지배지분 측정',
         질문='비지배지분은 어떻게 측정하셨나요?', 선택지=['비례지분', '공정가치'], 형식='선택',
         조건='K-IFRS 이고 종속기업 있음', 전기확인=True,
         확인문구='전기 연결정산표 기준으로 비지배지분을 {값}으로 측정하신 것으로 보입니다. 맞을까요?',
         매핑=['정책 nci_measurement(proportionate, fair_value)']),
    dict(id='Q11', 층='1차', 묶음=2, 주제='종속기업 취득·처분',
         질문='당기 중 종속기업을 새로 취득하거나 처분하신 건이 있나요?',
         선택지=['없음', '신규 취득', '일부 처분', '지배력 상실'], 형식='복수',
         조건='항상', 전기확인=False,
         매핑=['신규 취득: 00 회사 시트 당기 취득일 행', '일부 처분·지배력 상실: 00 지분변동 시트', '정책 goodwill_on_partial_disposal, loss_of_control_*']),
    dict(id='Q10', 층='1차', 묶음=0, 주제='영업권 내용연수',
         질문='영업권 내용연수를 종속기업별로 알려 주시겠어요? 일반기업회계기준에서는 회사가 정하는 값이라 여쭙습니다. '
              '처음 연결하시는 경우 취득일부터 누적 상각하므로 인수하신 종속기업만 주시면 됩니다.',
         선택지=[], 형식='표', 조건='일반기업회계기준이고 종속기업 있음(최초 연결이면 인수 종속기업만)', 전기확인=True,
         확인문구='전기 연결정산표의 영업권 상각 내역으로 보면 내용연수가 {값}년입니다. 당기에도 같게 볼까요?',
         매핑=['00 회사 시트 20열 영업권 내용연수(년)', '정책 파라미터 goodwill_useful_life_years',
               '최초 연결이면 취득일부터 누적 상각(일반기업회계기준 제12장 문단 12.32, 20년 이내 정액). 설립 종속기업은 영업권 없음']),
    dict(id='Q12', 층='1차', 묶음=3, 주제='그 밖의 지분 변동',
         질문='그 밖에 당기 중 지분 변동이 있었나요?', 선택지=['없음', '추가 취득', '증자·감자', '단계 취득'], 형식='복수',
         조건='항상', 전기확인=False, 매핑=['00 지분변동 시트 유형 추가취득·유상증자·유상감자·단계취득']),
    dict(id='Q13', 층='1차', 묶음=3, 주제='결산일 차이',
         질문='종속기업 중 결산일이 지배기업과 다른 곳이 있나요?', 선택지=['모두 같음', '3개월 이내 차이', '3개월 초과 차이'], 형식='선택',
         조건='종속기업 있음', 전기확인=False, 매핑=['정책 reporting_date_gap_max_months(엔진 범위 밖, 종속기업 결산일 = 지배기업 결산일 가정)']),
    dict(id='Q14', 층='1차', 묶음=3, 주제='회계정책 통일',
         질문='종속기업 회계정책이 지배기업과 다른 부분이 있나요?', 선택지=['모두 같음', '다른 부분 있음'], 형식='선택',
         조건='종속기업 있음', 전기확인=False, 매핑=['정책 policy_alignment_exception', '다르면 종속기업 잔액을 조정 후 입력']),
    dict(id='Q15', 층='1차', 묶음=3, 주제='연결현금흐름표',
         질문='연결현금흐름표도 함께 작성할까요?', 선택지=['작성', '작성하지 않음'], 형식='선택',
         조건='항상', 전기확인=False, 매핑=['01 CF 시트', '02 CF내부거래 시트']),
    # ------------------------------------------------------------------ 1차 연결범위 판단 묶음(S00~S08)
    # 전기 최종 연결정산표가 있으면 범위는 정산표에서 읽고 S00(바뀐 점)만 여쭙는다. 바뀐 점이 있을 때만 S01~S08 을 여쭙는다
    dict(id='S00', 층='1차', 묶음=4, 주제='연결범위 변동',
         질문='전기 연결정산표의 연결범위에서 당기에 지배 판단이 바뀌었거나 새로 검토하실 회사가 있나요?',
         선택지=['바뀐 점 없음', '바뀐 점 있음'], 형식='선택', 조건='Q01 있음이고 종속기업 있음', 전기확인=False,
         매핑=['범위는 전기 정산표에서 읽음', '바뀐 점 있음이면 S01~S08 을 여쭘']),
    dict(id='S01', 층='1차', 묶음=5, 주제='연결 작성 면제',
         질문='지배기업이 다른 회사의 종속기업이고, 그 상위 지배기업이 공개된 연결재무제표를 작성하고 있나요?',
         선택지=['해당 없음', '해당함(면제 검토)', '해당하지만 작성'], 형식='선택', 조건='종속기업 있음(전기 정산표가 있으면 S00 바뀐 점 있음)',
         전기확인=False,
         매핑=['K-IFRS 제1110호 문단 4(1) 네 요건 모두 충족 시 면제 가능, 투자기업은 제1110호 문단 4B',
               '일반기업회계기준 제4장 문단 4.3(지배기업 자체가 종속기업이고 상위 지배기업이 일반 목적 연결재무제표 작성. 금융업·보험업은 면제 없음)',
               '정책 consolidation_exemption(엔진 범위 밖, 입력 전 점검)']),
    dict(id='S02', 층='1차', 묶음=5, 주제='과반 미달 지배',
         질문='의결권 과반을 보유하지 않으시지만 지배하고 계신 회사가 있나요?', 선택지=['없음', '있음'], 형식='선택',
         조건='S01 과 같음', 전기확인=False,
         매핑=['K-IFRS 제1110호 문단 B38, B39', '일반기업회계기준 제4장 문단 4.5', '있으면 00 회사 시트 구분 종속(지분율은 실제 소유지분율)과 지배력 판단 근거 칸']),
    dict(id='S03', 층='1차', 묶음=5, 주제='잠재적 의결권',
         질문='전환사채, 신주인수권, 콜옵션처럼 행사하면 의결권이 생기는 권리를 회사나 다른 주주가 보유한 투자처가 있나요?',
         선택지=['없음', '있음'], 형식='선택', 조건='S01 과 같음', 전기확인=False,
         매핑=['K-IFRS 제1110호 문단 B47(실질적인 권리만 고려, 제1110호 문단 B22)', '일반기업회계기준 제4장 문단 4.8(손익 배분은 현재 소유지분율)',
               '엔진은 회사 시트 지분율로 배분']),
    dict(id='S04', 층='1차', 묶음=5, 주제='대리인 관계',
         질문='다른 투자자를 대신해 운용만 하시는 회사나, 운용사에 맡겨 두신 투자처가 있나요?', 선택지=['없음', '있음'], 형식='선택',
         조건='S01 과 같음', 전기확인=False, 매핑=['K-IFRS 제1110호 문단 B58(본인·대리인)', '대리인이면 연결하지 않음']),
    dict(id='S05', 층='1차', 묶음=6, 주제='SPC·펀드',
         질문='특정 목적으로 세운 회사(SPC)나 출자하신 펀드·조합이 있나요?', 선택지=['없음', 'SPC 있음', '펀드·조합 있음', '둘 다 있음'],
         형식='선택', 조건='S01 과 같음', 전기확인=False,
         매핑=['K-IFRS 제1110호 문단 B19(특별한 관계의 징후)', '일반기업회계기준 제4장 문단 4.4, 4.6(특수목적기업)',
               '지배하면 00 회사 시트 종속 행(지분 0% 면 지분율 0)과 지배력 판단 근거 칸']),
    dict(id='S06', 층='1차', 묶음=6, 주제='청산·매각 예정 종속기업',
         질문='청산이나 매각을 앞둔 종속기업이 있나요?', 선택지=['없음', '청산 예정', '매각 예정'], 형식='선택',
         조건='S01 과 같음', 전기확인=False,
         매핑=['K-IFRS 제1110호 문단 20(지배력을 상실할 때까지 연결)', '청산 예정은 그대로 연결',
               '매각예정 분류 표시는 엔진 미지원(수기조정 안내)']),
    dict(id='S07', 층='1차', 묶음=6, 주제='중요성으로 제외하는 회사',
         질문='규모가 작아 연결에서 빼고자 하시는 종속기업이 있나요?', 선택지=['없음', '있음'], 형식='선택',
         조건='S01 과 같음', 전기확인=False,
         매핑=['K-IFRS 제1008호 문단 8(적용효과가 중요하지 않으면 회계정책을 적용하지 않을 수 있음) [적용 판단: 유추]',
               '제외 회사는 00 회사 시트에 넣지 않음. 연결 제외를 직접 정한 문단은 확인 불가(원문 미확인)']),
    dict(id='S08', 층='1차', 묶음=6, 주제='관계기업 지분법 예외',
         질문='관계기업이나 공동기업 투자 중 매각예정이거나, 벤처캐피탈·펀드 형태로 보유해 공정가치로 측정하시는 것이 있나요?',
         선택지=['없음', '매각예정', '공정가치 측정', '둘 다 있음'], 형식='선택',
         조건='관계기업 있음(전기 정산표가 있으면 S00 바뀐 점 있음)', 전기확인=False,
         매핑=['K-IFRS 제1028호 문단 17(면제 지배기업), 제1028호 문단 18(벤처캐피탈 등 공정가치 선택), 제1028호 문단 20(매각예정)',
               '일반기업회계기준 관계기업 지분법 예외 문단은 확인 불가(원문 미확인)',
               '매각예정·공정가치 측정은 엔진 미지원(수기조정 안내)']),
    # ------------------------------------------------------------------ 1차 최초 연결 묶음(F01~F06)
    # Q01 이 최초 연결이거나 전기 연결은 했으나 정산표가 없을 때만 여쭙는다. 이미 답하신 회사·항목은 다시 여쭙지 않는다
    dict(id='F01', 층='1차', 묶음=0, 주제='설립·인수 구분',
         질문='종속기업마다 회사가 직접 설립해 출자하신 곳인지, 다른 주주에게서 인수하신 곳인지 알려 주시겠어요? '
              '설립하신 곳은 설립일과 출자액만 주시면 됩니다.',
         선택지=[], 형식='표', 조건='최초 연결(또는 전기 정산표 없음)이고 종속기업 있음', 전기확인=False,
         매핑=['설립: 00 회사 시트 취득일 = 설립일, 취득대가 = 출자액, 비고 설립 출자. 00 취득시 자본 자본금 = 출자액(영업권·PPA 없음)',
               '인수: F02 로 취득일·취득대가·PPA 유무를 여쭘', '답변 {종속기업 코드: "설립" 또는 {구분, 설립일, 출자액}}']),
    dict(id='F02', 층='1차', 묶음=0, 주제='인수 종속기업 취득 정보',
         질문='인수하신 종속기업마다 취득일, 취득대가, 취득 때 공정가치 평가(PPA) 보고서가 있는지 알려 주시겠어요?',
         선택지=[], 형식='표', 조건='F01 인수 종속기업 있음', 전기확인=False,
         매핑=['00 회사 시트 취득일·취득대가', '03 PPA 시트(있음)', '없음이면 F03 으로 처리 판단을 여쭘',
               '답변 {종속기업 코드: {취득일, 취득대가, PPA(있음/없음)}}. Q06 에 이미 있는 취득일·취득대가는 다시 여쭙지 않음']),
    dict(id='F03', 층='1차', 묶음=7, 주제='평가 보고서 없는 인수 건',
         질문='공정가치 평가 보고서가 없는 인수 건은 취득일 공정가치와 장부금액의 차이를 어떻게 보면 좋을까요? 회계사님 판단이 필요한 부분이라 여쭙습니다.',
         선택지=['취득일 장부금액을 공정가치로 봄', '사후에 공정가치 평가를 받음'], 형식='선택',
         조건='F02 PPA 없음인 인수 종속기업 있음', 전기확인=False,
         매핑=['장부금액: 03 PPA 시트 행 없이 계산(가정 목록에 표시)', '사후 평가: 03 PPA 시트 필요(자료요청 사후 공정가치 평가 결과)',
               '정한 문단은 확인 불가(원문 미확인). 엔진이 대신 정하지 않음']),
    dict(id='F04', 층='1차', 묶음=7, 주제='개시 전 지분 변동',
         질문='종속기업을 설립하거나 인수하신 뒤 전기말까지 추가 취득, 일부 처분, 증자나 감자 같은 지분 변동이 있었나요?',
         선택지=['없음', '있음', '잘 모름(원장으로 찾아 주기를 원함)'], 형식='선택',
         조건='최초 연결(또는 전기 정산표 없음)이고 종속기업 있음', 전기확인=False,
         매핑=['있음: 자료요청 취득 이후 지분 변동 명세(주주명부 변동 이력), 00 지분변동 시트 개시 전 행',
               '잘 모름: 지배기업 투자주식 계정별 원장을 취득일부터 받아 원천 스캔 equity --history 로 이력 초안']),
    dict(id='F05', 층='1차', 묶음=7, 주제='비교 전기 연결 표시',
         질문='비교 표시하는 전기 재무제표도 연결 기준으로 함께 작성할까요? 처음 연결하시는 해에도 비교 전기는 연결 기준으로 보여 드리는 것을 기본으로 두고 있습니다. 괜찮으실까요?',
         선택지=['예(기본)', '아니요'], 형식='선택', 조건='최초 연결(또는 전기 정산표 없음)이고 비교기간 있음', 전기확인=False,
         매핑=['예: 00 설정 기준일에 전기말 포함, 자료요청 전기말 회사별 시산표·내부거래', '답 전에는 예로 두고 정책초안 가정에 표시',
               'K-IFRS 제1001호 문단 38(전기 비교정보 표시. 제1118호 시행 전 기준)']),
    dict(id='F06', 층='1차', 묶음=7, 주제='해외 종속기업 자본 환율 이력',
         질문='해외 종속기업의 취득일(설립일) 환율과 그 뒤 연도별 이익잉여금 증감에 적용한 환율 이력을 갖고 계신가요?',
         선택지=['있음', '일부만 있음', '없음'], 형식='선택', 조건='최초 연결(또는 전기 정산표 없음)이고 해외 종속기업 있음', 전기확인=False,
         매핑=['있음: 자료요청 자본 항목별 환율 이력, 00 회사 시트 취득일 환율, 05 환율 자본환율 시트', '없음·일부: 엔진 근사 환산(정책초안 가정에 표시)']),
    # ------------------------------------------------------------------ 2차
    dict(id='C01', 층='2차', 묶음=11, 주제='환율 출처',
         질문='외화 환산에 쓰실 환율 출처를 알려 주시겠어요?', 선택지=['서울외국환중개 매매기준율', '한국은행 고시', '회사 적용 환율'], 형식='선택',
         조건='해외 종속기업 또는 관계기업 있음', 전기확인=False, 매핑=['05 환율 시트 비고(출처)']),
    dict(id='C02', 층='2차', 묶음=11, 주제='평균환율 산정',
         질문='기간 평균환율은 어떻게 산정하시나요?', 선택지=['월평균의 단순평균', '일별 환율 평균', '회사 산정값'], 형식='선택',
         조건='해외 종속기업 또는 관계기업 있음', 전기확인=False, 매핑=['05 환율 시트 기간 평균환율']),
    dict(id='C03', 층='2차', 묶음=11, 주제='내부거래 유형 1',
         질문='연결회사 간 거래 중 해당하는 것을 골라 주시겠어요?', 선택지=['채권채무', '매출·매입', '기말 내부 재고', '유형자산 거래'], 형식='복수',
         조건='종속기업 또는 관계기업 있음', 전기확인=False,
         매핑=['02 채권채무', '02 수익비용', '02 미실현_재고', '02 미실현_유형자산']),
    dict(id='C04', 층='2차', 묶음=11, 주제='내부거래 유형 2',
         질문='아래 연결회사 간 거래도 있는지 알려 주시겠어요?', 선택지=['배당', '대여금·이자', '사채·리스', '대손충당금'], 형식='복수',
         조건='종속기업 또는 관계기업 있음', 전기확인=False,
         매핑=['02 배당', '02 채권채무·수익비용(대여금·이자)', '02 내부사채·내부리스', '02 내부충당금']),
    dict(id='C05', 층='2차', 묶음=12, 주제='내부 재고 이익률',
         질문='내부 재고의 미실현이익은 어떤 이익률로 계산할까요?', 선택지=['판매회사 매출총이익률', '품목별 이익률', '회사 산정 명세'], 형식='선택',
         조건='C03 기말 내부 재고', 전기확인=False, 매핑=['02 미실현_재고 매출총이익률']),
    dict(id='C06', 층='2차', 묶음=12, 주제='취득 공정가치 평가',
         질문='취득 건의 공정가치 평가(PPA) 보고서가 있나요?', 선택지=['있음', '작성 중', '공정가치 차액 없음'], 형식='선택',
         조건='당기 신규 취득, 또는 전기 정산표 없이 종속기업 있음', 전기확인=False, 매핑=['03 PPA 시트', '03 측정기간조정 시트(작성 중이면 잠정 금액)']),
    dict(id='C07', 층='2차', 묶음=12, 주제='취득대가 구성',
         질문='취득대가에 현금 외 항목이 있나요?', 선택지=['현금만', '조건부대가', '주식 교부', '취득부대비용 자본화'], 형식='복수',
         조건='C06 과 같음', 전기확인=False, 매핑=['00 취득대가 시트(취득관련원가는 금액과 그중 당기에 실제 지급한 금액 칸)', '00 조건부대가 시트']),
    dict(id='C08', 층='2차', 묶음=12, 주제='일부 처분 시 영업권',
         질문='일부 처분 시 영업권은 어떻게 처리하시나요?', 선택지=['비지배지분으로 대체', '처분 비율만큼 제거'], 형식='선택',
         조건='일반기업회계기준이고 Q11 일부 처분', 전기확인=False,
         매핑=['정책 goodwill_on_partial_disposal(nci_transfer, pro_rata)']),
    dict(id='C09', 층='2차', 묶음=13, 주제='잔여 지분 분류',
         질문='처분 후 남은 지분은 어떻게 분류하시나요?', 선택지=['관계기업', '공동기업', '기타포괄손익 공정가치', '당기손익 공정가치'], 형식='선택',
         조건='Q11 지배력 상실', 전기확인=False, 매핑=['00 지분변동 지배력상실 행 잔여지분 분류']),
    dict(id='C10', 층='2차', 묶음=13, 주제='지배력 상실 시 기타포괄손익',
         질문='지배력 상실 때 종속기업 관련 기타포괄손익은 어떻게 처리하시나요?', 선택지=['처분 비율만큼', '전액'], 형식='선택',
         조건='일반기업회계기준이고 Q11 지배력 상실', 전기확인=False, 매핑=['정책 loss_of_control_oci(pro_rata, full)']),
    dict(id='C11', 층='2차', 묶음=13, 주제='단계 취득 이전 보유지분',
         질문='단계 취득 전 보유하던 지분은 어떻게 분류하고 계셨나요?', 선택지=['관계기업', '기타포괄손익 공정가치', '당기손익 공정가치'], 형식='선택',
         조건='Q12 단계 취득', 전기확인=False, 매핑=['00 지분변동 단계취득 칸 이전 보유지분 분류', '정책 step_acq_remeasure_to']),
    dict(id='C12', 층='2차', 묶음=13, 주제='전기 이월 자료',
         질문='전기 연결 작업 때 남겨 두신 연결 이월 자료가 있나요?', 선택지=['있음', '없음'], 형식='선택',
         조건='Q01 있음', 전기확인=False, 매핑=['04_전기연결 연결이월_<전기말>.json. 없으면 전기 정산표로 개시 자료를 옮김']),
    dict(id='C13', 층='2차', 묶음=14, 주제='전기 연결감사보고서',
         질문='전기 연결감사보고서도 함께 받을 수 있을까요?', 선택지=['보내 드림', '아직 없음'], 형식='선택',
         조건='Q01 최초 연결이 아님', 전기확인=False, 매핑=['04_전기연결 개시자본.xlsx 대사']),
    dict(id='C14', 층='2차', 묶음=14, 주제='투자 관련 이연법인세',
         질문='종속기업투자 관련 이연법인세를 인식하고 계신가요?', 선택지=['인식하지 않음', '인식함'], 형식='선택',
         조건='종속기업 있음', 전기확인=False, 매핑=['00 회사 시트 15~17열 투자 일시적차이 인식·세무기준액·세율', '이월 자료가 없으면 00 회사 시트 26·27번째 칸(기초 잔액, 그중 기타포괄손익 인식분)',
                                       '정책 outside_basis_downstream(장부금액에서 하향 미실현 차감, 기본 none. 회계사 판단 사항이라 여쭙지 않고 run 전 알림)']),
    dict(id='C15', 층='2차', 묶음=14, 주제='간접 보유',
         질문='종속기업이 다른 종속기업 지분을 보유하는 구조가 있나요?', 선택지=['없음', '있음'], 형식='선택',
         조건='종속기업 있음', 전기확인=True, 확인문구='전기 연결정산표 기준으로 지배구조를 {값}로 보았습니다. 맞을까요?',
         매핑=['00 소유관계 시트']),
    dict(id='C16', 층='2차', 묶음=14, 주제='종속기업 우선주',
         질문='종속기업이 발행한 우선주나 전환증권이 있나요?', 선택지=['없음', '있음'], 형식='선택',
         조건='종속기업 있음', 전기확인=True, 확인문구='전기 연결정산표 기준으로 종속기업 우선주는 {값}으로 보았습니다. 맞을까요?',
         매핑=['00 우선주·우선주기간 시트']),
    dict(id='C17', 층='2차', 묶음=15, 주제='영업권 손상',
         질문='당기에 영업권 손상이나 별도재무제표의 종속기업투자 손상을 인식하셨거나 검토 중인 건이 있나요?', 선택지=['없음', '있음', '검토 중'], 형식='선택',
         조건='종속기업 있음', 전기확인=False, 매핑=['03 영업권손상 시트', '00 회사 시트 24·25번째 칸(지배기업 장부 종속기업투자 손상차손 계정·손상차손누계액 계정)']),
    dict(id='C18', 층='2차', 묶음=15, 주제='이자·배당 현금흐름 분류',
         질문='이자와 배당의 현금흐름은 어느 활동으로 분류하시나요?',
         선택지=['회사 재무제표대로', '모두 영업활동', '수취는 투자, 지급은 재무'], 형식='선택',
         조건='K-IFRS 이고 Q15 작성', 전기확인=False,
         매핑=['정책 cf_interest_dividend(company_input, all_operating, investing_financing)']),
    dict(id='C19', 층='2차', 묶음=15, 주제='해외 종속기업 작성기준',
         질문='해외 종속기업 재무제표는 어떤 기준으로 받으시나요?', 선택지=['연결 기준으로 조정된 것', '현지 기준 그대로'], 형식='선택',
         조건='일반기업회계기준이고 해외 종속기업 있음', 전기확인=False, 매핑=['정책 allow_local_gaap_foreign_sub(no, yes)']),
    dict(id='C20', 층='2차', 묶음=15, 주제='중소기업 특례',
         질문='중소기업회계처리 특례를 적용하시나요?', 선택지=['적용하지 않음', '적용함'], 형식='선택',
         조건='일반기업회계기준', 전기확인=False, 매핑=['정책 sme_flags(none, sme)']),
    dict(id='C21', 층='2차', 묶음=16, 주제='세율 변경·자본 항목 대체',
         질문='당기나 비교 기간에 아래에 해당하는 내용이 있었는지 알려 주시겠어요?',
         선택지=['없음', '이연법인세에 적용하는 세율 변경', '지배기업의 준비금 전입이나 이익소각', '기타포괄손익의 이익잉여금 대체'],
         형식='복수', 조건='종속기업 있음', 전기확인=False, 매핑=['03 기간별세율 시트', '00 지배기업자본변동 시트']),
]
QBY = {q['id']: q for q in Q}


# ====================================================================== 답변 해석
def _blank(v):
    if isinstance(v, str):
        return v.strip() in UNKNOWN
    if isinstance(v, (list, dict)):
        return len(v) == 0
    return v is None


def _d(v):
    if v is None or v == '':
        return None
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    try:
        return dt.date.fromisoformat(str(v)[:10])
    except ValueError:
        return None


def _sel(v):
    """선택·복수 답을 문자열 목록으로."""
    if _blank(v):
        return []
    if isinstance(v, dict):
        v = v.get('유형', v.get('값', []))
    if isinstance(v, str):
        return [v.strip()]
    return [str(x).strip() for x in v]


class Ctx:
    """답변에서 나온 판단 값."""

    def __init__(self, ans):
        self.a = ans or {}
        a = self.a
        self.prior = s(a.get('Q01'))                      # 있음(보내 드림) / 이번이 최초 연결 / 전기 연결은 했으나 정산표 없음
        self.has_prior_wp = self.prior.startswith('있음')
        self.first = self.prior.startswith('이번이 최초')
        self.no_wp = self.prior.startswith('전기 연결은 했으나')
        self.initial = self.first or self.no_wp            # 최초 연결 묶음(F01~F06)을 여쭙는 경우
        self.prior_unknown = _blank(a.get('Q01'))
        self.f05 = s(a.get('F05'))
        self.cmp_consol = not self.f05.startswith('아니')  # 비교 전기 연결 표시(답 전 기본 예)
        std = s(a.get('Q02'))
        self.std = IFRS if std.upper().replace(' ', '') in ('K-IFRS', 'KIFRS', 'IFRS') else (GAAP if std in (GAAP, '일반', 'K-GAAP', 'KGAAP') else None)
        self.period = s(a.get('Q03')) or None
        self.end = _d(a.get('Q04'))
        ncmp = s(a.get('Q05'))
        self.ncmp = {'전기 1개': 1, '전기와 전전기 2개': 2, '비교 없음': 0}.get(ncmp)
        if self.ncmp is None and isinstance(a.get('Q05'), (int, float)):
            self.ncmp = int(a['Q05'])
        sc = a.get('Q06') if isinstance(a.get('Q06'), dict) else {}
        self.scope = sc
        self.parent = sc.get('지배기업') or {}
        self.subs = list(sc.get('종속기업') or [])
        self.subs_known = not _blank(a.get('Q06'))
        self.ccy = s(sc.get('표시통화')) or 'KRW'
        q7 = a.get('Q07')
        self.assoc = list(q7.get('목록') or []) if isinstance(q7, dict) else []
        self.assoc_flag = (s(q7.get('여부')) if isinstance(q7, dict) else s(q7)) or None
        self.has_assoc = self.assoc_flag == '있음' or bool(self.assoc)
        self.fy_start_month = int(self.parent.get('회계연도 시작월') or (self.end.month % 12 + 1 if self.end and self.period == '연간' else 1))
        self.basis = s(a.get('Q08')) or None
        self.nci = s(a.get('Q09')) or None
        self.gw_life = a.get('Q10') if isinstance(a.get('Q10'), dict) else {}
        self.chg = _sel(a.get('Q11'))
        self.chg_other = _sel(a.get('Q12'))
        self.events = []
        for k in ('Q11', 'Q12'):
            v = a.get(k)
            if isinstance(v, dict):
                self.events += list(v.get('내역') or [])
        self.gap = s(a.get('Q13')) or None
        self.policy_diff = s(a.get('Q14')) or None
        self.cf = s(a.get('Q15')) or None
        self.ic = set(_sel(a.get('C03'))) | set(_sel(a.get('C04')))
        self.ic_known = not (_blank(a.get('C03')) and _blank(a.get('C04')))
        pr = a.get('_전기정산표') or {}
        self.read_prior = set(pr.get('읽은 질문') or [])
        self.confirmed = set(pr.get('확인된 질문') or [])
        self.dates = expected_dates(self)
        self.scope_changed = s(a.get('S00')) == '바뀐 점 있음'

    # ---------------------------------------------------------------- 판단
    def answered(self, qid):
        if qid == 'F01' and self.subs_known:
            return all(self.origin(s(x.get('코드'))) for x in self.subs)
        if qid == 'F02' and self.subs_known:
            return not self.f02_missing()
        if qid == 'Q10' and self.initial and self.subs_known and isinstance(self.a.get('Q10'), dict):
            return all(not _blank(self.gw_life.get(k)) for k in self.gw_subs())
        return not _blank(self.a.get(qid))

    # ---------------------------------------------------------------- 최초 연결
    def _sub(self, k):
        return next((x for x in self.subs if s(x.get('코드')) == k), {})

    def _f(self, qid, k):
        v = self.a.get(qid)
        return v.get(k) if isinstance(v, dict) else None

    def origin(self, k):
        """종속기업 k 의 설립·인수 구분('설립'/'인수'). 모르면 None. F01 답 > Q06 행 '취득형태'."""
        v = self._f('F01', k)
        if isinstance(v, dict):
            v = v.get('구분')
        v = s(v) or s(self._sub(k).get('취득형태'))
        if v.startswith('설립'):
            return '설립'
        if v.startswith(('인수', '취득')):
            return '인수'
        return None

    def founded(self):
        return [s(x.get('코드')) for x in self.subs if self.origin(s(x.get('코드'))) == '설립']

    def found_info(self, k):
        """설립 종속기업의 (설립일, 출자액). F01 답 > Q06 행 취득일·취득대가."""
        v = self._f('F01', k)
        v = v if isinstance(v, dict) else {}
        x = self._sub(k)
        d = _d(v.get('설립일')) or _d(x.get('설립일')) or _d(x.get('취득일'))
        amt = v.get('출자액', x.get('출자액', x.get('취득대가')))
        return d, (None if _blank(amt) else amt)

    def acq_info(self, k):
        """인수 종속기업의 dict(취득일, 취득대가, PPA). F02 답 > Q06 행."""
        v = self._f('F02', k)
        v = v if isinstance(v, dict) else {}
        x = self._sub(k)
        d = _d(v.get('취득일')) or _d(x.get('취득일'))
        amt = v.get('취득대가', x.get('취득대가'))
        ppa = s(v.get('PPA')) or s(x.get('PPA'))
        ppa = '있음' if ppa.startswith('있') else ('없음' if ppa.startswith('없') else None)
        return dict(취득일=d, 취득대가=None if _blank(amt) else amt, PPA=ppa)

    def acquired(self):
        """인수 종속기업(설립이 아니라고 답하셨거나 아직 모르는 곳 포함)."""
        return [s(x.get('코드')) for x in self.subs if self.origin(s(x.get('코드'))) != '설립']

    def f02_missing(self):
        return [k for k in self.acquired() if self.origin(k) == '인수'
                and any(v is None for v in self.acq_info(k).values())]

    def no_ppa(self):
        """PPA 보고서가 없다고 하신 인수 종속기업."""
        return [k for k in self.acquired() if self.origin(k) == '인수' and self.acq_info(k)['PPA'] == '없음']

    def no_ppa_choice(self, k):
        """평가 보고서 없는 인수 건 처리('장부금액'/'사후 평가'/None)."""
        v = self.a.get('F03')
        if isinstance(v, dict):
            v = v.get(k)
        v = s(v)
        return '장부금액' if v.startswith('취득일 장부금액') else ('사후 평가' if v.startswith('사후') else None)

    def gw_subs(self):
        """영업권 내용연수가 필요한 종속기업. 최초 연결이면 설립 종속기업은 빼고 인수 종속기업만."""
        if self.initial:
            return self.acquired()
        return [s(x.get('코드')) for x in self.subs]

    def foreign_subs(self):
        f = self.foreign()
        if f is None:
            return None
        sc = {s(x.get('코드')) for x in self.subs}
        return [k for k, _ in f if k in sc]

    def prior_end(self):
        st = self.fy_start()
        return st - dt.timedelta(days=1) if st else None

    @property
    def has_subs(self):
        return bool(self.subs) or not self.subs_known     # 모르면 있다고 보고 묻는다

    def fy_start(self, d=None):
        d = d or self.end
        if d is None:
            return None
        m = self.fy_start_month
        y = d.year if d.month >= m else d.year - 1
        return dt.date(y, m, 1)

    def foreign(self):
        """해외(기능통화 != 표시통화) 회사 목록 [(코드, 통화)]. 모르면 None."""
        if not self.subs_known:
            return None
        out = []
        for c in self.subs + self.assoc:
            f = s(c.get('기능통화')) or self.ccy
            if f != self.ccy:
                out.append((s(c.get('코드')), f))
        return out

    def new_subs(self):
        """당기 신규 취득 종속기업 코드(취득일이 당기 회계연도 시작일 이후)."""
        st = self.fy_start()
        out = [s(c.get('코드')) for c in self.subs if st and _d(c.get('취득일')) and _d(c.get('취득일')) >= st]
        return out

    def acq_subs(self):
        """취득 원천 자료(주식매매계약, 취득일 재무제표, PPA)가 필요한 종속기업. 전기 정산표가 있으면 당기 신규만."""
        fd = set(self.founded())                          # 설립 종속기업은 취득 원천 자료를 요청하지 않는다
        if self.has_prior_wp:
            return [k for k in self.new_subs() if k not in fd]
        return [s(c.get('코드')) for c in self.subs if s(c.get('코드')) not in fd]

    def event_types(self):
        m = {'일부 처분': '일부처분', '지배력 상실': '지배력상실', '추가 취득': '추가취득', '단계 취득': '단계취득', '증자·감자': '증자감자'}
        return [m[x] for x in self.chg + self.chg_other if x in m]


def s(v):
    return '' if v is None else str(v).strip()


def expected_dates(c):
    """착수 답변으로 정하는 기준일 목록(오름차순). 연간: 당기말과 비교 연도말. 반기·분기: 비교 1개 이상이면
    전년 동기말, 전기말, 당기말(전기말은 재무상태표 비교, 전년 동기말은 손익 비교). 정보가 없으면 []."""
    if c.end is None or c.ncmp is None or c.period is None:
        return []
    if c.initial and not c.cmp_consol and c.ncmp:      # 최초 연결에서 비교 전기를 연결로 보이지 않기로 하신 경우
        return [c.end]

    def back(d, years):
        try:
            return d.replace(year=d.year - years)
        except ValueError:                       # 2월 29일
            return d.replace(year=d.year - years, day=28)
    if c.period == '연간':
        return [back(c.end, k) for k in range(c.ncmp, 0, -1)] + [c.end]
    out = {c.end}
    for k in range(1, c.ncmp + 1):
        out.add(back(c.end, k))
        out.add(c.fy_start(back(c.end, k - 1)) - dt.timedelta(days=1))
    return sorted(out)


# 질문을 여쭐 조건 (Ctx -> bool). 조건이 아직 판단되지 않으면(앞 질문 미답) 여쭙지 않고 기다린다(None)
def _cond(q, c):
    i = q['id']
    if i in ('Q01', 'Q02', 'Q03', 'Q04', 'Q05', 'Q06', 'Q07', 'Q11', 'Q12', 'Q15'):
        return True
    if i in ('Q08', 'Q13', 'Q14', 'C14', 'C15', 'C16', 'C17', 'C21'):
        return c.has_subs
    if i == 'Q09':
        return None if c.std is None else (c.std == IFRS and c.has_subs)
    if i == 'Q10':
        if c.std is None:
            return None
        if c.std == GAAP and c.initial and c.subs_known and c.subs:
            return None if not c.answered('F01') else bool(c.gw_subs())
        return c.std == GAAP and c.has_subs
    if i in ('C01', 'C02'):
        f = c.foreign()
        return None if f is None else bool(f)
    if i in ('C03', 'C04'):
        return c.has_subs or c.has_assoc
    if i == 'C05':
        return None if not c.ic_known else '기말 내부 재고' in c.ic
    if i in ('C06', 'C07'):
        if c.prior_unknown or not c.subs_known:
            return None
        if c.initial and not c.answered('F01'):
            return None
        acq = c.acq_subs()
        if i == 'C06' and c.initial and acq:
            return None if c.f02_missing() else False     # 최초 연결은 F02 로 종속기업별 PPA 유무를 받는다
        return bool(acq)
    if i[0] == 'F':
        if c.prior_unknown:
            return None
        if not c.initial:
            return False
        if not c.subs_known:
            return None
        if not c.subs:
            return False
        if i in ('F01', 'F04'):
            return True
        if i == 'F02':
            return None if not c.answered('F01') else bool([k for k in c.acquired() if c.origin(k) == '인수'])
        if i == 'F03':
            if c.no_ppa():
                return True
            return None if c.f02_missing() or not c.answered('F01') else False
        if i == 'F05':
            return None if c.ncmp is None else c.ncmp > 0
        if i == 'F06':
            f = c.foreign_subs()
            return None if f is None else bool(f)
    if i == 'C08':
        return None if c.std is None else (c.std == GAAP and '일부 처분' in c.chg)
    if i == 'C09':
        return '지배력 상실' in c.chg
    if i == 'C10':
        return None if c.std is None else (c.std == GAAP and '지배력 상실' in c.chg)
    if i == 'C11':
        return '단계 취득' in c.chg_other
    if i == 'C12':
        return None if c.prior_unknown else c.has_prior_wp
    if i == 'C13':
        return None if c.prior_unknown else not c.first
    if i == 'C18':
        return None if (c.std is None or c.cf is None) else (c.std == IFRS and c.cf == '작성')
    if i == 'C19':
        f = c.foreign()
        return None if (c.std is None or f is None) else (c.std == GAAP and bool([x for x in f if x[0] in {s(y.get('코드')) for y in c.subs}]))
    if i == 'C20':
        return None if c.std is None else c.std == GAAP
    if i == 'S00':
        return None if c.prior_unknown else (c.has_prior_wp and (c.has_subs or c.has_assoc))
    if i[0] == 'S':
        base = c.has_assoc if i == 'S08' else c.has_subs
        if not base:
            return False
        if c.prior_unknown:
            return None
        if c.has_prior_wp:
            # 전기 정산표가 있으면 범위는 정산표에서 읽는다. 바뀐 점이 있다고 하실 때만 여쭙는다
            return None if not c.answered('S00') else c.scope_changed
        return True
    return True


def _public(q):
    return {k: q[k] for k in ('id', '층', '묶음', '주제', '질문', '선택지', '형식', '조건', '전기확인') if k in q} | (
        {'확인문구': q['확인문구']} if q.get('확인문구') else {}) | {'매핑': q['매핑']}


def next_questions(ans):
    """답변 상태에서 다음에 여쭐 질문. 반환 dict(여쭐 질문 묶음, 확인 요청, 대기, 완료 여부)."""
    c = Ctx(ans)
    ask, confirm, wait = [], [], []
    for q in Q:
        cond = _cond(q, c)
        if cond is False:
            continue
        if cond is None:
            wait.append(q['id'])
            continue
        if q['전기확인'] and c.has_prior_wp:
            if q['id'] in c.confirmed:
                continue
            if q['id'] in c.read_prior:
                v = ans.get(q['id'])
                if isinstance(v, dict):
                    v = ', '.join(sorted({str(x) for x in v.values()}))
                val = v if isinstance(v, str) else ''
                confirm.append(dict(id=q['id'], 주제=q['주제'], 확인문구=q['확인문구'].replace('{값}', val or '정산표 내용')))
            elif not c.answered(q['id']):
                wait.append(q['id'])              # 전기 정산표를 받은 뒤 읽고 확인만 받는다
            continue
        if not c.answered(q['id']):
            ask.append(q)
    # 4개 이내 묶음: 선택형은 묶음 번호 순서로 4개씩, 날짜·표 형식은 대화로 하나씩
    sel = [q for q in ask if q['형식'] in ('선택', '복수')]
    free = [q for q in ask if q['형식'] not in ('선택', '복수')]
    first_layer = [q for q in sel if q['층'] == '1차']
    pool = first_layer if first_layer else sel
    batch = sorted(pool, key=lambda q: (q['묶음'], Q.index(q)))[:4]
    free_out = []
    for q in free:
        if not (q['층'] == '1차' or not first_layer):
            continue
        x = _public(q)
        who = _ask_targets(q['id'], c)
        if who:
            x['대상'] = who                               # 아직 답을 받지 못한 회사만(회사명(코드))
        free_out.append(x)
    return dict(다음_묶음=[_public(q) for q in batch], 대화로_여쭐_질문=free_out,
                전기정산표_확인=confirm, 앞_답변_대기=wait, 남은_질문수=len(ask), 착수_완료=not ask and not confirm and not wait)


def _ask_targets(qid, c):
    """표 형식 질문에서 아직 답을 받지 못한 회사 목록(문구용 회사명(코드))."""
    if not c.subs_known:
        return []
    if qid == 'F01':
        ks = [s(x.get('코드')) for x in c.subs if not c.origin(s(x.get('코드')))]
    elif qid == 'F02':
        ks = c.f02_missing()
    elif qid == 'Q10' and c.initial and c.answered('F01'):
        ks = [k for k in c.gw_subs() if _blank((c.gw_life or {}).get(k))]
    else:
        return []
    return [_cl(c, k) for k in ks]


def questions_md():
    L = ['# 연결 착수 질문', '',
         '연결재무제표 작성 요청을 받으면 계산 전에 아래 순서로 여쭙는다. 질문 데이터의 원본은 `scripts/consol_intake.py` 의 `Q` 목록이고, 이 파일은 `consol_intake.py questions --md` 출력이다.', '',
         '- 한 번에 여쭙는 질문은 4개 이내다. 선택형은 묶음 번호가 같은 것끼리 AskUserQuestion 한 번으로 묻는다. 날짜·표 형식(Q04, Q06, Q10)은 대화로 여쭙는다.',
         '- Q01 에서 전기 최종 연결정산표가 있다고 하시면 그 파일부터 받는다. 전기확인 = 예 인 질문은 정산표에서 읽고 확인 문구로 맞는지만 여쭙는다.',
         '- 취득 원천 자료(주식매매계약, 취득일 재무제표, PPA)는 전기 정산표가 없거나 당기 신규 취득이 있을 때만 여쭙는다.',
         '- 모르시는 항목은 "확인 후 알려 주셔도 됩니다"로 열어 두고, 답이 올 때까지 정책값을 정하지 않는다(정책초안 null).',
         '- 매핑 열은 내부용이다. 질문 문장에 정책 필드명, 파일 경로, 영문 키를 쓰지 않는다.',
         '- 연결범위 판단 묶음(S01~S08)은 최초 연결이거나 전기 정산표가 없을 때 여쭙는다. 전기 정산표가 있으면 범위는 정산표에서 읽고 S00 으로 바뀐 점만 여쭈며, '
         '바뀐 점이 있다고 하실 때만 S01~S08 을 여쭙는다. 답에 따라 자료요청목록 연결범위 분류에 근거 자료(주주간 계약, 의결권 위임 약정 등)를 넣는다.',
         '- 아직 자동 처리하지 않는 거래(매각예정 분류, 관계기업 공정가치 측정)는 "이 거래는 아직 자동 처리하지 않습니다. 수기조정으로 넣어 주시면 반영됩니다" 식으로 안내한다(plan 출력 안내).',
         '- 최초 연결 묶음(F01~F06)은 Q01 이 "이번이 최초 연결" 또는 "전기 연결은 했으나 정산표 없음"일 때만 여쭙는다. 종속기업별 설립·인수 구분(F01, 설립이면 설립일·출자액만), '
         '인수 종속기업의 취득일·취득대가·PPA 유무(F02, Q06 에 이미 있는 값은 다시 여쭙지 않음), PPA 가 없으면 공정가치 차액 처리 판단(F03, 회계사 판단이라 엔진이 정하지 않음), '
         '취득 이후 개시일 전 지분 변동(F04), 비교 전기 연결 표시(F05, 기본 예), 해외 종속기업 자본 환율 이력(F06), 일반기업회계기준이면 인수 종속기업 영업권 내용연수(Q10, 취득일부터 누적 상각) 순이다. '
         '선택형 F03~F06 은 한 번에 묶고, 표 형식 F01·F02 는 아직 답이 없는 회사만(`대상`) 대화로 여쭙는다.',
         '- 설립 종속기업은 영업권·PPA 없이 출자금과 자본을 상계한다. plan 은 회사 시트 취득일 = 설립일, 취득대가 = 출자액, 비고 "설립 출자", 취득시 자본 자본금 = 출자액(해외는 기능통화 출자액을 주셨을 때만)으로 미리 채우고, 취득 원천 자료(주식매매계약, 취득일 재무상태표, PPA)는 요청하지 않는다.',
         '- 엔진이 가정으로 계산하는 항목(평가 보고서 없는 인수 건을 장부금액으로 봄, 비교 전기 연결 기본값, 해외 자본 근사 환산)은 정책초안과 plan 출력 `가정` 에 한곳에 모아 정중한 문구로 보인다.', '']
    for layer in ('1차', '2차'):
        L += [f'## {layer} 질문', '', '| ID | 묶음 | 주제 | 질문 | 선택지 | 형식 | 조건 | 전기확인 | 매핑(내부) |', '|---|---|---|---|---|---|---|---|---|']
        for q in Q:
            if q['층'] != layer:
                continue
            L.append('| {} | {} | {} | {} | {} | {} | {} | {} | {} |'.format(
                q['id'], q['묶음'] or '대화', q['주제'], q['질문'], ', '.join(q['선택지']) or '직접 답', q['형식'], q['조건'],
                '예' if q['전기확인'] else '', '; '.join(q['매핑'])))
        L.append('')
    L += ['## 원천 자료 요청', '',
          '종속기업이나 관계기업이 있으면 자료요청목록 원천 자료 분류에 아래 문구로 넣는다. 받은 원천은 원천 스캔(`scripts/consol_ledger.py`)으로 읽어 '
          '관계사 거래처 사전과 내부거래 초안을 만들고, 회계사 확인 뒤에만 입력 폴더로 옮긴다.', '',
          '| 번호 | 자료 | 요청 문구 | 대상 | 쓰임(내부) |', '|---|---|---|---|---|']
    for code, cat, text, base, scope, kind, why, inp, qid, cond in ITEMS:
        if code[0] == 'W' or code == 'G2':
            L.append(f'| {code} | {why} | {text} | {dict(회사별="회사별", 투자회사별="지배기업(간접 보유 시 보유 종속기업)", 그룹="연결실체").get(scope, scope)} | {inp} |')
    L.append('')
    L += ['## 최초 연결 자료 요청', '',
          'Q01 이 최초 연결이거나 전기 정산표가 없을 때 자료요청목록 최초 연결 분류에 아래 문구로 넣는다. 설립 종속기업은 취득 원천 자료 대신 N6 만 요청한다.', '',
          '| 번호 | 요청 문구 | 기준일 | 대상 | 관련 질문 | 쓰임(내부) |', '|---|---|---|---|---|---|']
    for code, cat, text, base, scope, kind, why, inp, qid, cond in ITEMS:
        if code[0] == 'N':
            L.append(f'| {code} | {text} | {base} | {scope} | {qid} | {inp} |')
    L.append('')
    L += ['## 답변 JSON 형식', '', '질문 ID 를 키로 쓴다. null, "모름", "확인 필요" 는 미답변이다.', '', '```json', json.dumps(SAMPLE, ensure_ascii=False, indent=1), '```', '',
          '- Q06 종속기업 행: 코드, 회사명(선택), 지분율, 취득일, 기능통화, 법인세율, 취득대가(선택). 지배기업: 코드, 기능통화, 법인세율, 회계연도 시작월.',
          '- Q07 은 "없음" 또는 {"여부": "있음", "목록": [{코드, 구분, 보유회사, 지분율, 취득일, 기능통화}]}.',
          '- Q11, Q12 는 선택지 목록 또는 {"유형": [...], "내역": [{코드, 유형, 이벤트일}]}. 내역의 유형은 지분변동 시트 유형(일부처분, 지배력상실, 추가취득, 유상증자, 유상감자, 단계취득 등).',
          '- Q10 은 {종속기업 코드: 내용연수(년)}.',
          '- F01 은 {종속기업 코드: "설립" 또는 "인수"} 또는 {코드: {"구분": "설립", "설립일": "yyyy-mm-dd", "출자액": 금액, "출자액(기능통화)": 금액(해외만)}}. Q06 행의 "취득형태" 칸으로 주셔도 된다.',
          '- F02 는 {종속기업 코드: {"취득일", "취득대가", "PPA": "있음"/"없음"}}. 취득일·취득대가는 Q06 행 값이 있으면 그대로 쓴다. F03 은 선택지 하나(전 인수 건 공통) 또는 {코드: 선택지}.',
          '- 전기 정산표에서 읽은 값은 "_전기정산표": {"읽은 질문": [...], "확인된 질문": [...]} 로 표시한다. 확인되지 않은 값은 정책초안에 확인 대기로 남는다.', '',
          '## 점검(check) 항목', '',
          '| 코드 | 내용 | 내부 등급 |', '|---|---|---|']
    for k, (txt, sev) in CHECKS.items():
        L.append(f'| {k} | {txt} | {sev} |')
    L += ['', '중대가 하나라도 있으면 exit 1 이고 run 하지 않는다. 사용자에게는 등급 대신 "추가로 부탁드릴 자료" 목록만 보인다.', '']
    return '\n'.join(L)


SAMPLE = {
    'Q01': '이번이 최초 연결', 'Q02': 'K-IFRS', 'Q03': '연간', 'Q04': '2026-12-31', 'Q05': '전기 1개',
    'Q06': {'연결실체명': '연결실체', '표시통화': 'KRW',
            '지배기업': {'코드': 'P', '기능통화': 'KRW', '법인세율': 0.22, '회계연도 시작월': 1},
            '종속기업': [{'코드': 'S1', '지분율': 0.8, '취득일': '2025-01-01', '기능통화': 'KRW', '법인세율': 0.22}]},
    'Q07': '없음', 'Q08': '원가법', 'Q09': '비례지분', 'Q11': ['없음'], 'Q12': ['없음'],
    'Q13': '모두 같음', 'Q14': '모두 같음', 'Q15': '작성', 'C03': ['채권채무', '매출·매입'], 'C04': ['배당'],
    '_전기정산표': {'읽은 질문': [], '확인된 질문': []},
}

# ====================================================================== 자료요청 항목
# 원천 자료 요청 문구(신호목록 B절 R01, R03·R04, R05, R08, R12). 회사에 그대로 보내는 문장이다
SRC_TEXT = {
    '거래처 마스터': '연결 대상 회사별로 거래처 목록(거래처 코드, 거래처명, 사업자등록번호)을 보내 주시겠어요? 연결회사 간 거래를 찾는 데 쓰려고 합니다.',
    '분개장': '회사별로 당기 1월부터 기말까지 분개장을 엑셀로 받을 수 있을까요? 전표일자, 전표번호, 계정코드, 계정명, 차변, 대변, 거래처 코드, '
           '거래처명, 적요 칸이 있으면 충분합니다. 분개장 대신 계정별 원장으로 주셔도 됩니다. 거래처 칸이 함께 나오는 형식이면 더 좋습니다.',
    '거래처별 잔액명세': '기말 기준 거래처별 채권·채무 잔액명세를 부탁드립니다. 매출채권·매입채무 외에 미수금, 미지급금, 선급금, 선수금, 미수수익, '
                  '미지급비용, 보증금, 대여금, 가지급금, 가수금도 포함해 주시면 감사하겠습니다.',
    '투자주식 명세': '종목별 보유 주식수, 지분율, 취득원가, 당기 증감 내역이 나오는 투자주식 명세를 부탁드립니다. 출자금, 수익증권, 조합 출자도 함께 넣어 주시면 됩니다.',
    '주주명부': '연결 대상 종속회사의 기초와 기말 주주명부, 기중 변동이 있었다면 변동일 기준 명부를 부탁드립니다.',
}
# (코드, 분류, 요청 문구, 기준일 표기, 범위, 구분, 요청 사유, 입력 위치, 관련 질문, 조건)
# 범위: 그룹 / 회사별(지배+종속) / 종속별 / 취득별 / 해외별 / 관계별 / 이벤트별
# 구분(사용자용): 우선 / 기본 / 해당 시
ITEMS = [
    ('P1', '전기 연결', '전기 최종 연결정산표(연결조정분개, 연결재무제표 포함)', '전기말', '그룹', '우선', '연결 개시 금액과 연결범위 확인',
     '04_전기연결(정산표에서 개시 금액, 취득시 자본, PPA 잔액 옮김)', 'Q01', lambda c: c.has_prior_wp or c.prior_unknown),
    ('P2', '전기 연결', '전기 연결감사보고서', '전기말', '그룹', '기본', '개시 연결 자본과 비교 표시 금액 대사',
     '04_전기연결/개시자본.xlsx', 'C13', lambda c: not c.first and s(c.a.get('C13')) != '아직 없음'),
    ('P3', '전기 연결', '전기 연결 작업 이월 자료', '전기말', '그룹', '해당 시', '전기 개시분개 그대로 승계',
     '04_전기연결/연결이월_<전기말>.json', 'C12', lambda c: c.has_prior_wp and s(c.a.get('C12')) == '있음'),
    ('P4', '전기 연결', '전기 연결재무제표와 연결조정 내역(정산표가 없는 경우)', '전기말', '그룹', '기본', '개시분개 재구성',
     '04_전기연결/개시자본.xlsx, 00 취득시 자본', 'Q01', lambda c: c.prior.startswith('전기 연결은 했으나')),
    ('G1', '일반', '연결대상 회사 현황(회사별 지분율, 의결권, 취득일, 기능통화)', '당기말', '그룹', '기본', '연결범위와 지분율 확인',
     '00 회사 시트', 'Q06', lambda c: not (c.has_prior_wp and 'Q06' in c.confirmed)),
    ('G2', '일반', SRC_TEXT['주주명부'], '당기말', '그룹', '기본', '지분율과 자기주식, 비지배지분 확인',
     '00 회사 시트 지분율, 00 소유관계 시트', 'Q06', lambda c: c.has_subs),
    ('G3', '일반', '회사별 적용 법인세율', '당기', '회사별', '기본', '연결조정 이연법인세 계산',
     '00 회사 시트 법인세율', 'Q06', lambda c: c.has_subs),
    ('G4', '일반', '이사회와 주주총회 의사록(배당, 증자, 감자 결의)', '당기', '회사별', '기본', '배당과 자본 변동 확인',
     '02 배당, 00 지분변동', 'C04', lambda c: c.has_subs),
    ('G5', '일반', '연결 공시계정 체계(계정과목별 연결 표시 과목)', '당기말', '그룹', '기본', '연결재무제표 표시 과목 정리',
     '00 공시계정 시트, 01 잔액 공시계정 칸', 'Q02', lambda c: True),
    ('F1', '회사별 재무자료', '합계잔액시산표(기능통화)', '기준일별', '회사별', '기본', '회사별 금액 합산',
     '01 잔액 시트', 'Q06', lambda c: True),
    ('F2', '회사별 재무자료', '재무상태표, 손익계산서, 자본변동표(기능통화)', '기준일별', '회사별', '기본', '시산표와 재무제표 대사',
     '01 잔액 시트(대사용)', 'Q06', lambda c: True),
    ('F3', '회사별 재무자료', '현금흐름표와 현금흐름 정산표', '기준일별', '회사별', '해당 시', '연결현금흐름표 작성',
     '01 CF 시트', 'Q15', lambda c: c.cf != '작성하지 않음'),
    ('F4', '회사별 재무자료', '회계정책 차이 조정 내역', '기준일별', '종속별', '해당 시', '연결실체 회계정책 통일',
     '01 잔액(조정 후 금액), 06 수기조정', 'Q14', lambda c: c.policy_diff == '다른 부분 있음'),
    ('F5', '회사별 재무자료', '결산일 차이 기간의 유의적 거래 내역', '기준일별', '종속별', '해당 시', '결산일 차이 기간 조정',
     '06 수기조정', 'Q13', lambda c: c.gap == '3개월 이내 차이'),
    ('F6', '회사별 재무자료', '현지 기준과 연결 기준의 차이 조정 내역', '기준일별', '해외별', '해당 시', '해외 종속기업 재무제표 기준 통일',
     '01 잔액(조정 후 금액)', 'C19', lambda c: s(c.a.get('C19')) == '현지 기준 그대로' or (c.std == GAAP and s(c.a.get('C19')) == '' and bool(c.foreign()))),
    ('A1', '취득', '주식매매계약서와 취득대가 지급 내역', '취득일', '취득별', '기본', '취득일과 이전대가 확인',
     '00 회사 시트 취득일·취득대가, 00 취득대가 시트', 'C07', lambda c: True),
    ('A2', '취득', '취득일 재무상태표(기능통화)', '취득일', '취득별', '기본', '취득일 순자산과 영업권 계산',
     '00 취득시 자본 시트', 'Q06', lambda c: True),
    ('A3', '취득', '공정가치 평가(PPA) 보고서와 항목별 내용연수', '취득일', '취득별', '기본', '공정가치 차액과 상각 계산',
     '03 PPA 시트(작성 중이면 03 측정기간조정)', 'C06', lambda c: s(c.a.get('C06')) != '공정가치 차액 없음'),
    ('A4', '취득', '조건부대가 약정과 기말 공정가치 평가', '기준일별', '취득별', '해당 시', '조건부대가 측정',
     '00 조건부대가 시트', 'C07', lambda c: '조건부대가' in _sel(c.a.get('C07'))),
    ('A5', '취득', '취득일 환율', '취득일', '취득해외별', '기본', '취득 금액 환산',
     '00 회사 시트 취득일 환율', 'C01', lambda c: True),
    ('A6', '취득', '영업권 손상검사 자료', '당기말', '그룹', '해당 시', '영업권 손상 반영',
     '03 영업권손상 시트', 'C17', lambda c: s(c.a.get('C17')) in ('있음', '검토 중')),
    ('E1', '지분 변동', '지분 변동 명세(거래일, 지분율 변동 전후, 거래대가, 현금 수수)', '거래일', '이벤트별', '기본', '지분 변동 회계처리',
     '00 지분변동 시트', 'Q11', lambda c: True),
    ('E2', '지분 변동', '지분 거래 계약서와 이사회 결의', '거래일', '이벤트별', '기본', '거래 조건 확인',
     '00 지분변동 시트 비고', 'Q11', lambda c: True),
    ('E3', '지분 변동', '지배기업 장부의 처분손익과 투자주식 변동 내역', '거래일', '처분이벤트별', '기본', '지배기업 장부와 연결 처분손익 대사',
     '00 지분변동 31~33열', 'Q11', lambda c: True),
    ('E4', '지분 변동', '처분 후 남은 지분의 공정가치 평가', '지배력 상실일', '상실이벤트별', '기본', '잔여 지분 측정',
     '00 지분변동 지배력상실 칸', 'C09', lambda c: True),
    ('E5', '지분 변동', '이전 보유지분의 장부금액과 취득일 공정가치', '취득일', '단계이벤트별', '기본', '단계 취득 재측정',
     '00 지분변동 단계취득 칸', 'C11', lambda c: True),
    ('E6', '지분 변동', '증자와 감자 내역(주금 납입, 등기)', '거래일', '증감자이벤트별', '기본', '종속기업 자본 변동 반영',
     '00 지분변동 유상증자·유상감자 행', 'Q12', lambda c: True),
    ('I1', '내부거래', '연결회사 간 채권채무 대사표', '기준일별', '그룹', '기본', '내부 채권채무 상계',
     '02 채권채무 시트', 'C03', lambda c: (not c.ic_known) or '채권채무' in c.ic or '대여금·이자' in c.ic),
    ('I2', '내부거래', '연결회사 간 매출, 매입 등 수익비용 명세', '기준일별', '그룹', '기본', '내부 수익비용 상계',
     '02 수익비용 시트', 'C03', lambda c: (not c.ic_known) or '매출·매입' in c.ic or '대여금·이자' in c.ic),
    ('I3', '내부거래', '기말 내부 매입 재고와 판매회사 매출총이익률', '기준일별', '그룹', '기본', '재고 미실현이익 제거',
     '02 미실현_재고 시트', 'C05', lambda c: (not c.ic_known) or '기말 내부 재고' in c.ic),
    ('I4', '내부거래', '연결회사 간 유형자산 거래 명세(거래일, 매각대금, 장부금액, 내용연수)', '거래일', '그룹', '기본', '유형자산 미실현이익 제거',
     '02 미실현_유형자산 시트', 'C03', lambda c: (not c.ic_known) or '유형자산 거래' in c.ic),
    ('I5', '내부거래', '연결회사 간 배당 명세(지급회사, 수취회사, 배당일)', '기준일별', '그룹', '기본', '내부 배당 제거',
     '02 배당 시트', 'C04', lambda c: (not c.ic_known) or '배당' in c.ic),
    ('I6', '내부거래', '연결회사 간 대여금과 이자 명세', '기준일별', '그룹', '기본', '내부 대여금과 이자 상계',
     '02 채권채무, 수익비용 시트', 'C04', lambda c: (not c.ic_known) or '대여금·이자' in c.ic),
    ('I7', '내부거래', '연결회사 간 사채와 리스 명세', '기준일별', '그룹', '기본', '내부 사채와 리스 제거',
     '02 내부사채, 내부리스 시트', 'C04', lambda c: (not c.ic_known) or '사채·리스' in c.ic),
    ('I8', '내부거래', '연결회사 간 채권의 대손충당금 명세', '기준일별', '그룹', '기본', '내부 채권 충당금 제거',
     '02 내부충당금 시트', 'C04', lambda c: (not c.ic_known) or '대손충당금' in c.ic),
    ('I9', '내부거래', '연결회사 간 거래의 현금흐름 명세', '기준일별', '그룹', '기본', '연결현금흐름표 내부 현금흐름 제거',
     '02 CF내부거래 시트', 'Q15', lambda c: c.cf != '작성하지 않음' and ((not c.ic_known) or bool(c.ic))),
    # 원천 자료(원천 스캔: consol_ledger.py). 요청 문구는 SRC_TEXT(신호목록 B절)
    ('W1', '원천 자료', SRC_TEXT['거래처 마스터'], '당기말', '회사별', '기본', '연결회사 간 거래처 식별',
     '원천 스캔 거래처 사전(consol_ledger.py party)', 'C03', lambda c: True),
    ('W2', '원천 자료', SRC_TEXT['분개장'], '당기', '회사별', '기본', '내부거래 초안과 회사 명세 대사',
     '원천 스캔 표준 전표(consol_ledger.py parse). 확인 후 02 내부거래', 'C03', lambda c: True),
    ('W3', '원천 자료', SRC_TEXT['거래처별 잔액명세'], '당기말', '회사별', '기본', '내부 채권채무 대사',
     '원천 스캔 거래처 잔액(consol_ledger.py parse). 확인 후 02 채권채무', 'C03', lambda c: True),
    ('W4', '원천 자료', SRC_TEXT['투자주식 명세'], '당기말', '투자회사별', '기본', '지분 변동과 연결범위 확인',
     '원천 스캔 일반 표. 확인 후 00 회사·지분변동·소유관계', 'Q06', lambda c: True),
    ('X1', '환율', '통화별 기말환율과 기간 평균환율', '기준일별', '통화별', '기본', '해외 회사 재무제표 환산',
     '05 환율 시트', 'C01', lambda c: True),
    ('X2', '환율', '전기말 환율', '전기말', '통화별', '해당 시', '기초 순자산 환산',
     '05 환율(전기 이월이 없을 때)', 'C12', lambda c: not c.first and s(c.a.get('C12')) != '있음'),
    ('R1', '관계기업', '관계기업 재무제표(순자산, 당기순이익, 기타포괄손익)', '기준일별', '관계별', '기본', '지분법 평가',
     '00 관계기업 시트', 'Q07', lambda c: True),
    ('R2', '관계기업', '관계기업 취득 내역과 투자차액 명세', '취득일', '관계별', '기본', '투자차액 상각',
     '00 회사 시트 관계기업 행', 'Q07', lambda c: not c.has_prior_wp),
    ('R3', '관계기업', '보유회사의 지분법 평가 명세', '기준일별', '관계별', '기본', '보유회사 장부와 대사',
     '00 관계기업 시트 보유회사 장부금액', 'Q07', lambda c: True),
    ('O1', '기타', '지배기업 별도재무제표 종속기업투자 지분법 평가 명세', '기준일별', '종속별', '기본', '지분법 장부를 원가로 환원',
     '00 지분법 시트', 'Q08', lambda c: c.basis == '지분법'),
    ('O2', '기타', '종속기업 투자 관련 세무기준액', '당기말', '종속별', '해당 시', '투자 일시적차이 이연법인세',
     '00 회사 시트 15~17열', 'C14', lambda c: s(c.a.get('C14')) == '인식함'),
    ('O3', '기타', '간접 보유 지분 명세(보유회사, 피보유회사, 지분율)', '당기말', '그룹', '해당 시', '유효지분율 계산',
     '00 소유관계 시트', 'C15', lambda c: s(c.a.get('C15')) == '있음'),
    ('O5', '기타', '종속기업 투자 관련 이연법인세의 전기말 잔액(그중 자본에 직접 인식한 금액)', '전기말', '종속별', '해당 시', '투자 일시적차이 기초 금액',
     '00 회사 시트 26·27번째 칸', 'C14', lambda c: s(c.a.get('C14')) == '인식함' and not c.first and s(c.a.get('C12')) != '있음'),
    ('O6', '기타', '이연법인세 적용 세율의 변경 내역(변경 시점, 회사별 세율)', '기준일별', '그룹', '해당 시', '공정가치 차액과 투자 이연법인세 재측정',
     '03 기간별세율 시트', 'C21', lambda c: '이연법인세에 적용하는 세율 변경' in _sel(c.a.get('C21'))),
    ('O7', '기타', '지배기업 자본 항목 간 대체 내역(준비금 전입, 이익소각 등의 결의일과 금액)', '기준일별', '그룹', '해당 시', '연결 자본변동표 작성',
     '00 지배기업자본변동 시트', 'C21', lambda c: any(x.startswith(('지배기업', '기타포괄손익')) for x in _sel(c.a.get('C21')))),
    ('O4', '기타', '종속기업 우선주와 전환증권 발행 조건', '당기말', '종속별', '해당 시', '비지배지분 배분',
     '00 우선주·우선주기간 시트', 'C16', lambda c: s(c.a.get('C16')) == '있음'),
    # 최초 연결(전기 연결정산표 없음) 묶음(F01~F06 답에 따라). 설립 종속기업은 취득 원천 자료(A1~A5) 대신 N6 만 요청한다
    ('N1', '최초 연결', '최초 연결이라 비교 전기도 연결 기준으로 다시 작성합니다. 회사별 전기말 시산표와 재무상태표, 손익계산서를 부탁드립니다.',
     '전기말', '회사별', '기본', '비교 전기 연결재무제표 작성과 연결 개시 금액 확인', '01 잔액 시트 전기말 기준일 칸', 'F05', lambda c: True),
    ('N2', '최초 연결', '전기말 기준 연결회사 간 채권채무와 거래 명세, 전기말 내부 매입 재고와 판매회사 매출총이익률, '
     '전기말까지 연결회사 간 사고판 유형·무형자산 명세(거래일, 매각대금, 장부금액, 내용연수)를 부탁드립니다.',
     '전기말', '그룹', '기본', '전기말 내부거래 제거와 미실현이익 이월', '02 내부거래 전기말 기준일 행, 미실현_재고 기초 미실현이익, 미실현_유형자산',
     'C03', lambda c: c.has_subs),
    ('N3', '최초 연결', '해외 종속기업의 취득일(설립일) 환율과 그 뒤 연도별 당기순이익·배당 및 적용 환율, 증자 때 환율 등 자본 항목별 환율 이력을 부탁드립니다.',
     '취득일부터 전기말', '해외별', '기본', '자본 항목 역사적 환율 환산', '00 회사 시트 취득일 환율, 05 환율 자본환율 시트', 'F06', lambda c: True),
    ('N4', '최초 연결', '취득 이후 전기말까지의 지분 변동 명세(추가 취득, 일부 처분, 증자·감자의 일자, 지분율 변동 전후, 거래대가)와 변동일 기준 주주명부를 부탁드립니다.',
     '취득일부터 전기말', '종속별', '해당 시', '개시 전 지분 변동 반영', '00 지분변동 시트 개시 전 행', 'F04', lambda c: s(c.a.get('F04')) != '없음'),
    ('N5', '최초 연결', '지배기업 종속기업투자 계정의 계정별 원장을 종속기업 취득일(설립일)부터 당기말까지 여러 해 함께 부탁드립니다. '
     '취득 이후 지분 변동 이력을 원장에서 찾아 정리해 드리겠습니다.',
     '취득일부터 당기말', '투자회사별', '기본', '취득 이후 지분 변동 이력 초안', '원천 스캔 equity 이력(consol_ledger.py equity --history)', 'F04',
     lambda c: s(c.a.get('F04')).startswith('잘 모름')),
    ('N6', '최초 연결', '설립하신 종속기업의 법인 등기사항증명서와 설립 때 출자(주금 납입) 내역을 부탁드립니다.', '설립일', '설립별', '기본',
     '설립 출자금과 자본 상계 확인', '00 회사 시트 취득일·취득대가, 00 취득시 자본 자본금', 'F01', lambda c: True),
    ('N7', '최초 연결', '공정가치 평가 보고서가 없는 인수 건의 사후 공정가치 평가 결과(항목별 공정가치 차액과 내용연수)를 부탁드립니다.', '취득일', '사후평가별', '기본',
     '공정가치 차액과 상각 계산', '03 PPA 시트', 'F03', lambda c: True),
    # 연결범위 판단 근거 자료(S01~S08 답에 따라)
    ('S1', '연결범위', '상위 지배기업의 공개 연결재무제표와 연결 작성 면제 요건 확인 자료(지분 구조, 상장 여부, 다른 주주 안내 내역)', '당기말',
     '그룹', '해당 시', '연결재무제표 작성 면제 여부 판단', '연결범위 판단 메모', 'S01', lambda c: s(c.a.get('S01')).startswith('해당함')
     or s(c.a.get('S01')) == '해당하지만 작성'),
    ('S2', '연결범위', '주주간 계약, 의결권 위임 약정, 이사회 구성과 임원 선임 권리 자료', '당기말', '그룹', '해당 시',
     '의결권 과반 미달 회사의 지배력 판단', '00 회사 시트 구분', 'S02', lambda c: s(c.a.get('S02')) == '있음'),
    ('S3', '연결범위', '전환사채, 신주인수권, 옵션 등 의결권이 생기는 권리의 발행 조건과 행사 가능 시기', '당기말', '그룹', '해당 시',
     '잠재적 의결권의 실질성 판단', '00 회사 시트 구분, 지분율', 'S03', lambda c: s(c.a.get('S03')) == '있음'),
    ('S4', '연결범위', '자산운용·업무위탁 계약(보수 조건, 해임 권리 포함)', '당기말', '그룹', '해당 시',
     '본인과 대리인 판단', '00 회사 시트 구분', 'S04', lambda c: s(c.a.get('S04')) == '있음'),
    ('S5', '연결범위', 'SPC·펀드·조합의 설립 약정, 정관, 출자 약정과 운용 보고서', '당기말', '그룹', '해당 시',
     '특수목적기업과 펀드의 지배력 판단', '00 회사 시트 종속 행', 'S05', lambda c: s(c.a.get('S05')) not in ('', '없음')),
    ('S6', '연결범위', '청산 또는 매각 결의 자료와 예정 일정', '당기말', '종속별', '해당 시',
     '연결 제외 시점 판단(지배력을 잃을 때까지 연결)', '00 회사 시트 처분일, 00 지분변동', 'S06', lambda c: s(c.a.get('S06')) not in ('', '없음')),
    ('S7', '연결범위', '연결에서 제외하려는 회사의 재무제표(자산, 매출, 순이익)', '당기말', '그룹', '해당 시',
     '중요성 판단', '연결범위 판단 메모', 'S07', lambda c: s(c.a.get('S07')) == '있음'),
    ('S8', '연결범위', '관계기업 매각 계약·이사회 결의, 또는 공정가치 측정 선택 근거와 평가 자료', '당기말', '관계별', '해당 시',
     '관계기업 지분법 적용 예외 판단', '00 관계기업 시트, 06 수기조정', 'S08', lambda c: c.has_assoc and s(c.a.get('S08')) not in ('', '없음')),
]
# 아직 자동 처리하지 않는 거래 안내(사용자용 정중한 문구). (질문, 답 판정, 문구)
NOTICES = [
    ('S01', lambda v: v.startswith('해당함'), '연결 작성 면제 요건에 해당하시면 연결재무제표를 작성하지 않으실 수 있습니다. '
     '요건 확인 자료를 보내 주시면 함께 검토하겠습니다.'),
    ('S06', lambda v: v == '매각 예정', '종속기업의 매각예정 분류 표시는 아직 자동 처리하지 않습니다. 수기조정으로 넣어 주시면 반영됩니다.'),
    ('S08', lambda v: v in ('매각예정', '둘 다 있음'), '관계기업 투자의 매각예정 분류는 아직 자동 처리하지 않습니다. 수기조정으로 넣어 주시면 반영됩니다.'),
    ('S08', lambda v: v in ('공정가치 측정', '둘 다 있음'), '관계기업 투자를 공정가치로 측정하는 경우는 아직 자동 처리하지 않습니다. '
     '그 회사를 관계기업 목록에서 빼고 공정가치 평가액을 수기조정으로 넣어 주시면 반영됩니다.'),
]


def notices(ans):
    """답변에 따라 사용자에게 드릴 안내 문구 목록."""
    c = Ctx(ans)
    out = []
    for qid, f, msg in NOTICES:
        cond = _cond(QBY[qid], c)
        if cond and f(s(c.a.get(qid))) and msg not in out:
            out.append(msg)
    return out
EVENT_SCOPE = {'이벤트별': None, '처분이벤트별': ('일부처분', '지배력상실'), '상실이벤트별': ('지배력상실',),
               '단계이벤트별': ('단계취득',), '증감자이벤트별': ('증자감자', '유상증자', '유상감자', '무상증자', '무상감자', '자기주식취득', '자기주식처분')}


def _companies(c):
    p = s(c.parent.get('코드')) or None
    return ([p] if p else []) + [s(x.get('코드')) for x in c.subs]


def _events(c):
    """[(코드, 유형)]. 내역이 없으면 유형만 (None, 유형)."""
    ev = [(s(e.get('코드')) or None, s(e.get('유형')).replace(' ', '')) for e in c.events]
    have = {t for _, t in ev}
    for t in c.event_types():
        if t not in have and not (t == '증자감자' and have & set(EVENT_SCOPE['증감자이벤트별'])):
            ev.append((None, t))
    return ev


def _date_label(c, base):
    if base == '기준일별':
        return ', '.join(d.isoformat() for d in c.dates) if c.dates else '당기와 비교 기준일'
    if base in ('당기말',) and c.end:
        return c.end.isoformat()
    if base == '당기' and c.end:
        st = c.fy_start()
        return f'{st.isoformat()} ~ {c.end.isoformat()}'
    if base == '전기말' and c.end:
        return (c.fy_start() - dt.timedelta(days=1)).isoformat()
    return base


def _n2_text(c):
    """전기말 내부거래 요청 문구: 내부거래 유형 답(C03·C04)에 있는 것만. 답 전이면 전부."""
    parts = []
    if not c.ic_known or c.ic & {'채권채무', '매출·매입', '대여금·이자', '배당'}:
        parts.append('연결회사 간 채권채무와 거래 명세')
    if not c.ic_known or '기말 내부 재고' in c.ic:
        parts.append('내부 매입 재고와 판매회사 매출총이익률')
    if not c.ic_known or '유형자산 거래' in c.ic:
        parts.append('그때까지 연결회사 간 사고판 유형·무형자산 명세(거래일, 매각대금, 장부금액, 내용연수)')
    parts = parts or ['연결회사 간 채권채무와 거래 명세']
    return '전기말 기준 ' + ', '.join(parts) + '를 부탁드립니다.'


def _start_of(c, k):
    """종속기업 k 가 연결회사가 된 날(설립일 또는 취득일)."""
    if c.origin(k) == '설립':
        return c.found_info(k)[0]
    if c.origin(k) == '인수':
        return c.acq_info(k)['취득일']
    return _d(c._sub(k).get('취득일'))


def build_items(ans):
    """자료요청 행 목록. 행 = dict(분류, 요청, 기준일, 대상, 구분, 사유, 입력, 질문, 코드)."""
    c = Ctx(ans)
    rows = []
    fx = c.foreign() or []
    fx_ccy = sorted({f for _, f in fx})
    acq = c.acq_subs() if not c.prior_unknown else [s(x.get('코드')) for x in c.subs]
    sub_by = {s(x.get('코드')): x for x in c.subs}
    evs = _events(c)
    ass_by = {s(x.get('코드')): x for x in c.assoc}
    ev_date = {}
    for e in c.events:
        dd = _d(e.get('이벤트일'))
        if dd:
            ev_date[f'{s(e.get("코드")) or "대상 회사"} {s(e.get("유형")).replace(" ", "")}'] = dd
    for code, cat, text, base, scope, kind, why, inp, qid, cond in ITEMS:
        if code[0] == 'A' and not acq:
            continue
        if code[0] == 'E' and not evs:
            continue
        if code[0] == 'X' and not fx:
            continue
        if code[0] == 'R' and not c.has_assoc:
            continue
        if code[0] in ('I', 'W') and not (c.has_subs or c.has_assoc):
            continue
        if code in ('G2', 'G3', 'G4') and not c.has_subs:
            continue
        if code[0] == 'N' and not (c.initial and c.subs):
            continue
        if not cond(c):
            continue
        pe = c.prior_end()
        if code == 'N1':
            # 전기말에 이미 연결회사였던 곳(지배기업, 전기말 이전 설립·취득 종속기업)
            p = s(c.parent.get('코드'))
            targets = ([p] if p else []) + [k for k in (s(x.get('코드')) for x in c.subs)
                                            if not (pe and _d(_start_of(c, k)) and _d(_start_of(c, k)) > pe)]
            targets = targets or ['회사별']
        elif code == 'A3' and c.initial:
            targets = [k for k in acq if c.acq_info(k)['PPA'] != '없음']
            if not targets:
                continue
        elif scope == '설립별':
            targets = c.founded()
        elif scope == '사후평가별':
            targets = [k for k in c.no_ppa() if c.no_ppa_choice(k) == '사후 평가']
        elif code == 'A5':
            targets = [x for x in acq if (s(sub_by.get(x, {}).get('기능통화')) or c.ccy) != c.ccy]
            if not targets:
                continue
        elif scope == '취득별':
            targets = acq
        elif scope == '회사별':
            targets = _companies(c) or ['회사별']
        elif scope == '투자회사별':
            # 지배기업, 간접 보유가 있으면 종속기업도(종속기업이 다른 회사 지분을 보유)
            targets = (_companies(c) if s(c.a.get('C15')) == '있음' else _companies(c)[:1]) or ['지배기업']
        elif scope == '종속별':
            targets = [s(x.get('코드')) for x in c.subs] or ['종속기업별']
        elif scope == '해외별':
            targets = [x for x, _ in fx if x in sub_by]
        elif scope == '통화별':
            targets = fx_ccy
        elif scope == '관계별':
            targets = [s(x.get('코드')) for x in c.assoc] or ['관계기업별']
        elif scope in EVENT_SCOPE:
            allow = EVENT_SCOPE[scope]
            targets = [f'{e or "대상 회사"} {t}' for e, t in evs if allow is None or t in allow]
            targets = list(dict.fromkeys(targets))
        else:
            targets = ['연결실체']
        base_lbl = _date_label(c, base)
        k2 = '기본' if kind == '해당 시' and c.answered(qid) else kind
        if not targets:
            continue
        for t in targets:
            bl = base_lbl
            dd = None
            if base.startswith('취득일부터') and t in sub_by:
                d0 = _d(_start_of(c, t))
                d1 = c.prior_end() if base.endswith('전기말') else c.end
                if d1:
                    bl = f'{d0.isoformat() if d0 else "취득일"} ~ {d1.isoformat()}'
            elif base.startswith('취득일부터'):
                d1 = c.prior_end() if base.endswith('전기말') else c.end
                ds = [_d(_start_of(c, s(x.get('코드')))) for x in c.subs]
                ds = [x for x in ds if x]
                if d1:
                    bl = f'{min(ds).isoformat() if ds else "취득일"} ~ {d1.isoformat()}'
            elif base == '설립일':
                dd = c.found_info(t)[0]
            elif base == '취득일' and c.initial and t in sub_by:
                dd = c.acq_info(t)['취득일']
            elif base == '취득일':
                dd = _d((sub_by.get(t) or ass_by.get(t) or {}).get('취득일'))
            elif scope in EVENT_SCOPE:
                dd = ev_date.get(t)
            if dd:
                bl = dd.isoformat()
            if code == 'N2':
                text = _n2_text(c)
            rows.append(dict(코드=code, 분류=cat, 요청=text, 기준일=bl, 대상=t, 구분=k2, 사유=why, 입력=inp, 질문=qid))
    rows.sort(key=lambda r: (0 if r['구분'] == '우선' else 1))
    return rows


# ====================================================================== 엑셀 (RFI정리 스킬 감사 Data Request 양식 호환)
HEAD = ['No.', 'Categories', '세부번호', 'Data Request', '자료 기준일', '자료 요청일', '자료 수령일', '수령여부', 'Comments', 'Auditor_Comment',
        '수령 확인 내역', '대상 회사', '구분', '요청 사유']
WIDTH = [6, 16, 9, 56, 24, 13, 13, 9, 24, 20, 28, 14, 9, 30]
USER_COLS = len(HEAD)          # 사용자에게 보이는 열(모두). 입력 매핑은 _작업 폴더 JSON 에만 둔다


def write_request_xlsx(rows, path, title, base_label, req_date):
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter as CL
    thin = Side(style='thin', color='FFBFBFBF')
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    f = Font(name=FONT, size=11)
    fb = Font(name=FONT, size=11, bold=True)
    fh = Font(name=FONT, size=11, bold=True, color='FFFFFFFF')
    hdr = PatternFill('solid', fgColor='FF000000')
    yel = PatternFill('solid', fgColor='FFFFFF00')
    wrap = Alignment(wrap_text=True, vertical='top')
    mid = Alignment(horizontal='center', vertical='center', wrap_text=True)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '1. RFI'
    ws.sheet_view.showGridLines = False
    ws['A1'] = title
    ws['A1'].font = Font(name=FONT, size=11, bold=True)
    ws['J3'] = base_label
    ws['J3'].font = f
    for j, h in enumerate(HEAD, 1):
        ws.merge_cells(start_row=5, start_column=j, end_row=6, end_column=j)
        for r in (5, 6):
            cc = ws.cell(r, j)
            cc.fill, cc.font, cc.alignment, cc.border = hdr, fh, mid, box
        ws.cell(5, j).value = h
        ws.column_dimensions[CL(j)].width = WIDTH[j - 1]
    r = 7
    cats, major, prev_cat, minor, starts = [], 0, None, 0, []
    for x in rows:
        if x['분류'] != prev_cat:
            major += 1
            minor = 0
            prev_cat = x['분류']
            starts.append(r)
            ws.cell(r, 1).value = major
            ws.cell(r, 2).value = x['분류']
        minor += 1
        x['DR'] = f'{major}-{minor}'
        vals = [None, None, x['DR'], x['요청'], x['기준일'], req_date, None, 'X', None, None, None, x['대상'], x['구분'], x['사유']]
        for j, v in enumerate(vals, 1):
            cc = ws.cell(r, j)
            if v is not None:
                cc.value = v
            cc.font, cc.border = f, box
            cc.alignment = Alignment(horizontal='center', vertical='top', wrap_text=True) if j in (1, 3, 6, 7, 8, 13) else wrap
        ws.cell(r, 6).number_format = 'yyyy-mm-dd'
        ws.cell(r, 7).number_format = 'yyyy-mm-dd'
        lines = max(1, -(-len(x['요청']) // 26), -(-len(x['사유']) // 13), -(-len(str(x['기준일'])) // 22))
        ws.row_dimensions[r].height = 17 * lines + 4
        r += 1
    last = r - 1
    starts.append(last + 1)
    for i in range(len(starts) - 1):
        a, b = starts[i], starts[i + 1] - 1
        if b > a:
            ws.merge_cells(start_row=a, start_column=1, end_row=b, end_column=1)
            ws.merge_cells(start_row=a, start_column=2, end_row=b, end_column=2)
        ws.cell(a, 1).alignment = mid
        ws.cell(a, 2).alignment = mid
    # 검증: 수령여부 집계와 항목 수
    top = last + 2
    rng = f'H7:H{last}'
    lines = [('O', f'=COUNTIF({rng},"O")'), ('△', f'=COUNTIF({rng},"△")'), ('X', f'=COUNTIF({rng},"X")'),
             ('요청 항목 수', f'=COUNTA(D7:D{last})'), ('차이', f'=K{top + 3}-SUM(K{top}:K{top + 2})')]
    for i, (t, fm) in enumerate(lines):
        lc, vc = ws.cell(top + i, 10), ws.cell(top + i, 11)
        lc.value, vc.value = t, fm
        for cc in (lc, vc):
            cc.font, cc.border = f, box
        lc.alignment = Alignment(horizontal='right')
        vc.alignment = Alignment(horizontal='center')
        vc.number_format = '#,##0;[Red](#,##0);-'
        if t == '차이':
            vc.fill = yel
            lc.font = fb
    ws.freeze_panes = 'E7'
    ws.print_title_rows = '5:6'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_area = f'A1:N{last}'
    p = wb.properties
    p.creator = ''
    p.lastModifiedBy = ''
    p.title = None
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    wb.save(path)
    _strip_app(path)
    return rows


def _strip_app(path):
    """docProps/app.xml 의 작성 프로그램 흔적을 비운다."""
    import zipfile
    import shutil
    tmp = path + '.tmp'
    with zipfile.ZipFile(path) as zi, zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zo:
        for it in zi.infolist():
            data = zi.read(it.filename)
            if it.filename == 'docProps/app.xml':
                t = data.decode('utf-8')
                t = re.sub(r'<Application>.*?</Application>', '<Application></Application>', t)
                t = re.sub(r'<AppVersion>.*?</AppVersion>', '', t)
                data = t.encode('utf-8')
            zo.writestr(it, data)
    shutil.move(tmp, path)


# ====================================================================== 정책 초안
def policy_draft(ans):
    import consol_policy as CP
    c = Ctx(ans)
    std = c.std
    out = dict(적용기준=std, 기준일=[d.isoformat() for d in c.dates], 필드={}, 파라미터={}, 회사별={}, 재질문=[])

    def need(qid):
        if qid not in out['재질문']:
            out['재질문'].append(qid)

    if std is None:
        need('Q02')
    if not c.dates:
        for q in ('Q03', 'Q04', 'Q05'):
            if not c.answered(q):
                need(q)
    pending_prior = c.has_prior_wp

    # 답변으로 정하는 필드 -> (질문, 값 함수)
    def nci():
        return {'비례지분': 'proportionate', '공정가치': 'fair_value'}.get(c.nci) if std == IFRS else 'proportionate'

    def basis():
        if c.basis is None:
            return None
        if std == GAAP:
            return 'equity'          # 일반기업회계기준 허용값은 지분법 하나. 회사 시트 칸으로 종속기업별 원가 처리
        return {'원가법': 'cost', '지분법': 'equity'}.get(c.basis)

    def gw_partial():
        v = s(c.a.get('C08'))
        return {'비지배지분으로 대체': 'nci_transfer', '처분 비율만큼 제거': 'pro_rata'}.get(v)

    def loc_oci():
        return {'처분 비율만큼': 'pro_rata', '전액': 'full'}.get(s(c.a.get('C10')))

    def cfid():
        if std == GAAP:
            return 'kgaap_fixed'
        return {'회사 재무제표대로': 'company_input', '모두 영업활동': 'all_operating', '수취는 투자, 지급은 재무': 'investing_financing'}.get(s(c.a.get('C18')))

    def gap():
        return {'모두 같음': 0, '3개월 이내 차이': 3, '3개월 초과 차이': None}.get(c.gap)

    def align():
        if c.policy_diff == '모두 같음':
            return 'none'
        return None

    def local():
        return {'연결 기준으로 조정된 것': 'no', '현지 기준 그대로': 'yes'}.get(s(c.a.get('C19')))

    def sme():
        return {'적용하지 않음': 'none', '적용함': 'sme'}.get(s(c.a.get('C20')))

    MAP = {
        'nci_measurement': ('Q09', nci, lambda: std == IFRS and c.has_subs),
        'investment_basis': ('Q08', basis, lambda: c.has_subs),
        'goodwill_on_partial_disposal': ('C08', gw_partial, lambda: std == GAAP and '일부 처분' in c.chg),
        'loss_of_control_oci': ('C10', loc_oci, lambda: std == GAAP and '지배력 상실' in c.chg),
        'cf_interest_dividend': ('C18', cfid, lambda: std == IFRS and c.cf == '작성'),
        'reporting_date_gap_max_months': ('Q13', gap, lambda: c.has_subs),
        'policy_alignment_exception': ('Q14', align, lambda: c.has_subs),
        'allow_local_gaap_foreign_sub': ('C19', local, lambda: std == GAAP and bool(c.foreign())),
        'sme_flags': ('C20', sme, lambda: std == GAAP),
    }
    for name, f in CP.FIELDS.items():
        dflt = f['defaults'][std] if std else None
        if name in MAP:
            qid, fn, applies = MAP[name]
            if std is None:
                out['필드'][name] = dict(값=None, 출처='미답변', 재질문=qid)
                continue
            if not applies():
                out['필드'][name] = dict(값=dflt, 출처='기준 기본값(해당 거래 없음)', 재질문=None)
                continue
            v = fn()
            if v is None:
                out['필드'][name] = dict(값=None, 출처='미답변', 재질문=qid)
                need(qid)
            elif v not in f['allowed'][std] and name != 'reporting_date_gap_max_months':
                out['필드'][name] = dict(값=None, 출처=f'답변 {qid} 값 {v} 는 {std} 허용값 밖', 재질문=qid)
                need(qid)
            else:
                src = f'답변 {qid}'
                if pending_prior and QBY.get(qid, {}).get('전기확인') and qid not in c.confirmed:
                    src += '(전기 정산표, 확인 대기)'
                out['필드'][name] = dict(값=v, 출처=src, 재질문=None)
        else:
            out['필드'][name] = dict(값=dflt, 출처='기준 기본값' if std else '미답변', 재질문=None if std else 'Q02')
    # 파라미터: 영업권 내용연수(일반기업회계기준 기본값 없음)
    if std == GAAP and c.subs:
        gl = {}
        need_gw = set(c.gw_subs())
        for x in c.subs:
            k = s(x.get('코드'))
            if k not in need_gw:
                continue                                  # 최초 연결의 설립 종속기업: 영업권 없음
            v = c.gw_life.get(k) if c.gw_life else None
            gl[k] = v if not _blank(v) else None
            if gl[k] is None:
                need('Q10')
        out['파라미터']['goodwill_useful_life_years'] = gl
    # 회사별 칸
    for x in c.subs:
        k = s(x.get('코드'))
        out['회사별'][k] = {'투자주식 장부 기준': {'원가법': '원가', '지분법': '지분법'}.get(c.basis),
                         '투자 일시적차이 이연법인세 인식': {'인식함': 'Y', '인식하지 않음': 'N'}.get(s(c.a.get('C14')))}
    for q in Q:
        cond = _cond(q, c)
        if cond and not c.answered(q['id']) and not (q['전기확인'] and c.has_prior_wp):
            need(q['id'])
    out['재질문'] = sorted(set(out['재질문']), key=lambda i: [x['id'] for x in Q].index(i))
    # 연결범위 판단 답변(내부 기록). 전기 정산표가 있고 바뀐 점이 없으면 정산표 범위 그대로
    out['범위판단'] = {q['id']: (s(c.a.get(q['id'])) or None) for q in Q if q['id'][0] == 'S' and _cond(q, c)}
    out['안내'] = notices(ans)
    out['최초연결'], out['가정'] = initial_summary(c)
    return out


def _cl(c, k):
    """문구용 회사 표시: 회사명(코드)."""
    x = c._sub(k) or next((y for y in c.assoc if s(y.get('코드')) == k), {})
    nm = s(x.get('회사명'))
    return f'{nm}({k})' if nm and nm != k else k


def initial_summary(c):
    """최초 연결 판단 기록(내부)과 엔진이 가정으로 계산하는 항목(사용자에게 한곳에 모아 보이는 정중한 문구)."""
    if not c.initial:
        return None, []
    info = dict(구분={}, 비교전기연결=('예' if c.cmp_consol else '아니요') + ('' if c.f05 else '(답 전 기본값)'),
                평가보고서없음={}, 개시전지분변동=s(c.a.get('F04')) or None, 환율이력=s(c.a.get('F06')) or None)
    notes = []
    for x in c.subs:
        k = s(x.get('코드'))
        o = c.origin(k)
        if o == '설립':
            d, amt = c.found_info(k)
            info['구분'][k] = dict(구분='설립', 설립일=d.isoformat() if d else None, 출자액=amt)
        elif o == '인수':
            ai = c.acq_info(k)
            info['구분'][k] = dict(구분='인수', 취득일=ai['취득일'].isoformat() if ai['취득일'] else None, 취득대가=ai['취득대가'], PPA=ai['PPA'])
        else:
            info['구분'][k] = None
    for k in c.no_ppa():
        ch = c.no_ppa_choice(k)
        info['평가보고서없음'][k] = ch
        if ch == '장부금액':
            notes.append(f'{_cl(c, k)}의 인수 건은 공정가치 평가 보고서가 없어, 말씀하신 대로 취득일 장부금액을 공정가치로 보고 공정가치 차액 없이 계산합니다.')
    if c.ncmp and not c.f05:
        notes.append('비교 전기를 연결 기준으로 함께 작성할지 답을 주시기 전까지는 연결 기준으로 작성하는 것으로 두었습니다.')
    fs = c.foreign_subs() or []
    hist = s(c.a.get('F06'))
    if fs and hist in ('없음', '일부만 있음'):
        who = ', '.join(_cl(c, k) for k in fs)
        notes.append(f'{who}의 자본 항목은 환율 이력이 {"없어" if hist == "없음" else "일부만 있어"} 취득일 환율과 연도별 평균환율로 근사해 환산합니다. '
                     '환율 이력을 받으면 다시 계산하겠습니다.')
    return info, notes


# ====================================================================== plan
def _prefill(folder, ans, draft):
    """template 입력 폴더에 착수 답변 값만 미리 채운다(설정, 회사, 정책 덮어쓰기)."""
    import openpyxl
    import consol_policy as CP
    c = Ctx(ans)
    p = os.path.join(folder, '00_연결구조.xlsx')
    wb = openpyxl.load_workbook(p)
    ws = wb['설정']
    put = {}
    if c.std:
        put[CP.SETTING_KEY] = c.std
    if s(c.scope.get('연결실체명')):
        put['연결실체명'] = s(c.scope.get('연결실체명'))
    if s(c.parent.get('코드')):
        put['지배기업 회사코드'] = s(c.parent.get('코드'))
    put['표시통화'] = c.ccy
    if c.end:
        put['회계연도 시작월'] = c.fy_start_month
    for i, d in enumerate(c.dates[:6], 1):
        put[f'기준일{i}'] = dt.datetime(d.year, d.month, d.day)
    for r in range(2, ws.max_row + 1):
        k = ws.cell(r, 1).value
        if k in put:
            ws.cell(r, 2).value = put[k]
    wc = wb['회사']
    rows = []
    if s(c.parent.get('코드')):
        rows.append({1: s(c.parent.get('코드')), 2: c.parent.get('회사명'), 3: '지배', 4: s(c.parent.get('기능통화')) or c.ccy,
                     5: c.parent.get('법인세율')})
    basis = {'원가법': '원가', '지분법': '지분법'}.get(c.basis)
    oth = {'인식함': 'Y', '인식하지 않음': 'N'}.get(s(c.a.get('C14')))
    eq_rows = []
    for x in c.subs:
        k = s(x.get('코드'))
        d = _d(x.get('취득일'))
        amt, note = x.get('취득대가'), None
        o = c.origin(k) if c.initial else None
        if o == '설립':
            # 설립 출자: 취득일 = 설립일, 취득대가 = 출자액, 취득시 자본 = 자본금(출자액). 영업권·PPA 없음
            d0, a0 = c.found_info(k)
            d, amt, note = d0 or d, a0 if a0 is not None else amt, '설립 출자'
            fc = (c._f('F01', k) or {}) if isinstance(c._f('F01', k), dict) else {}
            if (s(x.get('기능통화')) or c.ccy) != c.ccy:
                a_fc = fc.get('출자액(기능통화)')            # 해외 설립: 기능통화 출자액을 주셨을 때만 채운다
                if not _blank(a_fc):
                    eq_rows.append([k, '자본금', a_fc, '설립 출자'])
            elif a0 is not None:
                eq_rows.append([k, '자본금', a0, '설립 출자'])
        elif o == '인수':
            ai = c.acq_info(k)
            d = ai['취득일'] or d
            amt = ai['취득대가'] if ai['취득대가'] is not None else amt
            if ai['PPA'] == '없음' and c.no_ppa_choice(k) == '장부금액':
                note = '평가 보고서 없음, 취득일 장부금액을 공정가치로 봄'
        rows.append({1: k, 2: x.get('회사명'), 3: '종속', 4: s(x.get('기능통화')) or c.ccy, 5: x.get('법인세율'), 6: x.get('지분율'),
                     8: dt.datetime(d.year, d.month, d.day) if d else None, 9: amt, 15: oth, 18: note,
                     20: (c.gw_life or {}).get(k) if (c.std == GAAP and o != '설립') else None, 21: basis})
    for x in c.assoc:
        d = _d(x.get('취득일'))
        rows.append({1: s(x.get('코드')), 2: x.get('회사명'), 3: s(x.get('구분')) or '관계기업', 4: s(x.get('기능통화')) or c.ccy,
                     5: x.get('법인세율'), 6: x.get('지분율'), 8: dt.datetime(d.year, d.month, d.day) if d else None})
    for i, row in enumerate(rows, 2):
        for j, v in row.items():
            if v not in (None, ''):
                wc.cell(i, j).value = v
                if j == 8:
                    wc.cell(i, j).number_format = 'yyyy-mm-dd'
    if eq_rows and '취득시 자본' in wb.sheetnames:
        we = wb['취득시 자본']
        have = {(s(we.cell(r, 1).value), s(we.cell(r, 2).value)) for r in range(2, we.max_row + 1)}
        r = 2
        for row in eq_rows:
            if (row[0], row[1]) in have:
                continue
            while we.cell(r, 1).value not in (None, ''):
                r += 1
            for j, v in enumerate(row, 1):
                we.cell(r, j).value = v
            r += 1
    # 정책 덮어쓰기: 답변으로 정했고 기준 기본값과 다른 값만
    wp = wb['정책']
    for r in range(2, wp.max_row + 1):
        name = wp.cell(r, 1).value
        x = draft['필드'].get(name)
        if not x or x['값'] is None or not str(x['출처']).startswith('답변') or not c.std:
            continue
        if name == 'reporting_date_gap_max_months':
            continue
        if x['값'] != CP.FIELDS[name]['defaults'][c.std]:
            wp.cell(r, 6).value = x['값']
    wb.save(p)


def plan(ans_path, out):
    ans = json.load(open(ans_path, encoding='utf-8'))
    c = Ctx(ans)
    os.makedirs(out, exist_ok=True)
    work = os.path.join(out, '_작업')
    os.makedirs(work, exist_ok=True)
    rows = build_items(ans)
    stamp = c.end.isoformat() if c.end else '기준일미정'
    req_date = dt.date.today()
    title = (s(c.scope.get('연결실체명')) + ' ').lstrip() + '연결재무제표 자료요청목록'
    base = '기준일 : ' + (', '.join(d.isoformat() for d in c.dates) if c.dates else '확인 중')
    xp = os.path.join(out, f'자료요청목록_{stamp}.xlsx')
    write_request_xlsx(rows, xp, title, base, req_date)
    mp = [dict(DR=r['DR'], 항목코드=r['코드'], 대상=r['대상'], 입력위치=r['입력'], 관련질문=r['질문']) for r in rows]
    draft = policy_draft(ans)
    with open(os.path.join(work, '정책초안.json'), 'w', encoding='utf-8') as fh:
        json.dump(draft, fh, ensure_ascii=False, indent=1)
    with open(os.path.join(work, '자료요청_매핑.json'), 'w', encoding='utf-8') as fh:
        json.dump(mp, fh, ensure_ascii=False, indent=1)
    inp = os.path.join(out, '입력폴더')
    rc = subprocess.call([sys.executable, os.path.join(HERE, 'run_consol.py'), 'template', inp], stdout=subprocess.DEVNULL, env=consol_paths.child_env())
    if rc != 0:
        print('입력 폴더 생성 실패', rc)
        return 2
    _prefill(inp, ans, draft)
    print(json.dumps(dict(자료요청목록=xp, 항목수=len(rows), 입력폴더=inp, 정책초안=os.path.join(work, '정책초안.json'),
                          재질문=draft['재질문'], 안내=draft['안내'], 가정=draft['가정']), ensure_ascii=False))
    return 0


# ====================================================================== check
CHECKS = {
    'K01': ('설정 적용기준 = 착수 답변 Q02', '중대'),
    'K02': ('설정 기준일 = 착수 답변으로 정한 기준일 목록', '중대'),
    'K03': ('설정 지배기업 회사코드 = Q06 지배기업', '중대'),
    'K04': ('회사 시트 종속기업 = Q06 종속기업(빠짐, 더 있음)', '중대'),
    'K05': ('종속기업 지분율, 취득일, 기능통화 = Q06', '중대'),
    'K06': ('관계기업 행과 관계기업 시트(Q07 있음)', '중대'),
    'K07': ('해외 회사 통화의 기준일별 환율', '중대'),
    'K08': ('취득 대상 종속기업의 취득시 자본', '중대'),
    'K09': ('취득 대상 종속기업의 PPA(C06 있음 또는 미답변)', '중대'),
    'K10': ('일반기업회계기준 영업권 내용연수', '중대'),
    'K11': ('투자주식 장부 기준 = Q08, 지분법이면 지분법 시트', '중대'),
    'K12': ('계속 연결이면 전기 이월 자료 또는 개시자본', '중대'),
    'K13': ('Q11·Q12 지분 변동 = 지분변동 시트 행', '중대'),
    'K14': ('연결현금흐름표 작성이면 회사별 CF', '중대'),
    'K15': ('회사 시트 지배·종속 회사의 잔액 행', '중대'),
    'K16': ('C03·C04 내부거래 유형별 시트 행', '보완'),
    'K17': ('종속기업 법인세율', '보완'),
    'K18': ('결산일 3개월 초과 차이', '중대'),
    'K19': ('간접 보유(C15 있음)이면 소유관계 시트', '중대'),
    'K20': ('엔진이 기본값으로만 계산하는 정책 답변(비지배지분 공정가치, 결산일 차이, 정책 불일치)', '검토'),
    'K21': ('착수 답변 미완료(다시 여쭐 질문)', '보완'),
    'K22': ('지분변동 시트에 답변에 없는 거래', '보완'),
    'K23': ('최초 연결이고 비교 전기 연결이면 회사별 전기말 시산표(잔액 시트 전기말 칸)', '중대'),
    'K24': ('평가 보고서 없는 인수 건의 공정가치 차액 처리 판단(F03)', '중대'),
    'K25': ('최초 연결 해외 종속기업 자본 환율 이력(F06 답, 취득일 환율)', '보완'),
    'K26': ('최초 연결 취득 이후 개시일 전 지분 변동 이력(F04 답, 지분변동 시트 개시 전 행)', '보완'),
    'K27': ('최초 연결 전기말 내부거래·내부 재고 미실현(전기말 기준일 행)', '보완'),
    'K28': ('최초 연결 엔진이 가정으로 계산하는 항목(정책초안 가정 목록)', '검토'),
}
ICT_SHEET = {'채권채무': ['채권채무'], '매출·매입': ['수익비용'], '기말 내부 재고': ['미실현_재고'], '유형자산 거래': ['미실현_유형자산'],
             '배당': ['배당'], '대여금·이자': ['채권채무', '수익비용'], '사채·리스': ['내부사채', '내부리스'], '대손충당금': ['내부충당금']}


def _f(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def check(inp, ans_path, out=None):
    import consol_io
    import consol_policy as CP
    ans = json.load(open(ans_path, encoding='utf-8'))
    c = Ctx(ans)
    raw = consol_io.read_folder(inp)
    st = raw['settings']
    res = []     # (코드, 등급, 내부 메시지, 사용자 요청 문구 또는 None, 대상)

    def add(k, msg, ask=None, who='연결실체', sev=None):
        res.append(dict(코드=k, 등급=sev or CHECKS[k][1], 내용=msg, 요청=ask, 대상=who))

    for e in raw.get('errors') or []:
        add('K15', e, '회사별 시산표와 연결 기초 자료', sev='중대')
    # K01
    std_in = CP.STD_ALIASES.get(s(st.get(CP.SETTING_KEY)).upper().replace(' ', ''), CP.STD_ALIASES.get(s(st.get(CP.SETTING_KEY)), '?'))
    if c.std and std_in != c.std:
        add('K01', f'설정 적용기준 {std_in} 와 답변 {c.std} 다름')
    # K02
    dates = [_d(st.get(f'기준일{i}')) for i in range(1, 7)]
    dates = [d for d in dates if d]
    if c.dates and dates != c.dates:
        add('K02', f'설정 기준일 {[d.isoformat() for d in dates]} 와 착수 기준일 {[d.isoformat() for d in c.dates]} 다름')
    K = len(dates)
    # K03
    pc = s(c.parent.get('코드'))
    if pc and s(st.get('지배기업 회사코드')) != pc:
        add('K03', f'설정 지배기업 {s(st.get("지배기업 회사코드"))} 와 답변 {pc} 다름')
    co = {s(r[0]): r for r in raw.get('회사') or [] if s(r[0])}
    subs_in = {k: r for k, r in co.items() if s(r[2]) == '종속'}
    assoc_in = {k: r for k, r in co.items() if s(r[2]) in ('관계기업', '공동기업')}
    subs_ans = {s(x.get('코드')): x for x in c.subs}
    # K04 / K05
    if c.subs_known:
        for k in sorted(set(subs_ans) - set(subs_in)):
            add('K04', f'답변 종속기업 {k} 가 회사 시트에 없음', '연결대상 회사 현황(회사별 지분율, 취득일)', k)
        for k in sorted(set(subs_in) - set(subs_ans)):
            add('K04', f'회사 시트 종속기업 {k} 가 착수 답변에 없음', '연결범위 확인(착수 때 말씀하신 범위와 다른 회사)', k)
        if len(subs_in) != len(subs_ans):
            add('K04', f'종속기업 수 답변 {len(subs_ans)}, 회사 시트 {len(subs_in)}')
        for k in sorted(set(subs_ans) & set(subs_in)):
            x, r = subs_ans[k], subs_in[k]
            sh, si = _f(x.get('지분율')), _f(r[5])
            if sh is not None and k not in _struct_subs(raw) and (si is None or abs(sh - si) > 1e-6):
                add('K05', f'{k} 지분율 답변 {sh}, 회사 시트 {si}', '종속기업 지분율 확인', k)
            da, di = _d(x.get('취득일')), _d(r[7])
            if da and da != di:
                add('K05', f'{k} 취득일 답변 {da}, 회사 시트 {di}', '종속기업 취득일 확인', k)
            fa, fi = s(x.get('기능통화')) or c.ccy, s(r[3]) or c.ccy
            if fa != fi:
                add('K05', f'{k} 기능통화 답변 {fa}, 회사 시트 {fi}', '종속기업 기능통화 확인', k)
    # K06
    if c.has_assoc:
        want = [s(x.get('코드')) for x in c.assoc]
        if not assoc_in and not want:
            add('K06', '관계기업 있음으로 답했으나 회사 시트에 관계기업 행 없음', '관계기업 현황(보유회사, 지분율, 취득일)')
        for k in want:
            if k not in assoc_in:
                add('K06', f'관계기업 {k} 회사 시트에 없음', '관계기업 현황(보유회사, 지분율, 취득일)', k)
        have = {s(r[0]) for r in raw.get('관계기업') or []}
        for k in (want or list(assoc_in)):
            if k not in have:
                add('K06', f'관계기업 {k} 관계기업 시트 행 없음', '관계기업 재무제표(순자산, 당기순이익, 기타포괄손익)', k)
    # K07 환율
    pres = s(st.get('표시통화')) or c.ccy
    fx_need = {}
    for k, r in {**subs_in, **assoc_in}.items():
        f = s(r[3]) or pres
        if f != pres:
            fx_need.setdefault(f, []).append(k)
    for k, f in (c.foreign() or []):
        fx_need.setdefault(f, [])
        if k not in fx_need[f]:
            fx_need[f].append(k)
    rates = {}
    for r in raw.get('환율') or []:
        try:
            rates.setdefault(s(r[0]), set()).add(int(float(r[1])))
        except (TypeError, ValueError):
            pass
    for f, ks in sorted(fx_need.items()):
        miss = [i for i in range(1, K + 1) if i not in rates.get(f, set())]
        if miss:
            add('K07', f'{f} 환율 기준일 번호 {miss} 없음(대상 {", ".join(ks)})', f'{f} 기말환율과 기간 평균환율', f)
    # K08 / K09 취득 자료
    acq = c.acq_subs() if c.subs_known and not c.prior_unknown else list(subs_in)
    carry = bool(raw.get('carry'))
    eq_have = {s(r[0]) for r in raw.get('취득시 자본') or []}
    ppa_have = {s(r[0]) for r in raw.get('PPA') or []}
    ppa_ans = s(ans.get('C06'))
    # 전기 정산표가 있어도 이월 자료가 없으면 엔진은 취득일부터 다시 쌓는다: 모든 종속기업 취득시 자본이 필요(정산표에서 옮김)
    need_eq = set(acq) | (set(subs_in) if not carry else set())
    for k in sorted(need_eq):
        if k in subs_in and k not in eq_have:
            from_wp = c.has_prior_wp and k not in c.new_subs()
            fnd = c.initial and c.origin(k) == '설립'
            add('K08', f'{k} 취득시 자본 행 없음' + (' (전기 정산표 투자·자본 상계 내역에서 옮길 것)' if from_wp else '') + (' (설립 출자)' if fnd else ''),
                None if from_wp else ('설립 때 출자(주금 납입) 내역과 법인 등기사항증명서' if fnd else '취득일 재무상태표'), k)
    for k in sorted(acq):
        if k not in subs_in or k in ppa_have:
            continue
        if c.initial and c.acq_info(k)['PPA'] == '없음':
            ch = c.no_ppa_choice(k)
            if ch is None:
                add('K24', f'{k} 평가 보고서 없음, 처리 판단 미답', '평가 보고서가 없는 인수 건의 공정가치 차액 처리 방법(취득일 장부금액을 공정가치로 볼지, '
                    '사후 평가를 받으실지)', k)
            elif ch == '사후 평가':
                add('K09', f'{k} 사후 평가로 답, PPA 행 없음', '사후 공정가치 평가 결과(항목별 공정가치 차액과 내용연수)', k)
            continue
        if ppa_ans != '공정가치 차액 없음':
            add('K09', f'{k} PPA 행 없음(C06 답변 {ppa_ans or "없음"})', '공정가치 평가(PPA) 보고서', k)
    # K10 영업권 내용연수
    if c.std == GAAP:
        common = None
        for r in raw.get('정책') or []:
            if s(r[0]) == CP.PARAM_GW_LIFE and s(r[5]):
                common = r[5]
        for k, r in subs_in.items():
            if c.initial and c.origin(k) == '설립':
                continue                                  # 설립 출자: 영업권 없음
            if (len(r) <= CP.COMPANY_GW_LIFE_COL or s(r[CP.COMPANY_GW_LIFE_COL]) == '') and common is None:
                add('K10', f'{k} 영업권 내용연수 없음', '영업권 내용연수', k)
    # K11 투자주식 장부 기준
    if c.basis in ('원가법', '지분법'):
        want = '원가' if c.basis == '원가법' else '지분법'
        eqm = {s(r[0]) for r in raw.get('지분법') or []}
        for k, r in subs_in.items():
            got = s(r[20]) if len(r) > 20 else ''
            got = got or '원가'
            if got != want:
                add('K11', f'{k} 투자주식 장부 기준 {got}, 답변 {want}')
            if want == '지분법' and k not in eqm:
                add('K11', f'{k} 지분법 시트 행 없음', '종속기업투자 지분법 평가 명세', k)
    # K12 계속 연결
    if not c.first and not c.prior_unknown:
        if not carry and not raw.get('open_equity'):
            add('K12', '전기 이월 자료와 개시자본 모두 없음', '전기 최종 연결정산표' if c.has_prior_wp else '전기 연결감사보고서')
    # K13 지분 변동
    ev_rows = [(s(r[0]), s(r[2]).replace(' ', '')) for r in raw.get('지분변동') or [] if s(r[0])]
    ev_types = {t for _, t in ev_rows}
    for code, t in _events(c):
        alts = EVENT_SCOPE['증감자이벤트별'] if t == '증자감자' else (t,)
        hit = [x for x in ev_rows if x[1] in alts and (code is None or x[0] == code)]
        if not hit:
            add('K13', f'지분 변동 {code or ""} {t} 행 없음', '지분 변동 명세(거래일, 지분율 변동 전후, 거래대가)', code or '연결실체')
    if not _events(c) and ev_rows and c.answered('Q11') and c.answered('Q12'):
        add('K22', f'답변은 지분 변동 없음, 지분변동 시트 {len(ev_rows)}행', '당기 지분 변동 여부 확인')
    for k in c.new_subs():
        r = subs_in.get(k)
        if r is not None and _d(r[7]) and c.fy_start() and _d(r[7]) < c.fy_start():
            add('K05', f'{k} 신규 취득으로 답했으나 회사 시트 취득일이 당기 전', '종속기업 취득일 확인', k)
    _ = ev_types
    # K14 CF
    if c.cf == '작성':
        cf = raw.get('CF') or []
        if not cf:
            add('K14', '연결현금흐름표 작성인데 CF 시트 비어 있음', '회사별 현금흐름표와 현금흐름 정산표')
        else:
            have = {(s(r[0]), int(_f(r[1]) or 0)) for r in cf}
            for k in [pc] + list(subs_in) if pc else list(subs_in):
                ks = [i for i in range(1, K + 1) if (k, i) not in have]
                d_acq = _d(subs_in[k][7]) if k in subs_in else None
                ks = [i for i in ks if not (d_acq and i - 1 < len(dates) and dates[i - 1] < d_acq)]
                if ks:
                    add('K14', f'{k} CF 기준일 번호 {ks} 없음', '현금흐름표와 현금흐름 정산표', k, sev='보완')
    # K15 잔액
    bal = {s(r[0]) for r in raw.get('잔액') or []}
    for k in ([pc] if pc else []) + list(subs_in):
        if k and k not in bal:
            add('K15', f'{k} 잔액 행 없음', '합계잔액시산표(기능통화)', k)
    # K16 내부거래
    for t in sorted(c.ic):
        sheets = ICT_SHEET.get(t, [])
        if sheets and not any(raw.get(x) for x in sheets):
            add('K16', f'내부거래 {t} 있음으로 답했으나 {", ".join(sheets)} 시트 비어 있음', _ICT_ASK.get(t, '연결회사 간 거래 명세'))
    # K17 법인세율
    for k, r in subs_in.items():
        if _f(r[4]) is None:
            add('K17', f'{k} 법인세율 없음', '회사별 적용 법인세율', k)
    # K18 결산일
    if c.gap == '3개월 초과 차이':
        add('K18', '결산일 차이 3개월 초과: 종속기업 추가 재무제표 필요', '지배기업 결산일 기준 종속기업 재무제표')
    # K19 간접 보유
    if s(ans.get('C15')) == '있음' and not raw.get('소유관계'):
        add('K19', '간접 보유 있음, 소유관계 시트 비어 있음', '간접 보유 지분 명세(보유회사, 피보유회사, 지분율)')
    # K20 엔진 처리 한계
    if c.std == IFRS and c.nci == '공정가치':
        add('K20', '비지배지분 공정가치 측정은 엔진이 비례지분으로 계산(REVIEW U22)')
    if c.gap == '3개월 이내 차이':
        add('K20', '결산일 차이 조정은 엔진 밖: 06 수기조정으로 반영')
    if c.policy_diff == '다른 부분 있음':
        add('K20', '회계정책 차이는 조정 후 잔액 입력 또는 06 수기조정')
    # K23~K28 최초 연결
    if c.initial and c.subs_known:
        _check_initial(c, raw, dates, subs_in, pc, add)
    # K21 미답변
    nq = next_questions(ans)
    pend = [q['id'] for q in nq['다음_묶음'] + nq['대화로_여쭐_질문']] + [x['id'] for x in nq['전기정산표_확인']]
    if pend:
        add('K21', f'다시 여쭐 질문 {pend}', None)
    crit = [x for x in res if x['등급'] == '중대']
    code = 1 if crit else 0
    summary = dict(결과='계산 진행 가능' if code == 0 else '자료 보완 후 계산', exit=code,
                   중대=len(crit), 보완=len([x for x in res if x['등급'] == '보완']), 검토=len([x for x in res if x['등급'] == '검토']),
                   항목=res)
    asks = []
    for x in res:
        if x['요청']:
            key = (x['요청'], x['대상'])
            if key not in [(a['요청'], a['대상']) for a in asks]:
                asks.append(dict(요청=x['요청'], 대상=x['대상'], 분류='추가 요청', 사유=_ASK_WHY.get(x['코드'], '연결 계산 전 확인')))
    summary['추가로_부탁드릴_자료'] = asks
    if out:
        os.makedirs(os.path.join(out, '_작업'), exist_ok=True)
        with open(os.path.join(out, '_작업', '점검결과.json'), 'w', encoding='utf-8') as fh:
            json.dump(summary, fh, ensure_ascii=False, indent=1, default=str)
        if asks:
            rows = [dict(코드='추가', 분류='추가로 부탁드릴 자료', 요청=a['요청'], 기준일=_date_label(c, '기준일별'), 대상=a['대상'],
                         구분='기본', 사유=a['사유'], 입력='', 질문='') for a in asks]
            stamp = c.end.isoformat() if c.end else '기준일미정'
            write_request_xlsx(rows, os.path.join(out, f'추가자료요청_{stamp}.xlsx'), '연결재무제표 추가로 부탁드릴 자료',
                               '기준일 : ' + (', '.join(d.isoformat() for d in c.dates) or '확인 중'), dt.date.today())
    return code, summary


_ICT_ASK = {'채권채무': '연결회사 간 채권채무 대사표', '매출·매입': '연결회사 간 매출, 매입 등 수익비용 명세',
            '기말 내부 재고': '기말 내부 매입 재고와 판매회사 매출총이익률', '유형자산 거래': '연결회사 간 유형자산 거래 명세',
            '배당': '연결회사 간 배당 명세', '대여금·이자': '연결회사 간 대여금과 이자 명세', '사채·리스': '연결회사 간 사채와 리스 명세',
            '대손충당금': '연결회사 간 채권의 대손충당금 명세'}
_ASK_WHY = {'K04': '연결범위 확인', 'K05': '연결범위와 지분율 확인', 'K06': '지분법 평가', 'K07': '해외 회사 재무제표 환산',
            'K08': '취득일 순자산과 영업권 계산', 'K09': '공정가치 차액과 상각 계산', 'K10': '영업권 상각',
            'K11': '지분법 장부를 원가로 환원', 'K12': '연결 개시 금액 확인', 'K13': '지분 변동 회계처리', 'K14': '연결현금흐름표 작성',
            'K15': '회사별 금액 합산', 'K16': '내부거래 제거', 'K17': '연결조정 이연법인세 계산', 'K18': '결산일 차이 해소',
            'K19': '유효지분율 계산', 'K22': '지분 변동 확인', 'K23': '비교 전기 연결재무제표 작성', 'K24': '공정가치 차액 처리',
            'K25': '해외 종속기업 자본 환산', 'K26': '개시 전 지분 변동 반영', 'K27': '전기말 내부거래 제거와 미실현이익 이월'}


def _check_initial(c, raw, dates, subs_in, pc, add):
    """최초 연결(전기 연결정산표 없음)에서 빠지기 쉬운 자료 점검."""
    pe = c.prior_end()
    pi = dates.index(pe) + 1 if (pe and pe in dates) else None
    # K23 전기말 시산표: 전기말에 연결회사였던 곳의 잔액 시트 전기말 칸
    if c.cmp_consol and c.ncmp and pi is None and pe:
        add('K23', f'기준일에 전기말 {pe.isoformat()} 없음', '회사별 전기말 시산표와 재무상태표, 손익계산서')
    if pi is not None:
        col = 4 + pi - 1
        have = defaultdict(bool)
        for r in raw.get('잔액') or []:
            if len(r) > col and _f(r[col]) not in (None, 0):
                have[s(r[0])] = True
        for k in ([pc] if pc else []) + list(subs_in):
            st = _d(_start_of(c, k)) if k != pc else None
            if st and st > pe:
                continue
            if not have.get(k):
                add('K23', f'{k} 전기말 잔액 없음', '회사별 전기말 시산표와 재무상태표, 손익계산서', k)
    # K25 해외 종속기업 자본 환율 이력
    fs = [k for k in (c.foreign_subs() or []) if k in subs_in]
    if fs:
        hist = s(c.a.get('F06'))
        hrows = defaultdict(list)                         # 05 환율 자본환율 시트(엔진 선택 입력)
        for r in raw.get('자본환율') or []:
            if r and s(r[0]):
                hrows[s(r[0])].append(s(r[1]).replace(' ', '') if len(r) > 1 else '')
        txt = '해외 종속기업 자본 항목별 환율 이력(취득일 환율, 연도별 이익잉여금 증감과 적용 환율)'
        for k in fs:
            if hrows.get(k):
                continue
            if not hist:
                add('K25', f'{k} 자본 환율 이력 미답', txt, k)
            elif hist in ('있음', '일부만 있음'):
                add('K25', f'{k} 환율 이력 {hist}로 답, 자본환율 시트 행 없음', txt, k)
        for k in fs:
            r = subs_in[k]
            acq_hist = any(x.startswith('취득') for x in hrows.get(k, []))
            if c.origin(k) != '설립' and (len(r) <= 9 or _f(r[9]) is None) and not acq_hist:
                add('K25', f'{k} 회사 시트 취득일 환율 없음', '해외 종속기업 취득일 환율', k)
        if hist in ('없음', '일부만 있음'):
            add('K28', f'해외 종속기업 {", ".join(fs)} 자본 근사 환산(환율 이력 {hist})')
    # K26 개시 전 지분 변동 이력
    f4 = s(c.a.get('F04'))
    st0 = c.fy_start()
    pre = [r for r in raw.get('지분변동') or [] if s(r[0]) and _d(r[1]) and st0 and _d(r[1]) < st0]
    if not f4:
        add('K26', '개시 전 지분 변동 여부 미답', '취득 이후 전기말까지의 지분 변동 명세(주주명부 변동 이력)')
    elif f4 != '없음' and not pre:
        add('K26', f'개시 전 지분 변동 {f4}, 지분변동 시트 개시 전 행 없음',
            '지배기업 종속기업투자 계정별 원장(취득일부터)' if f4.startswith('잘 모름') else '취득 이후 전기말까지의 지분 변동 명세(주주명부 변동 이력)')
    # K27 전기말 내부거래·내부 재고
    if pi is not None:
        def at(sheet):
            return any(_f(r[0]) == pi for r in raw.get(sheet) or [] if r)
        if '기말 내부 재고' in c.ic and not at('미실현_재고'):
            add('K27', '전기말 내부 재고 행 없음', '전기말 내부 매입 재고와 판매회사 매출총이익률')
        if ('채권채무' in c.ic or '대여금·이자' in c.ic) and not at('채권채무'):
            add('K27', '전기말 내부 채권채무 행 없음', '전기말 연결회사 간 채권채무 대사표')
        if '매출·매입' in c.ic and not at('수익비용'):
            add('K27', '전기 내부 수익비용 행 없음', '전기 연결회사 간 매출, 매입 등 수익비용 명세')
    # K28 엔진 가정
    for k in c.no_ppa():
        if c.no_ppa_choice(k) == '장부금액':
            add('K28', f'{k} 평가 보고서 없음, 취득일 장부금액을 공정가치로 봄')
    if c.ncmp and not c.f05:
        add('K28', '비교 전기 연결 표시 답 전, 연결 기준으로 둠')


def _struct_subs(raw):
    """소유관계 시트에 행이 있는 종속기업(회사 시트 지분율을 엔진이 읽지 않음)."""
    return {s(r[1]) for r in raw.get('소유관계') or [] if s(r[1])}


# ====================================================================== main
def main(argv):
    consol_paths.utf8_console()
    if len(argv) >= 2 and argv[1] == 'questions':
        if '--md' in argv:
            print(questions_md())
            return 0
        if '--answers' in argv:
            ans = json.load(open(argv[argv.index('--answers') + 1], encoding='utf-8'))
            print(json.dumps(next_questions(ans), ensure_ascii=False, indent=1))
            return 0
        print(json.dumps(dict(질문=[_public(q) for q in Q], 답변_예시=SAMPLE), ensure_ascii=False, indent=1))
        return 0
    if len(argv) >= 4 and argv[1] == 'plan':
        return plan(argv[2], argv[3])
    if len(argv) >= 4 and argv[1] == 'check':
        out = argv[argv.index('--out') + 1] if '--out' in argv else None
        code, sm = check(argv[2], argv[3], out)
        for x in sm['항목']:
            print(f"{x['등급']} {x['코드']} {x['대상']}: {x['내용']}")
        if sm['추가로_부탁드릴_자료']:
            print('추가로 부탁드릴 자료')
            for a in sm['추가로_부탁드릴_자료']:
                print(f"  {a['대상']}: {a['요청']}")
        print(f"점검 {sm['결과']} (중대 {sm['중대']}, 보완 {sm['보완']}, 검토 {sm['검토']}) exit {code}")
        return code
    print(__doc__)
    return 2


if __name__ == '__main__':
    sys.exit(main(sys.argv))
