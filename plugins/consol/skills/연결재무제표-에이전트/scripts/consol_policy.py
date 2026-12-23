# -*- coding: utf-8 -*-
"""적용기준별 정책 객체. 적용기준(K-IFRS / 일반기업회계기준) 이름으로 분기하는 코드는 이 파일에만 둔다.

다른 모듈은 정책 필드 값과 공시 양식(references/forms_<id>.json)만 읽는다.

입력
  00_연결구조 설정 시트  '적용기준(K-IFRS/일반기업회계기준, 공란 = K-IFRS)'
  00_연결구조 정책 시트  (선택) 정책 필드, 덮어쓰기 값. 공란이면 적용기준 기본값
  00_연결구조 회사 시트  '영업권 내용연수(년, 일반기업회계기준 필수, 20 이하)', '투자주식 장부 기준(원가/지분법, 공란 = 원가)'
  00_연결구조 정책 시트  입력 파라미터 goodwill_useful_life_years(공통 내용연수), goodwill_amortization_proration(월할/연할, 기본 월할)
  00_연결구조 공시계정 시트  '표시구분(일반기업회계기준, 공란 = 자동)'

판정
  - 기준서가 허용하지 않는 값(예: 일반기업회계기준에서 비지배지분 공정가치 측정): V01 입력 결함(m.errors)
  - 허용되지만 엔진이 계산하지 못하는 값: 현재 엔진 처리로 계산하고 REVIEW 로 무엇이 미반영인지 남김
  - 엔진 계산과 무관한 점검 항목(범위 밖): INFO
  - 적용기준 공란 또는 K-IFRS 이고 덮어쓰기가 없으면 결과 JSON 에 정책을 싣지 않는다(기준선 해시 유지)
"""
import json
import os

from consol_common import s_, n_

HERE = os.path.dirname(os.path.abspath(__file__))
REF = os.path.join(os.path.dirname(HERE), 'references')

STD_IFRS, STD_GAAP = 'K-IFRS', '일반기업회계기준'
STD_ALIASES = {
    '': STD_IFRS, 'K-IFRS': STD_IFRS, 'KIFRS': STD_IFRS, 'IFRS': STD_IFRS, '한국채택국제회계기준': STD_IFRS,
    'K-GAAP': STD_GAAP, 'KGAAP': STD_GAAP, '일반기업회계기준': STD_GAAP, '일반': STD_GAAP,
}
SETTING_KEY = '적용기준(K-IFRS/일반기업회계기준, 공란 = K-IFRS)'
COMPANY_GW_LIFE_COL = 19          # 회사 시트 20번째 칸(0부터 19)
GW_LIFE_MAX_YEARS = 20

# 외부차이(종속기업투자 일시적차이) 장부금액의 하향 미실현 차감 정책 값(consol_tax.ob_downstream 이 읽는다)
OB_DOWN_VALUES = ['none', 'pretax', 'after_tax']

# 상태 구분 (보고용)
#   impl   : 기준별 값대로 계산·표시한다
#   same   : 두 기준 값이 같고 엔진이 그 값으로 계산한다
#   check  : 엔진이 다시 분류하지는 않고 정책과 입력의 일치만 점검한다(불일치 REVIEW)
#   ifrs   : 엔진은 K-IFRS 기본값으로만 계산한다. 다른 값이면 REVIEW(미반영)
#   out    : 엔진 계산 범위 밖 점검 항목(INFO)
# rel: REVIEW 를 낼 조건. always, subs(종속기업 있음), retained(잔여지분 처분), disposal, unreal(미실현 입력), ob(외부차이 인식),
#      unreal_loss(내부거래 손실), never(엔진 입력에 해당 거래 칸이 없음, INFO 한 줄로 묶음)
# (필드, 묶음, 카드, 설명, K-IFRS 기본, K-IFRS 허용, 일반기준 기본, 일반기준 허용, 엔진 값, 상태, rel, 미반영 내용)
_F = [
    # ---------------------------------------------------------------- 범위와 입력 전제
    ('consolidation_exemption', '범위', 'KC-GAAP-001', '연결 작성 면제 요건',
     'ifrs_4req', ['ifrs_4req'], 'parent_is_sub', ['parent_is_sub'], None, 'out', 'never', '면제 여부는 입력 전 점검'),
    ('control_definition', '범위', 'KC-GAAP-002', '지배력 정의',
     'power_returns_link', ['power_returns_link'], 'policy_control', ['policy_control'], None, 'out', 'never', '연결 범위는 회사 시트 입력'),
    ('investment_entity_exception', '범위', 'KC-GAAP-002', '투자기업 연결 예외',
     'none', ['none', 'investment_entity_fv'], 'none', ['none'], 'none', 'ifrs', 'always', '투자기업 공정가치 측정 미반영'),
    ('reporting_date_gap_max_months', '범위', 'KC-GAAP-003', '종속기업 결산일 차이 상한(월)',
     3, [0, 1, 2, 3], 3, [0, 1, 2, 3], None, 'out', 'never', '결산일 입력 칸 없음(종속기업 결산일 = 지배기업 결산일 가정)'),
    ('policy_alignment_exception', '범위', 'KC-GAAP-004', '회계정책 일치 예외',
     'none', ['none'], 'none', ['none', 'sme_or_ifrs_sub'], 'none', 'ifrs', 'subs', '정책 불일치 종속기업 재무제표를 수정 없이 합산'),
    ('allow_local_gaap_foreign_sub', '범위', 'KC-GAAP-005', '해외종속 현지 기준 재무제표 사용',
     'no', ['no'], 'no', ['no', 'yes'], 'no', 'ifrs', 'subs', '현지 기준 재무제표를 그대로 합산(유의적 차이 검토 필요)'),
    ('input_basis_check', '범위', 'KC-GAAP-006', '개별재무제표 작성기준 점검',
     'policy_aligned', ['policy_aligned'], 'kgaap_separate', ['kgaap_separate'], None, 'out', 'never', '입력 재무제표 기준 위배 여부는 입력 전 점검'),
    ('sme_flags', '범위', 'KC-GAAP-007', '중소기업 특례',
     'na', ['na'], 'none', ['none', 'sme'], 'none', 'ifrs', 'always', '중소기업 특례(관계기업 지분법 생략, 법인세 납부액) 미반영'),
    # ---------------------------------------------------------------- 투자자본 상계와 영업권
    ('investment_basis', '상계', 'KC-GAAP-008', '지배기업 장부 투자주식 측정',
     'cost', ['cost', 'fv_1109', 'equity'], 'equity', ['equity'], 'company', 'impl', 'subs',
     '회사 시트 투자주식 장부 기준(원가/지분법) 칸으로 종속기업별 계산. 지분법이면 원가 환원 분개(지분법환원)'),
    ('equity_unwind_method', '상계', 'KC-GAAP-010', '지분법 역분개 방식',
     'na', ['na'], 'cost_revert', ['cost_revert'], 'cost_revert', 'impl', 'subs', ''),
    ('check_parent_separate_tieout', '상계', 'KC-GAAP-009', '지배기업 개별 = 연결 지배지분 일치 검증',
     'na', ['na'], 'v15', ['v15'], 'v15', 'impl', 'subs', ''),
    ('nci_measurement', '상계', 'KC-ACQ-010', '비지배지분 측정',
     'proportionate', ['proportionate', 'fair_value'], 'proportionate', ['proportionate'], 'proportionate', 'ifrs', 'subs',
     '공정가치 측정(전부영업권) 미반영(U22). 비례지분으로 계산'),
    ('goodwill_amortization', '상계', 'KC-GAAP-011', '영업권 상각',
     'none', ['none'], 'straight_line', ['straight_line'], 'straight_line', 'impl', 'subs',
     '종속기업별 영업권 내용연수 입력 시 정액 상각(월할 또는 연할). 미입력이면 상각하지 않고 REVIEW'),
    ('goodwill_impairment_test', '상계', 'KC-GAAP-012', '영업권 손상검사 시기',
     'annual', ['annual'], 'indicator', ['indicator'], None, 'out', 'never', '손상검사는 엔진 밖. 손상차손은 03_PPA 영업권손상 시트 입력값으로 반영(U11)'),
    ('goodwill_impairment_reversal', '상계', 'KC-GAAP-012', '영업권 손상차손 환입',
     'prohibited', ['prohibited'], 'prohibited', ['prohibited'], 'prohibited', 'same', 'never', ''),
    ('goodwill_impairment_gross_up', '상계', 'KC-GAAP-013', '손상검사 시 비지배 몫 영업권 가산',
     'gross_up', ['gross_up'], 'gross_up', ['gross_up'], None, 'out', 'never', '손상검사 범위 밖'),
    ('bargain_purchase', '상계', 'KC-ACQ-014', '염가매수차익',
     'pl', ['pl'], 'pl', ['pl'], 'pl', 'same', 'never', ''),
    ('step_acq_remeasure_to', '상계', 'KC-GAAP-016', '단계취득 이전 보유지분 재측정 손익',
     'pl', ['pl', 'oci'], 'pl', ['pl'], 'pl', 'impl', 'never',
     '지분변동 시트 단계취득 행으로 계산(consol_events.step_acquisition). 당기손익, K-IFRS 에서 이전 보유지분이 FVOCI 지분상품이면 기타포괄손익'),
    ('goodwill_fx', '상계', 'KC-FX-012', '영업권 환산',
     'closing_rate', ['closing_rate'], 'closing_rate', ['closing_rate'], 'closing_rate', 'same', 'never', ''),
    # ---------------------------------------------------------------- 지분 변동과 지배력 상실
    ('goodwill_on_partial_disposal', '지분변동', 'KC-GAAP-014', '일부 처분 시 영업권',
     'unchanged', ['unchanged'], 'nci_transfer', ['nci_transfer', 'pro_rata'], 'unchanged', 'ifrs', 'retained',
     '일반기업회계기준 기본 nci_transfer: 영업권 유지, 처분비율 몫을 비지배지분으로 대체하고 이후 영업권 상각은 그 비율로 비지배 귀속'
     '(제4장 적용사례6). pro_rata(처분비율 제거)는 선택값'),
    ('equity_transaction_account', '지분변동', 'KC-GAAP-015', '지배력 유지 지분거래 차액 계정',
     'equity', ['equity'], 'consol_capital_surplus', ['consol_capital_surplus'], None, 'out', 'never', '지분변동 이벤트가 있으면 계산(consol_events)'),
    ('loss_of_control_retained', '지분변동', 'KC-GAAP-017', '지배력 상실 시 잔여 투자 측정',
     'fair_value', ['fair_value'], 'carrying', ['carrying'], None, 'impl', 'retained',
     '지분변동 시트 지배력상실 행으로 계산. 회사 시트 잔여 지분율만 있으면 전부 처분으로 계산하고 REVIEW'),
    ('loss_of_control_gain_base', '지분변동', 'KC-GAAP-017', '지배력 상실 처분손익 산식',
     'full_derecognition', ['full_derecognition'], 'disposed_share', ['disposed_share'], None, 'impl', 'retained',
     '지배력상실 행으로 계산(잔여지분 측정과 함께 정해짐)'),
    ('loss_of_control_oci', '지분변동', 'KC-GAAP-017', '지배력 상실 시 OCI 처리',
     'full', ['full'], 'pro_rata', ['pro_rata', 'full'], None, 'impl', 'retained',
     '일반기업회계기준 기본 pro_rata(처분비율 실현). full 은 해외사업 처분 문단 해석에 따른 선택값(REVIEW)'),
    ('negative_nci', '지분변동', 'KC-NCI-004', '부(-)의 비지배지분 배분',
     'attribute_all', ['attribute_all'], 'attribute_all', ['attribute_all', 'contract'], 'attribute_all', 'ifrs', 'subs',
     '손실부담 계약 비율 배분 미반영(U06). 지분율로 배분'),
    ('preferred_shares_nci', '지분변동', 'KC-NCI-010', '우선주와 비지배 배분',
     'cumulative_adjust', ['cumulative_adjust'], 'type_formula', ['type_formula'], None, 'impl', 'never',
     '우선주 시트(consol_pref, U19)로 계산. 누적·비누적, 참가·비참가 4유형 산식, 잔여재산 분배 참가 여부, 우선주 취득 차액(일반기업회계기준 자본)'),
    # ---------------------------------------------------------------- 내부거래와 세금, 환산
    ('unrealized_loss_impairment', '내부거래', 'KC-ICT-014', '내부거래 손실과 손상',
     'eliminate_all', ['eliminate_all'], 'impairment_portion_pl', ['impairment_portion_pl'], 'eliminate_all', 'ifrs', 'unreal_loss',
     '손상 해당분 당기손실 인식 미반영(U09). 손실 전액 제거'),
    ('fx_translation', '내부거래', 'KC-FX-001', '해외사업장 수익·비용 환산 환율',
     'avg_rate', ['avg_rate'], 'avg_rate', ['avg_rate'], 'avg_rate', 'same', 'never', ''),
    ('dta_recognition_threshold', '내부거래', 'KC-DTX-012', '연결조정 이연법인세자산 인식 문턱',
     'probable', ['probable'], 'highly_probable', ['highly_probable'], 'probable', 'ifrs', 'unreal',
     '실현가능성 판단 입력 칸 없음(U06). 미실현 세효과 전액 인식'),
    ('outside_basis_dtl', '내부거래', 'KC-DTX-014', '종속기업투자 일시적차이 미인식 조건',
     'probable_not_reverse', ['probable_not_reverse'], 'highly_probable_not_reverse', ['highly_probable_not_reverse'],
     'probable_not_reverse', 'ifrs', 'ob', '회사 시트 인식(Y/N) 판단을 일반기업회계기준 문턱으로 다시 확인(U06)'),
    ('outside_basis_downstream', '내부거래', 'KC-DTX-013', '종속기업투자 장부금액에서 하향 미실현 차감',
     'none', OB_DOWN_VALUES, 'none', OB_DOWN_VALUES, None, 'impl', 'ob',
     'none(기본): 차감하지 않음(하향 미실현 세효과는 매입회사 미실현 이연법인세자산으로만 반영). pretax: 기말 하향 미실현 잔액 전액 차감, '
     'after_tax: 매입회사 세율 세효과 차감 후 잔액 차감. 공란이고 하향 미실현이 있으면 REVIEW'),
    ('deferred_tax_classification', '내부거래', 'KC-GAAP-018', '이연법인세 유동·비유동 분류',
     'noncurrent', ['noncurrent'], 'by_related_item', ['by_related_item'], 'noncurrent', 'ifrs', 'always',
     '관련 자산·부채 분류에 따른 유동 구분 미반영(U04 잔여). 공시계정 표시구분대로 표시'),
    # ---------------------------------------------------------------- 표시와 양식
    ('equity_presentation', '표시', 'KC-NCI-025', '자본 구분 표시',
     'kifrs', ['kifrs'], 'kgaap', ['kgaap'], 'form', 'impl', 'never', ''),
    ('bs_template', '표시', 'KC-GAAP-018', '재무상태표 양식',
     'kifrs', ['kifrs'], 'kgaap', ['kgaap'], 'form', 'impl', 'never', ''),
    ('pl_template', '표시', 'KC-GAAP-019', '손익계산서 양식',
     'kifrs', ['kifrs'], 'kgaap', ['kgaap'], 'form', 'impl', 'never', ''),
    ('oci_presentation', '표시', 'KC-GAAP-020', '기타포괄손익 표시 위치',
     'kifrs', ['kifrs'], 'kgaap', ['kgaap'], 'form', 'impl', 'never', ''),
    ('ce_template', '표시', 'KC-GAAP-021', '자본변동표 양식',
     'kifrs', ['kifrs'], 'kgaap', ['kgaap'], 'form', 'impl', 'never', ''),
    ('cf_interest_dividend', '표시', 'KC-GAAP-022', '이자·배당 현금흐름 분류',
     'company_input', ['company_input', 'kgaap_fixed', 'all_operating', 'investing_financing'], 'kgaap_fixed', ['kgaap_fixed'],
     None, 'impl', 'always',
     'company_input 이면 회사 CF 입력 활동대로 합산. 그 밖의 값은 이자·배당 줄(연결태그 또는 항목명)을 정책 활동으로 재분류 후 합산(V20)'),
    ('cf_subsidiary_change', '표시', 'KC-GAAP-022', '연결범위 변동 현금흐름',
     'investing', ['investing'], 'investing', ['investing'], 'investing', 'same', 'never', ''),
    ('cf_equity_transaction', '표시', 'KC-GAAP-022', '지배력 유지 지분거래 현금흐름',
     'financing', ['financing'], 'financing', ['financing'], 'financing', 'same', 'never', ''),
    ('reclass_discontinued', '표시', 'KC-GAAP-023', '연결실체 내 이전 중단사업손익 재분류',
     'na', ['na'], 'reclass', ['reclass'], None, 'out', 'never', '중단사업 재분류 입력 칸 없음'),
    ('subsequent_events_date', '표시', 'KC-GAAP-023', '보고기간후사건 기준일',
     'na', ['na'], 'board_approval', ['board_approval'], None, 'out', 'never', '메타 정보(엔진 계산 없음)'),
    # ---------------------------------------------------------------- 범위 밖 구조 거래
    ('common_control_method', '구조', 'KC-GAAP-024', '동일지배 거래',
     'policy', ['policy'], 'carrying', ['carrying'], None, 'out', 'never', '범위 밖'),
    ('new_parent_reorg', '구조', '-', '새 지배기업 설립 재편',
     'parent_equity_share', ['parent_equity_share'], 'parent_equity_share', ['parent_equity_share'], None, 'out', 'never', '범위 밖'),
    ('top_parent', '구조', 'KC-GAAP-025', '최상위 지배기업 판단',
     'formation_parent', ['formation_parent'], 'unverified', ['unverified'], None, 'out', 'never', '일반기업회계기준 값 확인 불가(원문 미확인)'),
]
FIELDS = {x[0]: dict(group=x[1], card=x[2], desc=x[3], defaults={STD_IFRS: x[4], STD_GAAP: x[6]},
                     allowed={STD_IFRS: x[5], STD_GAAP: x[7]}, engine=x[8], status=x[9], rel=x[10], gap=x[11]) for x in _F}
# 정책 필드 밖의 입력 파라미터
PARAM_GW_LIFE = 'goodwill_useful_life_years'        # 기본값 없음(일반기업회계기준 필수)
PARAM_GW_PRORATE = 'goodwill_amortization_proration'  # 월할(기본) / 연할
GW_PRORATE_VALUES = ('월할', '연할')
GW_AMORT_ACCT = '영업권상각비'
PARAM_EQTX_NAME = 'equity_transaction_account_name'   # K-IFRS 자본거래 차액 계정명(공란 = 기본). 공시계정도 같은 이름
PARAM_MUTUAL = 'mutual_parent_method'                 # 종속기업 보유 지배기업 주식 귀속: treasury(기본, 자기주식법) / simultaneous(전통법)
MUTUAL_VALUES = ('treasury', 'simultaneous')
# 종속기업 보유 지배기업 주식 처분 차액 계정 [(계정, 공시계정)]. 일반기업회계기준은 이익(자본잉여금), 손실(이익과 상계 후 자본조정)
TS_DISP_ACCTS = {STD_IFRS: [('자기주식처분손익', '기타자본구성요소')],
                 STD_GAAP: [('자기주식처분이익', '자기주식처분이익'), ('자기주식처분손실', '자기주식처분손실')]}
# 지배력 유지 지분거래 차액 계정 (정책 equity_transaction_account 값별, (계정, 공시계정) 차감 순서대로)
EQTX_ACCTS = {'equity': [('지분거래차액', '기타자본구성요소')],
              'consol_capital_surplus': [('연결자본잉여금(지분거래)', '연결자본잉여금'), ('연결자본조정(지분거래)', '연결자본조정')]}
EQTX_FORM_GROUP = {'연결자본조정': '자본조정'}      # 고정 양식에서 이름으로 분류되지 않는 공시계정
# 지분변동 이벤트(consol_events)가 있으면 계산하는 정책 필드
EVENT_FIELDS = ('goodwill_on_partial_disposal', 'equity_transaction_account', 'cf_equity_transaction')
# 회사 시트 투자주식 장부 기준 (consol_eqm 이 읽는다)
BASIS_COST, BASIS_EQUITY = '원가', '지분법'
STATUS_NAME = dict(impl='구현(기준별 계산·표시)', same='두 기준 같음(엔진 일치)', check='점검만(불일치 REVIEW)',
                   ifrs='K-IFRS 값만 계산(그 밖 REVIEW)', out='엔진 범위 밖(INFO)')
FORM_FIELDS = ('bs_template', 'pl_template', 'oci_presentation', 'ce_template', 'equity_presentation')

# 이자·배당 현금흐름 항목 판별 (항목명 키워드, 정책 kgaap_fixed 의 기대 활동)
# 이자·배당 현금흐름 정책 값별 활동(이자수취, 이자지급, 배당수취, 배당지급). company_input 은 재분류 없음.
# kgaap_fixed: 일반기업회계기준 제2장 문단 2.61, 2.62, 2.71. all_operating·investing_financing: K-IFRS 제1007호 문단 33, 34 선택
CF_ID_TARGETS = {'kgaap_fixed': {'이자 수취': '영업', '이자 지급': '영업', '배당 수취': '영업', '배당 지급': '재무'},
                 'all_operating': {'이자 수취': '영업', '이자 지급': '영업', '배당 수취': '영업', '배당 지급': '영업'},
                 'investing_financing': {'이자 수취': '투자', '이자 지급': '재무', '배당 수취': '투자', '배당 지급': '재무'}}
CF_ID_TAGS = {'이자수취': '이자 수취', '이자지급': '이자 지급', '배당수취': '배당 수취', '배당지급': '배당 지급'}
CF_ID_RULES = [
    ('이자 수취', ('이자',), ('수취', '수입', '받은'), '영업'),
    ('이자 지급', ('이자',), ('지급', '지출', '납부'), '영업'),
    ('배당 수취', ('배당',), ('수취', '수입', '받은'), '영업'),
    ('배당 지급', ('배당',), ('지급', '지출'), '재무'),
]


class Policy:
    """정책 필드 값과 판정 메시지. explicit 이 False 면 결과 JSON 에 싣지 않는다."""

    def __init__(self, standard):
        self.standard = standard
        self.values = {k: f['defaults'][standard] for k, f in FIELDS.items()}
        self.source = {k: '기본' for k in FIELDS}
        self.params = {PARAM_GW_LIFE: {}, PARAM_GW_PRORATE: '', PARAM_EQTX_NAME: '', PARAM_MUTUAL: '', 'nci_component_denominator': ''}
        self.review = []          # (등급, 정책 필드, 메시지)
        self.errors = []
        self.explicit = False
        self.disc_alt = {}        # 공시계정: 표시구분(일반기업회계기준) 입력값

    def get(self, name):
        return self.values[name]

    def form_id(self, statement='bs_template'):
        return self.values[statement]

    def to_json(self):
        return dict(standard=self.standard, fields=self.values, source={k: v for k, v in self.source.items() if v != '기본'},
                    params={k: v for k, v in self.params.items() if v}, review=self.review, disc_alt=self.disc_alt,
                    forms={k: self.values[k] for k in FORM_FIELDS})


def norm_standard(v):
    t = s_(v).upper().replace(' ', '') if s_(v).isascii() else s_(v).replace(' ', '')
    return STD_ALIASES.get(t)


def _coerce(name, v):
    f = FIELDS[name]
    if isinstance(f['defaults'][STD_IFRS], int):
        return int(n_(v)) if s_(v) not in ('',) and n_(v) == int(n_(v)) else s_(v)
    return s_(v)


def load_form(form_id):
    """references/forms_<id>.json. 정책 값이 양식 이름이다."""
    p = os.path.join(REF, f'forms_{form_id}.json')
    with open(p, encoding='utf-8') as fh:
        return json.load(fh)


def default_form():
    return load_form(FIELDS['bs_template']['defaults'][STD_IFRS])


def form_for_meta(meta):
    """렌더가 쓰는 양식: 결과 JSON 에 정책이 있으면 그 값, 없으면 K-IFRS 기본 양식."""
    pol = meta.get('policy')
    return load_form(pol['forms']['bs_template']) if pol else default_form()


def _relevant(rel, m):
    subs = getattr(m, 'subs', [])
    co = getattr(m, 'co', {})
    if rel == 'always':
        return True
    if rel == 'subs':
        return bool(subs)
    if rel == 'retained':
        return any(co[s].get('retained') for s in subs)
    if rel == 'disposal':
        return any(co[s].get('disp') for s in subs)
    if rel == 'ob':
        return any(co[s].get('ob') for s in subs)
    if rel == 'unreal':
        return any(getattr(m, 'un_inv', [[]])[k] for k in range(len(getattr(m, 'un_inv', [])))) or bool(getattr(m, 'un_ppe', []))
    if rel == 'unreal_loss':
        inv = [e for ks in getattr(m, 'un_inv', []) for e in ks if e['margin'] < 0]
        ppe = [e for e in getattr(m, 'un_ppe', []) if e['price'] < e['bv']]
        return bool(inv or ppe)
    return False


def build(raw, m):
    """원시 입력과 정규화 모델에서 Policy 를 만든다. 입력 결함은 m.errors 에 더한다."""
    st = raw['settings']
    std_raw = st.get(SETTING_KEY)
    std = norm_standard(std_raw)
    if std is None:
        m.errors.append(f'설정: 적용기준 "{s_(std_raw)}" 는 K-IFRS 또는 일반기업회계기준이어야 함')
        std = STD_IFRS
    P = Policy(std)
    P.explicit = std != STD_IFRS
    # 정책 시트 덮어쓰기
    for r in raw.get('정책', []):
        name, val = s_(r[0]), r[5] if len(r) > 5 else None
        if not name or s_(val) == '':
            continue
        if name == PARAM_GW_LIFE:
            P.params[PARAM_GW_LIFE]['*'] = val
            P.explicit = True
            continue
        if name == PARAM_GW_PRORATE:
            if s_(val) not in GW_PRORATE_VALUES:
                P.errors.append(f'정책: {PARAM_GW_PRORATE} = {s_(val)} 는 {"/".join(GW_PRORATE_VALUES)} 중 하나여야 함')
            else:
                P.params[PARAM_GW_PRORATE] = s_(val)
            P.explicit = True
            continue
        if name == PARAM_EQTX_NAME:
            P.params[PARAM_EQTX_NAME] = s_(val)
            P.explicit = True
            continue
        if name == PARAM_NCI_DENOM:
            if s_(val) not in NCI_DENOM_VALUES:
                P.errors.append(f'정책: {PARAM_NCI_DENOM} = {s_(val)} 는 {"/".join(NCI_DENOM_VALUES)} 중 하나여야 함')
            else:
                P.params[PARAM_NCI_DENOM] = s_(val)
            P.explicit = True
            continue
        if name == PARAM_MUTUAL:
            if s_(val) not in MUTUAL_VALUES:
                P.errors.append(f'정책: {PARAM_MUTUAL} = {s_(val)} 는 {"/".join(MUTUAL_VALUES)} 중 하나여야 함')
            else:
                P.params[PARAM_MUTUAL] = s_(val)
            P.explicit = True
            continue
        if name not in FIELDS:
            P.errors.append(f'정책: 알 수 없는 정책 필드 {name}')
            continue
        v = _coerce(name, val)
        P.explicit = True
        if v not in FIELDS[name]['allowed'][std]:
            P.errors.append(f'정책: {name} = {v} 는 {std} 에서 허용되지 않음(허용 {FIELDS[name]["allowed"][std]})')
            continue
        P.values[name] = v
        P.source[name] = '입력'
    # 회사별 영업권 내용연수
    for r in raw.get('회사', []):
        code = s_(r[0])
        if code and len(r) > COMPANY_GW_LIFE_COL and s_(r[COMPANY_GW_LIFE_COL]) != '':
            P.params[PARAM_GW_LIFE][code] = r[COMPANY_GW_LIFE_COL]
            P.explicit = True
    # 공시계정 표시구분(일반기업회계기준)
    for r in raw.get('공시계정', []):
        if len(r) > 4 and s_(r[0]) and s_(r[4]):
            P.disc_alt[s_(r[0])] = s_(r[4])
            P.explicit = True
    form = load_form(P.form_id('bs_template'))
    if P.disc_alt:
        valid = {n['key'] for sec in ('bs', 'pl') for n in form.get(sec, []) if n['type'] == 'leaves'}
        for d, g in P.disc_alt.items():
            if form.get('layout') == 'fixed' and g not in valid:
                P.errors.append(f'공시계정: {d} 표시구분(일반기업회계기준) "{g}" 는 양식 그룹이 아님(허용 {", ".join(sorted(valid))})')
    _judge(P, m)
    m.errors.extend(P.errors)
    return P


def _judge(P, m):
    std = P.standard
    subs = getattr(m, 'subs', [])
    # 영업권 내용연수: 일반기업회계기준은 기본값 없이 종속기업별 입력 필수(20년 이하). 미입력 종속기업은 상각하지 않는다
    lives = P.params[PARAM_GW_LIFE]
    amort = P.values['goodwill_amortization'] != 'none'
    for code, v in list(lives.items()):
        x = n_(v)
        if not (0 < x <= GW_LIFE_MAX_YEARS):
            P.errors.append(f'정책: 영업권 내용연수({code}) {s_(v)} 는 0 초과 {GW_LIFE_MAX_YEARS}년 이하여야 함')
        elif not amort:
            P.review.append(('INFO', PARAM_GW_LIFE, f'영업권 내용연수({code}) 입력은 영업권 상각을 하지 않는 정책이라 쓰지 않음'))
        lives[code] = x
    if amort:
        missing = [s for s in subs if s not in lives and '*' not in lives]
        for s in missing:
            P.review.append(('REVIEW', PARAM_GW_LIFE, f'영업권 내용연수 미입력: {s} (일반기업회계기준 필수, 20년 이하. 회사 시트 입력). '
                             '입력 전까지 영업권을 상각하지 않고 계산'))
    elif P.params[PARAM_GW_PRORATE]:
        P.review.append(('INFO', PARAM_GW_PRORATE, '영업권 상각 기간 기준 입력은 영업권 상각을 하지 않는 정책이라 쓰지 않음'))
    # 보통주 비지배 비례 몫 분모(우선주 시트, U19)
    dn = P.params.get('nci_component_denominator')
    if dn == 'gross' and std == STD_GAAP:
        P.errors.append('정책: nci_component_denominator = gross 는 일반기업회계기준에서 허용되지 않음(제4장 문단 실4.15 보통주주지분·우선주주지분 구분)')
    elif dn == 'net' and std == STD_IFRS:
        P.review.append(('REVIEW', 'nci_component_denominator', '보통주 비지배 비례 몫을 비적격 요소 측정액 차감 순자산으로 계산(net 선택). '
                         'K-IFRS 제1103호 문단 19(2) 는 인식한 식별가능 순자산 금액의 비례 몫. 선택 근거 문서화'))
    # 투자주식 장부 기준: 회사 시트 칸(원가/지분법)으로 종속기업별 처리. 공란은 원가
    basis = getattr(m, 'eqm_basis', {})
    if P.values['investment_basis'] == 'equity':
        blank = [s for s in subs if not basis.get(s)]
        cost = [s for s in subs if basis.get(s) == BASIS_COST]
        if blank:
            P.review.append(('REVIEW', 'investment_basis', '투자주식 장부 기준 미입력: ' + ', '.join(blank)
                             + '. 원가 장부로 계산(지분법 금액 제거 분개 없음). 지배기업 장부가 지분법이면 회사 시트 장부 기준과 지분법 시트 입력'))
        if cost:
            P.review.append(('INFO', 'investment_basis', '투자주식 원가 장부 종속기업(지분법 금액 제거 분개 없음, V15 대사 생략): ' + ', '.join(cost)))
    elif P.values['investment_basis'] == 'fv_1109' and subs:
        P.review.append(('REVIEW', 'investment_basis', '지배기업 장부 투자주식 측정 = fv_1109: 공정가치 평가액 제거 분개 미반영. 회사 시트 장부 기준 원가로 계산'))
    # 외부차이 장부금액의 하향 미실현 차감(KC-DTX-013): 기준서가 정하지 않는 선택이라 기본값이 아니면 근거 문서화 REVIEW
    obd = P.values['outside_basis_downstream']
    if obd != 'none' and _relevant('ob', m):
        P.review.append(('REVIEW', 'outside_basis_downstream', f'종속기업투자 일시적차이 장부금액에서 하향 미실현 차감 = {obd}: '
                         'K-IFRS 제1012호 문단 38 은 영업권 장부금액을 포함한 순자산 중 지배기업 지분으로만 정하고 하향 미실현 처리는 정하지 않음. '
                         '매입회사 미실현 이연법인세자산과 같은 차이를 두 번 반영하지 않는지 선택 근거 문서화'))
    # 정책 값별 판정
    never = []
    out = []
    for name, f in FIELDS.items():
        v = P.values[name]
        if f['status'] == 'out':
            if v != f['defaults'][STD_IFRS] or std != STD_IFRS:
                out.append(name)
            continue
        if f['status'] in ('impl', 'same'):
            continue
        if f['status'] == 'check':
            if v != f['engine']:
                _cf_check(P, m, name, v)
            continue
        if v == f['engine']:
            continue
        if _relevant(f['rel'], m):
            P.review.append(('REVIEW', name, f'{f["desc"]} = {v}: {f["gap"]}'))
        else:
            never.append(name)
    if getattr(m, 'events', None):
        # 지분변동 이벤트 반영(U12): 이 필드들은 이벤트 계산이 정책 값대로 처리한다
        never = [x for x in never if x not in EVENT_FIELDS]
        out = [x for x in out if x not in EVENT_FIELDS]
        P.review.append(('INFO', '-', '지배력 유지 지분변동 이벤트 반영: 자본거래 차액 계정 '
                         + ', '.join(a for a, _ in eqtx_accounts(P)) + ', 일부처분 영업권 '
                         + {'unchanged': '불변', 'pro_rata': '처분비율 제거', 'nci_transfer': '유지(처분비율 몫 비지배지분 대체)'}.get(
                             P.values['goodwill_on_partial_disposal'], '')
                         + ', 지분거래 현금흐름 재무활동'))
        if std == STD_GAAP and P.values['goodwill_on_partial_disposal'] == 'pro_rata':
            P.review.append(('REVIEW', 'goodwill_on_partial_disposal', '일부처분 영업권 처분비율 제거(pro_rata) 선택: 제4장 적용사례6 은 영업권을 유지하고 '
                             '처분비율 몫을 비지배지분으로 대체(nci_transfer, 기본값). 선택 근거 검토'))
        if P.params[PARAM_EQTX_NAME] and P.values['equity_transaction_account'] != 'equity':
            P.review.append(('INFO', PARAM_EQTX_NAME, '자본거래 차액 계정명 입력은 연결자본잉여금·연결자본조정 기준이라 쓰지 않음'))
    losses = {s: x for s, x in (getattr(m, 'losses', None) or {}).items() if x['r'] > 0}
    if losses:
        P.review.append(('INFO', 'loss_of_control_retained', '지배력 상실 잔여지분 반영: 잔여 투자 '
                         + ('상실일 공정가치, 처분손익 = 처분대가 + 잔여지분 공정가치 - (순자산 지배 몫 + 영업권)'
                            if P.values['loss_of_control_retained'] == 'fair_value'
                            else '상실 시점 장부금액 승계(순자산 x r + 영업권 x r/p), 처분손익 = 처분대가 - (순자산 x d + 영업권 x d/p)')
                         + ', 기타포괄손익 ' + ('처분비율(d/p) 실현' if P.values['loss_of_control_oci'] == 'pro_rata' else '전액 처리')))
        if std == STD_GAAP:
            P.review.append(('REVIEW', 'loss_of_control_oci', f'지배력 상실 기타포괄손익 = {P.values["loss_of_control_oci"]}: 일반기업회계기준 제4장 문단 4.15 문언은 처분비율 실현'
                             '(기본 pro_rata). 해외사업장은 일반기업회계기준 제23장 문단 실23.2, 23.17 을 함께 읽어 전액 재분류(full)로 해석할 여지가 있어 검토'))
    if getattr(m, 'steps', None):
        P.review.append(('INFO', 'step_acq_remeasure_to', '단계취득 반영: 이전 보유지분 취득일 공정가치 재측정, 차손익 '
                         + ('당기손익' if std == STD_GAAP else '당기손익(FVOCI 지분상품은 기타포괄손익)')
                         + ', 이전 보유지분 기타포괄손익은 직접 처분 시 방법'))
    if never:
        P.review.append(('INFO', '-', '해당 거래가 입력에 없어 미반영 영향 없음: ' + ', '.join(never)))
    if out:
        P.review.append(('INFO', '-', '엔진 범위 밖 점검 항목(계산 없음, 입력 전 확인): ' + ', '.join(out)))
    if std == STD_GAAP:
        P.review.append(('INFO', '-', '일반기업회계기준 공시 양식(재무상태표·손익계산서·포괄손익 주석·자본변동표·현금흐름표)으로 표시'))


def cf_id_targets(pol):
    """이자·배당 현금흐름 재분류 목표 활동 {구분: 활동}. 재분류하지 않으면 None(company_input)."""
    if pol is None:
        return None
    return CF_ID_TARGETS.get(pol.get('cf_interest_dividend'))


def cf_id_label(item, tag=''):
    """CF 줄의 이자·배당 구분: 연결태그(이자수취/이자지급/배당수취/배당지급) 우선, 없으면 항목명 규칙. 해당 없으면 None."""
    if s_(tag) in CF_ID_TAGS:
        return CF_ID_TAGS[s_(tag)]
    nm = s_(item).replace(' ', '')
    for label, keys, verbs, _ in CF_ID_RULES:
        if any(x in nm for x in keys) and any(x in nm for x in verbs):
            return label
    return None


def _cf_check(P, m, name, v):
    """이자·배당 현금흐름 분류 점검: 엔진은 다시 분류하지 않는다. 정책과 다른 입력 활동을 REVIEW 로 남긴다."""
    bad = []
    for code, ks in getattr(m, 'cf', {}).items():
        for k, items in enumerate(ks):
            for i in items:
                nm = i['item'].replace(' ', '')
                for label, keys, verbs, act in CF_ID_RULES:
                    if any(x in nm for x in keys) and any(x in nm for x in verbs) and i['act'] in ('영업', '투자', '재무'):
                        if i['act'] != act:
                            bad.append(f'{code} 기준일{k + 1} {i["item"]}({i["act"]}, 기대 {act})')
                        break
    if bad:
        P.review.append(('REVIEW', name, f'{FIELDS[name]["desc"]} 정책({v})과 다른 회사 CF 입력 활동: ' + '; '.join(bad[:8])
                         + ('' if len(bad) <= 8 else f' 외 {len(bad) - 8}건') + '. ' + FIELDS[name]['gap']))


# ------------------------------------------------------------------ 공시 분류 (일반기업회계기준 양식 등 고정 줄 양식)
def classify_disc(form, disc, sec, cls, acc_types, alt=None):
    """고정 줄 양식에서 공시계정이 들어갈 그룹 키. (그룹 키, 추정 여부)
    sec: 자산/부채/자본/손익. cls: 공시계정 시트 표시구분(엔진 분류). acc_types: 그 공시계정 계정유형 집합."""
    rules = form['classify']
    if alt:
        return alt, False
    if sec == '자본':
        for t, g in rules['equity_by_type'].items():
            if t in acc_types and t != '자본-기타':
                return g, False
        for g, keys in rules['equity_other']:
            if any(x in disc for x in keys):
                return g, False
        return rules['equity_default'], True
    if sec == '손익':
        g = rules['pl_by_cls'].get(cls)
        if g:
            return g, False
        return (rules['pl_income'] if acc_types <= {'수익'} else rules['pl_expense']), True
    spec = rules[sec]
    cands = spec['by_cls'].get(cls)
    pool = cands if cands else [g for g, _ in spec['keywords']]
    for g, keys in spec['keywords']:
        if g in pool and any(x in disc for x in keys):
            return g, False
    if cands:
        return spec['default_by_cls'][cls], len(cands) > 1
    return spec['default'], True


def gw_amort_months(pol, s):
    """종속기업 s 의 영업권 상각 내용연수(월). 상각하지 않는 정책이거나 내용연수 미입력·범위 밖이면 None."""
    if pol is None or pol.values['goodwill_amortization'] == 'none':
        return None
    lives = pol.params[PARAM_GW_LIFE]
    x = lives.get(s, lives.get('*'))
    if x is None:
        return None
    x = n_(x)
    if not (0 < x <= GW_LIFE_MAX_YEARS):
        return None
    return int(round(x * 12))


def mutual_method(pol):
    """종속기업 보유 지배기업 주식 귀속 방법. 기본 treasury(K-IFRS 제1032호 문단 33, 일반기업회계기준 제4장 문단 실4.16)."""
    return (pol.params.get(PARAM_MUTUAL) if pol is not None else '') or MUTUAL_VALUES[0]


def treasury_disposal_accounts(pol):
    """종속기업 보유 지배기업 주식 처분 차액 계정 [(계정, 공시계정)]."""
    return list(TS_DISP_ACCTS[pol.standard if pol is not None else STD_IFRS])


def eqtx_accounts(pol):
    """지배력 유지 지분거래 차액 계정 [(계정, 공시계정)]. 일반기업회계기준은 연결자본잉여금, 부족분 연결자본조정 순서."""
    v = pol.values['equity_transaction_account'] if pol is not None else FIELDS['equity_transaction_account']['defaults'][STD_IFRS]
    if v == 'equity' and pol is not None and pol.params.get(PARAM_EQTX_NAME):
        nm = pol.params[PARAM_EQTX_NAME]
        return [(nm, nm)]
    out = list(EQTX_ACCTS[v])
    if pol is not None:
        for _, disc in out:
            if disc in EQTX_FORM_GROUP and pol.explicit:
                pol.disc_alt.setdefault(disc, EQTX_FORM_GROUP[disc])
    return out


# 단계취득(consol_events.step_acquisition): 이전 보유지분 분류
STEP_CLASSES = ('관계기업', 'FVOCI', 'FVPL')
STEP_TREAT = ('recycle', 'transfer', 'keep')       # 이전 보유지분 OCI: 당기손익 재분류, 이익잉여금 대체, 유지


def step_remeasure_dest(pol, cls):
    """단계취득 이전 보유지분 재측정 차손익의 귀속: 'pl' 또는 'oci'.
    기타포괄손익은 적용기준이 허용(K-IFRS)하고 이전 보유지분이 공정가치 변동을 기타포괄손익으로 표시하던 지분상품(FVOCI)일 때만.
    일반기업회계기준은 당기손익만(KC-GAAP-016)."""
    std = pol.standard if pol is not None else STD_IFRS
    if cls == 'FVOCI' and 'oci' in FIELDS['step_acq_remeasure_to']['allowed'][std]:
        return 'oci'
    return 'pl'


def step_oci_default(pol, cls, recycle_flag):
    """이전 보유지분 OCI 처리 기본값(직접 처분했다면 적용할 방법, KC-CHG-012).
    K-IFRS FVOCI 지분상품: 재분류 금지, 기본은 유지(이익잉여금 대체는 입력으로 선택).
    일반기업회계기준 FVOCI(매도가능증권): 처분 시와 같이 당기손익 재분류.
    관계기업: 공시계정 시트 OCI 재분류 칸(재분류면 당기손익, 비재분류면 이익잉여금 대체, 공란은 이익잉여금 대체 후 REVIEW).
    반환 (처리, 판별 불가 여부)."""
    std = pol.standard if pol is not None else STD_IFRS
    if cls == 'FVOCI':
        return ('keep', False) if std == STD_IFRS else ('recycle', False)
    if recycle_flag is None:
        return 'transfer', True
    return ('recycle' if recycle_flag else 'transfer'), False


# 지배력 상실 잔여지분 연결 계정(분류별 기본, 회사 장부 계정명과 같으면 그대로 합산)
LOSS_ACCTS = {STD_IFRS: {'관계기업': '관계기업투자', '공동기업': '공동기업투자', 'FVOCI': '기타포괄손익-공정가치측정금융자산',
                         'FVPL': '당기손익-공정가치측정금융자산'},
              STD_GAAP: {'관계기업': '지분법적용투자주식', '공동기업': '지분법적용투자주식', 'FVOCI': '매도가능증권', 'FVPL': '단기매매증권'}}


def loss_retained_account(pol, cls):
    std = pol.standard if pol is not None else STD_IFRS
    return LOSS_ACCTS[std].get(cls) or LOSS_ACCTS[std]['관계기업']


def loss_retained_fair_value(pol):
    """지배력 상실 잔여 투자: 공정가치(K-IFRS 제1110호 문단 25) 또는 상실 시점 장부금액 승계(일반기업회계기준 제4장 문단 4.16)."""
    v = pol.values['loss_of_control_retained'] if pol is not None else FIELDS['loss_of_control_retained']['defaults'][STD_IFRS]
    return v == 'fair_value'


def loss_oci_pro_rata(pol):
    """지배력 상실 OCI: 처분비율(d/p)만 실현(일반기업회계기준 제4장 문단 4.15)하는지. 아니면 전액(K-IFRS 제1110호 문단 B99)."""
    return pol is not None and pol.values['loss_of_control_oci'] == 'pro_rata'


def gw_partial_pro_rata(pol):
    """지배력 유지 일부처분 때 영업권을 처분비율(d/p)만큼 제거하는지(선택값 pro_rata)."""
    return pol is not None and pol.values['goodwill_on_partial_disposal'] == 'pro_rata'


def gw_partial_nci_transfer(pol):
    """지배력 유지 일부처분 때 영업권은 유지하고 지배기업 몫 영업권 중 처분비율(d/p) 해당액을 비지배지분으로 대체하는지
    (일반기업회계기준 기본값. 제4장 문단 실4.33 의 처분 장부금액에 영업권 처분비율 몫을 넣고, 적용사례6 처럼 영업권은 그대로 두며
    비지배지분이 그 몫을 갖는다. 이후 영업권 상각은 비지배 영업권 비율만큼 비지배지분에 귀속)."""
    return pol is not None and pol.values['goodwill_on_partial_disposal'] == 'nci_transfer'


def gw_proration(pol):
    """영업권 상각 기간 기준: 월할(취득일부터) 또는 연할(취득 회계연도 시작일부터 1년 단위)."""
    return (pol.params.get(PARAM_GW_PRORATE) if pol is not None else '') or GW_PRORATE_VALUES[0]


def ob_downstream(pol):
    """외부차이 장부금액의 하향 미실현 차감 정책 (값, 정책 시트에 입력했는지). 정책 객체가 없으면 ('none', False)."""
    if pol is None:
        return 'none', False
    return pol.values.get('outside_basis_downstream', 'none'), pol.source.get('outside_basis_downstream') == '입력'


# 관계기업·공동기업 지분법(consol_assoc, 작업 단위 U20): 기준별 차이는 여기서만 나눈다
ASSOC_ACCTS = {STD_IFRS: dict(inv='관계기업투자', inc='지분법손익', oci_r='지분법자본변동',
                              oci_n='지분법자본변동(재분류 제외)', imp='관계기업투자손상차손', rev='관계기업투자손상차손환입',
                              gain='관계기업투자처분손익'),
               STD_GAAP: dict(inv='지분법적용투자주식', inc='지분법손익', oci_r='지분법자본변동',
                              oci_n='지분법자본변동(재분류 제외)', imp='지분법적용투자주식손상차손', rev='지분법적용투자주식손상차손환입',
                              gain='지분법적용투자주식처분손익')}


def _std(pol):
    return pol.standard if pol is not None else STD_IFRS


def assoc_accounts(pol):
    """관계기업 지분법 연결 계정 기본값(입력 칸이 있으면 입력이 우선)."""
    return dict(ASSOC_ACCTS[_std(pol)])


def assoc_goodwill_amortize(pol):
    """투자차액(영업권 상당액) 정액 상각 여부. 일반기업회계기준 상각(제8장 문단 8.11, 내용연수 20년 이하), K-IFRS 상각 안 함."""
    return _std(pol) == STD_GAAP


def assoc_impairment_goodwill_first(pol):
    """손상차손을 미상각 투자차액에 먼저 배분하고 그 부분은 환입하지 않는지(일반기업회계기준 제8장 문단 8.29, 8.30).
    K-IFRS 는 투자 전체를 단일 자산으로 보고 영업권 상당액에 배분하지 않으며 환입 가능(제1028호 문단 40, 42)."""
    return _std(pol) == STD_GAAP


def assoc_loss_fair_value(pol):
    """유의적 영향력 상실 잔여지분: 공정가치 재측정(K-IFRS 제1028호 문단 22) 또는 장부금액 승계(일반기업회계기준 제8장 문단 8.33)."""
    return _std(pol) == STD_IFRS


def assoc_oci_all_recycle(pol):
    """처분 시 재분류 제외 지분법 기타포괄손익도 처분손익에 넣는지. 일반기업회계기준은 지분법자본변동 처분분을 처분손익에 반영
    (제8장 문단 8.31), K-IFRS 는 재분류 제외 항목을 이익잉여금으로 대체."""
    return _std(pol) == STD_GAAP


def assoc_gross_presentation(pol):
    """관계기업이 둘 이상일 때 지분법이익과 지분법손실 등을 상계하지 않고 각각 표시하는지(일반기업회계기준 제8장 문단 8.36).
    엔진은 지분법손익 한 계정으로 계산하고 총액 표시는 점검 메시지(REVIEW)로만 낸다."""
    return _std(pol) == STD_GAAP


# 우선주·보통주 외 비지배 요소(consol_pref, 작업 단위 U19)와 취득 회계 보강(consol_acq, U15): 기준별 차이는 여기서만 나눈다
PARAM_NCI_DENOM = 'nci_component_denominator'      # 보통주 비지배 비례 몫 분모: gross(순자산 전액) / net(비적격 요소 측정액 차감)
NCI_DENOM_VALUES = ('gross', 'net')
PREF_CAP_ACCTS = [('연결자본잉여금(우선주)', '연결자본잉여금')]
ACQ_COST_ACCT = '취득관련원가'
CC_PL_ACCT = '조건부대가평가손익'


def pref_nonqual_fair_value(pol):
    """청산 시 순자산 비례 몫이 없는 비지배 요소(잔여재산 비참가 우선주, 전환권 등)의 취득일 측정.
    K-IFRS 는 공정가치(제1103호 문단 19 후단), 일반기업회계기준은 우선주주지분(우선주 자본금 등, 제4장 문단 실4.15)."""
    return _std(pol) == STD_IFRS


def pref_denominator(pol):
    """보통주 비지배 비례 몫의 분모. K-IFRS 기본 gross(인식한 식별가능 순자산 전액, 제1103호 문단 19(2)), net 은 선택(REVIEW).
    일반기업회계기준은 순자산을 보통주주지분과 우선주주지분으로 나누므로 net(제4장 문단 실4.15)."""
    v = (pol.params.get(PARAM_NCI_DENOM) if pol is not None else '') or ''
    if v:
        return v
    return 'gross' if _std(pol) == STD_IFRS else 'net'


def pref_acq_to_capital(pol):
    """지배기업이 취득한 종속기업 우선주의 투자·자본 상계 차액: 일반기업회계기준은 우선주주지분 환급으로 보아 연결자본잉여금
    (부족분 연결이익잉여금, 제4장 문단 실4.13). K-IFRS 는 지배력 획득일에 함께 취득한 우선주 대가를 이전대가에 넣는다(영업권)."""
    return _std(pol) == STD_GAAP


def pref_capital_accounts(pol):
    return list(PREF_CAP_ACCTS)


def cc_liability_to_pl(pol):
    """부채 분류 조건부대가의 후속 공정가치 변동: 당기손익(K-IFRS 제1103호 문단 58(2)). 일반기업회계기준은 제6장 금융상품이면
    당기손익 또는 기타포괄손익, 아니면 제14장(제12장 문단 12.38). 엔진은 당기손익으로 계산하고 일반기업회계기준은 REVIEW."""
    return _std(pol) == STD_IFRS


def summary():
    """보고용: 상태별 필드 수."""
    out = {}
    for name, f in FIELDS.items():
        out.setdefault(f['status'], []).append(name)
    return out


if __name__ == '__main__':
    import os
    import sys
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    import consol_paths
    consol_paths.utf8_console()
    sm = summary()
    print(f'정책 필드 {len(FIELDS)}개 + 입력 파라미터 2개({PARAM_GW_LIFE}, {PARAM_GW_PRORATE})')
    for k in ('impl', 'same', 'check', 'ifrs', 'out'):
        print(f'  {STATUS_NAME[k]}: {len(sm.get(k, []))}  ' + ', '.join(sm.get(k, [])))
