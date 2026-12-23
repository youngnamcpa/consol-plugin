# -*- coding: utf-8 -*-
"""독립 손계산(PPA 차액 이연법인세 기본형). 취득·영업권 손계산 식을 쓴다(case_oracle_acq.py: 이연법인세부채 = 미상각 차액 x 세율,
순자산 = 차액 x (1 - 세율)). 미실현 세효과·외부차이는 범위 밖(예외). 엔진 모듈 import 금지."""
from case_oracle_acq import expect  # noqa: F401
