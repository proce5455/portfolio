# -*- coding: utf-8 -*-
"""
dart_excel_pipeline.py — DART(재무, 연결) + KRX(주가) → 실적 엑셀 자동 작성 범용 파이프라인

DART에 정기보고서를 내는 모든 기업에 적용 가능(12월 결산 일반기업 기준 레이아웃).
실적 모델링 양식의 4개 탭을 만든다.
    · 연간 실적            (손익/재무상태/현금흐름 + 억원 환산표)
    · 연간 실적 세부항목    (매출 세그먼트·비용 구성 / BS·CF 세부 계정)
    · 분기별 실적
    · 분기별 실적 세부항목
  + 주가     (KRX: 기말/분기말 수정종가·시총·지수·KRX 밸류지표 + DART 연계 PER/PBR/EV/EBITDA/ROE)
  + 주가(일별) (KRX 일별 시세·시총·지수·밸류지표)
  + 원본_연간 / 원본_분기 (공시된 모든 계정 그대로 — 레이아웃 매핑과 무관한 전수 데이터)
  + 비율 분석 (템플릿 '비율 분석' — 주당지표·주가배수·수익성·성장성·재무건전성·자산자본구조·현금흐름, 전부 수식.
             주식수는 DART '주식의 총수 현황', DPS·공시 EPS는 '배당에 관한 사항' 공시값. 분기는 손익 최근 4분기 합)
  + 검증  (맨 위 '판정' 행: 기간별 OK / 확인 필요 + 확인 필요 칸 수.
           아래에 ① 공시 합계 vs 시트 '차이' ② 기타 내역 정합 ③ 커버리지 — 임계 초과 칸은 빨강)
  + 미매핑 계정 (레이아웃 어느 행에도 안 잡힌 공시 계정 × 기간 — 패턴 보강 대상)
  + 수집현황 (못 찾은 항목 목록 + 과거 수치 재작성 감지 알림)
  + 차트 (맨 앞 탭: 당기순이익·영업활동현금흐름 연간/분기 막대, 일별 주가 선)

데이터 원칙 — 공시된 숫자만
--------------------------
· 값 셀은 전부 DART 공시(재무제표 API 또는 공시 원문 표)의 숫자 그대로다. 추정·보간·임의 조정 없음.
· 공시가 아닌 칸은 엑셀 수식으로만 만든다(눈으로 확인 가능): 합계·비율, 분기 차분(4Q = 연간 − 3Q 누적),
  '[차액]' 행(공시 소계 − 개별 항목). '[차액]'은 합계를 맞추는 숫자가 아니라 '개별 항목으로 못 나눈 금액'의 표시다.
· '미매핑 계정 합' 행 = 어느 행에도 안 잡힌 실제 공시 계정들의 합(계정별 내역은 '미매핑 계정' 시트).
  공시 합계에서 역산하지 않으므로 매핑이 틀리면 '검증' 시트 차이로 드러난다.
· 부호 정규화(API가 유출액을 양수로 싣는 공시)는 ① 이름·XBRL 요소가 유출인 계정(취득·지급·상환·납부)을 관례대로
  음수화하거나 ② 방향이 모호한 계정은 공시 소계를 정확히(반올림 수준) 재현할 때만 뒤집는다. 근사 맞춤 없음.
· 환율변동효과·기말현금 등도 공시값을 쓰고, 맞지 않으면 검증 시트에 차이로 남긴다.
  예) 다음 해 보고서가 기초현금을 재작성(합병·회계정책 변경)하면 시트의 기초현금(=전기 기말 공시값)과 달라
  '기말현금' 검증에 그 차이가 그대로 보인다. 숫자를 맞추려고 고치지 않는다.

서버 요청 제한 대응
------------------
· DART가 요청이 몰리면 연결을 끊거나 '020 요청 제한'을 응답 → 재무제표 API·공시검색·상장사 목록은 대기(3→6→12→24→48초) 후
  같은 요청을 재시도. 일시 장애 때문에 별도재무제표로 넘어가거나 빈 결과가 캐시되지 않음(실패는 저장 안 함 → 다음 실행 때 재시도).
· 공시 원문은 목차만 먼저 받고, 실제로 읽는 페이지(주석·사업의 내용 등)만 받아 페이지별로 캐시.
· 캐시(회사별 .dart_cache/<종목코드>/): fs_cache(재무제표) · api_cache(주식수·배당) · search_cache(공시검색) ·
  pages/<접수번호>/(원문 목차·페이지) · px(주가). 모두 받은 즉시 저장 → 재실행 시 받은 것은 다시 요청하지 않음.
· 재시도해도 안 풀리면(차단) 빈칸 엑셀을 만들지 않고 DartBlockedError로 멈춤. 받은 데이터는 캐시에 남으므로
  차단이 풀린 뒤 같은 코드를 다시 실행하면 못 받은 부분부터 이어서 진행.
· 모든 DART 요청(dart_fss 내부 포함)이 한 관문을 거침: 최소 간격 + 무작위 0~30% + 최근 60초 요청 수 상한.
  기본 원문 뷰어 2초·분당 20회, OpenAPI 1초·분당 40회. 끊김이 잦으면
  build_excel(..., page_interval=3.0, page_per_minute=12)처럼 늘리거나 set_dart_rate(...)로 조정.

주황 칸 — 세부 합 ≠ 공시 합계
----------------------------
· 공시 합계가 참값. 그 기간 세부 항목의 합이 공시 합계와 다르면 메인 시트 해당 행과 세부항목 시트의 내역 행을
  주황색으로 칠한다(조건부 서식, 시트 맨 위에 범례). 차이 금액은 검증 시트. 규칙은 _apply_marks().

세부항목 수준 — detail='core'(기본) / 'full'
----------------------------------------
· core: 주요 항목(현금·매출채권·재고·유무형자산·차입금·사채·리스·충당·확정급여·이연법인세, CAPEX·차입/상환·배당 등)은
  따로 잡고, 나머지는 '기타 = 공시 합계 − 주요 항목' 한 줄(수식). 그 아래 '└' 행은 기타를 이루는 대표 공시 계정과
  '그 외 공시 계정 합'(어느 행에도 안 잡힌 실제 계정)이며, '[검증] 차감 − 내역 합'이 0이어야 정상.
  → 합계는 항상 공시와 일치하고, 회사마다 다른 세부 계정명 때문에 생기는 오분류 영향이 '기타' 안에만 머문다.
  → 한 계정은 레이아웃에서 먼저 나오는 행 하나에만 집계(중복 집계 방지).
· full: 기타를 세부 계정 행(주석 표의 미수금·미수수익 등 포함)으로 모두 펼친다 (이전 방식).
· 영업비용 성격별(매출원가+판관비, 두 모드 공통, 세부항목 시트 왼쪽 '매출원가,판관비 관련' — 두산테스나 템플릿 구간):
  주석 '비용의 성격별 분류' 표에서 원재료·상품 / 인건비(└급여·상여·퇴직급여·복리후생비) / 감가상각 / 외주가공 /
  장비임차료·소모품 / 전력·수도광열 / 수선·유지 / 연구개발 / 지급수수료 / 운반 / 광고판촉 / 기타 — 각 매출대비%,
  주요 원가 요소는 YoY%. 표 합은 손익계산서 매출원가+판관비와 대조(아래 판관비와 같은 규칙). 규칙은 COST_GROUPS.
· 판매비와관리비 세부(두 모드 공통, 세부항목 시트 왼쪽): 주석 '판매비와관리비' 표의 계정을 성격별로 묶음 —
  인건비 / 광고·판촉·판매수수료 / 연구개발비(경상) / 감가상각·무형자산상각 / 지급수수료·용역비 / 운반·물류·보관비 /
  임차료·시설관리·수도광열 / 출장·접대·차량 / 세금과공과 / 대손상각비 / 판매보증·A/S /
  기타(소액이거나 성격이 다른 계정: 소모품·사무용품·도서인쇄·통신·보험·교육훈련·잡비 등). 같은 표 하나에서 모두 읽고, 그 표의 항목 합이 손익계산서 판관비와 일치할 때만 채운다
  (연구개발비는 경상분 한 번만 — 총지출·자산화 행과 중복 집계 안 함). 일치하는 표가 없으면 합계가 가장 가까운
  내역 표(분류된 행 3개 이상, 합계 ±50% 이내)를 그대로 보여 주고 '주석 표 항목 합 ≠ 판관비'인 기간을 주황색으로 표시(기타 = 주석 표 합 − 묶음 합이라
  차이가 기타에 묻히지 않음). 가까운 표도 없으면 빈칸 (지어내지 않음).
  분기값: 2·3분기는 같은 표의 '3개월' 열(합계 검증 통과 시), 4분기는 연간 − 3분기 누적. 회사가 분기마다 계정 구분을
  바꿔 공시하면 4분기 묶음 값에 그 차이가 반영될 수 있음(판관비 합계는 항상 일치). 묶음 규칙은 SGA_GROUPS에서 수정.
· 경고: '그 외' 중 단일 계정이 총자산의 warn_single(기본 3%)을 넘으면 — 주요 항목이 낯선 이름으로 기타에
  숨었을 수 있음 — 검증 시트에서 강조하고 판정을 '확인 필요'로, 콘솔에도 계정명을 출력.

설계 원칙 (dart_pipeline.py와 동일한 철학)
---------------------------------------
· 바뀌는 값은 전부 ExcelConfig에. 행 구성(어떤 행을 어디서 가져오나)은 build_layout()의 '행 정의'로.
· 범용 잎 함수는 dart_utils를 그대로 호출(cached_fetch, KRX 조회).
  주석 파싱은 parse_note_item의 로직(페이지 키워드 → 행 키워드 → 단위 감지 → 당기 숫자)을
  공시(Filing) 단위로 일반화해서 분기보고서에도 쓰고, 페이지 HTML을 디스크에 캐시한다.
· 재무제표 기준은 회사 단위로 하나만 쓴다(기간마다 연결·별도를 섞지 않음).
  가장 최근 보고서의 기준을 따름 → 종속회사가 없는 회사는 별도(OFS) 기준으로 채움.
  별도 기준인데 연결 보고서를 낸 기간은 같은 보고서의 별도 재무제표를 직접 받아 쓴다.
  연결 기준인데 별도만 있는 기간: 연간은 다음 연도 사업보고서의 전기 열(같은 기준으로 공시된 값)로 채우고,
  분기는 빈칸으로 둔다(수집현황에 사유 기록). strict_consolidated=False면 섞어서 쓴다(비권장).
· 예측(E) 열은 헤더만 만들고 비워 둔다. 실제 공시된 기간만 채운다.

데이터 소스 4종 (행 정의에서 사용)
-------------------------------
    FS   : 재무제표 본문(fnlttSinglAcntAll). account_id 우선, account_nm 정규식 폴백.
    Doc  : 공시 원문 표. scope='note'(연결재무제표 주석) / 'biz'(사업의 내용) / 'any'.
    F    : 엑셀 수식. '{키}', '{시트!키}', '{키@-1}'(직전 기간), '{시트!키@year}'(같은 연도 연간 열).
    (a, b, ...) : 튜플이면 폴백 체인 — 앞에서부터 값이 나오는 첫 소스를 사용.

범용성 장치 (여러 업종 50개사 배치 진단으로 보강)
-----------------------------------------------
· 미분류 잔여 FS(how='rest'): 재무상태표 5개 구간·투자/재무CF마다 '어느 행도 안 가져간 잎 계정' 합을 「미분류」 행으로
  넣어 합계가 항상 공시와 일치. 부모-자식 계정(자본금=보통주+우선주 등)은 금액 합으로 판별해 중복 집계 방지.
  '잡힌 계정' 판단은 축(연간/분기)별 레이아웃 기준.
· 영업CF: 공시 '조정'·'자산부채의 변동' 소계 대비 「미분류」 행, 손익: 공시 세전이익 대비 「영업외 미분류」 행.
· 데이터 정규화(_prep_fs): CF 유출 부호(구간 합계와 맞는 조합 탐색), 구간 합계가 아래에 오는 BS/CF 배치,
  현금유입/유출 소계 배치, ord가 뒤섞인 CF(이름·ID로 구간 재판별), 자본 계정 위치 오류, 지분법손익 부호,
  영업CF 조정 항목을 전부 양수로 싣는 공시(이익·수익 항목을 '조정' 소계와 맞도록 음수화).
· 영업CF 조정: 주석 '조정내역'의 금융수익/금융비용·회사 공시 '기타'·투자자산 처분손익·손상차손 등도 행으로 수집.
· 운전자본 자동분류(WC 소스): 보고서마다 공시된 운전자본 세부 계정을 모두 모아(본문 XBRL 증감요소·'…의 감소(증가)'·
  계정명 단독 표기 / 주석의 소계 하위행·이름 없는 '소계' 구간·운전자본 전용 표) 계정 사전(_WC_RULES)으로 분류.
  사전에 없는 계정은 '기타 운전자본(세부)'로 합산하고 미매핑 계정 시트에 표시 → 새 표기는 _WC_RULES에 한 줄 추가.
  세부 합이 공시 소계와 다르면 부호 조합 탐색으로 정규화(퇴직금 지급 등을 양수로 싣는 공시).
  소계가 없는 회사(SK하이닉스)는 '창출 − 순이익 − 운전자본 세부 합'을 조정 합계로 사용.
· 폴백 체인 (본문, 주석): 본문 값이 0이면 주석의 0 아닌 값 우선. 주석 표 검색에서 재무제표 본문 페이지는 제외.
· Doc(how='sum')도 패턴마다 표 안의 모든 매칭 행을 합산(같은 행 1회).
· FS(how='sum')는 패턴별 모든 매칭을 합산하되 합계-구성 관계면 구성(자식)은 제외. neg=(차감 패턴), solo=True(다른
  계정의 구성으로 공시된 계정 제외, 예: 매출에 포함된 지분법손익).
· ExcelConfig(restated_flows=True): 손익·CF를 다음 연도 보고서의 전기(재작성) 열로 — 중단영업 재분류 등 비교 일관성.
· KRX: 캐시가 있으면 로그인 없이 사용, 로그인 실패(점검 등)는 재시도 후 주가 생략(파이프라인은 계속).

분기 처리
--------
· 손익·현금흐름(흐름 항목)은 '누적값'을 받아 차분: 1Q=1Q, 2Q=반기누적−1Q누적, 3Q=3분기누적−반기누적,
  4Q=사업보고서(연간)−3분기누적. (DART는 4분기 보고서가 없음)
· 재무상태표(잔액 항목)는 각 분기말 값 그대로.

사용 예 — 기업과 기간만 지정
---------------------------
명령행:
    python dart_excel_pipeline.py 삼성전자 --start 2021 --end 2025          # 연간 2021~2025, 분기 2021 1Q~2025 4Q
    python dart_excel_pipeline.py 005930 --start 2023Q1 --end 2026Q3 --out ./excel
    python dart_excel_pipeline.py 클래시스 --start 2022 --no-price --unit 백만원
    (옵션: --detail core|full, --as-of 기준일, --no-charts, --no-estimates, --restated, --env 키파일, --cache 캐시폴더)

파이썬:
    from dart_excel_pipeline import build_excel
    path = build_excel('005930', start='2021', end='2025Q3', out_dir='./excel')

여러 기업 (끊겨도 재실행하면 이어서 — 만든 파일은 건너뛰고, 받은 데이터는 캐시 재사용):
    from dart_excel_pipeline import build_many
    res = build_many(['005930', '000660', '214150'], start='20231Q', end='20254Q', out_dir='./excel')
    # DART 차단이면 즉시 멈춤 → 풀린 뒤 같은 줄 다시 실행. 현황: out_dir/작업현황_<기간>.csv

· company: 종목코드(6자리) / DART 고유번호(8자리) / 회사명 — 상장사 목록(DART corpCode)에서 찾음
· start/end: 'YYYY' 또는 'YYYYQn'. 연간 열 = 범위 안에서 사업보고서가 나온 해, 분기 열 = 범위 안 공시된 분기
  (기준일 as_of까지 공시 기한이 지난 보고서만). 생략하면 최근 5년 / 3년치 분기.
· 키: 환경변수 또는 ./API.env.local 의 DART_API_KEY (필수), KRX_ID/KRX_PW (주가, 없으면 주가 시트 생략)
· 결과: out_dir/{회사명}_실적_{start}~{end}.xlsx — '차트' 탭(순이익·영업현금흐름 연간/분기, 일별 주가) 포함
· 캐시: out_dir/.dart_cache (API·공시 원문) — 같은 기업을 다시 만들면 빠름

세부 제어(레이아웃 교체 등)가 필요하면 기존처럼 ExcelConfig + DartExcelPipeline 직접 사용:
    cfg = ExcelConfig(stock_code='131970', base_path='.../tesna', start='2021', end='2025')
    pipe = DartExcelPipeline(cfg, corp_list_obj).run()     # corp_list_obj: dart_fss corp_list 또는 _CorpList()
    pipe.out_path, pipe.missing

    # 매출 세그먼트는 기본 자동 탐지(사업의 내용 '매출실적' 표). 직접 지정하려면:
    cfg = ExcelConfig(stock_code='005930', base_path='...',
                      segments={'DX': ['DX'], 'DS': ['DS']}, segment_split=False)

주가(KRX)는 pykrx 사용 — KRX_ID/KRX_PW 필요. 수정주가 소스(네이버)가 막히면 KRX 원주가로 대체.
제약: 12월 결산이 아닌 기업은 경고만 출력(분기 매핑 미지원). 금융업(은행·보험·증권)은 손익 구조가
달라 기본 레이아웃의 매출/원가 행이 비므로 ExcelConfig(layout=...)로 전용 레이아웃을 넘길 것.
"""
import os
import re
import json
import itertools
import time
import logging
from dataclasses import dataclass, field
from typing import Optional

import numpy as np
import pandas as pd
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import FormulaRule
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.workbook.properties import CalcProperties

try:        # 패키지(dart_excel/)로 설치한 경우
    from .dart_utils import (cached_fetch,
                             get_adjusted_ohlcv_krx, get_fundamental_krx, _ensure_krx_login)
except ImportError:   # 단일 파일로 실행·임포트한 경우
    from dart_utils import (cached_fetch,
                            get_adjusted_ohlcv_krx, get_fundamental_krx, _ensure_krx_login)

logger = logging.getLogger(__name__)
import warnings as _warnings
# 계정명 정규식에 그룹이 있어 pandas가 매번 내는 경고(동작에는 영향 없음) — 주피터 출력이 지저분해지지 않게 끔
_warnings.filterwarnings('ignore', message='This pattern is interpreted as a regular expression')

REPRT_CODE = {1: '11013', 2: '11012', 3: '11014', 4: '11011'}   # 1Q / 반기 / 3Q / 사업보고서
UNIT_MULT = {'억원': 1e8, '백만원': 1e6, '천원': 1e3, '원': 1.0}
# CF 유출 계정 식별 (부호 정규화용)
_CF_OUT_ID = r'Purchase|Payments?(?:Of|For|To)|Repayments?|Acquisition|Paid|DecreaseInNoncontrolling|CashFlowsUsedIn|Outflows?Of'
_CF_OUT_NM = r'취득|지급|상환|납부|유출|지출'
# 구간 소계(현금유입액/현금유출액) — 구성 계정과 인접하지 않게 공시되는 경우가 있어 이름으로 식별
_CF_SUBTOTAL = r'^(영업|투자|재무)활동(으로부터의|으로부터|으로인한|으로|에서의|에서|의)?현금(유입|유출)'
_CF_IN_NM = r'처분|차입|수취|수입|수령|유입|발행|회수|환급|받은|증가$|정부보조금'
_CF_NET_NM = r'순증|순감|증감|증가\(감소\)|감소\(증가\)|유출입|입출'


# ──────────────────────────────────────────────────────────────────────────
# 1. 소스 정의
# ──────────────────────────────────────────────────────────────────────────
@dataclass(frozen=True)
class FS:
    """재무제표 본문 계정 (fnlttSinglAcntAll, 연결).

    nm     : account_nm 정규식들 (공백·번호 제거 후 re.search). ids 다음 순서로 시도.
    ids    : account_id 후보 (가장 정확 — 먼저 시도)
    sj     : sj_div 필터 ('BS' / 'IS','CIS' / 'CF')
    region : 표 안 위치 제한. BS: CA·NCA·CL·NCL·EQ / CF: OP·INV·FIN  (같은 이름 계정 구분용)
    how    : 'first' = 첫 매칭 / 'sum' = 후보별 첫 매칭을 모두 합산
             'rest'  = 같은 region에서 레이아웃의 다른 어떤 FS 행도 가져가지 않은 잎 계정 합 (미분류 잔여)
    neg    : how='sum'일 때 차감할 계정 정규식들 (예: 지분법이익 − 지분법손실)
    """
    nm: tuple = ()
    ids: tuple = ()
    sj: tuple = ('BS',)
    region: Optional[str] = None
    how: str = 'first'
    sign: int = 1
    exclude: Optional[str] = None
    neg: tuple = ()
    solo: bool = False          # True면 다른 계정의 구성(자식)으로 공시된 계정은 제외 (예: 매출에 포함된 지분법손익)
    balance: bool = False       # 현금흐름표 계정이지만 잔액(기초·기말현금) — 분기 차분 안 함
    alt: tuple = ()             # 위 패턴이 하나도 안 잡힐 때만 쓰는 구성 계정 패턴(합산) — 예: '유형자산' 대신 토지·건물…
    axis: Optional[str] = None  # how='rest' 전용: 어느 축('A'/'Q') 레이아웃 기준으로 '잡힌 계정'을 판단할지

    @property
    def stock(self):
        return self.sj == ('BS',) or self.balance

    def describe(self):
        if self.how in ('rest', 'restmax'):
            return f"FS[{'/'.join(self.sj)}:{self.region}] {'미분류 잔여' if self.how == 'rest' else '미분류 중 최대 계정'}"
        return f"FS[{'/'.join(self.sj)}] {' | '.join(self.ids + self.nm + tuple('−' + x for x in self.neg))}"


@dataclass(frozen=True)
class Doc:
    """공시 원문 표에서 한 행의 '당기' 숫자.

    scope    : 'note'(연결재무제표 주석) / 'biz'(사업의 내용) / 'any'(전체 페이지 제목 검색)
    title_kw : 페이지 제목 또는 본문 소제목 정규식 (예: '비용의\\s*성격별')
    row_kw   : 행 라벨 정규식들. how='first'면 첫 매칭, 'sum'이면 각 패턴 첫 매칭 합산
               (여러 키워드를 '모두' 포함해야 하면 all_kw('Wafer','내수') 사용)
    stock    : True면 잔액(분기 차분 안 함), False면 흐름(분기 누적 차분)
    col_kw   : 값 열을 헤더 정규식으로 강제 지정 (기본: 전기 제외 → '누적' 우선 → '합계' 우선)
    annual_only : 사업보고서에서만 조회 (예: 배당)
    """
    scope: str
    title_kw: str
    row_kw: tuple
    how: str = 'first'
    stock: bool = False
    sign: int = 1
    col_kw: Optional[str] = None
    exclude: Optional[str] = None
    annual_only: bool = False
    sig: tuple = ()             # 제목으로 못 찾을 때: 행 라벨에 이 정규식들이 모두 나오는 표를 대신 사용 (XBRL형 무제목 주석 표)

    def describe(self):
        return f"Doc[{self.scope}:{self.title_kw}] {' | '.join(self.row_kw)}"


@dataclass(frozen=True)
class F:
    """엑셀 수식. first: 참조할 직전 기간이 없을 때(첫 열) 대신 쓸 소스."""
    expr: str
    first: object = None


@dataclass(frozen=True)
class PX:
    """KRX 시세 — 기간 말일(연말/분기말) 이전 마지막 거래일 값.
    kind  : 'ohlcv'(수정주가) / 'cap'(시가총액·상장주식수) / 'fund'(PER·PBR·EPS·BPS·DPS·DIV) / 'index'(지수)
    money : True면 금액(시트 단위로 나눔, 예: 시가총액), False면 그대로(주가·배수·주식수)"""
    kind: str
    col: str
    money: bool = False
    stock = True

    def describe(self):
        return f"KRX[{self.kind}] {self.col}"


@dataclass(frozen=True)
class WC:
    """운전자본 세부 자동분류 소스. 보고서마다 공시된 운전자본 증감 계정(본문 또는 주석)을 모두 모아
    계정명 사전(_WC_RULES)으로 bucket에 분류한 합. bucket='합계'면 세부 전체 합.
    → 회사마다 다른 계정명·표기('매출채권의 감소(증가)' / '매출채권' / '운전자본조정소계|매출채권및기타채권')를
      개별 정규식 없이 처리하고, 사전에 없는 계정은 '기타'로 모아 미매핑 계정 시트에 표시."""
    bucket: str
    stock = False

    def describe(self):
        return f"WC[{self.bucket}] 운전자본 세부 자동분류"


@dataclass(frozen=True)
class API:
    """DART OpenAPI 정기보고서 주요정보 — 공시값 그대로.
    endpoint : 'stockTotqySttus'(주식의 총수 현황, 잔액) / 'alotMatter'(배당에 관한 사항, 사업보고서만)
    row      : 구분(se) 정규식   field : 값 열 (주식수: istc_totqy·tesstk_co·distb_stock_co / 배당: thstrm)
    knd      : 주식 종류(stock_knd) 정규식 (배당의 주당 항목: '보통주' 등)
    mult     : 원 단위 환산 배수 (예: '(백만원)' 항목 1e6)   money : 금액이면 True (시트 단위로 나눔)"""
    endpoint: str
    row: str
    field: str
    knd: Optional[str] = None
    mult: float = 1.0
    money: bool = False

    @property
    def stock(self):
        return self.endpoint == 'stockTotqySttus'

    def describe(self):
        return f"API[{self.endpoint}] {self.row} {self.field}" + (f" {self.knd}" if self.knd else '')


@dataclass(frozen=True)
class SGA:
    """판매비와관리비 주석 표의 묶음(bucket) 금액. 같은 보고서의 한 표에서 모든 묶음을 함께 읽고,
    그 표의 항목 합(연구개발비는 경상분 한 번만)이 손익계산서 판관비와 일치할 때만 값을 낸다 — 다른 표·열을
    섞어 읽거나 중복 집계하는 것을 구조적으로 막음. 일치하는 표가 없으면 빈칸. bucket='합계'면 표 항목 합."""
    bucket: str
    kind: str = 'sga'           # 'sga' = 판매비와관리비 주석 / 'cost' = 비용의 성격별 분류 주석(매출원가+판관비)
    stock = False

    def describe(self):
        return f"NOTE[{self.kind}:{self.bucket}] 주석 표 묶음"


@dataclass
class Row:
    label: Optional[str]
    src: object = None          # FS / Doc / F / tuple(폴백 체인) / None
    key: Optional[str] = None   # 수식 참조용 키 (기본 = label)
    fmt: str = 'amt'            # 'amt'(정수) / 'pct'(%) / 'x'(배수 0.00) / 'num'(#,##0.00)
    bold: bool = False
    header: bool = False        # 소제목 행(값 없음)
    flag: Optional[float] = None  # 절대값이 이 값을 넘으면 강조 (검증/커버리지용 비율 행)
    mark: Optional[str] = None    # 참이면 칸을 주황색으로 (F 문법 조건식) — 세부 합이 공시 합계와 다른 기간 표시
    warn: tuple = ()            # 세부 불일치 표시: 엑셀 조건식들('{키}' 참조, 첫 기간 열 기준) — 하나라도 참이면 셀 바탕 주황


@dataclass
class Block:
    title: str
    rows: list
    axis: str = 'A'             # 'A'=연간 / 'Q'=분기
    lane: int = 0               # 0=왼쪽, 1=오른쪽 (템플릿의 좌/우 표)
    mirror: bool = False        # 억원 환산표를 오른쪽에 붙일지
    est: bool = True            # (E) 열 표시 여부


@dataclass
class SheetSpec:
    name: str
    blocks: list


# 행 정의를 짧게 쓰기 위한 헬퍼 ----------------------------------------------
def is_(*nm, ids=(), **kw): return FS(nm=nm, ids=ids, sj=('IS', 'CIS'), **kw)
def bs(*nm, ids=(), **kw):  return FS(nm=nm, ids=ids, sj=('BS',), **kw)
def cf(*nm, ids=(), **kw):  return FS(nm=nm, ids=ids, sj=('CF',), **kw)
def rest(sj, region, axis=None): return FS(sj=sj, region=region, how='rest', axis=axis)
def note(title, *row, **kw): return Doc('note', title, row, **kw)
def biz(title, *row, **kw):  return Doc('biz', title, row, **kw)
def anydoc(title, *row, **kw): return Doc('any', title, row, **kw)
# ── 운전자본 세부 자동분류 ──
# 계정명(증감 접미사 제거)을 위에서부터 첫 매칭 bucket으로. 모든 기업 공통 — 새 표기는 여기에 추가.
_WC_RULES = [
    ('퇴직급여 승계', r'승계'),
    ('퇴직급여 지급', r'퇴직금|퇴직급여(의)?(지급|납부)|퇴직급여지급'),
    ('순확정급여부채 증가(감소)', r'사외적립|확정급여|순확정|퇴직연금|퇴직보험|퇴직급여부채'),
    ('비유동 운전자본', r'^(장기|비유동|장기성)(?!.*(차입|사채))|^기타비유동'),
    ('매채권 감소(증가)', r'^(장단기|단기|유동)?(매출채권|공사미수금|분양미수금)'),
    ('재고 감소(증가)', r'재고자산|^(상품|제품|원재료|재공품|저장품|미착품)$'),
    ('매채무 증가(감소)', r'^(장단기|단기|유동)?매입채무'),
    ('기타금융부채 증가(감소)', r'미지급|기타(유동)?채무|지급채무|금융부채|(임대|예수)보증금|예수부채'),
    ('기타유동부채 증가(감소)', r'선수|예수|충당부채|계약부채|환불부채|이연수익|초과청구|기타(유동)?부채|기타의?부채|'
                              r'상품권|당기법인세부채|미지급법인세|부가(가치)?세|유동부채'),
    ('기타수취채권 감소(증가)', r'미수|기타(유동)?채권|수취채권|유동채권|금융자산|금융상품|예치금|대여금|보증금|리스채권'),
    ('기타유동자산 감소(증가)', r'선급|선납|계약자산|미청구|회수권|환불자산|기타(유동)?자산|기타의?자산|당기법인세자산|유동자산'),
]
_WC_BUCKETS = [b for b, _ in _WC_RULES] + ['기타']
# 증감 접미사: '…의 감소(증가)', '…의 증가', '…의 순증감', '…변동', '…납부' 등
_WC_SUFFIX = r'(의)?(순)?((감소|증가|증감|변동|납부|지급)(\((증가|감소)\))?)(조정)?$'
# 운전자본 성격 계정명 (접미사 없는 계정명만 쓰는 회사 포함)
_WC_NAME = (r'(감소|증가)\)?$|증감$|^(장단기|단기|장기|유동|비유동)?(매출채권|재고자산|매입채무|미수|미지급|선급|선수|예수|기타금융(자산|부채)|'
            r'충당부채|기타(유동|비유동)?(자산|부채|채권|채무)|기타의?(자산|부채)|보증금|대여금|계약(자산|부채)|'
            r'환불(자산|부채)|미청구|초과청구|이연수익|단기금융상품|수취채권|지급채무|금융(자산|부채))|퇴직금|사외적립|순확정급여')
# 운전자본이 아닌 것: 조정(손익) 항목·직접 항목·소계
_WC_NOT = (r'(손익|이익|손실|비용|수익|상각비|상각|평가|전입|환입|차익|차손|보상|급여|배당금|이자|법인세|창출|'
           r'순이익|순손익|조정|가감|가산|차감|자산부채|운전자본|합계|소계|현금흐름)(\))?$|^이자|^배당|^법인세|창출|'
           r'평가손|처분손|처분이|손상|전입액|환입액|순전입|순환입|:$')
 # '…의 감소(증가)' 짝 표기는 접미사('조정' 등)가 붙어도 운전자본
_WC_PAIRED = r'(감소|증가)\((증가|감소)\)(조정|,?영업활동)?$'
_WC_SUBTOTAL = r'자산(및|과)?부채의?(변동|증감)(합계|소계|계)?$|^운전자본(의)?(조정|변동|증감)(소계|합계|계)?$'


def _wc_fix_signs(rows, sub):
    """운전자본 세부 합이 공시 소계와 다르면 부호를 뒤집어 맞는 조합을 찾는다.
    ① 유출 성격(퇴직금·지급·납부·납입·사외적립) 양수 항목만 → ② 금액 큰 14개 전체. 적게 뒤집는 조합 우선."""
    if not rows:
        return rows
    base = sum(v for _, v in rows)
    tol = max(5e6, abs(sub) * 1e-6)             # 반올림 수준만 허용 (근사 채택 안 함)
    if abs(base - sub) <= tol:
        return rows
    out_ish = [k for k, (n, v) in enumerate(rows) if v > 0 and re.search(r'퇴직금|지급|납부|납입|사외적립|유출', n)]
    big = sorted(range(len(rows)), key=lambda k: -abs(rows[k][1]))[:14]
    for cand in (out_ish[:16], big):
        if not cand:
            continue
        best = None
        for mask in range(1, 1 << len(cand)):
            sel = [cand[j] for j in range(len(cand)) if (mask >> j) & 1]
            d = abs(base - 2 * sum(rows[k][1] for k in sel) - sub)
            if d <= tol and (best is None or len(sel) < len(best)):
                best = sel
        if best:
            return [(n, -v if k in best else v) for k, (n, v) in enumerate(rows)]
    return rows


def _wc_bucket(nm):
    core = re.sub(_WC_SUFFIX, '', nm)
    for b, pat in _WC_RULES:
        if re.search(pat, core):
            return b
    return '기타'


# 비용의 성격별 분류 표 식별용 (제목 없는 XBRL형 표)
COST_SIG = (r'원재료|재고자산의?(변동|증감)|제품.*변동', r'감가상각', r'급여')


def all_kw(*kws):
    """모든 키워드를 포함하는 행 정규식 (순서 무관)."""
    return ''.join(f'(?=.*{k})' for k in kws)


# ──────────────────────────────────────────────────────────────────────────
# 2. 설정
# ──────────────────────────────────────────────────────────────────────────
@dataclass
class ExcelConfig:
    stock_code: str                       # 종목코드 6자리 (또는 corp_code 8자리를 corp_code에)
    base_path: str                        # 캐시·결과 폴더
    corp_code: Optional[str] = None
    corp_name: Optional[str] = None
    as_of: str = field(default_factory=lambda: pd.Timestamp.today().strftime('%Y-%m-%d'))  # 기준일 → 최신 공시 기간 자동 결정

    # 기간 범위: 'YYYY' 또는 'YYYYQn' (예: start='2021', end='2025Q3'). 지정하면 n_years/n_q_years 대신 사용.
    #   연간 열 = start~end 연도 중 사업보고서가 나온 해, 분기 열 = start~end 사이 공시된 분기.
    start: Optional[str] = None
    end: Optional[str] = None
    charts: bool = True                   # '차트' 탭 (순이익·영업활동현금흐름·주가)
    n_years: int = 5                      # 연간 실제 열 수 (start 미지정 시)
    n_est_years: int = 3                  # 연간 (E) 열 수 (빈칸)
    n_q_years: int = 3                    # 분기: 최근 n년의 1Q부터 최신 분기까지
    n_est_quarters: int = 4               # 분기 (E) 열 수 (빈칸)
    label_style: str = 'year'             # 'year' → '2025', '2025 1Q' / 'term' → '5기', '5기 1Q'

    unit: str = '천원'                    # 엑셀 표기 단위 (템플릿 = 천원)
    strict_consolidated: bool = True      # 재무제표 기준(연결/별도)을 회사 단위로 하나만 사용 — 다른 기준 기간은 섞지 않음
    # 손익·현금흐름을 '다음 연도 보고서의 전기(재작성) 값'으로 채움 — 중단영업 재분류·회계정책 변경 등으로
    # 과거 수치가 재작성된 회사에서 기간 비교 일관성 확보 (재무상태표는 당기 보고서 값 유지). 기본은 공시 원값.
    restated_flows: bool = False
    cover_flag: float = 0.01              # 커버리지(미분류 비중) 강조 기준
    # 세부항목 수준: 'core'(기본) = 주요 항목 + '기타 = 공시 합계 − 주요 항목' 한 줄(+대표 내역·검증 행)
    #               'full' = 기타를 세부 계정 행(주석 표 포함)으로 모두 펼침 — 회사별 계정명 차이에 더 민감
    detail: str = 'core'
    warn_single: float = 0.03             # '그 외' 중 단일 계정이 총자산의 이 비율 넘으면 확인 필요 (주요 항목 누락 의심)
    wc_from_notes: bool = True            # 운전자본 세부를 본문에 없으면 주석 '현금흐름' 표에서 수집

    # 매출 세그먼트: {엑셀 표시명: 사업의 내용 매출실적 표의 행 키워드 정규식들}
    #   None이면 최신 사업보고서의 매출실적 표에서 자동 탐지
    segments: Optional[dict] = None
    segment_split: Optional[bool] = None  # True=품목별 내수/수출 분리, False=품목별 합계 (None=자동)
    sales_title_kw: str = r'매출'                 # 사업의 내용 중 매출 페이지/소제목
    domestic_kw: str = r'내수|국내'
    export_kw: str = r'수출|해외'
    cost_title_kw: str = r'비용의\s*성격별|성격별로?\s*분류'   # 주석: 비용의 성격별 분류
    sga_title_kw: str = r'판매비\s*(와|및)\s*(일반)?관리비|판매관리비'   # 주석: 판매비와관리비 내역
    cf_note_title_kw: str = r'현금흐름|영업에서\s*창출'      # 주석: 현금흐름표 (조정 항목 폴백)

    # 주가 (KRX / pykrx)
    use_price: bool = True
    index_code: Optional[str] = None      # '1001'=코스피, '2001'=코스닥. None이면 자동 판별
    raw_sheets: bool = True               # 원본_연간/원본_분기 시트(공시 전 계정) 포함

    layout: Optional[list] = None         # None이면 build_layout(...) 사용 (직접 넘겨 커스터마이즈 가능)
    out_path: Optional[str] = None
    sleep: float = 0.3                    # API 호출 간격(초)
    # DART 요청 속도 (모든 요청 공통 관문). 원문 뷰어는 차단 기준이 엄격해 더 느리게. 끊김이 잦으면 늘릴 것.
    page_interval: float = 2.0            # 원문 뷰어(dart.fss.or.kr) 최소 간격(초)
    page_per_minute: int = 20             # 원문 뷰어 분당 최대 요청 수
    api_interval: float = 1.0             # OpenAPI(opendart.fss.or.kr) 최소 간격(초)
    api_per_minute: int = 40              # OpenAPI 분당 최대 요청 수


# ──────────────────────────────────────────────────────────────────────────
# 3. 기본 레이아웃 (두산테스나 템플릿 4개 탭)
# ──────────────────────────────────────────────────────────────────────────
A_MAIN, A_DET, Q_MAIN, Q_DET = '연간 실적', '연간 실적 세부항목', '분기별 실적', '분기별 실적 세부항목'


def _parse_period(s, role='start'):
    """'2021' → (2021, None) / '2023Q2'·'2023.2Q'·'2023-2' → (2023, 2).
    날짜도 가능: 20230101 · '2023-01-01' · '2023.01.01' · date/datetime/Timestamp
      role='start' → 그 날짜가 속한 분기부터 (1/1이면 그해 전체)
      role='end'   → 그 날짜까지 끝난 마지막 분기까지 (12/31이면 그해 전체)"""
    if hasattr(s, 'year') and hasattr(s, 'month'):            # date / datetime / Timestamp
        s = f'{s.year:04d}{s.month:02d}{s.day:02d}'
    t = re.sub(r'[\s.\-/]', '', str(s))
    if re.fullmatch(r'\d{8}', t):
        d = pd.Timestamp(t)
        if role == 'start':
            return (d.year, None) if (d.month, d.day) == (1, 1) else (d.year, (d.month - 1) // 3 + 1)
        q = sum(1 for mm, dd in ((3, 31), (6, 30), (9, 30), (12, 31)) if (d.month, d.day) >= (mm, dd))
        return (d.year, None) if q == 4 else ((d.year - 1, None) if q == 0 else (d.year, q))
    m = re.fullmatch(r'\s*(\d{4})\s*(?:[.\-_/ ]?\s*(?:Q\s*([1-4])|([1-4])\s*Q|([1-4])))?\s*', str(s), flags=re.I)
    if not m:
        raise ValueError(f"기간 형식 오류: {s!r} — 'YYYY', 'YYYYQn' 또는 날짜 YYYYMMDD (예: 2021, 2023Q2, 20230101)")
    q = m.group(2) or m.group(3) or m.group(4)
    return int(m.group(1)), (int(q) if q else None)


def _adj(*args, how=None):
    """현금흐름 조정·운전자본 항목: CF 본문(영업활동) → 주석 '현금흐름' 표 폴백.
    _adj(패턴..., cfg) — 패턴이 여럿이면 how='sum'(각 패턴 첫 매칭 합산)."""
    cfg, pats = args[-1], args[:-1]
    how = how or ('sum' if len(pats) > 1 else 'first')
    return (cf(*pats, region='OP', how=how), note(cfg.cf_note_title_kw, *pats, how=how))


def build_layout(cfg: ExcelConfig, segments=None, split=True, index_name='지수', price=True, seg_scope='biz'):
    segments = segments if segments is not None else (cfg.segments or {})
    out = [
        SheetSpec(A_MAIN, _main_blocks(cfg, 'A')),
        SheetSpec(A_DET, _detail_blocks(cfg, 'A', segments, split, seg_scope)),
        SheetSpec(Q_MAIN, _main_blocks(cfg, 'Q')),
        SheetSpec(Q_DET, _detail_blocks(cfg, 'Q', segments, split, seg_scope)),
    ]
    out.append(SheetSpec(RATIO, _ratio_blocks(cfg, price)))
    if price:
        out.append(SheetSpec('주가', _price_blocks(index_name)))
    out.append(SheetSpec('검증', _check_blocks(cfg, has_seg=bool(segments))))
    _apply_marks(out, cfg, has_seg=bool(segments))
    return out


def _apply_marks(layout, cfg, has_seg=False):
    """세부 합 ≠ 공시 합계인 기간의 칸을 주황색으로 (공시 합계가 참 — 세부 쪽 확인 대상).
    · 메인 시트 합계 행: 검증 시트의 같은 항목 '차이'가 0이 아니면
    · '기타'를 차감으로 만든 행(core): '[검증] 차감 − 내역 합'이 0이 아니면 — 기타 행·내역 행·메인 시트 대응 행 모두
    · 판관비 묶음: 주석 항목 합 ≠ 판관비 / 매출 세그먼트: 세그먼트 합이 매출액과 1% 넘게 다르면"""
    tol = f'{10000 / UNIT_MULT.get(cfg.unit, 1000):g}'
    core = cfg.detail == 'core'
    diff = lambda ref: f'ABS(N({ref}))>{tol}'
    rules = {}                                   # (시트, 키) → 조건식
    for ax, M, D in (('A', A_MAIN, A_DET), ('Q', Q_MAIN, Q_DET)):
        for key, name in (('영업이익', '영업이익'), ('당기순이익', '당기순이익'), ('유동자산', '유동자산'),
                          ('비유동자산', '비유동자산'), ('총자산', '자산총계'), ('유동부채', '유동부채'),
                          ('비유동부채', '비유동부채'), ('총부채', '부채총계'), ('총자본', '자본총계'),
                          ('영업활동현금흐름', '영업활동현금흐름'), ('투자활동현금흐름', '투자활동현금흐름'),
                          ('재무활동현금흐름', '재무활동현금흐름'), ('기말현금', '기말현금')):
            rules[(M, key)] = diff(f'{{검증!{ax}_{name}_d}}')
        if core:
            for reg, mkey, dkey in (('CA', '기타유동자산', '기타 유동자산'), ('NCA', '기타비유동자산', 'g_기타비유동자산'),
                                    ('CL', '기타유동부채', 'g_기타유동부채'), ('NCL', '기타비유동부채', 'g_기타비유동부채'),
                                    ('INV', '기타투자활동', '기타투자활동'), ('FIN', '기타재무활동', '기타재무활동')):
                rules[(M, mkey)] = diff(f'{{{D}!d_{reg}}}')
                rules[(D, dkey)] = diff(f'{{d_{reg}}}')
                rules[(D, ('내역', reg))] = diff(f'{{d_{reg}}}')
        sga = diff('{sga_주석차이}')
        subs = lambda p: tuple(f'{p}_인건비_{sb}' for sb, _ in _PAY_SUB)
        for k in _SGA_ORDER + ('sga_기타', 'sga_주석합계') + subs('sga'):
            rules[(D, k)] = sga
        for k in _COST_ORDER + ('cost_기타', 'cost_주석합계') + subs('cost'):
            rules[(D, k)] = diff('{cost_주석차이}')
        if has_seg:
            seg = 'ABS(N({매출_기타}))>0.01*ABS(N({%s!매출액}))' % M
            rules[(D, '매출_기타')] = seg
            rules[(D, ('세그먼트',))] = seg
    for sh in layout:
        for b in sh.blocks:
            D = sh.name in (A_DET, Q_DET)
            reg, in_seg = None, False
            for r in b.rows:
                if r.label is None:
                    continue
                k = r.key or r.label
                if r.header:
                    in_seg = r.label == '매출액 관련'
                    continue
                if D and isinstance(r.src, FS) and r.src.how == 'restmax':
                    continue
                if D and k.startswith('d_'):
                    reg = None
                    continue
                if D and r.label.startswith('  └') and reg:            # core 기타의 내역 행
                    r.mark = rules.get((sh.name, ('내역', reg)))
                    continue
                if (sh.name, k) in rules:
                    r.mark = rules[(sh.name, k)]
                    reg = next((x for x in ('CA', 'NCA', 'CL', 'NCL', 'INV', 'FIN') if f'd_{x}' in r.mark), None) if D else None
                elif D and in_seg and r.fmt == 'amt' and (sh.name, ('세그먼트',)) in rules:
                    r.mark = rules[(sh.name, ('세그먼트',))]


RATIO = '비율 분석'


def _ratio_blocks(cfg, price=True):
    """투자지표·주요비율 (두산테스나 템플릿 '비율 분석'). 전부 수식 — 원자료는 실적 시트·주가 시트·DART 공시.
    · 주당지표 = 금액 ÷ 유통주식수(보통주+우선주, 기말, 공시 '주식의 총수 현황'), 원 단위
    · 순이익·자본은 지배주주 귀속 우선 (비지배지분이 없는 회사는 연결 전체와 같음)
    · 분기: 손익·현금흐름 기반 비율(ROE·ROA·ROIC·EPS·PER·EV/EBITDA 등)은 최근 4분기 합(TTM), 이익률은 해당 분기"""
    mult = UNIT_MULT.get(cfg.unit, 1000)
    blocks = []
    for ax, M, title in (('A', A_MAIN, '투자지표·주요비율 (연간)'), ('Q', Q_MAIN, '투자지표·주요비율 (분기, 손익은 최근 4분기 합)')):
        Q = ax == 'Q'
        lag = 4 if Q else 1
        m = lambda k: f'{{{M}!{k}}}'
        t = (lambda k: m(k)) if not Q else (lambda k: '(' + '+'.join(f'{{{M}!{k}{s_}}}' for s_ in ('', '@-1', '@-2', '@-3')) + ')')
        tr = (lambda k: f'{{{k}}}') if not Q else (lambda k: '(' + '+'.join(f'{{{k}{s_}}}' for s_ in ('', '@-1', '@-2', '@-3')) + ')')
        div = lambda a, b: F(f'IFERROR(({a})/({b}),"")')
        yoy = lambda k: F(f'IFERROR({{{k}}}/{{{k}@-{lag}}}-1,"")')
        R = Row
        shares = (API('stockTotqySttus', r'^(합계|계|총계)$', 'distb_stock_co'),
                  API('stockTotqySttus', r'^보통주', 'distb_stock_co')) + ((PX('cap', '상장주식수'),) if price else ())
        rows = [
            R('기초 데이터', header=True),
            R('순이익(지배주주)', F(f'IF({m("지배주주순이익")}="",{m("당기순이익")},{m("지배주주순이익")})'), key='r_ni'),
            R('자본(지배주주)', F(f'IF({m("지배주주지분")}="",{m("총자본")},{m("지배주주지분")})'), key='r_eq'),
            R('총차입금', F(m('총차입금')), key='r_debt'),
            R('순현금(순차입금)', F(f'{m("현금 및 현금성자산")}+{m("단기금융상품")}-{m("총차입금")}'), key='r_netcash'),
            R('발행주식수(주, 합계)', API('stockTotqySttus', r'^(합계|계|총계)$', 'istc_totqy'), key='r_issued'),
            R('자기주식수(주, 합계)', API('stockTotqySttus', r'^(합계|계|총계)$', 'tesstk_co'), key='r_treasury'),
            R('유통주식수(주) — 주당지표 기준', shares, key='r_sh', bold=True),
            R(None),
            R('주당지표 (원)', header=True),
            R('EPS' + (' (TTM)' if Q else ''), div(f'{tr("r_ni")}*{mult:g}', '{r_sh}'), key='r_eps'),
            *([] if Q else [R('  공시 EPS (가중평균주식수 기준)', API('alotMatter', r'주당순이익', 'thstrm'), key='r_eps_d')]),
            R('BPS', div(f'{{r_eq}}*{mult:g}', '{r_sh}'), key='r_bps'),
            R('CFPS' + (' (TTM)' if Q else ''), div(f'({tr("r_ni")}+{t("감가상각비")})*{mult:g}', '{r_sh}'), key='r_cfps'),
            R('SPS' + (' (TTM)' if Q else ''), div(f'{t("매출액")}*{mult:g}', '{r_sh}'), key='r_sps'),
            *([] if Q else [R('DPS (공시, 보통주)', API('alotMatter', r'주당현금배당금', 'thstrm', knd='보통주'), key='r_dps')]),
        ]
        if price:
            rows += [
                R(None),
                R('주가배수 (배)', header=True),
                R('주가(원, 기말)', F(f'{{주가!{ax}_px}}'), key='r_px'),
                R('PER', div('{r_px}', '{r_eps}'), fmt='x'),
                R('PBR', div('{r_px}', '{r_bps}'), fmt='x'),
                R('PCFR', div('{r_px}', '{r_cfps}'), fmt='x'),
                R('PSR', div('{r_px}', '{r_sps}'), fmt='x'),
                *([] if Q else [R('배당수익률(DY)', div('{r_dps}', '{r_px}'), fmt='pct')]),
                R('EV/EBITDA', div(f'{{주가!{ax}_ev}}', t('EBITDA')), fmt='x'),
            ]
        rows += [
            R(None),
            R('수익성 (%)', header=True),
            R('매출총이익률', div(m('매출총이익'), m('매출액')), fmt='pct'),
            R('영업이익률', div(m('영업이익'), m('매출액')), fmt='pct'),
            R('EBITDA 마진', div(m('EBITDA'), m('매출액')), fmt='pct'),
            R('순이익률', div(m('당기순이익'), m('매출액')), fmt='pct'),
            R('ROE' + (' (TTM)' if Q else ''), div(tr('r_ni'), '{r_eq}'), fmt='pct'),
            R('ROA' + (' (TTM)' if Q else ''), div(t('당기순이익'), m('총자산')), fmt='pct'),
            R('유효세율' + (' (TTM)' if Q else ''), div(t('법인세'), t('세전이익')), key='r_tax', fmt='pct'),
            R('ROIC' + (' (TTM)' if Q else ''),
              F(f'IFERROR({t("영업이익")}*(1-IF(ISNUMBER({{r_tax}}),MAX(0,MIN({{r_tax}},0.5)),0))/({m("총자본")}-{{r_netcash}}),"")'),
              fmt='pct'),
            R(None),
            R('성장성 (YoY, %)', header=True),
            R('매출 YoY', yoy(f'{M}!매출액'), fmt='pct'),
            R('영업이익 YoY', yoy(f'{M}!영업이익'), fmt='pct'),
            R('EBITDA YoY', yoy(f'{M}!EBITDA'), fmt='pct'),
            R('순이익(지배) YoY', yoy('r_ni'), fmt='pct'),
            R('EPS YoY', yoy('r_eps'), fmt='pct'),
            R(None),
            R('재무건전성', header=True),
            R('부채비율', div(m('총부채'), m('총자본')), fmt='pct'),
            R('유동비율', div(m('유동자산'), m('유동부채')), fmt='pct'),
            R('이자보상배율(영업이익/금융비용)', div(m('영업이익'), m('금융비용')), fmt='x'),
            R('순현금(순차입금)/EBITDA' + (' (TTM)' if Q else ''), div('{r_netcash}', t('EBITDA')), fmt='x'),
            R(None),
            R('자산·자본 구조 (%)', header=True),
            R('투자자산/총자산', div(m('투자자산'), m('총자산')), fmt='pct'),
            R('순현금/총자산', div('{r_netcash}', m('총자산')), fmt='pct'),
            R('차입금 비중', div('{r_debt}', f'{{r_debt}}+{m("총자본")}'), fmt='pct'),
            R('자기자본 비중', div(m('총자본'), f'{{r_debt}}+{m("총자본")}'), fmt='pct'),
            R(None),
            R('현금흐름 (%)', header=True),
            R('FCF 마진', div(m('FCF'), m('매출액')), fmt='pct'),
            R('CCR(영업CF/순이익)', div(m('영업활동현금흐름'), m('당기순이익')), fmt='x'),
            R('CAPEX/매출', div(f'-{m("CAPEX")}', m('매출액')), fmt='pct'),
            *([] if Q else [R('배당성향(배당총액/지배순이익)', div(m('배당'), '{r_ni}'), fmt='pct')]),
        ]
        # 한 시트에 연간·분기 블록이 같이 있으므로 참조 키에 축 접두어 (A_r_ni / Q_r_ni)
        for r in rows:
            if r.key and r.key.startswith('r_'):
                r.key = f'{ax}_{r.key}'
            if isinstance(r.src, F):
                r.src = F(re.sub(r'\{r_', '{' + ax + '_r_', r.src.expr), r.src.first)
        blocks.append(Block(title, rows, ax, est=False))
    return blocks


def _price_blocks(index_name):
    """KRX 시세(기간 말) + DART 재무 연계 밸류에이션. 분기 PER·EV/EBITDA·ROE는 최근 4분기 합(TTM)."""
    blocks = []
    for ax, main, title in (('A', A_MAIN, '주가·밸류에이션 (연말 기준)'), ('Q', Q_MAIN, '주가·밸류에이션 (분기말 기준)')):
        ttm = lambda k: (f'{{{main}!{k}}}' if ax == 'A' else
                         '(' + '+'.join(f'{{{main}!{k}{m}}}' for m in ('', '@-1', '@-2', '@-3')) + ')')
        t = '' if ax == 'A' else ', TTM'
        rows = [
            Row('수정종가(원)', PX('ohlcv', '종가'), key=f'{ax}_px', fmt='amt'),
            Row('상장주식수(주)', PX('cap', '상장주식수'), key=f'{ax}_sh'),
            Row('시가총액', PX('cap', '시가총액', money=True), key=f'{ax}_mc', bold=True),
            Row(f'{index_name} 지수', PX('index', '종가'), fmt='num'),
            Row(None),
            Row(f'PER(배{t})', F(f'{{{ax}_mc}}/{ttm("당기순이익")}'), fmt='x'),
            Row('PBR(배)', F(f'{{{ax}_mc}}/{{{main}!총자본}}'), fmt='x'),
            Row('EV', F(f'{{{ax}_mc}}+{{{main}!총차입금}}-{{{main}!현금 및 현금성자산}}-{{{main}!단기금융상품}}'), key=f'{ax}_ev'),
            Row(f'EV/EBITDA(배{t})', F(f'{{{ax}_ev}}/{ttm("EBITDA")}'), fmt='x'),
            Row(f'ROE{t.replace(", ", " ")}', F(f'{ttm("당기순이익")}/{{{main}!총자본}}'), fmt='pct'),
            Row(None),
            Row('KRX PER(배)', PX('fund', 'PER'), fmt='x'),
            Row('KRX PBR(배)', PX('fund', 'PBR'), fmt='x'),
            Row('KRX EPS(원)', PX('fund', 'EPS')),
            Row('KRX BPS(원)', PX('fund', 'BPS')),
            Row('KRX DPS(원)', PX('fund', 'DPS')),
            Row('KRX 배당수익률(%)', PX('fund', 'DIV'), fmt='x'),
        ]
        blocks.append(Block(title + ' — 시가총액·EV 단위는 시트 단위', rows, ax, est=False))
    return blocks


def _main_blocks(cfg, ax):
    Q = ax == 'Q'
    DET = Q_DET if Q else A_DET
    d = lambda k: f'{{{DET}!{k}}}'                       # 세부항목 시트 참조
    R = Row

    def share(key):    # 분기: 연간 대비 비중 / 연간: 없음
        return [R('1년 내 비중', F(f'{{{key}}}/{{{A_MAIN}!{key}@year}}'), key=f'{key}_비중', fmt='pct')] if Q else []

    # ── 손익계산서 ──
    is_rows = [
        R('매출액', is_(r'^매출액$', r'^수익\(매출액\)$', r'^영업수익$', r'^매출$', r'^수익$', r'^매출액\(영업수익\)$', ids=('ifrs-full_Revenue',)), bold=True),
        *share('매출액'),
        R('매출원가', is_(r'^매출원가$', r'^영업비용$', ids=('ifrs-full_CostOfSales',))),
        *(share('매출원가') or [R('매출대비%', F('{매출원가}/{매출액}'), key='매출원가율', fmt='pct')]),
        R('매출총이익', F('{매출액}-{매출원가}')),
        R('판관비', is_(r'^판매비와관리비$', r'^판매비및관리비$', r'^판매관리비$', r'^판매및일반관리비$', r'^판매비와일반관리비$',
                        r'^판매비$', r'^관리비$', r'^일반관리비$', r'^(경상)?(연구)?개발비$', how='sum',
                        ids=('dart_TotalSellingGeneralAdministrativeExpenses',))),   # 나눠 공시하면 구성 합산 (합계가 있으면 하위는 자동 제외)
        *(share('판관비') or [R('매출대비%', F('{판관비}/{매출액}'), key='판관비율', fmt='pct')]),
        R('감가상각비', F(f"{d('유형자산상각비')}+{d('무형자산상각비')}")),
        *share('감가상각비'),
        # 영업이익에 포함되는 기타영업수익/비용 (LG화학·삼성SDI 등) — 없으면 빈칸(=0)
        R('기타영업손익', is_(r'^기타영업(수익|이익)$', how='sum', neg=(r'^기타영업(비용|손실)$',), solo=True)),
        R('영업이익', F('{매출총이익}-{판관비}+{기타영업손익}'), bold=True),
        R('EBITDA', F('{영업이익}+{감가상각비}')),
        R('금융수익', is_(r'^금융수익$', r'^금융(손익|이익)$', r'^순금융(수익|손익)', ids=('ifrs-full_FinanceIncome',))), *share('금융수익'),
        R('금융비용', is_(r'^금융(비용|원가)$', ids=('ifrs-full_FinanceCosts',))), *share('금융비용'),
        R('기타수익', is_(r'^기타(영업외)?(수익|이익)$', r'^영업외(수익|이익)$', r'^(기타)?영업외손익$', r'^기타손익$',
                        ids=('dart_OtherGains', 'ifrs-full_OtherIncome'))),
        *share('기타수익'),
        R('기타비용', is_(r'^기타(영업외)?(비용|손실)$', r'^영업외(비용|손실)$',
                        ids=('dart_OtherLosses', 'ifrs-full_OtherExpenseByFunction'))), *share('기타비용'),
        # 지분법이익/지분법손실을 따로 공시하면 이익 − 손실
        R('지분법손익', is_(r'지분법.*(손익|이익)', r'관계기업.*(손익|이익)', how='sum', exclude=r'주당|포괄|자본변동|처분|^매출|영업수익', solo=True,
                            neg=(r'지분법.*손실$', r'관계기업.*손실$'), ids=(
            'ifrs-full_ShareOfProfitLossOfAssociatesAndJointVenturesAccountedForUsingEquityMethod',))), *share('지분법손익'),
        # 공시 세전이익 − 위 항목 (영업외 계정을 위 행들로 못 잡은 몫; 0이 정상)
        R('[차액] 공시 세전이익 − 위 항목', F('{세전이익}-({영업이익}+{금융수익}-{금융비용}+{기타수익}-{기타비용}+{지분법손익})'),
          key='영업외미분류'),
        R('세전이익', is_(r'법인세(비용)?차감전', ids=('ifrs-full_ProfitLossBeforeTax',))),
        R('법인세', is_(r'^법인세비용(\(수익\))?$', r'^법인세(수익)?비용$', r'^법인세(비용)?(\(수익\))?$',
                        ids=('ifrs-full_IncomeTaxExpenseContinuingOperations',))), *share('법인세'),
        R('중단영업손익', is_(r'중단영업(이익|손익|손실)', exclude=r'주당',
                              ids=('ifrs-full_ProfitLossFromDiscontinuedOperations',))),   # 세후, 없으면 빈칸(=0)
        R('당기순이익', F('{세전이익}-{법인세}+{중단영업손익}'), bold=True),
        R('  지배주주순이익', is_(r'^지배기업(의)?(소유주|소유지분|주주)', r'^지배주주', r'^지배기업지분', exclude=r'포괄',
                               ids=('ifrs-full_ProfitLossAttributableToOwnersOfParent',)), key='지배주주순이익'),
        R('배당', None if Q else (API('alotMatter', r'현금배당금총액', 'thstrm', mult=1e6, money=True),
                                 anydoc(r'배당', r'현금배당금\s*총액', annual_only=True))),
    ]

    # ── 재무상태표 ──
    bs_rows = [
        R('유동자산', F('{현금 및 현금성자산}+{단기금융상품}+{매출채권}+{재고자산}+{기타유동자산}'), bold=True),
        R('현금 및 현금성자산', bs(r'^현금및현금성자산$', ids=('ifrs-full_CashAndCashEquivalents',))),
        R('단기금융상품', bs(r'^단기금융상품$', r'^단기금융자산$', r'^단기예금', r'^단기상각후원가', r'^(단기|유동)?당기손익.*(공정가치|인식)',
                            r'^단기투자(자산|증권)', r'^(단기)?금융(기관)?예치금', r'^단기금융예치금', r'^(유동)?상각후원가측정금융자산',
                            r'^(유동)?공정가치측정금융자산$', r'상각후원가(로)?측정하?는?(유동)?금융자산', region='CA', how='sum',
                            ids=('dart_ShortTermDepositsNotClassifiedAsCashEquivalents',
                                 'ifrs-full_ShorttermDepositsNotClassifiedAsCashEquivalents'))),
        R('매출채권', bs(r'^매출채권', r'^(유동)?매출채권및기타(유동)?채권', region='CA', alt=(r'^(공사|분양)미수금',),
                         ids=('ifrs-full_CurrentTradeReceivables', 'dart_ShortTermTradeReceivable'))),
        *([] if Q else [R('매출대비%', F('{매출채권}/{매출액}'), key='매출채권율', fmt='pct')]),
        R('재고자산', bs(r'^재고자산(합계)?$', alt=(r'^(상품|제품|원재료|부재료|재공품|반제품|저장품|미착품|미완성공사|용지|완성주택)$',),
                         how='sum', region='CA', ids=('ifrs-full_Inventories',))),
        *([] if Q else [R('매출원가대비%', F('{재고자산}/{매출원가}'), key='재고율', fmt='pct')]),
        R('기타유동자산', F(d('기타 유동자산'))),
        R(None),
        R('비유동자산', F('{투자자산}+{유형자산}+{무형자산}+{기타비유동자산}'), bold=True),
        R('투자자산', F(d('투자자산'))),
        R('유형자산', bs(r'^유형자산$', r'^사용권자산$', r'^운용리스자산$', how='sum', region='NCA',
                         alt=(r'^(토지|건물|구축물|기계장치|차량운반구|비품|집기비품|공구(와|와기구|기구)|공기구비품|건설중인자산|'
                              r'시설장치|건설장비|선박|항공기|기타유형자산|금형|임차개량자산)$', r'^(감가상각|손상차손)누계액$',
                              r'^(정부|국고)보조금$'),
                         ids=('ifrs-full_PropertyPlantAndEquipment', 'ifrs-full_RightofuseAssets'))),
        R('무형자산', bs(r'^무형자산$', r'^영업권$', r'^무형자산및영업권$', r'^영업권및(기타)?무형자산$', how='sum', region='NCA',
                         ids=('ifrs-full_IntangibleAssetsOtherThanGoodwill', 'ifrs-full_Goodwill'))),
        R('기타비유동자산', F(d('g_기타비유동자산'))),
        R('총자산', F('{유동자산}+{비유동자산}'), bold=True),
        R(None),
        R('유동부채', F('{매입채무}+{단기차입금}+{유동성장기부채}+{미지급법인세}+{기타유동부채}'), bold=True),
        R('매입채무', bs(r'^매입채무$', r'^매입채무및기타(유동)?채무$', r'^(유동|단기)?매입채무', region='CL')),
        *([] if Q else [R('매출원가대비%', F('{매입채무}/{매출원가}'), key='매입채무율', fmt='pct')]),
        R('단기차입금', F(d('g_단기차입금'))),
        R('유동성장기부채', bs(r'^유동성장기', r'^유동성사채및장기차입금', r'유동성대체부분(합계)?$|의유동성(대체)?(부분)?$',
                              r'^유동성(금융기관)?차입금', r'^유동장기부채', r'^(유동성)?사채및장기차입금', how='sum', region='CL')),
        R('미지급법인세', bs(r'^당기법인세부채$', r'^미지급법인세$', ids=('ifrs-full_CurrentTaxLiabilities',))),
        R('기타유동부채', F(d('g_기타유동부채'))),
        *([] if Q else [R('매출대비%', F('{기타유동부채}/{매출액}'), key='기타유동부채율', fmt='pct')]),
        R(None),
        R('비유동부채', F('{장기차입금}+{기타비유동부채}'), bold=True),
        R('장기차입금', F(d('g_장기차입금'))),
        R('기타비유동부채', F(d('g_기타비유동부채'))),
        R('총부채', F('{유동부채}+{비유동부채}'), bold=True),
        R('총차입금', F('{단기차입금}+{유동성장기부채}+{장기차입금}')),
        R(None),
        R('자본금', bs(r'^자본금$', alt=(r'^(보통주|우선주)자본금$',), how='sum', region='EQ', ids=('ifrs-full_IssuedCapital',))),
        R('자본잉여금', bs(r'^(연결)?자본잉여금$', r'^주식발행초과금$', how='sum', region='EQ', ids=('ifrs-full_SharePremium',))),
        R('이익잉여금', bs(r'^(미처분)?이익잉여금', r'^결손금', r'^미처리결손금', r'^(법정|임의)?적립금$', how='sum', region='EQ',
                           ids=('ifrs-full_RetainedEarnings',))),
        R('기타포괄손익누계액', bs(r'기타포괄손익누계', ids=('ifrs-full_AccumulatedOtherComprehensiveIncome',))),
        R('기타자본', bs(r'^기타자본', r'^자본조정$', r'기타자본구성요소', r'^기타불입자본', r'^자기주식', r'^신종자본증권',
                         r'^주식선택권', r'^주식기준보상',
                         r'^기타자본잉여금', how='sum', region='EQ')),
        R('비지배주주지분', bs(r'^비지배지분$', r'^비지배주주지분$', ids=('ifrs-full_NoncontrollingInterests',))),
        R('  지배주주지분', bs(r'^지배기업(의)?(소유주|소유지분|주주)', r'^지배주주지분', ids=('ifrs-full_EquityAttributableToOwnersOfParent',)),
          key='지배주주지분'),
        R('자본 미매핑 계정 합', rest(('BS',), 'EQ', ax), key='r_EQ'),
        R('총자본', F('{자본금}+{자본잉여금}+{이익잉여금}+{기타포괄손익누계액}+{기타자본}+{비지배주주지분}+{r_EQ}'), bold=True),
        R('부채+자본', F('{총부채}+{총자본}'), bold=True),
    ]

    # ── 현금흐름표 ──
    ocf_total = cf(r'^영업활동(으로인한)?현금흐름', r'^영업활동', ids=('ifrs-full_CashFlowsFromUsedInOperatingActivities',))
    icf_total = cf(r'^투자활동(으로인한)?현금흐름', r'^투자활동', ids=('ifrs-full_CashFlowsFromUsedInInvestingActivities',))
    fcf_total = cf(r'^재무활동(으로인한)?현금흐름', r'^재무활동', ids=('ifrs-full_CashFlowsFromUsedInFinancingActivities',))
    capex_ppe = cf(r'^유형자산(및투자부동산)?의?(취득|증가)',
                   r'^(토지|건물|구축물|기계장치|차량운반구|비품|공구와기구|공기구비품|건설중인자산|시설장치|금형)의?(취득|증가)',
                   how='sum', region='INV')
    capex_int = cf(r'^무형자산의?(취득|증가)', r'^(기타무형자산|개발비|산업재산권|소프트웨어|회원권|라이선스|특허권|상표권)의?(취득|증가)',
                   how='sum', region='INV')
    begin_cash = cf(r'^기초(의)?현금', r'기초현금', balance=True, ids=('dart_CashAndCashEquivalentsAtBeginningOfPeriodCf',))

    if not Q:
        ocf = F('{CF_당기순이익}+{비현금조정}+{운전자본변동}+{이자지급}+{이자수취}+{배당금수취}+{법인세납부}')
        icf = F('{유형자산 취득}+{유형자산 처분}+{무형자산 취득}+{무형자산 처분}+{기타투자활동}')
        fin = F('{단기차입부채 차입}+{단기차입부채 상환}+{장기차입부채 차입}+{유동성장기차입부채 상환}'
                '+{장기차입부채 상환}+{리스료 납부}+{배당금 지급}+{기타재무활동}')
    else:   # 분기 템플릿은 하위 행이 일부 빠져 있어 합계는 공시값을 사용
        ocf, icf, fin = ocf_total, icf_total, fcf_total

    cf_rows = [
        R('영업활동현금흐름', ocf, bold=True),
        R('당기순이익', F('{당기순이익}'), key='CF_당기순이익'),
        R('비현금조정', F('{CF_감가상각비}+{퇴직급여}+{이자비용}+{이자수익}+{배당금수익}+{CF_지분법손익}'
                          '+{법인세비용(수익)}+{기타 비현금 조정}')),
        R('감가상각비', F(f"{d('유형자산상각비')}+{d('무형자산상각비')}"), key='CF_감가상각비'),
        R('퇴직급여', _adj(r'^퇴직급여(비용)?$|^확정급여', cfg)),
        R('이자비용', _adj(r'^이자비용$', cfg)),
        R('이자수익', _adj(r'^이자수익$', cfg)),
        R('배당금수익', _adj(r'^배당금수익$', cfg)),
        R('지분법손익', F('-{지분법손익}'), key='CF_지분법손익'),
        R('법인세비용 조정' if Q else '법인세비용(수익)', F('{법인세}'), key='법인세비용(수익)'),
        R('기타비현금조정' if Q else '기타 비현금 조정', F(d('기타 비현금 조정')), key='기타 비현금 조정'),
        R('운전자본변동', F('{매채권 감소(증가)}+{재고 감소(증가)}+{매채무 증가(감소)}+{기타 유동자산 감소(증가)}'
                            '+{기타 유동부채 증가(감소)}' + ('' if Q else '+{기타 운전자본 변동}'))),
        R('매채권 변동' if Q else '매채권 감소(증가)', WC('매채권 감소(증가)'), key='매채권 감소(증가)'),
        R('재고 변동' if Q else '재고 감소(증가)', WC('재고 감소(증가)'), key='재고 감소(증가)'),
        R('매채무 변동' if Q else '매채무 증가(감소)', WC('매채무 증가(감소)'), key='매채무 증가(감소)'),
        R('기타유동자산 변동' if Q else '기타 유동자산 감소(증가)', F(d('기타 유동자산 감소(증가)')), key='기타 유동자산 감소(증가)'),
        R('기타유동부채 변동' if Q else '기타 유동부채 증가(감소)', F(d('기타 유동부채 증가(감소)')), key='기타 유동부채 증가(감소)'),
        *([] if Q else [R('기타 운전자본 변동', F(d('기타운전자본')))]),
        R('이자지급', cf(r'이자.*(지급|납부)', region='OP')),
        R('이자수취', cf(r'이자.*(수취|수령|수입)', region='OP')),
        R('배당금수취', cf(r'배당금.*(수취|수령|수입)', region='OP')),
        R('법인세납부', cf(r'법인세.*(납부|지급|환급|부담)', region='OP')),
        R(None),
        R('투자활동현금흐름', icf, bold=True),
        R('유형자산 취득', capex_ppe),
        R('유형자산 처분', cf(r'^유형자산의?처분', r'^(토지|건물|구축물|기계장치|차량운반구|비품|공구와기구|공기구비품|금형)의?처분',
                                  how='sum', region='INV')),
        R('무형자산 취득', capex_int),
        R('무형자산 처분', cf(r'^무형자산의?처분', region='INV')),
        R('기타투자활동', F(d('기타투자활동'))),
        R(None),
        R('재무활동현금흐름', fin, bold=True),
        R('단기차입부채 차입', cf(r'^단기차입금의?(증가|차입)', r'^단기차입부채의?(증가|차입)', r'^단기차입금의?(순(증가|감소|증감)|증감)',
                                  r'^(유동|단기)(금융기관)?차입금의?(증가|차입)', r'^차입금의?순(증가|감소|증감)', r'^단기금융부채의?(증가|차입)',
                                  r'공급자금융약정.*(의차입|증가)$', r'^단기사채의?(차입|발행|증가)', how='sum', region='FIN')),
        *([] if Q else [R('단기차입부채 상환', cf(r'^단기차입금의?(감소|상환)', r'^단기차입부채의?(감소|상환)',
                                  r'^(유동|단기)(금융기관)?차입금의?(상환|감소)', r'^단기금융부채의?(감소|상환)',
                                  r'공급자금융약정.*(상환|감소)', how='sum', region='FIN'))]),
        R('장기차입부채 차입', cf(r'^장기차입(금|부채)의?(증가|차입)', r'^(장기)?사채의?(발행|증가)', r'^(전환|교환|신주인수권부)사채의?(발행|증가)',
                                  r'^(상환전환|전환상환)우선주(부채)?의?(발행|증가)',
                                  r'^(장기)?차입금(등|및사채)?의?(증가|차입)', r'^비유동(금융기관)?차입금의?(증가|차입)',
                                  r'^사채및(장기)?차입금의?(차입|증가|발행)', r'^장기차입금및사채의?(차입|증가|발행)',
                                  r'^상환전환우선주(부채)?의?발행', r'^(유동성)?회사채의?(발행|증가)', r'^전환사채의?(재매각|발행)', how='sum', region='FIN')),
        *([R('단기차입부채 상환', cf(r'^단기차입금의?(감소|상환)', r'^단기차입부채의?(감소|상환)',
                                  r'^(유동|단기)(금융기관)?차입금의?(상환|감소)', r'^단기금융부채의?(감소|상환)',
                                  r'공급자금융약정.*(상환|감소)', how='sum', region='FIN'))] if Q else
          [R('유동성장기차입부채 상환', cf(r'^유동성?장기(차입금|차입부채|부채)', r'^유동성장기차입금및사채', r'^유동성사채',
                                        how='sum', region='FIN', exclude=r'증가|발행|의차입$'))]),
        R('장기차입부채 상환', cf(r'^장기차입(금|부채)의?(조기)?(상환|감소)', r'^사채의?(조기)?상환', r'^사채및(장기)?차입금의?(상환|감소)',
                                  r'^(장기)?차입금(등|및사채)?의?(상환|감소)', r'^장기차입금및사채의?상환', r'^비유동(금융기관)?차입금의?상환',
                                  *([r'^유동성?장기(차입금|차입부채|부채)의?(상환|감소)'] if Q else []), r'^(유동성)?회사채의?(상환|감소)', r'회생채무의?(상환|변제)',
                                  *((r'^(전환|교환|신주인수권부)사채의?(조기)?(상환|감소|상환청구)',) if cfg.detail == 'core' else ()),
                                  how='sum', region='FIN')),
        R('리스료 납부', cf(r'리스부채.*(상환|감소|지급)', r'리스료', region='FIN')),
        R('단기리스료'),
        R('장기리스료'),
        R('배당금 지급', cf(r'^(현금)?배당금(의)?지급', r'에게지급(한|된)배당금$', r'^배당금지급액?$', how='sum', region='FIN')),
        R('기타재무활동', F(d('기타재무활동'))),
        R(None),
        R('CAPEX' if Q else 'Gross CAPEX', F('{유형자산 취득}+{무형자산 취득}'), key='CAPEX'),
        R('FCF', F('{영업활동현금흐름}+{CAPEX}'), bold=True),
        R(None),
        R('기초현금', F('{기말현금@-1}', first=begin_cash)),
        R('영업활동CF', F('{영업활동현금흐름}')),
        R('투자활동CF', F('{투자활동현금흐름}')),
        R('재무활동CF', F('{재무활동현금흐름}')),
        # 공시된 환율변동효과 (역산하지 않음 — 기말현금이 공시와 다르면 검증 시트에 차이로 표시)
        # 현금 증감 조정 구간(END)의 기초·기말·순증감 외 공시 항목 전부 (환율변동효과, 초인플레이션 회계, 매각예정 분류 등)
        R('환율변동 및 기타 효과', cf(r'.', how='sum', region='END',
                                     exclude=r'^기초|^(당|분|반)?기말|^현금및현금성자산의?(순)?(증가|감소|증감)$|^현금의?(순)?(증가|감소|증감)'
                                             r'|증가\(감소\)$|^환율변동효과적용후')),
        R('기말현금', F('{기초현금}+{영업활동CF}+{투자활동CF}+{재무활동CF}+{환율변동 및 기타 효과}'), bold=True),
    ]
    # 세부 합 ≠ 공시값이면 셀 바탕 주황: 검증 시트 '차이'(시트 합 − 공시) / 기타 내역 정합(차감 − 내역 합)
    tol = f'{10000 / UNIT_MULT.get(cfg.unit, 1000):g}'
    chk = {'영업이익': '영업이익', '당기순이익': '당기순이익', '유동자산': '유동자산', '비유동자산': '비유동자산',
           '총자산': '자산총계', '유동부채': '유동부채', '비유동부채': '비유동부채', '총부채': '부채총계', '총자본': '자본총계',
           '영업활동현금흐름': '영업활동현금흐름', '투자활동현금흐름': '투자활동현금흐름', '재무활동현금흐름': '재무활동현금흐름',
           '기말현금': '기말현금'}
    det = {'기타유동자산': 'CA', '기타비유동자산': 'NCA', '기타유동부채': 'CL', '기타비유동부채': 'NCL',
           '기타투자활동': 'INV', '기타재무활동': 'FIN'}
    for r in is_rows + bs_rows + cf_rows:
        k = r.key or r.label
        if k in chk:
            r.warn = (f'ABS(N({{검증!{ax}_{chk[k]}_d}}))>{tol}',)
        elif k in det and cfg.detail == 'core':
            r.warn = (f'ABS(N({{{DET}!d_{det[k]}}}))>{tol}',)
    return [Block('손익계산서', is_rows, ax, mirror=not Q),
            Block('재무상태표', bs_rows, ax, mirror=not Q),
            Block('현금흐름표', cf_rows, ax, mirror=not Q)]


def _detail_blocks(cfg, ax, segments, split, seg_scope='biz'):
    Q = ax == 'Q'
    MAIN = Q_MAIN if Q else A_MAIN
    m = lambda k: f'{{{MAIN}!{k}}}'
    lag = 4 if Q else 1
    R = Row

    def growth(key, base=None):
        """MoM%(분기만) + YoY% + 비중/매출대비% 행 묶음."""
        out = []
        if Q:
            out.append(R('MoM%', F(f'({{{key}}}-{{{key}@-1}})/{{{key}@-1}}'), key=f'{key}_mom', fmt='pct'))
        out.append(R('YoY%', F(f'({{{key}}}-{{{key}@-{lag}}})/{{{key}@-{lag}}}'), key=f'{key}_yoy', fmt='pct'))
        if base:
            out.append(R(base[0], F(f'{{{key}}}/{base[1]}'), key=f'{key}_share', fmt='pct'))
        return out

    # ── 왼쪽: 매출 세그먼트 / 비용 구성 ──
    left = [R('매출액 관련', header=True)]
    seg_keys = []
    for name, kws in segments.items():
        if seg_scope == 'sales':
            # '가. 매출실적' 표의 품목 행 (_sales_struct가 '품목|D'·'품목|E'·'품목|' 라벨로 정리해 둠)
            key = re.escape(kws[0])
            sales = lambda tag: Doc('sales', cfg.sales_title_kw, (rf'^{key}\|{tag}$',), how='sum')
            if not split:
                k = f'{name}_매출'
                seg_keys.append(k)
                left += [R(name, F(f'{{{k}}}'), bold=True),
                         R('판매', sales(''), key=k),
                         *growth(k, ('매출비중', '{매출합계}'))]
                continue
            dom, exp = f'{name}_내수', f'{name}_수출'
            seg_keys += [dom, exp]
            left += [R(name, F(f'{{{dom}}}+{{{exp}}}'), bold=True),
                     R('내수', sales('D'), key=dom), *growth(dom, ('매출비중', '{매출합계}')),
                     R('수출', sales('E'), key=exp), *growth(exp, ('매출비중', '{매출합계}'))]
            continue
        kw = '|'.join(kws)
        if not split:                      # 품목별 합계만 공시하는 회사
            k = f'{name}_매출'
            seg_keys.append(k)
            left += [R(name, biz(cfg.sales_title_kw, f'({kw})', exclude=r'합계|소계|총계'), key=k, bold=True),
                     *growth(k, ('매출비중', '{매출합계}'))]
            continue
        dom, exp = f'{name}_내수', f'{name}_수출'
        seg_keys += [dom, exp]
        left += [R(name, F(f'{{{dom}}}+{{{exp}}}'), bold=True),
                 R('내수', biz(cfg.sales_title_kw, all_kw(f'({kw})', f'({cfg.domestic_kw})'), exclude=r'합계|소계|총계'), key=dom),
                 *growth(dom, ('매출비중', '{매출합계}')),
                 R('수출', biz(cfg.sales_title_kw, all_kw(f'({kw})', f'({cfg.export_kw})'), exclude=r'합계|소계|총계'), key=exp),
                 *growth(exp, ('매출비중', '{매출합계}'))]
    seg_sum = '+'.join(f'{{{k}}}' for k in seg_keys) or '0'
    left += [
        R('[차액] 매출액 − 세그먼트 합', F(f"{m('매출액')}-({seg_sum})"), key='매출_기타'),
        R('합계', F(f'{seg_sum}+{{매출_기타}}'), key='매출합계', bold=True),
        *growth('매출합계'),
        R(None),
        *_cost_rows(cfg, m, lag),
        R(None),
        *_sga_rows(cfg, m, lag),
    ]

    # ── 오른쪽 위: 재무상태표 세부 ──
    note_fa = r'기타\s*금융자산|기타\s*채권|매출채권|금융상품'
    cur = r'(?<!비)유동'          # 유동/비유동 열이 나뉜 주석 표에서 유동 열 선택
    bsd = [
        R('유동자산 관련', header=True),
        R('기타 유동자산', F('{기타유동금융자산}+{기타유동자산}+{매각예정 또는 소유주에 대한 분배예정으로 분류된 비유동자산이나 처분자산집단}'
                            '+{r_CA}'), bold=True),
        R('기타유동금융자산', bs(r'^기타(유동)?금융자산$', r'^기타(유동)?채권$', r'^(단기)?미수금$', r'^미수수익$', r'^단기대여금',
                                 r'^(단기)?(임차)?보증금$', r'파생', r'^기타의?(유동)?(수취채권|금융자산)', r'리스채권', r'금융업채권',
                                 r'^(유동|단기)금융자산$', r'확정계약자산', r'보증금$', r'^기타투자자산', r'^(단기|유동)기타(금융자산|채권)', region='CA', how='sum',
                                 ids=('ifrs-full_OtherCurrentFinancialAssets',))),
        R('미수금', (bs(r'^미수금$', region='CA'), note(note_fa, r'^미수금', stock=True, col_kw=cur))),
        R('미수수익', (bs(r'^미수수익$', region='CA'), note(note_fa, r'^미수수익', stock=True, col_kw=cur))),
        R('단기보증금', (bs(r'^(단기)?(임차)?보증금$', region='CA'), note(note_fa, r'보증금', stock=True, col_kw=cur))),
        R('기타유동자산', bs(r'^기타의?(유동)?(비금융)?자산$', r'^선급금$', r'^선급비용$', r'^당기법인세자산$', r'회수권$',
                             r'^(유동)?계약자산', r'미청구공사', r'^선급법인세', region='CA', how='sum',
                             ids=('ifrs-full_OtherCurrentNonfinancialAssets',))),
        R('매각예정 또는 소유주에 대한 분배예정으로 분류된 비유동자산이나 처분자산집단', bs(r'매각예정', how='sum', region='CA')),
        R('유동자산 미매핑 계정 합', rest(('BS',), 'CA', ax), key='r_CA'),
        R(None),
        R('비유동자산 관련', header=True),
        R('투자자산', F('{기타채권}+{장기금융상품}+{당기익 공정가측정금융자산}+{기포손 공정가측정금융자산}+{관계기업투자}+{투자부동산}'), bold=True),
        R('기타채권', bs(r'^(장기)?기타채권$', r'^장기미수(금|채권)', r'^장기성', r'^(장기|비유동)?매출채권', r'^장기대여금', r'^(장기|비유동)?기타수취채권',
                         r'^장기성', r'^(비유동|장기)기타채권', r'^기타비유동채권', how='sum', region='NCA')),
        R('장기금융상품', bs(r'^장기금융상품$', r'^장기금융자산$', r'^장기예금', r'^장기투자(자산|증권)', r'^(비유동)?상각후원가측정금융자산',
                             r'^(장기)?금융(기관)?예치금', r'^장기금융예치금', r'^매도가능', r'^만기보유', r'^기타투자자산', how='sum', region='NCA')),
        R('당기익 공정가측정금융자산', bs(r'당기손익.*(공정가치|인식)', r'^공정가치(측정)?금융자산$', region='NCA')),
        R('기포손 공정가측정금융자산', bs(r'기타포괄손익.*공정가치', region='NCA')),
        R('관계기업투자', bs(r'관계기업|공동기업|지분법', region='NCA',
                             ids=('ifrs-full_InvestmentsInAssociatesAccountedForUsingEquityMethod',))),
        R('투자부동산', bs(r'^투자부동산$', ids=('ifrs-full_InvestmentProperty',))),
        R('기타비유동자산', F('{기타비유동금융자산}+{기타비유동자산}+{이연법인세자산}+{r_NCA}'), key='g_기타비유동자산', bold=True),
        R('기타비유동금융자산', bs(r'^기타(비유동)?금융자산$', r'^(장기)?(임차)?보증금$', r'파생', r'리스채권', r'금융업채권',
                                   r'^기타의?비유동금융자산', r'^비유동금융자산$', r'확정계약자산', r'^(장기|비유동)기타금융자산', how='sum', region='NCA',
                                   ids=('ifrs-full_OtherNoncurrentFinancialAssets',))),
        R('기타비유동자산', bs(r'^기타의?(비유동)?(비금융)?자산$', r'^(장기|비유동)선급', r'^(순)?확정급여자산$', r'종업원급여자산',
                               r'^(장기|비유동)?계약자산', r'매각예정', how='sum', region='NCA',
                               ids=('ifrs-full_OtherNoncurrentNonfinancialAssets',))),
        R('이연법인세자산', bs(r'^이연법인세자산$', ids=('ifrs-full_DeferredTaxAssets',))),
        R('비유동자산 미매핑 계정 합', rest(('BS',), 'NCA', ax), key='r_NCA'),
        R(None),
        R('유동부채 관련', header=True),
        R('단기차입금', F('{유동성사채}+{단기차입부채}+{당기손공정가금융부채}'), key='g_단기차입금', bold=True),
        R('유동성사채', bs(r'^유동성(전환|교환|신주인수권부)?사채$', r'^단기사채$', r'^(유동|단기)?(전환|교환|신주인수권부)?사채$',
                           r'^전자단기사채', r'^(유동)?(상환)?전환우선주부채', r'^(유동성)?(전환상환|상환전환)우선주부채', r'^(전환|교환|신주인수권부)사채\(유동\)', r'^유동성?회사채', how='sum', region='CL')),
        R('단기차입부채', bs(r'^단기차입금', r'^단기차입부채$', r'^(유동)?차입금$', r'^(유동|단기)금융기관차입금', r'^(유동)?(사채및)?차입금및?(사채)?$',
                             r'^단기금융부채$', how='sum', region='CL', ids=('ifrs-full_ShorttermBorrowings',))),
        R('당기손공정가금융부채', bs(r'당기손익.*(공정가치|인식).*부채', r'^공정가치측정금융부채', how='sum', region='CL')),
        R('기타유동부채', F('{기타유동채무}+{유동성리스부채}+{충당부채_유동}+{기타유동부채}+{r_CL}'), key='g_기타유동부채', bold=True),
        R('기타유동채무', bs(r'^기타(유동)?채무$', r'^기타(유동|단기)?금융부채$', r'^미지급금$', r'^미지급비용$', r'파생|통화선도|선물환|스왑',
                             r'^기타(유동)?지급채무', r'^기타의?유동금융부채', r'^미지급배당금', r'^(예수|임대)보증금', r'^유동금융부채$',
                             r'예수부채', r'상각후원가.*금융부채', r'금융보증', r'^(단기|유동)기타채무', how='sum', region='CL')),
        R('유동성리스부채', bs(r'리스부채', region='CL', ids=('ifrs-full_CurrentLeaseLiabilities',))),
        R('충당부채', bs(r'충당부채', how='sum', region='CL'), key='충당부채_유동'),
        R('기타유동부채', bs(r'^기타의?(유동)?(비금융)?부채$', r'선수금$', r'^예수금$', r'^환불부채$', r'^(유동)?계약부채',
                             r'^선수수익$', r'매각예정.*부채', r'초과청구공사', r'^상품권', r'이연수익', r'^(유동)?비금융부채',
                             how='sum', region='CL')),
        R('유동부채 미매핑 계정 합', rest(('BS',), 'CL', ax), key='r_CL'),
        R(None),
        R('장기부채 관련', header=True),
        R('장기차입금', F('{장기사채}+{장기차입부채}+{당기손공정가측정비유동금융부채}'), key='g_장기차입금', bold=True),
        R('장기사채', bs(r'^사채$', r'^전환사채$', r'^장기사채$', r'^교환사채$', r'^비유동성?사채', r'^사채의비유동',
                         r'^신주인수권부사채$', r'^(비유동)?(상환)?전환우선주부채', r'^(비유동성?)?회사채', r'^(전환|교환|신주인수권부)사채\(비유동\)', how='sum', region='NCL')),
        R('장기차입부채', bs(r'^장기차입금', r'^장기차입부채$', r'^(비유동)?차입금$', r'^(비유동|장기)금융기관차입금',
                             r'^(비유동)?사채및(장기)?차입금', r'^비유동성?(금융기관)?차입금', how='sum', region='NCL', ids=('ifrs-full_LongtermBorrowings',))),
        R('당기손공정가측정비유동금융부채', bs(r'당기손익.*(공정가치|인식).*부채', region='NCL')),
        R('기타비유동부채', F('{기타비유동채무}+{비유동리스부채}+{충당부채_비유동}+{확정급여채무}+{기타비유동부채}+{이연법인세부채}'
                              '+{r_NCL}'),
          key='g_기타비유동부채', bold=True),
        R('기타비유동채무', bs(r'^기타(비유동)?채무$', r'^기타(비유동|장기)?금융부채$', r'^장기미지급금$', r'^장기기타채무$',
                               r'^장기미지급비용$', r'파생|통화선도|선물환|스왑', r'(장기|비유동)?매입채무및기타채무', r'^장기매입채무',
                               r'^(장기|비유동)?기타지급채무', r'^기타의?비유동금융부채', r'^(장기)?(임대|예수)보증금', r'^장기성',
                               r'^비유동금융부채$', r'^장기금융부채', r'^(장기|비유동)기타채무', how='sum', region='NCL')),
        R('비유동리스부채', bs(r'리스부채', region='NCL', ids=('ifrs-full_NoncurrentLeaseLiabilities',))),
        R('충당부채', bs(r'충당부채', how='sum', region='NCL'), key='충당부채_비유동'),
        R('확정급여채무', bs(r'확정급여', r'퇴직급여', r'사외적립', r'퇴직(연금|급여)운용', how='sum', region='NCL')),
        R('기타비유동부채', bs(r'^기타의?(비유동)?(비금융)?부채$', r'^장기선수', r'^(장기|비유동)?계약부채', r'^장기환불부채$',
                               r'이연수익', r'종업원급여부채', r'^비유동비금융부채', how='sum', region='NCL')),
        R('이연법인세부채', bs(r'^이연법인세부채$', ids=('ifrs-full_DeferredTaxLiabilities',))),
        R('비유동부채 미매핑 계정 합', rest(('BS',), 'NCL', ax), key='r_NCL'),
    ]

    # ── 오른쪽 아래: 현금흐름표 세부 ──
    dep_ppe = (cf(r'^감가상각비$', r'^사용권자산(감가)?상각비$', r'투자부동산.*감가상각비|감가상각비.*투자부동산', how='sum', region='OP'),
               note(cfg.cf_note_title_kw, r'^감가상각비((에대한)?조정)?$', r'^사용권자산(감가)?상각비', how='sum'),
               note(cfg.cost_title_kw, r'^감가상각비$', r'^사용권자산(감가)?상각비', how='sum', sig=COST_SIG))
    dep_int = (cf(r'^무형자산(상각비|상각)$', region='OP'),
               note(cfg.cf_note_title_kw, r'^무형자산상각'), note(cfg.cost_title_kw, r'^무형자산상각', sig=COST_SIG))
    adj = lambda label, *pats, how=None: R(label, _adj(*pats, cfg, how=how))
    # 투자·재무 세부 행: 같은 구간에서 패턴에 맞는 계정은 같은 성격이므로 모두 합산 (예: 임차보증금 + 기타보증금)
    inv = lambda label, *pats, how='sum', **kw: R(label, cf(*pats, how=how, region='INV', **kw))
    fin = lambda label, *pats, how='sum', **kw: R(label, cf(*pats, how=how, region='FIN', **kw))
    NET = r'순(증가|감소)|증감'          # 순증감 계정은 취득/처분 행에서 제외 (별도 행)
    ADJ_ITEMS = ('외화환산손실', '외화거래손실', '외화환산이익', '공정가평가손실', '공정가처분손실', '공정가평가이익',
                 '유형자산처분손실', '유형자산처분이익', '무형자산처분손실', '무형자산손상차손', '파생상품평가손실',
                 '파생상품거래손실', '대손상각비 조정', '재고자산평가손실', '주식선택권', '사채상환손실', '지급수수료',
                 '판매보증비', '잡이익', '금융손익 조정', '기타 조정(공시)', '매출채권처분손실', '투자자산처분손익',
                 '공정가치 평가·처분손익', '충당부채 전입 등', '장기종업원급여', '금융상품·파생 손익')
    adj_explicit = '+'.join([m(k) for k in ('CF_감가상각비', '퇴직급여', '이자비용', '이자수익', '배당금수익',
                                            'CF_지분법손익', '법인세비용(수익)')] + ['{%s}' % k for k in ADJ_ITEMS])
    wc_explicit = '+'.join([m(k) for k in ('매채권 감소(증가)', '재고 감소(증가)', '매채무 증가(감소)')] +
                           ['{%s}' % k for k in ('기타 유동자산 감소(증가)', '기타 유동부채 증가(감소)', '퇴직급여 지급',
                                                 '퇴직급여 승계', '순확정급여부채 증가(감소)', '기타 운전자본(공시)',
                                                 '비유동 운전자본')])

    cfd = [
        R('영업현금흐름', header=True),
        R('비현금조정', header=True),
        R('유형자산상각비', dep_ppe),
        R('기초유형자산대비%', F(f'{{유형자산상각비}}/{{{MAIN}!유형자산@-{lag}}}'), fmt='pct'),
        R('무형자산상각비', dep_int),
        R('기초무형자산대비%', F(f'{{무형자산상각비}}/{{{MAIN}!무형자산@-{lag}}}'), fmt='pct'),
        R('기타 비현금 조정', F('+'.join('{%s}' % k for k in ADJ_ITEMS + ('미분류 비현금조정',))), bold=True),
        adj('외화환산손실', r'^외화환산손실'),
        adj('외화거래손실', r'^외환차손|^외화거래손실'),
        adj('외화환산이익', r'^외화환산이익'),
        adj('공정가평가손실', r'공정가치.*평가손실'),
        adj('공정가처분손실', r'공정가치.*처분손실'),
        adj('공정가평가이익', r'공정가치.*평가이익'),
        adj('유형자산처분손실', r'^유형자산처분손실'),
        adj('유형자산처분이익', r'^유형자산처분이익'),
        adj('무형자산처분손실', r'^무형자산처분(손실|이익|손익)', how='sum'),
        # 무형자산·유형자산·사용권자산·투자부동산·영업권·관계기업 손상차손(환입)
        adj('무형자산손상차손', r'^(무형자산|유형자산|사용권자산|투자부동산|영업권|관계기업.*|지분법.*|종속(기업|회사).*)손상(차손|환입)', how='sum'),
        adj('파생상품평가손실', r'파생상품평가손실'),
        adj('파생상품거래손실', r'파생상품거래손실'),
        adj('대손상각비 조정', r'대손(상각비|충당금)'),
        adj('재고자산평가손실', r'재고자산평가', r'재고자산폐기', how='sum'),
        adj('주식선택권', r'주식보상비용|주식선택권|주식기준보상'),
        adj('사채상환손실', r'사채상환손실'),
        adj('지급수수료', r'^지급수수료'),
        adj('판매보증비', r'판매보증'),
        adj('잡이익', r'^잡이익|^잡손실'),
        # 조정 내역을 이자 대신 금융수익/금융비용(순액)으로 공시하는 회사 (삼성전자 등)
        adj('금융손익 조정', r'^금융수익(\(이자수익\))?$', r'^금융(비용|원가)(\(이자비용\))?$'),
        adj('공정가치 평가·처분손익', r'공정가치.*평가손익', r'공정가치.*처분손익', how='sum'),
        # '금융상품평가이익'·'파생상품관련손익'처럼 공정가치 표현 없이 공시 (SK하이닉스 등) — 위 행들과 겹치지 않게
        adj('금융상품·파생 손익', r'^(?!.*공정가치)금융(상품|자산|부채).*(처분|평가)(이익|손실|손익)',
            r'^파생상품(관련)?손익$', r'^파생상품(평가|거래)이익$', how='sum'),
        # 판매보증 외 충당부채·환불부채 전입(환입), 환불자산 평가손실
        adj('충당부채 전입 등', r'^(?!.*판매보증).*(충당부채|환불부채)(전입|환입)', r'^환불자산평가', how='sum'),
        adj('장기종업원급여', r'^(기타)?장기종업원급여'),
        adj('매출채권처분손실', r'^매출채권처분손실'),
        adj('투자자산처분손익', r'^(관계기업|공동기업|종속(기업|회사)|지분법|매각예정).*처분(이익|손실|손익)', how='sum'),
        # 회사가 직접 '기타'로 공시한 조정 (예: 주석 '조정내역계 | 기타')
        adj('기타 조정(공시)', r'^조정(내역)?(계)?기타$', r'^기타조정(항목)?$', r'조정소계기타$'),
        # 공시 '조정' 소계 − 위 항목들 (소계가 공시된 경우만; 없으면 0) → 비현금조정 합계가 공시 소계와 일치
        R('[차액] 공시 조정 소계(없으면 창출−순이익−운전자본) − 위 항목', key='미분류 비현금조정', src=F(f'IF({{조정합계}}<>"",{{조정합계}}-({adj_explicit}),'
                                f'IF(AND({{영업창출현금}}<>"",{{운전자본세부합계}}<>""),'
                                f'{{영업창출현금}}-{m("CF_당기순이익")}-{{운전자본세부합계}}-({adj_explicit}),0))')),
        R(None),
        R('운전자본 변동', header=True),
        R('기타 유동자산 감소(증가)', F('{기타수취채권 감소(증가)}+{기타유동자산 감소(증가)}'), bold=True),
        R('기타수취채권 감소(증가)', WC('기타수취채권 감소(증가)')),
        R('기타유동자산 감소(증가)', WC('기타유동자산 감소(증가)')),
        R('기타 유동부채 증가(감소)', F('{기타금융부채 증가(감소)}+{기타유동부채 증가(감소)}'), bold=True),
        R('기타금융부채 증가(감소)', WC('기타금융부채 증가(감소)')),
        R('기타유동부채 증가(감소)', WC('기타유동부채 증가(감소)')),
        R('기타운전자본', F('{퇴직급여 지급}+{퇴직급여 승계}+{순확정급여부채 증가(감소)}+{기타 운전자본(공시)}+{비유동 운전자본}'
                          '+{미분류 운전자본}'), bold=True),
        R('퇴직급여 지급', WC('퇴직급여 지급')),
        R('퇴직급여 승계', WC('퇴직급여 승계')),
        R('순확정급여부채 증가(감소)', WC('순확정급여부채 증가(감소)')),
        R('기타 운전자본(세부)', WC('기타'), key='기타 운전자본(공시)'),   # 사전(_WC_RULES)에 없는 공시 세부 계정
        R('비유동 운전자본', WC('비유동 운전자본')),
        # 공시 '자산부채의 변동' 소계 − 위 항목들. 소계가 없고 '영업에서 창출된 현금'만 있으면 그것 − 순이익 − 비현금조정 − 위 항목들
        R('[차액] 공시 자산부채변동 소계(없으면 창출−순이익−비현금조정) − 위 항목', key='미분류 운전자본', src=F(f'IF({{운전자본합계}}<>"",{{운전자본합계}}-({wc_explicit}),'
                              f'IF({{영업창출현금}}<>"",{{영업창출현금}}-{m("CF_당기순이익")}-{m("비현금조정")}-({wc_explicit}),0))')),
        R(None),
        R('투자현금흐름', header=True),
        R('기타투자활동', F('+'.join('{%s}' % k for k in (
            '금융상품 취득', '금융상품 처분', '금융상품 순증감', '당기손공정가금융자산 취득', '당기손공정가금융자산처분',
            '기포손공정가금융자산 취득', '기포손공정가금융자산처분',
            '임차보증금 증가', '임차보증금 감소', '관계기업 투자자산 취득', '관계기업 투자자산 처분', '종속기업 투자자산 취득',
            '금융상품계약따른 투자활동', '기타비유동자산증가', '대여금 증감', '정부보조금 수취', '배당금 수취(투자)',
            '매각예정·사업양도', '기타 투자(공시)', '투자부동산 취득', '투자부동산 처분', '사용권자산 취득',
            'r_INV'))), bold=True),
        inv('금융상품 취득', r'^(단기|장기)?금융상품의?(취득|증가)', r'^(기타|상각후원가)금융자산의?(취득|증가)',
            r'^단기상각후원가금융자산의?(취득|증가)', r'^(기타)?(유동|비유동|단기|장기)금융자산의?(취득|증가)', r'^상각후원가측정금융자산의?(취득|증가)',
            r'^(장기|단기)투자(자산|증권)의?(취득|증가)', r'^(단기|장기)?금융(기관)?예치금의?(증가|예치|취득)',
            r'^금융자산\(?(유동|비유동)\)?의?(취득|증가)', r'^기타투자자산의?(취득|증가)', r'^(정기)?예적금의?(증가|가입|예치)',
            r'^정기예금의?(증가|가입|예치)', r'^(\(?(유동|비유동|단기|장기|장단기)\)?)?(기타)?(금융자산|금융상품|투자자산|투자증권|예치금)의?(취득|증가|매입|예치|가입)', how='sum', exclude=NET),
        inv('금융상품 처분', r'^(단기|장기)?금융상품의?(처분|감소)', r'^(기타|상각후원가)금융자산의?(처분|감소)',
            r'^단기상각후원가금융자산의?(처분|감소)', r'^(기타)?(유동|비유동|단기|장기)금융자산의?(처분|감소)', r'^상각후원가측정금융자산의?(처분|감소)',
            r'^(장기|단기)투자(자산|증권)의?(처분|감소)', r'^(단기|장기)?금융(기관)?예치금의?(감소|인출|처분)', r'^(단기|장기)?금융상품의?회수',
            r'^금융자산\(?(유동|비유동)\)?의?(처분|감소)', r'^기타투자자산의?(처분|감소)', r'^(정기)?예적금의?(감소|해지|만기)',
            r'^정기예금의?(감소|해지|만기)', r'^(\(?(유동|비유동|단기|장기|장단기)\)?)?(기타)?(금융자산|금융상품|투자자산|투자증권|예치금)의?(처분|감소|회수|상환|만기|해지)', how='sum', exclude=NET),
        inv('금융상품 순증감', r'^(장단기|단기|장기)?금융상품의?(순증|순감|증감)', r'^단기상각후원가.*(순증|순감|증감)',
            r'당기손익.*공정가치.*(순증|순감|증감)', r'^(기타|단기)금융자산의?(순증|순감|증감)', r'^(단기)?금융(기관)?예치금의?(순증|순감|증감)',
            r'^단기투자(자산|증권)의?(순증|순감|증감)', how='sum'),
        inv('당기손공정가금융자산 취득', r'^(\(?(유동|비유동|장기|단기)\)?)?당기-?손익?.*(공정가치|인식).*(취득|증가|매입)',
            r'^공정가치측정금융자산의?(취득|증가)', exclude=NET),
        inv('당기손공정가금융자산처분', r'^(\(?(유동|비유동|장기|단기)\)?)?당기-?손익?.*(공정가치|인식).*(처분|감소|회수)',
            r'^공정가치측정금융자산의?(처분|감소)', exclude=NET),
        inv('기포손공정가금융자산 취득', r'기타포괄.*공정가치.*(취득|증가)', exclude=NET),
        inv('기포손공정가금융자산처분', r'기타포괄.*공정가치.*(처분|감소)', exclude=NET),
        inv('임차보증금 증가', r'보증금의?(증가|지급|납입)', how='sum'),
        inv('임차보증금 감소', r'보증금의?(감소|회수|반환|수취)', how='sum'),
        inv('관계기업 투자자산 취득', r'(관계기업|공동기업|지분법).*(취득|증가)', how='sum'),
        inv('관계기업 투자자산 처분', r'(관계기업|지분법).*(처분|감소)', how='sum'),
        inv('종속기업 투자자산 취득', r'종속(기업|회사).*(취득|증가)|사업결합|지배력(의)?획득|합병', how='sum'),
        inv('금융상품계약따른 투자활동', r'금융상품계약'),
        inv('기타비유동자산증가', r'^기타비유동자산의?(증가|취득)'),
        inv('투자부동산 취득', r'^투자부동산의?(취득|증가)'),
        inv('투자부동산 처분', r'^투자부동산의?(처분|감소)'),
        inv('사용권자산 취득', r'^사용권자산의?(취득|증가)'),
        inv('대여금 증감', r'대여금.*(순증|순감|증감)', r'^(단기)?대여금.*(증가|대여)', r'^(단기)?대여금.*(감소|회수)', r'^장기대여금.*(증가|대여)',
            r'^장기대여금.*(감소|회수)', r'^(장기성)?기타(수취)?채권.*증가', r'^(장기성)?기타(수취)?채권.*감소', r'리스채권.*(회수|감소)', how='sum'),
        inv('정부보조금 수취', r'정부보조금'),
        inv('배당금 수취(투자)', r'배당금.*(수취|수령|수입)'),
        inv('매각예정·사업양도', r'매각예정', r'사업양도|영업양도|영업양수도|처분자산집단|종속(기업|회사).*처분|중단영업|연결범위(의)?변동', how='sum'),
        inv('기타 투자(공시)', r'^기타투자활동', r'^기타.*투자.*현금', r'파생상품', how='sum'),
        R('투자활동 미매핑 계정 합', rest(('CF',), 'INV', ax), key='r_INV'),
        *([] if Q else [R(None),
                        R('유형자산 처분 비율', F(f"{m('유형자산 처분')}/{m('유형자산 취득')}"), fmt='pct'),
                        R('유형자산 Net CAPEX', F(f"{m('유형자산 취득')}+{m('유형자산 처분')}"))]),
        R(None),
        R('재무현금흐름', header=True),
        R('기타재무활동', F('{전환사채 감소}+{주식발행비용}+{자기주식 증감}+{비지배지분 증감}+{이자 지급(재무)}'
                          '+{정부보조금(재무)}+{유상증자·주식발행}+{신종자본증권}+{보증금 증감(재무)}+{파생상품 정산(재무)}'
                          '+{기타 재무(공시)}+{r_FIN}'), bold=True),
        fin('전환사채 감소', r'전환사채의?(조기)?(상환|감소)', how='sum'),
        fin('주식발행비용', r'발행비'),
        fin('자기주식 증감', r'자기주식', r'^주식의?(취득|상환)', how='sum'),
        fin('비지배지분 증감', r'비지배', r'연결자본거래', r'종속(기업|회사).*(유상증자|소유지분|자기주식|유상감자)', how='sum'),
        fin('이자 지급(재무)', r'이자.*(지급|납부)'),
        fin('정부보조금(재무)', r'정부보조금'),
        fin('유상증자·주식발행', r'^유상증자', r'^주식의?발행', r'주식선택권.*행사', r'^신주', r'우선주(의)?발행', r'청약증거금',
            how='sum', exclude=r'발행비|종속(기업|회사)|부채'),
        fin('신종자본증권', r'(신종자본|영구채|하이브리드).*(발행|증가)', r'(신종자본|영구채|하이브리드).*(상환|감소)', how='sum'),
        fin('보증금 증감(재무)', r'보증금.*(증가|수령|수취)', r'보증금.*(감소|반환|지급)', how='sum'),
        fin('파생상품 정산(재무)', r'파생상품.*(유입|유출|정산|결제)', how='sum'),
        fin('기타 재무(공시)', r'^기타재무활동', r'매각예정', r'^기타.*재무.*현금', r'미지급금', how='sum'),
        R('재무활동 미매핑 계정 합', rest(('CF',), 'FIN', ax), key='r_FIN'),
    ]
    cfd += [
        R(None),
        R('공시 소계 (미분류 산출용)', header=True),
        R('조정 합계(공시)', (cf(r'^조정$', r'^조정(항목)?(합계|계)$', r'^(비현금|수익비용)(항목)?(의)?조정',
                                r'^현금의?유출이?없는', r'^현금의?유입이?없는', r'조정을위한가감', how='sum',
                                ids=('ifrs-full_AdjustmentsForReconcileProfitLoss',), region='OP'),
                             note(cfg.cf_note_title_kw, r'^비현금항목(의)?조정(소계|합계)?$', r'^조정(내역)?(계|합계|소계)$',
                                  r'조정을위한가감$', r'^소계$')), key='조정합계'),   # 이름 없는 첫 '소계' = 조정 소계
        R('자산부채변동 합계(공시)', (cf(r'자산(및|과)?부채의?(변동|증감)', r'^운전자본(의)?(변동|증감|조정)', exclude=r'창출',
                                        region='OP'),
                                     note(cfg.cf_note_title_kw, r'^운전자본(의)?(조정|변동|증감)(소계|합계|계)?$',
                                          r'^영업활동으로인한자산부채의변동계?$', r'^자산(및|과)?부채의?변동(합계|소계|계)?$')), key='운전자본합계'),
        R('운전자본 세부 합계(자동)', WC('합계'), key='운전자본세부합계'),
        R('영업에서 창출된 현금(공시)', cf(r'영업(에서|으로부터|활동에서|활동으로부터)창출', r'^영업으로인한현금', region='OP'),
          key='영업창출현금'),
    ]
    cfd += [R('투자활동CF(공시)', cf(r'^투자활동(으로인한)?현금흐름', r'^투자활동',
                                    ids=('ifrs-full_CashFlowsFromUsedInInvestingActivities',)), key='공시_ICF'),
            R('재무활동CF(공시)', cf(r'^재무활동(으로인한)?현금흐름', r'^재무활동',
                                    ids=('ifrs-full_CashFlowsFromUsedInFinancingActivities',)), key='공시_FCF')]
    if cfg.detail == 'core':
        # 핵심 모드: 재무상태표·투자·재무 '기타'는 공시 합계 − 주요 항목, 비현금조정 세부는 대표 항목만.
        # 운전자본(자동분류)과 공시 소계 구간은 그대로 사용.
        at = lambda lab: next(i for i, r in enumerate(cfd) if r.label == lab)
        c = _core_detail(cfg, ax, m, dep_ppe, dep_int, MAIN, lag)
        bsd = c['bs']
        cfd = c['adj'] + cfd[at('운전자본 변동'):at('투자현금흐름')] + c['inv'] + c['fin'] \
            + cfd[at('공시 소계 (미분류 산출용)') - 1:]
    return [Block('손익계산서', left, ax, lane=0),
            Block('재무상태표', bsd, ax, lane=1),
            Block('현금흐름표', cfd, ax, lane=1)]


# 판매비와관리비 세부 (주석 '판매비와관리비' 표) ------------------------------------
# 회사마다 계정 수·이름이 달라 성격이 같은 계정을 묶어 표시. 묶음 밖 계정은 '[차액] 기타' = 판관비 − 묶음 합.
# 각 묶음은 같은 표의 행을 합산(한 행은 한 번만). 주석 표 합계가 손익계산서 판관비와 다르면 검증 시트에서 강조.
SGA_GROUPS = (   # (표시명, 키, 행 정규식들) — 위에서부터 먼저 맞는 묶음 하나에만 들어감.
    # 성격이 비슷한 비용만 묶고, 소액·성격이 다른 계정(소모품·사무용품·도서인쇄·통신·보험·교육훈련·잡비 등)은 '기타'.
    ('인건비(급여·상여·퇴직·복리후생)', 'sga_인건비',
     (r'^(임직원|직원|임원|종업원)?(급여|급료|임금|상여|보수)', r'^인건비', r'^잡급', r'^제수당', r'급여및상여', r'^퇴직(급여|연금)',
      r'^복리후생', r'^사회보장', r'^주식(보상|기준보상)', r'^(장기)?종업원급여', r'^명예퇴직')),
    ('광고·판촉·판매수수료', 'sga_광고',
     (r'광고', r'판매촉진|판촉', r'^판매수수료', r'^견본', r'마케팅', r'홍보', r'판매장려')),
    ('감가상각·무형자산상각', 'sga_상각', (r'감가상각', r'무형(고정)?자산(의)?상각', r'^사용권자산.*상각', r'^상각비$')),
    ('지급수수료·용역비', 'sga_수수료', (r'^지급수수료', r'^(외주)?용역(비|수수료)', r'^수수료(비용)?$')),
    ('운반·물류·보관비', 'sga_운반', (r'^운반', r'^운송', r'^물류', r'^보관', r'^운임', r'^수출(제)?비', r'^포장')),
    ('임차료·시설관리·수도광열', 'sga_시설',
     (r'임차료', r'^(건물)?관리비$', r'^건물관리', r'^수도광열', r'^전력비', r'^가스(수도)?료', r'^수선(유지)?비', r'^시설')),
    ('출장·접대·차량', 'sga_출장', (r'^여비', r'^출장', r'^(교통|국내외여)', r'^접대비', r'^기업업무추진비', r'^차량')),
    ('세금과공과', 'sga_세금', (r'^세금과공과',)),
    ('대손상각비', 'sga_대손', (r'^(기타)?대손', r'손상차손.*(매출채권|채권)|(매출채권|채권).*손상')),
    ('판매보증·A/S', 'sga_보증', (r'판매보증', r'^하자보수', r'^서비스비$', r'^(A/?S|에이에스)', r'^품질(보증|관리)비')),
)
_SGA_ORDER = ('sga_인건비', 'sga_광고', 'sga_연구', 'sga_상각', 'sga_수수료', 'sga_운반', 'sga_시설', 'sga_출장',
              'sga_세금', 'sga_대손', 'sga_보증')
_SGA_RND = (r'^경상(연구)?(개발)?비', r'^연구(및)?개발비$', r'^연구비$')        # 판관비 중 연구개발비(비용 처리분)
_SGA_RND_PART = r'연구개발(비)?(의)?총지출|개발비(의)?자산화|연구개발.*정부보조금'  # 총지출 − 자산화 = 경상연구개발비
_SGA_SKIP = r'소계|합계|총계|^계$|^합$|^판(매비)?(와|및)?(일반)?관리비$'


_SGA_YOY = ('sga_인건비', 'sga_연구', 'sga_광고')          # 비용 예측용 증가율 표시 묶음

# 영업비용(매출원가+판관비) 성격별 — 주석 '비용의 성격별 분류' 표. 영업이익 예측에 쓰는 주요 원가 요소만 따로,
# 소액·본업과 직접 관련이 적은 항목은 기타.
COST_GROUPS = (
    ('원재료·상품(재고 변동 포함)', 'cost_재료',
     (r'원재료|부재료|원부자재|재료비|원자재|저장품', r'상품(의)?(매입|매출원가|판매|사용)', r'^상품$',
      r'(제품|재공품|반제품|상품|재고자산|완성품).*(변동|증감)', r'^(제품|상품)(의)?매출원가', r'^매입')),
    ('인건비(급여·상여·퇴직·복리후생)', 'cost_인건비', SGA_GROUPS[0][2]),
    ('감가상각·무형자산상각', 'cost_상각', SGA_GROUPS[2][2]),
    ('외주가공비', 'cost_외주', (r'^외주', r'외주가공', r'임가공', r'^도급', r'^용역원가', r'^하도급')),
    ('장비임차료·소모품비', 'cost_임차소모품', (r'임차료', r'^소모품')),
    ('전력·수도광열·연료', 'cost_전력', (r'^전력', r'^수도광열', r'^가스', r'유틸리티', r'^연료', r'^동력', r'^에너지')),
    ('수선·유지비', 'cost_수선', (r'^수선', r'유지보수', r'^수리')),
    ('지급수수료·용역비', 'cost_수수료', SGA_GROUPS[3][2]),
    ('운반·물류·보관비', 'cost_운반', SGA_GROUPS[4][2]),
    ('광고·판촉·판매수수료', 'cost_광고', SGA_GROUPS[1][2]),
)
_COST_ORDER = ('cost_재료', 'cost_인건비', 'cost_상각', 'cost_외주', 'cost_임차소모품', 'cost_전력', 'cost_수선', 'cost_연구',
               'cost_수수료', 'cost_운반', 'cost_광고')
_COST_YOY = ('cost_재료', 'cost_인건비', 'cost_상각', 'cost_외주', 'cost_임차소모품', 'cost_연구')
_COST_SKIP = _SGA_SKIP + r'|^매출원가(및|와|,)|^영업비용(합계)?$|^(매출원가|판매비와관리비)$|^성격별(비용|분류)|^비용(의)?성격별|^총비용'
NOTE_SPLITS = {   # 종류 → (제목 설정 이름, 묶음, 연구개발비 키, 대응 손익계산서 행, 표 서명(무제목 표 탐색), 제외 행,
                 #         연구개발 총지출·자산화 행으로 연구개발비 산출 여부)
    'sga': ('sga_title_kw', SGA_GROUPS, 'sga_연구', ('판관비',), None, _SGA_SKIP, True),
    'cost': ('cost_title_kw', COST_GROUPS, 'cost_연구', ('매출원가', '판관비'), COST_SIG, _COST_SKIP, False),
}
_PAY_SUB = (('급여', r'.'), ('퇴직', r'퇴직'), ('복리', r'^복리후생|^사회보장'))   # 인건비 하위 (뒤에서부터 우선)
_PAY_AGG = r'^(종업원)?급여(비용)?(합계)?$(?<!^급여$)|^종업원급여|^인건비'        # 퇴직·복리 포함 총액 행


def _cost_rows(cfg, m, lag):
    """영업비용(매출원가+판관비) 성격별 묶음 + 매출대비% + 주요 원가 요소 YoY% (두산테스나 템플릿의 '매출원가,판관비 관련')."""
    R = Row
    keys = list(_COST_ORDER)
    names = {k: lab for lab, k, _ in COST_GROUPS} | {'cost_연구': '연구개발비(경상)'}
    rev = m('매출액')
    pct = lambda key: R('매출대비%', F(f'IF(OR({{{key}}}="",N({rev})=0),"",{{{key}}}/{rev})'), key=f'{key}_pct', fmt='pct')
    yoy = lambda key: R('YoY%', F(f'IF(OR(N({{{key}@-{lag}}})=0,{{{key}}}=""),"",{{{key}}}/{{{key}@-{lag}}}-1)'),
                        key=f'{key}_yoy', fmt='pct')
    rows = [R('매출원가,판관비 관련 (영업비용 성격별)', header=True),
            R('매출원가+판관비(손익계산서)', F(f"{m('매출원가')}+{m('판관비')}"), key='cost_합계', bold=True), pct('cost_합계')]
    for label, key in [(names[k], k) for k in keys]:
        rows += [R(label, SGA(key, 'cost'), key=key, bold=key == 'cost_인건비')]
        if key == 'cost_인건비':
            rows += [R(f'  └ {nm}', SGA(f'{key}_{sb}', 'cost'), key=f'{key}_{sb}')
                     for sb, nm in (('급여', '급여·상여'), ('퇴직', '퇴직급여'), ('복리', '복리후생비'))]
        rows += [pct(key)] + ([yoy(key)] if key in _COST_YOY else [])
    rows += [R('기타(소액·본업과 직접 관련 적은 항목)', F('IF({cost_주석합계}="","",{cost_주석합계}-(' + '+'.join('{%s}' % k for k in keys) + '))'),
               key='cost_기타'), pct('cost_기타'),
             R('주석 표 항목 합(공시)', SGA('합계', 'cost'), key='cost_주석합계'),
             R('[검증] 주석 항목 합 − (매출원가+판관비)', F('IF({cost_주석합계}="",0,{cost_주석합계}-{cost_합계})'), key='cost_주석차이')]
    return rows


def _sga_rows(cfg, m, lag):
    """판관비 묶음별 금액 + 매출대비%(예측용 비율) + 주요 묶음 YoY%."""
    R = Row
    keys = list(_SGA_ORDER)
    names = {k: lab for lab, k, _ in SGA_GROUPS} | {'sga_연구': '연구개발비(경상)'}
    rev = m('매출액')
    pct = lambda key: R('매출대비%', F(f'IF(OR({{{key}}}="",N({rev})=0),"",{{{key}}}/{rev})'), key=f'{key}_pct', fmt='pct')
    yoy = lambda key: R('YoY%', F(f'IF(OR(N({{{key}@-{lag}}})=0,{{{key}}}=""),"",{{{key}}}/{{{key}@-{lag}}}-1)'),
                        key=f'{key}_yoy', fmt='pct')
    rows = [R('판매비와관리비 관련', header=True),
            R('판관비(손익계산서)', F(m('판관비')), key='sga_합계', bold=True), pct('sga_합계')]
    for label, key in [(names[k], k) for k in keys]:
        rows += [R(label, SGA(key), key=key, bold=key == 'sga_인건비')]
        if key == 'sga_인건비':
            rows += [R(f'  └ {nm}', SGA(f'{key}_{sb}'), key=f'{key}_{sb}')
                     for sb, nm in (('급여', '급여·상여'), ('퇴직', '퇴직급여'), ('복리', '복리후생비'))]
        rows += [pct(key)] + ([yoy(key)] if key in _SGA_YOY else [])
        if key == 'sga_연구':
            rows.append(R('  └ 연구개발 총지출(자산화 포함, 공시 시·정보용)', SGA('sga_연구총지출'), key='sga_연구총지출'))
    rows += [R('기타(소모품·통신·보험·교육 등 나머지)', F('IF({sga_주석합계}="","",{sga_주석합계}-(' + '+'.join('{%s}' % k for k in keys) + '))'),
               key='sga_기타'), pct('sga_기타'),
             R('주석 표 항목 합(공시)', SGA('합계'), key='sga_주석합계'),
             R('[검증] 주석 항목 합 − 판관비', F('IF({sga_주석합계}="",0,{sga_주석합계}-{sga_합계})'), key='sga_주석차이')]
    return rows


# 핵심(core) 모드 재무상태표·현금흐름 세부 ------------------------------------------
# 원칙: 주요 항목은 따로, 나머지는 '기타 = 공시 합계 − 주요 항목'(수식)으로 한 줄. 아래 '└' 내역 행은
# 기타를 구성하는 대표 공시 계정(정보용)과 '그 외 공시 계정 합'(어느 행에도 안 잡힌 실제 계정 합)이고,
# '[검증] 차감 − 내역 합'이 0이 아니면 계정이 두 번 잡히거나 부호가 틀린 것 → 검증 시트 판정에 반영.
_SUB = r'^(유동성?|단기)?(전환|교환|신주인수권부)?사채$|^단기사채$|^전자단기사채|^(유동성?|비유동성?)?회사채|^장기사채$|^비유동성?사채|^사채의비유동'
_DEBT_CONTRA = (r'^(전환권|신주인수권|교환권)조정$', r'^사채할인발행차금$', r'^사채할증발행차금$', r'^상환할증금$')
_DERIV = r'파생|통화선도|선물환|스왑|^(전환권|신주인수권|교환권|조기상환권|풋옵션|콜옵션)(부채|자산)?$'


def _core_detail(cfg, ax, m, dep_ppe, dep_int, MAIN, lag):
    Q = ax == 'Q'
    R = Row
    sub = lambda label, src, key: R('  └ ' + label, src, key=key)

    def other(label, key, total_key, major, parts, reg):
        """기타 = 공시 합계 − 주요 항목 (공시 합계가 없으면 내역 합). parts: [(라벨, 소스, 키)]."""
        psum = '+'.join('{%s}' % k for _, _, k in parts) + '+{r_%s}' % reg
        rows = [R(label, F('IF({%s}="",%s,{%s}-(%s))' % (total_key, psum, total_key, major)), key=key, bold=True)]
        rows += [sub(lab, src, k) for lab, src, k in parts]
        rows += [sub('그 외 공시 계정 합', rest(('BS',) if reg in ('CA', 'NCA', 'CL', 'NCL') else ('CF',), reg, ax), 'r_' + reg),
                 sub('그 중 최대 단일 계정', FS(sj=('BS',) if reg in ('CA', 'NCA', 'CL', 'NCL') else ('CF',), region=reg,
                                              how='restmax', axis=ax, balance=reg in ('INV', 'FIN')), 'x_' + reg),
                 R('[검증] 차감 − 내역 합', F('{%s}-(%s)' % (key, psum)), key='d_' + reg, flag=10000 / UNIT_MULT.get(cfg.unit, 1000))]
        return rows

    # ── 재무상태표 ──
    bsd = [R('유동자산 관련', header=True)]
    bsd += other('기타 유동자산 (= 공시 유동자산 − 주요 항목)', '기타 유동자산', '공시_CA',
                 '+'.join(m(k) for k in ('현금 및 현금성자산', '단기금융상품', '매출채권', '재고자산')), [
        ('기타금융자산·채권(미수금·대여금·보증금 등)',
         bs(r'^기타(유동)?금융자산$', r'^기타(유동)?채권$', r'^(단기)?미수금$', r'^미수수익$', r'^단기대여금', r'^(단기)?(임차)?보증금$',
            r'^기타의?(유동)?(수취채권|금융자산)', r'리스채권', r'금융업채권', r'^(유동|단기)금융자산$', r'보증금$', r'^기타투자자산',
            r'^(단기|유동)기타(금융자산|채권)', region='CA', how='sum', exclude=_DERIV,
            ids=('ifrs-full_OtherCurrentFinancialAssets',)), 'c_CA_fin'),
        ('파생상품자산', bs(_DERIV, r'확정계약자산', region='CA', how='sum'), 'c_CA_der'),
        ('계약자산(미청구공사)', bs(r'^(유동)?계약자산', r'미청구공사', region='CA', how='sum'), 'c_CA_con'),
        ('선급금·선급비용·당기법인세자산 등', bs(r'^기타의?(유동)?(비금융)?자산$', r'^선급금$', r'^선급비용$', r'^당기법인세자산$', r'회수권$',
                                          r'^선급법인세', r'^반품(회수|제품회수)', r'^환불자산', region='CA', how='sum',
                                          ids=('ifrs-full_OtherCurrentNonfinancialAssets',)), 'c_CA_pre'),
        ('매각예정자산', bs(r'매각예정', how='sum', region='CA'), 'c_CA_held')], 'CA')
    bsd += [R(None), R('비유동자산 관련', header=True),
            R('투자자산', F('{c_NCA_fin}+{관계기업투자}+{투자부동산}'), bold=True),
            sub('장기금융자산(예금·공정가치·상각후원가)',
                bs(r'^장기금융상품$', r'^장기금융자산$', r'^장기예금', r'^장기투자(자산|증권)', r'^(비유동)?상각후원가측정금융자산',
                   r'^(장기)?금융(기관)?예치금', r'^장기금융예치금', r'^매도가능', r'^만기보유', r'^기타투자자산',
                   r'당기손익.*(공정가치|인식)', r'^공정가치(측정)?금융자산$', r'기타포괄손익.*공정가치', how='sum', region='NCA'),
                'c_NCA_fin'),
            sub('관계기업투자', bs(r'관계기업|공동기업|지분법', region='NCA',
                                   ids=('ifrs-full_InvestmentsInAssociatesAccountedForUsingEquityMethod',)), '관계기업투자'),
            sub('투자부동산', bs(r'^투자부동산$', ids=('ifrs-full_InvestmentProperty',)), '투자부동산')]
    bsd += other('기타비유동자산 (= 공시 비유동자산 − 투자·유형·무형)', 'g_기타비유동자산', '공시_NCA',
                 '{투자자산}+' + m('유형자산') + '+' + m('무형자산'), [
        ('장기 채권·보증금·기타금융자산',
         bs(r'^(장기)?기타채권$', r'^장기미수(금|채권)', r'^장기성', r'^(장기|비유동)?매출채권', r'^장기대여금', r'^(장기|비유동)?기타수취채권',
            r'^(비유동|장기)기타채권', r'^기타비유동채권', r'^기타(비유동)?금융자산$', r'^(장기)?(임차)?보증금$', r'리스채권', r'금융업채권',
            r'^기타의?비유동금융자산', r'^비유동금융자산$', r'^(장기|비유동)기타금융자산', how='sum', region='NCA', exclude=_DERIV,
            ids=('ifrs-full_OtherNoncurrentFinancialAssets',)), 'c_NCA_rcv'),
        ('파생상품자산', bs(_DERIV, r'확정계약자산', region='NCA', how='sum'), 'c_NCA_der'),
        ('이연법인세자산', bs(r'^이연법인세자산$', ids=('ifrs-full_DeferredTaxAssets',)), 'c_NCA_dta'),
        ('선급·확정급여자산·계약자산 등', bs(r'^기타의?(비유동)?(비금융)?자산$', r'^(장기|비유동)선급', r'확정급여자산', r'종업원급여자산',
                                       r'^(장기|비유동)?계약자산', r'매각예정', r'^(장기)?선급비용', how='sum', region='NCA',
                                       ids=('ifrs-full_OtherNoncurrentNonfinancialAssets',)), 'c_NCA_misc')], 'NCA')
    bsd += [R(None), R('유동부채 관련', header=True),
            R('단기차입금', F('{유동성사채}+{단기차입부채}+{당기손공정가금융부채}'), key='g_단기차입금', bold=True),
            sub('사채(전환사채 등, 할인·전환권조정 차감)',
                bs(_SUB, r'^(유동)?(상환)?전환우선주부채', r'^(유동성)?(전환상환|상환전환)우선주부채',
                   r'^(전환|교환|신주인수권부)사채\(유동\)', *_DEBT_CONTRA, how='sum', region='CL'), '유동성사채'),
            sub('차입금', bs(r'^단기차입금', r'^단기차입부채$', r'^(유동)?차입금$', r'^(유동|단기)금융기관차입금',
                             r'^(유동)?(사채및)?차입금및?(사채)?$', r'^단기금융부채$', how='sum', region='CL',
                             ids=('ifrs-full_ShorttermBorrowings',)), '단기차입부채'),
            sub('당기손익-공정가치 금융부채', bs(r'당기손익.*(공정가치|인식).*부채', r'^공정가치측정금융부채', how='sum', region='CL'),
                '당기손공정가금융부채')]
    bsd += other('기타유동부채 (= 공시 유동부채 − 매입채무·차입·유동성장기부채·법인세)', 'g_기타유동부채', '공시_CL',
                 '+'.join([m('매입채무'), '{g_단기차입금}', m('유동성장기부채'), m('미지급법인세')]), [
        ('미지급금·미지급비용·기타금융부채',
         bs(r'^기타(유동)?채무$', r'^기타(유동|단기)?금융부채$', r'^(단기)?미지급금$', r'^(단기)?미지급비용$', r'^기타(유동)?지급채무',
            r'^기타의?유동금융부채', r'^미지급배당금', r'^(예수|임대)보증금', r'^유동금융부채$', r'예수부채', r'상각후원가.*금융부채',
            r'금융보증', r'^(단기|유동)기타채무', how='sum', region='CL', exclude=_DERIV), 'c_CL_fin'),
        ('파생상품부채(전환권 등)', bs(_DERIV, how='sum', region='CL', exclude=r'조정$'), 'c_CL_der'),
        ('리스부채', bs(r'리스부채', region='CL', ids=('ifrs-full_CurrentLeaseLiabilities',)), 'c_CL_lease'),
        ('계약부채·선수금', bs(r'^(유동)?계약부채', r'선수금$', r'^선수수익$', r'초과청구공사', r'^상품권', r'이연수익', how='sum',
                               region='CL'), 'c_CL_con'),
        ('충당부채', bs(r'충당부채', how='sum', region='CL'), 'c_CL_prov'),
        ('예수금·환불부채·기타부채', bs(r'^기타의?(유동)?(비금융)?부채$', r'^예수금$', r'^환불부채$', r'매각예정.*부채',
                                      r'^(유동)?비금융부채', r'^(유동)?종업원급여', r'^미지급(연차|상여)', how='sum', region='CL'),
         'c_CL_misc')], 'CL')
    bsd += [R(None), R('장기부채 관련', header=True),
            R('장기차입금', F('{장기사채}+{장기차입부채}+{당기손공정가측정비유동금융부채}'), key='g_장기차입금', bold=True),
            sub('사채(전환사채 등, 할인·전환권조정 차감)',
                bs(r'^사채$', r'^전환사채$', r'^장기사채$', r'^교환사채$', r'^비유동성?사채', r'^사채의비유동', r'^신주인수권부사채$',
                   r'^(비유동)?(상환)?전환우선주부채', r'^(비유동)?(전환상환|상환전환)우선주부채', r'^(비유동성?)?회사채',
                   r'^(전환|교환|신주인수권부)사채\(비유동\)', *_DEBT_CONTRA, how='sum', region='NCL'), '장기사채'),
            sub('차입금', bs(r'^장기차입금', r'^장기차입부채$', r'^(비유동)?차입금$', r'^(비유동|장기)금융기관차입금',
                             r'^(비유동)?사채및(장기)?차입금', r'^비유동성?(금융기관)?차입금', how='sum', region='NCL',
                             ids=('ifrs-full_LongtermBorrowings',)), '장기차입부채'),
            sub('당기손익-공정가치 금융부채', bs(r'당기손익.*(공정가치|인식).*부채', region='NCL'), '당기손공정가측정비유동금융부채')]
    bsd += other('기타비유동부채 (= 공시 비유동부채 − 장기차입금)', 'g_기타비유동부채', '공시_NCL', '{g_장기차입금}', [
        ('기타금융부채(장기미지급금·보증금 등)',
         bs(r'^기타(비유동)?채무$', r'^기타(비유동|장기)?금융부채$', r'^장기미지급금$', r'^장기기타채무$', r'^장기미지급비용$',
            r'(장기|비유동)?매입채무및기타채무', r'^장기매입채무', r'^(장기|비유동)?기타지급채무', r'^기타의?비유동금융부채',
            r'^(장기)?(임대|예수)보증금', r'^장기성', r'^비유동금융부채$', r'^장기금융부채', r'^(장기|비유동)기타채무',
            how='sum', region='NCL', exclude=_DERIV), 'c_NCL_fin'),
        ('파생상품부채(전환권 등)', bs(_DERIV, how='sum', region='NCL', exclude=r'조정$'), 'c_NCL_der'),
        ('리스부채', bs(r'리스부채', region='NCL', ids=('ifrs-full_NoncurrentLeaseLiabilities',)), 'c_NCL_lease'),
        ('확정급여채무', bs(r'확정급여', r'퇴직급여', r'사외적립', r'퇴직(연금|급여)운용', how='sum', region='NCL'), 'c_NCL_db'),
        ('충당부채', bs(r'충당부채', how='sum', region='NCL'), 'c_NCL_prov'),
        ('이연법인세부채', bs(r'^이연법인세부채$', ids=('ifrs-full_DeferredTaxLiabilities',)), 'c_NCL_dtl'),
        ('계약부채·이연수익 등', bs(r'^기타의?(비유동)?(비금융)?부채$', r'^장기선수', r'^(장기|비유동)?계약부채', r'^장기환불부채$',
                                  r'이연수익', r'종업원급여부채', r'^비유동비금융부채', r'^장기종업원급여', how='sum', region='NCL'),
         'c_NCL_misc')], 'NCL')
    bsd += [R(None), R('공시 합계 (기타 산출용)', header=True),
            R('유동자산(공시)', bs(r'^유동자산', ids=('ifrs-full_CurrentAssets',)), key='공시_CA'),
            R('비유동자산(공시)', bs(r'^비유동자산', ids=('ifrs-full_NoncurrentAssets',)), key='공시_NCA'),
            R('유동부채(공시)', bs(r'^유동부채', ids=('ifrs-full_CurrentLiabilities',)), key='공시_CL'),
            R('비유동부채(공시)', bs(r'^비유동부채', ids=('ifrs-full_NoncurrentLiabilities',)), key='공시_NCL')]

    # ── 현금흐름 비현금조정: 대표 항목만, 나머지는 공시 조정 소계와의 차액 ──
    adj = lambda label, *pats, how=None: R('  └ ' + label, _adj(*pats, cfg, how=how), key=label)
    items = ('외화환산·외환차손익', '손상차손(환입)', '주식보상비용', '대손상각비 조정', '재고자산평가·폐기손실',
             '유·무형자산 처분손익', '금융손익 조정', '공정가치·파생상품 손익', '충당부채 전입 등', '투자자산처분손익')
    explicit = '+'.join([m(k) for k in ('CF_감가상각비', '퇴직급여', '이자비용', '이자수익', '배당금수익',
                                        'CF_지분법손익', '법인세비용(수익)')] + ['{%s}' % k for k in items])
    adj_rows = [
        R('영업현금흐름', header=True),
        R('비현금조정', header=True),
        R('유형자산상각비', dep_ppe),
        R('기초유형자산대비%', F(f'{{유형자산상각비}}/{{{MAIN}!유형자산@-{lag}}}'), fmt='pct'),
        R('무형자산상각비', dep_int),
        R('기초무형자산대비%', F(f'{{무형자산상각비}}/{{{MAIN}!무형자산@-{lag}}}'), fmt='pct'),
        R('기타 비현금 조정', F('+'.join('{%s}' % k for k in items + ('미분류 비현금조정',))), bold=True),
        adj('외화환산·외환차손익', r'^외화환산(손실|이익|손익)', r'^외환차(손|익)', r'^외화거래(손실|이익)', how='sum'),
        adj('손상차손(환입)', r'^(무형자산|유형자산|사용권자산|투자부동산|영업권|관계기업.*|지분법.*|종속(기업|회사).*)손상(차손|환입)', how='sum'),
        adj('주식보상비용', r'주식보상비용|주식선택권|주식기준보상'),
        adj('대손상각비 조정', r'대손(상각비|충당금)'),
        adj('재고자산평가·폐기손실', r'재고자산평가', r'재고자산폐기', how='sum'),
        adj('유·무형자산 처분손익', r'^유형자산처분(손실|이익|손익)', r'^무형자산처분(손실|이익|손익)', how='sum'),
        adj('금융손익 조정', r'^금융수익(\(이자수익\))?$', r'^금융(비용|원가)(\(이자비용\))?$'),
        adj('공정가치·파생상품 손익', r'공정가치.*(평가|처분)(손실|이익|손익)',
            r'^(?!.*공정가치)금융(상품|자산|부채).*(처분|평가)(이익|손실|손익)', r'^파생상품.*(이익|손실|손익)$', how='sum'),
        adj('충당부채 전입 등', r'판매보증', r'(충당부채|환불부채)(전입|환입)', r'^환불자산평가', how='sum'),
        adj('투자자산처분손익', r'^(관계기업|공동기업|종속(기업|회사)|지분법|매각예정).*처분(이익|손실|손익)', how='sum'),
        R('  └ [차액] 그 외 (공시 조정 소계 − 위 항목)', key='미분류 비현금조정',
          src=F(f'IF({{조정합계}}<>"",{{조정합계}}-({explicit}),'
                f'IF(AND({{영업창출현금}}<>"",{{운전자본세부합계}}<>""),'
                f'{{영업창출현금}}-{m("CF_당기순이익")}-{{운전자본세부합계}}-({explicit}),0))')),
        R(None),
    ]

    # ── 투자활동: 기타 = 공시 투자CF − 유·무형자산 취득·처분 ──
    inv = lambda *pats, **kw: cf(*pats, how='sum', region='INV', **kw)
    inv_parts = [
        ('금융상품·금융자산 순투자',
         inv(r'^(\(?(유동|비유동|단기|장기|장단기)\)?)?(기타)?(금융자산|금융상품|투자자산|투자증권|예치금|금융기관예치금)',
             r'^(단기|장기)?금융(기관)?예치금', r'^상각후원가', r'^단기상각후원가', r'당기-?손익?.*(공정가치|인식)',
             r'^공정가치측정금융자산', r'기타포괄.*공정가치', r'^(정기)?예(적)?금',
             r'^기타(유동|비유동|단기|장기)?(금융자산|금융상품|투자자산)', r'^매도가능', r'^만기보유',
             r'^(유동|비유동|단기|장기)?(채무|지분)?증권', r'^금융자산\(?(유동|비유동)\)?', exclude=r'처분손익|평가'), 'c_INV_fin'),
        ('관계·종속기업 투자, 사업결합·양도',
         inv(r'(관계기업|공동기업|지분법).*(취득|증가|처분|감소)', r'종속(기업|회사)', r'사업결합', r'^영업권의?(취득|증가)', r'지배력(의)?(획득|상실)', r'합병',
             r'매각예정', r'사업양도|영업양도|영업양수도|처분자산집단|중단영업|연결범위(의)?변동'), 'c_INV_sub'),
        ('대여금·보증금·채권', inv(r'대여금', r'보증금', r'^(장기성)?기타(유동|비유동|장기|단기)?(수취)?채권', r'리스채권'), 'c_INV_loan'),
        ('투자부동산·사용권자산', inv(r'^투자부동산', r'^사용권자산'), 'c_INV_prop'),
        ('정부보조금·배당금 수취·파생상품 등', inv(r'정부보조금', r'배당금.*(수취|수령|수입)', r'파생상품', r'^기타비유동자산', r'^기타투자활동', r'^기타.*투자.*현금'), 'c_INV_misc'),
    ]
    psum = '+'.join('{%s}' % k for _, _, k in inv_parts) + '+{r_INV}'
    major = '+'.join(m(k) for k in ('유형자산 취득', '유형자산 처분', '무형자산 취득', '무형자산 처분'))
    inv_rows = [R('투자현금흐름', header=True),
                R('기타투자활동 (= 공시 투자CF − 유·무형자산 취득·처분)',
                  F(f'IF({{공시_ICF}}="",{psum},{{공시_ICF}}-({major}))'), key='기타투자활동', bold=True)]
    inv_rows += [R('  └ ' + lab, src, key=k) for lab, src, k in inv_parts]
    inv_rows += [R('  └ 그 외 공시 계정 합', rest(('CF',), 'INV', ax), key='r_INV'),
                 R('  └ 그 중 최대 단일 계정(누적)', FS(sj=('CF',), region='INV', how='restmax', axis=ax, balance=True), key='x_INV'),
                 R('[검증] 차감 − 내역 합', F(f'{{기타투자활동}}-({psum})'), key='d_INV', flag=10000 / UNIT_MULT.get(cfg.unit, 1000))]
    if not Q:
        inv_rows += [R(None), R('유형자산 처분 비율', F(f"{m('유형자산 처분')}/{m('유형자산 취득')}"), fmt='pct'),
                     R('유형자산 Net CAPEX', F(f"{m('유형자산 취득')}+{m('유형자산 처분')}"))]

    # ── 재무활동: 기타 = 공시 재무CF − 차입·상환·리스·배당 ──
    fin = lambda *pats, **kw: cf(*pats, how='sum', region='FIN', **kw)
    fin_parts = [
        ('유상증자·주식발행(발행비 차감)', fin(r'^유상증자', r'^주식의?발행', r'주식선택권.*행사', r'^신주', r'우선주(의)?발행',
                                             r'청약증거금', r'발행비', exclude=r'종속(기업|회사)|부채|사채'), 'c_FIN_eq'),
        ('자기주식', fin(r'자기주식', r'^주식의?(취득|상환)'), 'c_FIN_tre'),
        ('비지배지분 거래', fin(r'비지배', r'연결자본거래', r'종속(기업|회사).*(유상증자|소유지분|자기주식|유상감자)'), 'c_FIN_nci'),
        ('이자 지급(재무활동 분류)', fin(r'이자.*(지급|납부)'), 'c_FIN_int'),
        ('정부보조금·보증금·파생상품·신종자본증권 등', fin(r'정부보조금', r'보증금', r'파생상품', r'신종자본|영구채|하이브리드',
                                                      r'^기타재무활동', r'^기타.*재무.*현금', r'미지급금', exclude=r'이자'), 'c_FIN_misc'),
    ]
    fkeys = ['단기차입부채 차입', '장기차입부채 차입', '단기차입부채 상환', '장기차입부채 상환', '리스료 납부', '배당금 지급'] \
        + ([] if Q else ['유동성장기차입부채 상환'])
    psum = '+'.join('{%s}' % k for _, _, k in fin_parts) + '+{r_FIN}'
    fin_rows = [R(None), R('재무현금흐름', header=True),
                R('기타재무활동 (= 공시 재무CF − 차입·상환·리스·배당)',
                  F(f"IF({{공시_FCF}}=\"\",{psum},{{공시_FCF}}-({'+'.join(m(k) for k in fkeys)}))"), key='기타재무활동', bold=True)]
    fin_rows += [R('  └ ' + lab, src, key=k) for lab, src, k in fin_parts]
    fin_rows += [R('  └ 그 외 공시 계정 합', rest(('CF',), 'FIN', ax), key='r_FIN'),
                 R('  └ 그 중 최대 단일 계정(누적)', FS(sj=('CF',), region='FIN', how='restmax', axis=ax, balance=True), key='x_FIN'),
                 R('[검증] 차감 − 내역 합', F(f'{{기타재무활동}}-({psum})'), key='d_FIN', flag=10000 / UNIT_MULT.get(cfg.unit, 1000))]
    # 기타 구간(기타 행 ~ [검증] 행): 차감 ≠ 내역 합이면 바탕 주황
    tol = f'{10000 / UNIT_MULT.get(cfg.unit, 1000):g}'
    for rows in (bsd, inv_rows, fin_rows):
        for i, r in enumerate(rows):
            if not (r.key or '').startswith('d_'):
                continue
            cond = (f'ABS(N({{{r.key}}}))>{tol}',)
            j = i
            while j >= 0:                              # [검증] 행 → 위로 '└' 내역 행들 → 기타 행(굵게)까지
                rows[j].warn = cond
                if j < i and not rows[j].label.startswith('  └'):
                    break
                j -= 1
    return {'bs': bsd, 'adj': adj_rows, 'inv': inv_rows, 'fin': fin_rows}


def _check_blocks(cfg=None, has_seg=True):
    """① 공시 합계 vs 시트 수식 합계 — '차이'가 0이 아니면 세부 행(정규식) 보강 필요.
    ② 커버리지 — 미분류 잔여(어느 행에도 안 잡혀 '미분류'로 들어간 금액)와 기준 대비 비중.
       합계는 맞더라도 비중이 크면 패턴 보강 대상 ('미매핑 계정' 시트에 계정 목록)."""
    th = getattr(cfg, 'cover_flag', 0.01)
    core = getattr(cfg, 'detail', 'core') == 'core'
    ws_th = getattr(cfg, 'warn_single', 0.03)
    judge = {'A': [], 'Q': []}          # 판정에 넣을 (키, 임계)
    tol = 10000 / UNIT_MULT.get(getattr(cfg, 'unit', '천원'), 1000)   # 금액 차이 허용: 1만원 (원 단위 반올림 차이)
    items = [   # (이름, 공시 소스, 시트 키)
        ('영업이익', is_(r'^영업이익', ids=('dart_OperatingIncomeLoss',)), '영업이익'),
        ('당기순이익', is_(r'^(연결)?(당기|분기|반기)순(이익|손익|손실)', ids=('ifrs-full_ProfitLoss',)), '당기순이익'),
        ('유동자산', bs(r'^유동자산', ids=('ifrs-full_CurrentAssets',)), '유동자산'),
        ('비유동자산', bs(r'^비유동자산', ids=('ifrs-full_NoncurrentAssets',)), '비유동자산'),
        ('자산총계', bs(r'^자산총계', ids=('ifrs-full_Assets',)), '총자산'),
        ('유동부채', bs(r'^유동부채', ids=('ifrs-full_CurrentLiabilities',)), '유동부채'),
        ('비유동부채', bs(r'^비유동부채', ids=('ifrs-full_NoncurrentLiabilities',)), '비유동부채'),
        ('부채총계', bs(r'^부채총계', ids=('ifrs-full_Liabilities',)), '총부채'),
        ('자본총계', bs(r'^자본총계', ids=('ifrs-full_Equity',)), '총자본'),
        ('영업활동현금흐름', cf(r'^영업활동', ids=('ifrs-full_CashFlowsFromUsedInOperatingActivities',)), '영업활동현금흐름'),
        ('투자활동현금흐름', cf(r'^투자활동', ids=('ifrs-full_CashFlowsFromUsedInInvestingActivities',)), '투자활동현금흐름'),
        ('재무활동현금흐름', cf(r'^재무활동', ids=('ifrs-full_CashFlowsFromUsedInFinancingActivities',)), '재무활동현금흐름'),
        ('기말현금', cf(r'^(당|분|반)?기말(의)?현금', balance=True, ids=('dart_CashAndCashEquivalentsAtEndOfPeriodCf',)),
         '기말현금'),
    ]
    blocks = []
    for ax, sheet, title in (('A', A_MAIN, '검증(연간)'), ('Q', Q_MAIN, '검증(분기)')):
        rows = []
        for name, src, key in items:
            rows += [Row(f'{name} (공시)', src, key=f'{ax}_{name}_r'),
                     Row(f'{name} (시트)', F(f'{{{sheet}!{key}}}'), key=f'{ax}_{name}_s'),
                     Row('차이', F(f'{{{ax}_{name}_s}}-{{{ax}_{name}_r}}'), key=f'{ax}_{name}_d', bold=True, flag=tol)]
            judge[ax].append((f'{ax}_{name}_d', tol))
        blocks.append(Block(title + ' — 차이 = 시트 − 공시 (0이 정상)', rows, ax, est=False))
    if core:
        for ax, D, title in (('A', A_DET, '기타 내역 정합(연간)'), ('Q', Q_DET, '기타 내역 정합(분기)')):
            rows = []
            for reg, name in (('CA', '기타 유동자산'), ('NCA', '기타비유동자산'), ('CL', '기타유동부채'),
                              ('NCL', '기타비유동부채'), ('INV', '기타투자활동'), ('FIN', '기타재무활동')):
                rows.append(Row(f'{name}: 차감 − 내역 합', F(f'{{{D}!d_{reg}}}'), key=f'{ax}_d_{reg}', bold=True, flag=tol))
                judge[ax].append((f'{ax}_d_{reg}', tol))
            blocks.append(Block(title + ' — 0이 아니면 한 계정이 두 행에 잡혔거나 부호 오류', rows, ax, est=False))
    for ax, M, D, title in (('A', A_MAIN, A_DET, '커버리지(연간)'), ('Q', Q_MAIN, Q_DET, '커버리지(분기)')):
        cov = [   # (이름, 미분류 셀, 기준 셀, 임계)
            ('유동자산 미분류', f'{{{D}!r_CA}}', f'{{{M}!총자산}}', th),
            ('비유동자산 미분류', f'{{{D}!r_NCA}}', f'{{{M}!총자산}}', th),
            ('유동부채 미분류', f'{{{D}!r_CL}}', f'{{{M}!총자산}}', th),
            ('비유동부채 미분류', f'{{{D}!r_NCL}}', f'{{{M}!총자산}}', th),
            ('자본 미분류', f'{{{M}!r_EQ}}', f'{{{M}!총자산}}', th),
            ('영업외 미분류', f'{{{M}!영업외미분류}}', f'{{{M}!세전이익}}', th * 5),
            ('미분류 비현금조정', f'{{{D}!미분류 비현금조정}}', f'{{{M}!영업활동현금흐름}}', th * 5),
            ('미분류 운전자본', f'{{{D}!미분류 운전자본}}', f'{{{M}!영업활동현금흐름}}', th * 5),
            # 투자·재무CF는 분기 구간 합계가 작으면 비중이 과장되므로 총자산 대비
            ('투자활동 미분류', f'{{{D}!r_INV}}', f'{{{M}!총자산}}', th),
            ('재무활동 미분류', f'{{{D}!r_FIN}}', f'{{{M}!총자산}}', th),
        ] + ([('매출 세그먼트 기타', f'{{{D}!매출_기타}}', f'{{{M}!매출액}}', 0.05)] if has_seg else [])
        cov += [('판관비 주석 합계 − 판관비', f'{{{D}!sga_주석차이}}', f'{{{M}!판관비}}', 0.005),
                ('성격별 비용 주석 합계 − (매출원가+판관비)', f'{{{D}!cost_주석차이}}', f'{{{M}!매출액}}', 0.005)]
        if core:     # '그 외' 계정 중 최대 단일 계정 — 주요 항목이 이름 차이로 기타에 숨었는지
            cov += [(f'{nm} 그 외 최대 단일 계정', f'{{{D}!x_{reg}}}', f'{{{M}!총자산}}', ws_th)
                    for reg, nm in (('CA', '유동자산'), ('NCA', '비유동자산'), ('CL', '유동부채'), ('NCL', '비유동부채'),
                                    ('INV', '투자활동'), ('FIN', '재무활동'))]
        rows = []
        for k, (name, ref, base, t) in enumerate(cov):
            rows += [Row(name, F(ref), key=f'{ax}_cov{k}'),
                     Row('기준 대비', F(f'IF(N({base})=0,"",{{{ax}_cov{k}}}/ABS({base}))'), key=f'{ax}_cov{k}_p',
                         fmt='pct', flag=t)]
            if name not in ('미분류 비현금조정', '미분류 운전자본', '매출 세그먼트 기타'):   # 이 셋은 '그 외' 정보용(판정 제외)
                judge[ax].append((f'{ax}_cov{k}_p', t))
        blocks.append(Block(title + f' — 비중이 임계(유동성 {th:.0%} 등) 초과면 강조', rows, ax, est=False))
    # 판정 (맨 위): 위 차이·정합·커버리지 행 중 임계를 넘은 개수
    top = []
    for ax, title in (('A', '판정(연간)'), ('Q', '판정(분기)')):
        cnt = '+'.join(f'(ABS(N({{{k}}}))>{t:g})' for k, t in judge[ax])
        top.append(Block(title + ' — 확인 필요 = 아래 강조(빨강) 칸 수. 0이면 공시 합계와 모두 일치', [
            Row('확인 필요 칸 수', F(cnt), key=f'{ax}_judge_n', bold=True, flag=0),
            Row('판정', F(f'IF({{{ax}_judge_n}}=0,"OK","확인 필요")'), key=f'{ax}_judge', bold=True)], ax, est=False))
    return top + blocks


# ──────────────────────────────────────────────────────────────────────────
# 4. 공시 원문 표 파싱 (parse_note_item 로직의 일반화)
# ──────────────────────────────────────────────────────────────────────────
_NUM_RE = re.compile(r'^[\(△▲\-−]?\s*[\d,]+(\.\d+)?\s*\)?$')
_UNIT_RE = re.compile(r'단위\s*[:：]?\s*(억원|백만원|천원|원)')
_HEAD_RE = re.compile(r'^\s*(\d{1,2}(\.\d{1,2})*\.?|\(\d{1,2}\)|[가-하]\.|[IVX]{1,4}\.|[Ⅰ-Ⅻ]\.)\s*\S')


def _norm(s):
    s = re.sub(r'\s+', '', str(s))
    s = re.sub(r'^[\(\[]?(\d{1,2}|[IVX]{1,4}|[Ⅰ-Ⅻ]|[가-하])[\.\)\]]', '', s)   # '1.', 'Ⅱ.', '(가)' 등 번호
    s = re.sub(r'\(주(석)?[\d,\s]*\)', '', s)                                   # '(주석 12)'
    s = re.sub(r'\((\d{1,2},?)+\)$', '', s)                                       # '자본잉여금(22,24,25)'
    return s


def _to_num(s):
    """'(1,234)'·'△1,234' → -1234, '-' → 0, 숫자 아님 → None."""
    t = str(s).strip().replace(' ', '')
    if t in ('-', '−', '–'):
        return 0.0
    if not _NUM_RE.match(t):
        return None
    neg = t.startswith(('(', '△', '▲', '-', '−'))
    v = float(re.sub(r'[^\d\.]', '', t))
    return -v if neg else v


def _grid(table):
    """<table> → 2차원 문자열 격자 (rowspan/colspan 펼침)."""
    grid, spans = [], {}
    for r, tr in enumerate(table.find_all('tr')):
        row, c = [], 0
        cells = tr.find_all(['td', 'th'])
        while cells or (r, c) in spans:
            if (r, c) in spans:
                row.append(spans.pop((r, c))); c += 1; continue
            cell = cells.pop(0)
            txt = re.sub(r'\s+', ' ', cell.get_text(' ', strip=True))
            rs, cs = int(cell.get('rowspan', 1) or 1), int(cell.get('colspan', 1) or 1)
            for j in range(cs):
                row.append(txt)
                for i in range(1, rs):
                    spans[(r + i, c + j)] = txt
            c += cs
        if row:
            grid.append(row)
    return grid


def _unit_of(text):
    hits = _UNIT_RE.findall(text or '')
    return UNIT_MULT[hits[-1]] if hits else None


def _parse_table(tag, page_unit):
    """표 → {'header': [열 헤더], 'rows': [(정규화 라벨, {열: 값}, [원본 텍스트 셀])], 'unit': 원 환산배수}."""
    grid = _grid(tag)
    if len(grid) < 2:
        return None
    width = max(len(r) for r in grid)
    grid = [r + [''] * (width - len(r)) for r in grid]
    n_head = 0
    for r in grid[:4]:                                    # 숫자 없는 선두 행 = 헤더
        if any(_to_num(x) is not None and x.strip() not in ('-',) for x in r[1:]):
            break
        n_head += 1
    header = [' '.join(dict.fromkeys(grid[i][j] for i in range(n_head) if grid[i][j])) for j in range(width)]
    rows = []
    for r in grid[n_head:]:
        cells = list(dict.fromkeys(x for x in r if _to_num(x) is None and x.strip()))
        vals = {j: _to_num(x) for j, x in enumerate(r) if j > 0 and _to_num(x) is not None}
        if vals:
            rows.append((_norm(''.join(cells)), vals, cells))
    prev = ' '.join(s.strip() for s in reversed(tag.find_all_previous(string=True, limit=12)))
    unit = _unit_of(' '.join(header)) or _unit_of(prev[-300:]) or page_unit or 1.0
    return {'header': header, 'rows': rows, 'unit': unit}


def _pick_value(tbl, label, vals, stock, col_kw):
    """행에서 '당기' 값 열 선택: 전기 제외 → col_kw → (흐름이면) 누적 → 합계 → 첫 숫자."""
    cols = sorted(vals)
    hdr = tbl['header']
    h = lambda j: hdr[j] if j < len(hdr) else ''

    def narrow(cands, pat, keep=True):
        sel = [j for j in cands if bool(re.search(pat, h(j))) == keep]
        return sel or cands
    cols = narrow(cols, r'전기|전분기|전반기|전년|비율|%|종류|구분|과목|비고', keep=False)
    if col_kw:
        cols = narrow(cols, col_kw)
    if not stock:
        cols = narrow(cols, r'누\s*적')
    cols = narrow(cols, r'합\s*계|총\s*계')
    lu = re.search(r'\((억원|백만원|천원|원)\)', label)          # 라벨의 '(백만원)' 표기 우선
    unit = UNIT_MULT[lu.group(1)] if lu else tbl['unit']
    return vals[cols[0]] * unit


def _pick_3m(tbl, label, vals):
    """분·반기 표의 당기 '3개월' 열 값 (없으면 None)."""
    hdr = tbl['header']
    cols = [j for j in sorted(vals) if j < len(hdr) and re.search(r'3\s*개\s*월', hdr[j])
            and not re.search(r'전기|전분기|전반기|전년', hdr[j])]
    if not cols:
        return None
    lu = re.search(r'\((억원|백만원|천원|원)\)', label)
    return vals[cols[0]] * (UNIT_MULT[lu.group(1)] if lu else tbl['unit'])


def _pick_prior(tbl, label, vals):
    """행에서 '전기' 값: 헤더에 전기/전년이 있으면 그 열, '제N기' 열들이면 두 번째 기수 열. 판별 불가면 None."""
    cols = sorted(vals)
    hdr = tbl['header']
    h = lambda j: hdr[j] if j < len(hdr) else ''
    cols = [j for j in cols if not re.search(r'비율|%|종류|구분|과목|비고', h(j))]
    prev = [j for j in cols if re.search(r'전기|전년', h(j)) and not re.search(r'전전', h(j))]
    if not prev:
        terms = [j for j in cols if re.search(r'제\s*\d+\s*기', h(j))]
        prev = terms[1:2]
    if not prev:
        return None
    lu = re.search(r'\((억원|백만원|천원|원)\)', label)
    return vals[prev[0]] * (UNIT_MULT[lu.group(1)] if lu else tbl['unit'])


# ──────────────────────────────────────────────────────────────────────────
# 5. 파이프라인
# ──────────────────────────────────────────────────────────────────────────
# 구간 합계·소계 계정명 (미분류 잔여 산출에서 제외)
_TOTAL_NM = (r'총계|합계|^자산$|^부채$|^자본$|^총(자산|부채|자본)$|^(당|전)(반|분)?기(말|초)$|^(유동|비유동)(자산|부채)(계)?$|^자본(계|총계)?$|^지배기업|^부채(와|및|와자본|및자본)'
             r'|^(영업|투자|재무)활동|^현금및현금성자산의?(순)?(증가|감소|증감)|^기초|^기말|^(분|반)기말')
# 위치와 무관하게 자본으로 볼 계정
_EQ_NM = (r'^(연결)?자본잉여금$|^자본금$|^(보통주|우선주)자본금$|^주식발행초과금$|^(미처분)?이익잉여금|^기타자본구성요소$|^자본조정$'
          r'|^기타포괄손익누계액$|^기타불입자본$|^자기주식$|^비지배(주주)?지분$|^지배기업(의)?소유주(지분|에게귀속되는자본)'
          r'|^지배(주주)?지분$|^기타자본(항목|구성요소)?$')
# 손익 참고목록에서 뺄 소계·주당·귀속 계정
_OCI_ID = r'ComprehensiveIncome|BeforeTax$|NetOfTax|Reclassif|Remeasurement|ExchangeDifferences|CashFlowHedges'
_PL_SKIP = (r'재측정|환산손익|환산차이|자본변동|법인세효과|재분류|위험회피|주당|포괄|귀속|지배|비지배|매출총이익|영업이익|순이익|순손익|순손실|계속영업|차감전|세전|^조정|자산부채|창출'
            r'|^당기순|^(분|반)기순')


_REGION_TOTAL = {   # 구간 합계 계정 (id, 이름)
    'CA': ('ifrs-full_CurrentAssets', r'^유동자산(합계|계)?$'),
    'NCA': ('ifrs-full_NoncurrentAssets', r'^비유동자산(합계|계)?$'),
    'CL': ('ifrs-full_CurrentLiabilities', r'^유동부채(합계|계)?$'),
    'NCL': ('ifrs-full_NoncurrentLiabilities', r'^비유동부채(합계|계)?$'),
    'EQ': ('ifrs-full_Equity', r'^자본(총계|합계|계)?$'),
}


def _region_total(df, src):
    """구간 공시 합계 값. BS는 합계 계정(id·이름), CF 투자·재무는 구간 첫 행(구간 합계). 없으면 None."""
    if src.sj == ('BS',) and src.region in _REGION_TOTAL:
        aid, pat = _REGION_TOTAL[src.region]
        b = df[(df['sj_div'] == 'BS') & df['amt'].notna()]
        h = b[b['account_id'] == aid]
        if not len(h):
            h = b[b['nm'].str.contains(pat, regex=True)]
        return float(h['amt'].iloc[0]) if len(h) else None
    if src.sj == ('CF',):
        sec = df[(df['sj_div'] == 'CF') & (df['region'] == src.region)]
        if len(sec) and pd.notna(sec['amt'].iloc[0]) and re.search(r'^(투자|재무|영업)활동', sec['nm'].iloc[0]):
            return float(sec['amt'].iloc[0])
    return None


def _fs_hits(df, src):
    """FS 소스가 잡는 계정 인덱스 (hits, neg)."""
    d = df[df['sj_div'].isin(src.sj)]
    if not len(d) or src.how in ('rest', 'restmax'):
        return [], []
    d = d.assign(_o=d['sj_div'].map({x: i for i, x in enumerate(src.sj)})).sort_values(['_o', 'ord_n'], kind='stable')
    dn = d if src.region is None else d[d['region'] == src.region]
    if src.exclude and len(dn):
        dn = dn[~dn['nm'].map(lambda x: bool(re.search(src.exclude, x))).astype(bool)]
    hits = []
    for aid in src.ids:
        h = d[d['account_id'] == aid]
        if len(h):
            hits.append(h.index[0])
            if src.how == 'first':
                break
    if not hits or src.how == 'sum':
        for pat in src.nm:
            h = dn[dn['nm'].map(lambda x: bool(re.search(pat, x))) & ~dn.index.isin(hits)]
            if len(h):
                if src.how == 'first':
                    hits.append(h.index[0])
                    break
                hits.extend(h.index)                    # sum: 패턴에 맞는 계정 전부
    if not hits and src.alt:            # 합계 계정이 없을 때만 구성 계정으로 (부모·자식 동시 공시 시 중복 방지)
        for pat in src.alt:
            h = dn[dn['nm'].map(lambda x: bool(re.search(pat, x))) & ~dn.index.isin(hits)]
            hits.extend(h.index)
    if src.solo and hits:
        kids = _children_cached(df, src.sj)
        sub = {k for v in kids.values() for k in v}
        hits = [h for h in hits if h not in sub]
    if src.how == 'sum' and len(hits) > 1:
        # 합계 계정과 그 구성 계정이 함께 잡히면 구성(자식) 계정은 제외 (예: 판매비와관리비 + 그 아래 연구개발비)
        kids = _children_cached(df, src.sj)
        sub = {k for p in hits for k in kids.get(p, [])}
        hits = [h for h in hits if h not in sub]
    neg = []
    if src.how == 'sum':
        for pat in src.neg:
            h = dn[dn['nm'].map(lambda x: bool(re.search(pat, x))) & ~dn.index.isin(hits + neg)]
            neg.extend(h.index)
        if src.solo and neg:
            sub = {k for v in _children_cached(df, src.sj).values() for k in v}
            neg = [h for h in neg if h not in sub]
    return hits, neg


def _children_cached(df, sj):
    cache = df.attrs.setdefault('_kids', {})
    if sj not in cache:
        d = df[df['sj_div'].isin(sj)]
        d = d.assign(_o=d['sj_div'].map({x: i for i, x in enumerate(sj)})).sort_values(['_o', 'ord_n'], kind='stable')
        cache[sj] = _children(d)
    return cache[sj]


def _children(sec):
    """연속한 다음 행들의 합이 자기 금액과 같으면 그 행들을 자식으로 봄 (예: 자본금 = 보통주자본금 + 우선주자본금).
    반환 {부모 인덱스: [자식 인덱스]}."""
    idx, amt = list(sec.index), sec['amt'].tolist()
    out, taken = {}, set()
    for p in range(len(idx)):
        a = amt[p]
        if idx[p] in taken or pd.isna(a) or a == 0:
            continue
        tol = max(1e6, abs(a) * 1e-6)
        run = 0.0
        for k in range(p + 1, min(p + 13, len(idx))):
            if pd.isna(amt[k]):
                break
            run += amt[k]
            if k - p >= 2 and abs(run - a) <= tol:
                kids = idx[p + 1:k + 1]
                out[idx[p]] = kids
                taken.update(kids)
                break
    return out


def _bs_total_first(df):
    """재무상태표 구간 합계가 구간 아래에 오는 배치(현금…→'유동자산 합계')를 표준 배치로 재배열.
    판별(금액 기준): 첫 '유동자산' 합계 행 바로 위 계정들의 합이 그 금액과 같고, 아래 계정들의 합은 다를 때만."""
    bs = list(df.index[df['sj_div'] == 'BS'])
    if not bs:
        return df
    pat = r'^(유동|비유동)(자산|부채)(합계|계)?$'
    sep = r'총계|합계$|^자산$|^부채$|^자본(계)?$'
    tot = [i for i in bs if re.search(pat, df.at[i, 'nm'])]
    if not tot:
        return df

    def run_sum(rng):
        v = 0.0
        for i in rng:
            if re.search(pat, df.at[i, 'nm']) or re.search(sep, df.at[i, 'nm']):
                break
            if pd.notna(df.at[i, 'amt']):
                v += df.at[i, 'amt']
        return v
    t0, pos = tot[0], bs.index(tot[0])
    amt = df.at[t0, 'amt']
    if pd.isna(amt) or amt == 0:
        return df
    tol = max(1e6, abs(amt) * 1e-4)
    above, below = run_sum(reversed(bs[:pos])), run_sum(bs[pos + 1:])
    if not (abs(above - amt) <= tol and abs(below - amt) > tol):
        return df
    df = df.copy()
    order = list(df.index)
    start = bs[0]
    for t in tot:
        while start in bs and start < t and re.search(sep, df.at[start, 'nm']):
            start = bs[bs.index(start) + 1]
        order.remove(t)
        order.insert(order.index(start), t)
        df.at[t, 'ord_n'] = df.at[start, 'ord_n'] - 0.5
        after = [i for i in bs if i > t]
        if not after:
            break
        start = after[0]
    return df.loc[order].reset_index(drop=True)


_CF_END_NM = (r'^초인플레이션|^현금및현금성자산의?(순)?(증가|감소|증감)|^현금의?(순)?(증가|감소|증감)|^기초|^기말|^(분|반)기말'
              r'|환율변동(효과|으로)|^외화환산(으로인한|효과)|^현금및현금성자산(에대한|의)?환율|환산차이로인한|^현금의변동'
              r'|^매각예정분류$')
_CF_CLASS = [   # (구간, account_id 정규식, 계정명 정규식) — 이름/ID로 본 현금흐름 구간
    ('FIN', r'FinancingActivities|Borrowings|Bonds|DividendsPaid|LeaseLiabilities|TreasuryShares|Noncontrolling',
     r'차입|사채|배당금(의)?지급|리스부채|자기주식|비지배|유상증자|주식의?발행|신종자본|전환우선주|임대보증금|예수보증금'),
    ('INV', r'InvestingActivities|PurchaseOf|ProceedsFromSales|Loans|Deposits|FinancialInstruments|ObtainingControl',
     r'취득|처분|금융자산|금융상품|대여금|보증금|정부보조금|사업결합|매각예정|투자자산|예치금|리스채권'),
    ('OP', r'OperatingActivities|CashFlowsFromUsedInOperations|IncomeTaxesPaid',
     r'창출|법인세|이자의?(수취|수입)'),
]


def _cf_class(aid, nm):
    if re.search(r'(손익|이익|손실|비용|수익|차익|차손)(에대한)?(조정)?$|[가-힣]조정$', nm) and not re.search(r'(증가|감소)\)조정$', nm):
        # 영업CF 조정 항목(처분손실·평가이익·'…조정' 등)은 판별 안 함
        return None
    for reg, ip, npat in _CF_CLASS:
        if re.search(ip, aid) or re.search(npat, nm):
            return reg
    return None


def _cf_regions_by_name(df):
    df = _cf_adj_to_op(df)
    return _cf_regions_by_name_(df)


def _cf_adj_to_op(df):
    """투자·재무 구간에 끼어든 영업CF 조정 항목(XBRL 'AdjustmentsFor…' 손익 요소, '…조정' 계정)을 영업으로.
    (API 순서가 account_id 알파벳순인 공시에서 조정 행이 투자활동 뒤에 붙는 경우)"""
    cf = df[(df['sj_div'] == 'CF') & df['region'].isin(['INV', 'FIN'])]
    if not len(cf):
        return df
    aid = cf['account_id'].astype(str)
    adj = (((aid.str.contains(r'AdjustmentsFor') & ~aid.str.contains(r'IncreaseDecrease|DecreaseIncrease'))
            & cf['nm'].str.contains(r'(손익|이익|손실|비용|수익|상각비|손상차손)(조정)?$|조정$', regex=True))
           | cf['nm'].str.contains(r'(손익|이익|손실|비용|수익|상각비|손상차손)(에대한)?조정$', regex=True))
    if adj.any():
        df = df.copy()
        df.loc[cf.index[adj], 'region'] = 'OP'
    return df


def _cf_regions_by_name_(df):
    """현금흐름표 ord가 뒤섞인 공시(구간 합계와 구성 계정이 인접하지 않음) 보정:
    위치로 붙인 구간과 이름/ID로 본 구간이 3건 이상 어긋나면 이름/ID 기준으로 다시 붙인다(판별 불가는 위치 유지)."""
    cf = df.index[df['sj_div'] == 'CF']
    if not len(cf):
        return df
    heads = {i: r for i in cf for r, p in (('OP', r'^영업활동'), ('INV', r'^투자활동'), ('FIN', r'^재무활동'))
             if re.search(p, df.at[i, 'nm'])}
    conflicts, guess = 0, {}
    for i in cf:
        if i in heads:
            continue
        if re.search(_CF_END_NM, df.at[i, 'nm']):
            guess[i] = 'END'
            continue
        g = _cf_class(str(df.at[i, 'account_id']), df.at[i, 'nm'])
        guess[i] = g
        if g and g != df.at[i, 'region']:
            conflicts += 1
    if conflicts < 3:
        return df
    df = df.copy()
    order = sorted(guess, key=lambda i: df.at[i, 'ord_n'])
    for i in order:                        # 조정·운전자본 성격 계정(손익·증감·조정)은 영업활동
        if guess[i] is None and re.search(r'(손익|이익|손실|비용|수익|조정|차익|차손)$|\(감소\)$|\(증가\)$', df.at[i, 'nm']):
            guess[i] = 'OP'
    for k, i in enumerate(order):          # 판별 불가 계정 → ord상 가장 가까운 판별 계정의 구간
        if guess[i] is None:
            for d in range(1, len(order)):
                near = [guess[order[j]] for j in (k - d, k + d) if 0 <= j < len(order)
                        and guess[order[j]] not in (None, 'END')]
                if near:
                    guess[i] = near[0]
                    break
    for i, g in guess.items():
        df.at[i, 'region'] = g or df.at[i, 'region']
    for i, r in heads.items():
        df.at[i, 'region'] = r
    # 구간 합계(머리)가 구간 맨 앞에 오도록 ord 재배치: 머리 → 같은 구간 계정 (원래 순서 유지)
    rank = {'OP': 0, 'INV': 1, 'FIN': 2, 'END': 3, None: 4}
    sub = df.loc[cf].copy()
    sub['_r'] = sub['region'].map(lambda x: rank.get(x, 4))
    sub['_h'] = [0 if i in heads else 1 for i in sub.index]
    sub = sub.sort_values(['_r', '_h', 'ord_n'], kind='stable')
    base = float(df.loc[cf, 'ord_n'].min())
    df.loc[sub.index, 'ord_n'] = [base + k for k in range(len(sub))]
    df = df.sort_values(['sj_div', 'ord_n'], kind='stable').reset_index(drop=True)
    return df


def _fix_equity_method_sign(df):
    """지분법손익 부호 정규화. 'dart_LossesOfAssociates…'(손실 요소)로 공시하면서 이름은 '지분법손익'인 경우
    손실이 양수로 실리는 일이 있다. 세전이익 = 영업이익+금융수익−금융비용+기타수익−기타비용+지분법손익
    항등식이 부호를 뒤집었을 때만 맞으면 뒤집는다."""
    pl = df[df['sj_div'].isin(['IS', 'CIS'])]
    if not len(pl):
        return df
    pl = pl[pl['sj_div'] == pl['sj_div'].iloc[0]] if (pl['sj_div'] == 'IS').any() and (pl['sj_div'] == 'CIS').any() else pl
    aid = pl['account_id'].astype(str)

    def one(pat, by='id'):
        h = pl[aid.str.contains(pat, regex=True)] if by == 'id' else pl[pl['nm'].str.contains(pat, regex=True)]
        return (h.index[0], h['amt'].iloc[0]) if len(h) and pd.notna(h['amt'].iloc[0]) else (None, None)
    parts = [one(r'dart_OperatingIncomeLoss$'), one(r'ifrs-full_FinanceIncome$'), one(r'ifrs-full_FinanceCosts$'),
             one(r'dart_OtherGains$'), one(r'dart_OtherLosses$')]
    _, pbt = one(r'ifrs-full_ProfitLossBeforeTax$')
    ie, eq = one(r'ShareOfProfitLossOfAssociates|AssociatesAndJointVenturesAccountedForUsingEquityMethod$')
    if ie is None:
        ie, eq = one(r'지분법.*(손익|이익|손실)', by='nm')
    if pbt is None or ie is None or any(v is None for _, v in parts):
        return df
    base = parts[0][1] + parts[1][1] - parts[2][1] + parts[3][1] - parts[4][1]
    tol = max(5e6, abs(pbt) * 1e-6)
    if abs(base + eq - pbt) > tol and abs(base - eq - pbt) <= tol:
        df.loc[df['account_id'] == df.at[ie, 'account_id'], 'amt'] *= -1
    return df


def _cf_total_first(df):
    """구간 합계가 아래에 오는 현금흐름표('투자활동순현금흐름 합계' 등)를 표준 배치(합계가 구간 맨 위)로 재배열."""
    cf = df.index[df['sj_div'] == 'CF']
    tot = [i for i in cf if re.search(r'^(영업|투자|재무)활동.*합계$', df.at[i, 'nm'])]
    if not tot:
        return df
    df = df.copy()
    order, start = list(df.index), cf[0]
    for t in tot:
        order.remove(t)
        order.insert(order.index(start), t)
        df.at[t, 'ord_n'] = df.at[start, 'ord_n'] - 0.5      # 이후 ord_n 정렬에서도 합계가 구간 맨 위
        # 다음 구간 시작 = 원래 합계 바로 다음 행
        after = [i for i in cf if i > t]
        start = after[0] if after else None
        if start is None:
            break
    return df.loc[order].reset_index(drop=True)


def _fix_cf_signs(df):
    """CF 유출 계정 부호 정규화.
    일부 기업(삼성전자 등)은 API에 '취득·지급·상환' 유출액을 양수로 싣는다(XBRL Payments/Purchase 요소의 양수 관례).
    한 보고서 안에서도 표준계정은 양수·비표준계정은 음수로 섞이는 경우가 있어, 구간(OP/INV/FIN)별로
    '양수인 유출 계정' 중 어떤 것을 뒤집어야 구간 합계(공시 소계)와 맞는지 부분집합 탐색으로 결정한다.
    맞는 조합이 없으면(소계 행이 섞인 표 등) 표준 유출 계정 과반이 양수일 때만 그 계정들을 뒤집는다."""
    cf = df[df['sj_div'] == 'CF']
    if not len(cf):
        return df
    aid = cf['account_id'].astype(str)
    # id가 유출이어도 이름이 명백한 유입이면 유입 (예: CashFlowsUsedIn… '연결범위변동에 따른 현금유입')
    in_nm = r'유입|의수취|수취액|수령|회수|처분|환급|받은'
    by_id = aid.str.contains(_CF_OUT_ID, regex=True) & ~cf['nm'].str.contains(in_nm, regex=True)
    by_nm = (cf['nm'].str.contains(_CF_OUT_NM, regex=True) & ~cf['nm'].str.contains(_CF_NET_NM, regex=True)
             & ~aid.str.contains(r'Proceeds|Received|Inflow|Increase', regex=True))
    # 투자활동에서 자산의 '증가'(보증금·대여금·예치금의 증가 등)는 유출
    by_inv = ((cf['region'] == 'INV') & cf['nm'].str.contains(r'의?증가$', regex=True)
              & ~cf['nm'].str.contains(_CF_NET_NM, regex=True) & ~cf['nm'].str.contains(in_nm, regex=True))
    out = by_id | by_nm | by_inv
    flip = set()
    # '현금유입'/'현금유출' 소계 아래에 구성 계정을 나열하는 배치(LG화학 등): 유출 소계와 그 자식은 유출(음수)로,
    # 소계 자체는 구간 합산에서 제외
    parents = set()
    for reg in ('INV', 'FIN'):
        sec = cf[cf['region'] == reg].iloc[1:]
        for p, kids in _children(sec).items():
            parents.add(p)
            if re.search(r'유출', df.at[p, 'nm']) and df.at[p, 'amt'] > 0:
                df.loc[[p] + list(kids), 'amt'] = -df.loc[[p] + list(kids), 'amt'].abs()
    cf = df[df['sj_div'] == 'CF']
    for reg in ('OP', 'INV', 'FIN'):
        sec = cf[cf['region'] == reg]
        if len(sec) < 2 or pd.isna(sec['amt'].iloc[0]):
            continue
        total, mem = sec['amt'].iloc[0], sec.iloc[1:]
        mem = mem[~mem.index.isin(parents) & ~mem['nm'].str.contains(_CF_SUBTOTAL, regex=True)]
        direct = r'창출|^이자(의)?(지급|수취|수입|납부)|^배당금(의)?(수취|수입|수령)|^법인세(의)?(납부|환급|지급|부담)|^법인세납부'
        if reg == 'OP' and mem['nm'].str.contains(r'영업(에서|으로부터|활동에서)창출|영업으로인한현금').any():
            # '영업에서 창출된 현금' 소계가 있으면 구간 = 소계 + 이자·배당·법인세 (조정·운전자본 세부는 소계의 구성)
            mem = mem[mem['nm'].str.contains(direct, regex=True)]
        elif reg == 'OP':
            # 창출 소계가 없으면: 순이익 + '조정' 소계 + '자산부채 변동' 소계 + 직접 항목 (두 소계가 다 있을 때)
            maid = mem['account_id'].astype(str)
            adj_t = maid.str.contains('AdjustmentsForReconcileProfitLoss') | mem['nm'].str.contains(_ADJ_TOTAL_NM, regex=True)
            wc_t = (maid.str.contains('AdjustmentsForAssetsLiabilities') | mem['nm'].str.contains(_WC_SUBTOTAL, regex=True))
            ni = maid.str.contains(r'ifrs-full_ProfitLoss$') | mem['nm'].str.contains(r'^(당기|분기|반기)(연결)?순(이익|손익|손실)', regex=True)
            if adj_t.any() and wc_t.any():
                mem = mem[adj_t | wc_t | ni | mem['nm'].str.contains(direct, regex=True)]
        mem = mem[mem['amt'].notna()]
        pos = [i for i in mem.index if mem.at[i, 'amt'] > 0]
        strict = [i for i in pos if out[i]]
        # 모호 후보: '증감'·'순증가(감소)'처럼 방향이 이름에 없는 계정 (명백한 유입 계정은 제외)
        # 투자활동에서 '…증가'는 자산 증가 = 유출이므로 유입 판정에서 제외 (재무활동 '차입금의 증가'는 유입)
        in_re = _CF_IN_NM.replace('|증가$', '') if reg == 'INV' else _CF_IN_NM
        amb = [i for i in pos if not out[i] and not re.search(in_re, mem.at[i, 'nm'])
               and not re.search(r'Proceeds|Received|Inflow', str(mem.at[i, 'account_id']))]
        # 이름이 유입인데 음수로 실린 계정 (예: '연결범위변동에 따른 현금유입' −) — 양수로 뒤집을 후보
        amb += [i for i in mem.index if mem.at[i, 'amt'] < 0 and re.search(in_nm, mem.at[i, 'nm'])
                and not re.search(_CF_NET_NM, mem.at[i, 'nm'])]
        base, tol = mem['amt'].sum(), max(5e6, abs(total) * 1e-6)
        cand = strict + amb
        if reg == 'OP':        # 영업CF는 조정 항목 부호를 건드리지 않음 — 이자·법인세 등 직접 유출 항목만 후보
            cand = [i for i in pos if re.search(direct, mem.at[i, 'nm']) and re.search(r'지급|납부|부담', mem.at[i, 'nm'])]
        if abs(base - total) <= tol or not cand:
            continue
        # 후보가 많으면 금액 큰 14개만 완전탐색, 나머지는 '모두 그대로' / '유출계정만 뒤집음' 두 기준선으로 고정
        cand = sorted(cand, key=lambda i: -abs(mem.at[i, 'amt']))
        top, tail = cand[:14], cand[14:]
        tail_strict = [i for i in tail if i in strict]
        best = None
        for fixed in ([[]] + ([tail_strict] if tail_strict else [])):
            b0 = base - 2 * float(mem.loc[fixed, 'amt'].sum()) if fixed else base
            vals = mem.loc[top, 'amt'].to_numpy()
            for mask in range(0, 1 << len(top)):
                sel = [(mask >> j) & 1 for j in range(len(top))]
                d = abs(b0 - 2 * float(np.dot(sel, vals)) - total)
                n_amb = sum(f for f, i in zip(sel, top) if i not in strict)
                n_str = sum(f for f, i in zip(sel, top) if i in strict) + len(fixed)
                score = (round(d / tol) if d > tol else 0, n_amb, -n_str)
                if best is None or score < best[0]:
                    best = (score, d, [c for c, f in zip(top, sel) if f] + list(fixed))
        if best and best[1] <= tol:          # 공시 구간 합계를 정확히(반올림 수준) 재현하는 조합만 채택
            flip.update(best[2])
        else:
            # 정확히 맞는 조합이 없으면(공시 누락 소액 항목 등): 이름·XBRL 요소상 명백한 유출 계정
            # (취득·지급·상환·납부, Payments/Purchase 등)만 관례대로 음수화. 방향이 모호한 계정은 건드리지 않고
            # 남는 차이는 그대로 검증 시트에 표시된다 (합계를 맞추려 끼워 맞추지 않음).
            conv = [i for i in strict if reg != 'OP' or (re.search(direct, mem.at[i, 'nm'])
                                                         and re.search(r'지급|납부|부담', mem.at[i, 'nm']))]
            if conv and abs(base - 2 * float(mem.loc[conv, 'amt'].sum()) - total) < abs(base - total):
                flip.update(conv)
    if flip:
        df.loc[list(flip), 'amt'] = -df.loc[list(flip), 'amt']
    return _fix_adj_signs(df)


_ADJ_TOTAL_NM = (r'^조정$|^(당기순이익|분기순이익|반기순이익)?에?대한조정(사항)?$|^조정(항목)?(합계|계)$'
                 r'|조정을위한가감|^현금의?(유출|유입)이?없는|^(비현금|수익비용)(항목)?(의)?조정')


def _fix_adj_signs(df):
    """영업CF 조정 항목 부호 정규화. 일부 기업(클래시스 등)은 API에 조정 항목을 모두 양수로 싣는다
    (이자수익·처분이익·평가이익처럼 차감해야 할 항목도 +). 공시 '조정' 소계와 맞도록 이익·수익·환입 성격 항목 중
    뒤집을 조합을 찾는다(맞는 조합이 없으면 그대로)."""
    op = df[(df['sj_div'] == 'CF') & (df['region'] == 'OP')]
    if not len(op):
        return df
    aid = op['account_id'].astype(str)
    tot = op[aid.str.contains('AdjustmentsForReconcileProfitLoss') | op['nm'].str.contains(_ADJ_TOTAL_NM, regex=True)]
    tot = tot[tot['amt'].notna()]
    if not len(tot):
        return df
    total = tot['amt'].sum()          # '비용 등의 가산' + '수익 등의 차감' 처럼 둘로 나뉜 경우 합계
    wc = aid.str.contains(r'IncreaseDecrease|DecreaseIncrease|AssetsLiabilities|ReconcileProfitLoss|ProfitLoss$|Paid|Received')
    item_nm = r'(이익|손실|비용|수익|손익|상각비|환입|환입\)|평가손실\(환입\)|보상비용)$|\(환입\)$|상각비|개발비|보상비용'
    mem = op[~wc & ~op.index.isin(tot.index) & op['amt'].notna()
             & (aid.str.contains('AdjustmentsFor') | op['nm'].str.contains(item_nm, regex=True))]
    mem = mem[~mem['nm'].str.contains(r'창출|^법인세(의)?납부|^이자(의)?(지급|수취|수입)|^배당금(의)?(수취|수입)'
                                      r'|(증가|감소)\)?$', regex=True)]          # 운전자본 증감 계정 제외
    if len(mem) < 3:
        return df
    base, tol = mem['amt'].sum(), max(5e6, abs(total) * 1e-6)
    if abs(base - total) <= tol:
        return df
    gain = [i for i in mem.index if mem.at[i, 'amt'] > 0
            and re.search(r'이익$|수익$|환입\)?$|차익$', mem.at[i, 'nm']) and not re.search(r'손실|비용', mem.at[i, 'nm'])]
    gain = sorted(gain, key=lambda i: -mem.at[i, 'amt'])[:16]
    if not gain:
        return df
    vals = mem.loc[gain, 'amt'].to_numpy()
    best = None
    for mask in range(1, 1 << len(gain)):
        sel = [(mask >> j) & 1 for j in range(len(gain))]
        d = abs(base - 2 * float(np.dot(sel, vals)) - total)
        if best is None or d < best[0]:
            best = (d, [g for g, f in zip(gain, sel) if f])
    if best and best[0] <= tol:            # 공시 '조정' 소계를 정확히 재현하는 경우만 (근사 채택 안 함)
        df.loc[best[1], 'amt'] = -df.loc[best[1], 'amt']
    return df


class _RateGate:
    """DART 요청 속도 제한 — 최소 간격(+무작위 0~30%) + 최근 60초 요청 수 상한. 모든 DART 요청이 이 관문을 거침."""

    def __init__(self, interval, per_minute):
        import collections
        self.interval, self.per_minute = interval, per_minute
        self.last, self.hist = 0.0, collections.deque()

    def wait(self):
        import random
        now = time.time()
        gap = self.last + self.interval * (1 + random.random() * 0.3) - now
        if gap > 0:
            time.sleep(gap)
        while self.per_minute:
            now = time.time()
            while self.hist and now - self.hist[0] > 60:
                self.hist.popleft()
            if len(self.hist) < self.per_minute:
                break
            time.sleep(60 - (now - self.hist[0]) + 0.5)
        self.last = time.time()
        self.hist.append(self.last)


# 원문 뷰어(dart.fss.or.kr)는 차단 기준이 엄격 → 2초·분당 20회 / OpenAPI(opendart.fss.or.kr)는 1초·분당 40회
_DART_GATES = {'viewer': _RateGate(2.0, 20), 'api': _RateGate(1.0, 40)}


def _dart_gate(url):
    _DART_GATES['api' if 'opendart' in str(url) else 'viewer'].wait()


def set_dart_rate(viewer_interval=None, viewer_per_minute=None, api_interval=None, api_per_minute=None):
    """DART 요청 속도 조정 (연결 끊김·차단이 잦으면 간격을 늘리고 분당 상한을 낮추세요)."""
    for g, iv, pm in ((_DART_GATES['viewer'], viewer_interval, viewer_per_minute),
                      (_DART_GATES['api'], api_interval, api_per_minute)):
        if iv is not None:
            g.interval = iv
        if pm is not None:
            g.per_minute = pm


def _patch_dart_fss():
    """dart_fss 내부 HTTP 요청(공시검색·원문 목차·페이지)도 관문을 거치게 함 (dart_fss 자체 0.2초 대기는 끔)."""
    try:
        from dart_fss.utils.request import Request
    except Exception:
        return
    if getattr(Request.request, '_gated', False):
        return
    orig = Request.request

    def gated(self, url, *a, **kw):
        _dart_gate(url)
        return orig(self, url, *a, **kw)
    gated._gated = True
    Request.request = gated
    try:
        from dart_fss.utils.request import request as _req
        _req.set_delay(0)
    except Exception:
        pass


_patch_dart_fss()


class DartBlockedError(RuntimeError):
    """DART가 연결을 계속 끊거나 요청 제한(020)을 응답 — 재시도해도 안 풀림(차단으로 판단).
    빈칸 많은 엑셀을 만들지 않고 실행을 멈춘다. 그때까지 받은 데이터는 캐시에 남으므로,
    시간이 지난 뒤 같은 코드를 다시 실행하면 못 받은 부분부터 이어서 진행."""


_BLOCK_MSG = ("DART 요청이 차단된 것으로 보여 실행을 멈춥니다 (받은 데이터는 캐시에 저장됨). "
              "보통 수십 분~몇 시간 뒤 풀리니, 그때 같은 코드를 다시 실행하면 이어서 진행합니다. "
              "자주 차단되면 build_excel(..., page_interval=3.0, page_per_minute=12)처럼 속도를 낮추세요.")


class _TransientError(DartBlockedError):
    """연결 끊김·요청 제한 등 일시 장애 (재시도 후에도 실패) — 결과를 캐시하지 않기 위한 표시."""


_DART_RETRY_STATUS = {'020': '요청 제한 초과', '800': '시스템 점검', '900': '정의되지 않은 오류'}


def _fetch_fs_api(corp_code, corp_name, year, reprt_code, tries=5, fs_divs=('CFS', 'OFS')):
    """DART fnlttSinglAcntAll — 연결(CFS) 우선, '데이터 없음'일 때만 별도(OFS). fs_divs=('OFS',)면 별도만 요청.
    연결 끊김·HTTP 오류·요청 제한(020)·점검(800)은 대기(3→6→12→24→48초) 후 같은 요청을 재시도하고,
    끝내 실패하면 _TransientError — 일시 장애 때문에 별도 재무제표로 넘어가거나 빈 결과가 캐시되는 것을 막음."""
    import requests
    url = 'https://opendart.fss.or.kr/api/fnlttSinglAcntAll.json'
    for fs_div in fs_divs:
        params = {'crtfc_key': os.getenv('DART_API_KEY'), 'corp_code': corp_code, 'bsns_year': str(year),
                  'reprt_code': reprt_code, 'fs_div': fs_div}
        for k in range(tries):
            try:
                _dart_gate(url)
                r = requests.get(url, params=params, timeout=30)
                r.raise_for_status()
                data = r.json()
            except Exception as e:
                why = f'{type(e).__name__}: {e}'
            else:
                st = data.get('status')
                if st == '000' and data.get('list'):
                    df = pd.DataFrame(data['list'])
                    df['corp_name'], df['collect_year'], df['fs_div'] = corp_name, year, fs_div
                    return df
                if st not in _DART_RETRY_STATUS:         # 013(데이터 없음) 등 → 다음(OFS)으로
                    break
                why = f"{st} {_DART_RETRY_STATUS[st]}"
            if k == tries - 1:
                raise _TransientError(f'{corp_name} {year} {reprt_code} {fs_div}: {why}')
            wait = 3 * 2 ** k * (3 if 'why' in locals() and why.startswith('020') else 1)
            logger.warning(f"{corp_name} {year} {reprt_code} {fs_div} 재무제표 API 실패({k + 1}/{tries}): {why} — {wait}초 후 재시도")
            time.sleep(wait)
    return None


def _fetch_dart_list(endpoint, corp_code, corp_name, year, reprt_code, tries=5):
    """DART 정기보고서 주요정보 API(list 형식) — 일시 장애는 재시도, 끝내 실패하면 _TransientError, 데이터 없음은 None."""
    import requests
    url = f'https://opendart.fss.or.kr/api/{endpoint}.json'
    params = {'crtfc_key': os.getenv('DART_API_KEY'), 'corp_code': corp_code, 'bsns_year': str(year),
              'reprt_code': reprt_code}
    why = ''
    for k in range(tries):
        try:
            _dart_gate(url)
            r = requests.get(url, params=params, timeout=30)
            r.raise_for_status()
            data = r.json()
        except Exception as e:
            why = f'{type(e).__name__}: {e}'
        else:
            st = data.get('status')
            if st == '000' and data.get('list'):
                return pd.DataFrame(data['list'])
            if st not in _DART_RETRY_STATUS:
                return None
            why = f"{st} {_DART_RETRY_STATUS[st]}"
        if k == tries - 1:
            raise _TransientError(f'{corp_name} {year} {reprt_code} {endpoint}: {why}')
        wait = 3 * 2 ** k * (3 if why.startswith('020') else 1)
        logger.warning(f"{corp_name} {year} {reprt_code} {endpoint} 실패({k + 1}/{tries}): {why} — {wait}초 후 재시도")
        time.sleep(wait)


class _FilingRef:
    """디스크에 캐시한 공시검색 결과 한 건 (접수번호·보고서명). 원문 목차가 필요할 때만 dart_fss Report를 만든다."""

    def __init__(self, rcept_no, report_nm, rcept_dt=''):
        self.rcept_no, self.report_nm, self.rcept_dt = str(rcept_no), report_nm, rcept_dt
        self.html = None
        self._report = None

    def extract_pages(self):
        from dart_fss.filings.reports import Report
        if self._report is None or self.html is None:     # 재시도 시(html=None) 새로 받기
            self._report = Report(rcp_no=self.rcept_no)
        self.html = True
        return self._report.extract_pages()


class _LazyPage:
    """(title, html) 처럼 쓰는 원문 페이지. html은 처음 쓸 때 받아 파일로 캐시 (페이지별 재시도)."""

    def __init__(self, meta, path, sleep, report_nm=''):
        self.meta, self.path, self.sleep, self.report_nm = meta, path, sleep, report_nm
        self._html = None

    @property
    def html(self):
        if self._html is not None:
            return self._html
        if os.path.exists(self.path):
            with open(self.path, encoding='utf-8') as fp:
                self._html = fp.read()
            return self._html
        from dart_fss.filings.pages import Page
        m = self.meta
        for k in range(5):
            try:
                p = Page(m['title'], m['rcp_no'], m['dcm_no'], int(m['ele_id']), m['offset'], m['length'], m['dtd'])
                html = p.html
                if html:
                    with open(self.path, 'w', encoding='utf-8') as fp:
                        fp.write(html)
                    self._html = html
                    return html
            except Exception as e:
                logger.warning(f"{self.report_nm} '{m['title']}' 페이지 받기 실패({k + 1}/5): {e}")
            time.sleep(3 * 2 ** k)
        raise DartBlockedError(f"{_BLOCK_MSG}\n  ({self.report_nm} '{m['title']}' 페이지를 못 받음)")

    def __getitem__(self, i):
        return (self.meta['title'], None)[i] if i == 0 else self.html

    def __iter__(self):
        yield self.meta['title']
        yield self.html

    def __len__(self):
        return 2


class DartExcelPipeline:
    def __init__(self, cfg: ExcelConfig, corp_list_obj, valid_mapping=None):
        self.cfg, self.corp_list_obj = cfg, corp_list_obj
        os.makedirs(cfg.base_path, exist_ok=True)
        os.makedirs(self._p('pages'), exist_ok=True)

        # 기업 식별
        code, name = cfg.corp_code, cfg.corp_name
        if code is None and valid_mapping is not None:
            hit = valid_mapping[valid_mapping['stock_code'].astype(str).str.zfill(6) == str(cfg.stock_code).zfill(6)]
            if len(hit):
                code, name = hit.iloc[0]['corp_code'], name or hit.iloc[0]['corp_name']
        if code is None:
            corp = corp_list_obj.find_by_stock_code(str(cfg.stock_code).zfill(6))
            code, name = corp.corp_code, name or corp.corp_name
        self.corp_code, self.corp_name = str(code).zfill(8), name
        set_dart_rate(cfg.page_interval, cfg.page_per_minute, cfg.api_interval, cfg.api_per_minute)
        _patch_dart_fss()
        self.corp = corp_list_obj.find_by_corp_code(self.corp_code)

        # 기간 (lagging rule: 기준일까지 공시 기한이 지난 보고서만)
        asof = pd.Timestamp(cfg.as_of)
        last_fy = asof.year - 1 if asof >= pd.Timestamp(asof.year, 4, 1) else asof.year - 2
        deadline = {1: (0, 5, 16), 2: (0, 8, 15), 3: (0, 11, 15), 4: (1, 4, 1)}
        published = lambda y, q: pd.Timestamp(y + deadline[q][0], deadline[q][1], deadline[q][2]) <= asof
        if cfg.start or cfg.end:
            (y0, q0), (y1, q1) = _parse_period(cfg.start or '2000', 'start'), _parse_period(cfg.end or str(asof.year), 'end')
            q0, q1 = q0 or 1, q1 or 4
            if (y0, q0) > (y1, q1):
                raise ValueError(f"기간 범위 오류: start={cfg.start} > end={cfg.end}")
            self.years = [y for y in range(y0, y1 + 1) if y <= last_fy and (y, 4) <= (y1, q1) and y >= y0]
            quarters, y, q = [], y0, q0
            while (y, q) <= (y1, q1) and published(y, q):
                quarters.append((y, q)); y, q = (y + 1, 1) if q == 4 else (y, q + 1)
            if not cfg.start:            # end만 준 경우: end 기준 최근 n_years
                self.years = self.years[-cfg.n_years:]
                quarters = [p for p in quarters if p[0] > (self.years[-1] if self.years else y1) - cfg.n_q_years]
            if not self.years:
                raise ValueError(f"기간 {cfg.start}~{cfg.end}에 공시된 사업보고서가 없음 (기준일 {cfg.as_of}) — 범위를 넓히세요")
            last = self.years[-1]
        else:
            self.years = list(range(last_fy - cfg.n_years + 1, last_fy + 1))
            quarters, y, q = [], last_fy - cfg.n_q_years + 1, 1
            while published(y, q):
                quarters.append((y, q)); y, q = (y + 1, 1) if q == 4 else (y, q + 1)
            last = last_fy
        self.est_years = list(range(last + 1, last + 1 + cfg.n_est_years))
        y, q = quarters[-1] if quarters else (last, 4)
        y, q = (y + 1, 1) if q == 4 else (y, q + 1)
        self.quarters = quarters
        self.est_quarters = []
        for _ in range(cfg.n_est_quarters):
            self.est_quarters.append((y, q)); y, q = (y + 1, 1) if q == 4 else (y, q + 1)

        self.div = UNIT_MULT[cfg.unit]
        self.layout = None   # build()에서 세그먼트 탐지·지수 판별 후 생성
        self.out_path = cfg.out_path or self._p(f'{self.corp_name}_실적.xlsx')
        self._fs_cache, self._filing_cache, self._search_cache, self._claim_cache = {}, {}, {}, {}
        self._wc_cache, self._dup_cache = {}, {}
        self._lay_fs = None
        self._pages_cache, self._tables_cache, self._memo = {}, {}, {}
        self.missing = None
        self.basis, self._basis_dropped, self.basis_notes = None, set(), []   # 재무제표 기준 (_decide_basis)
        self._pxf, self.index_code = None, cfg.index_code
        self.segments, self.segment_split = cfg.segments, cfg.segment_split
        qs = f"{self._qlabel(*quarters[0])}~{self._qlabel(*quarters[-1])}" if quarters else '없음'
        print(f"[init] {self.corp_name}({self.corp_code}) 기준일 {cfg.as_of} → 연간 {self.years} "
              f"/ 분기 {qs} ({len(quarters)}개)")

    def _p(self, name):
        return os.path.join(self.cfg.base_path, name)

    # ── 라벨 ──
    def _ylabel(self, y, est=False):
        base = f'{y - self.years[0] + 1}기' if self.cfg.label_style == 'term' else str(y)
        return f'{base} (E)' if est else base

    def _qlabel(self, y, q, est=False):
        base = f'{y - self.years[0] + 1}기' if self.cfg.label_style == 'term' else str(y)
        return f'{base} {q}Q' + ('(E)' if est else '')

    # ── 수집: 재무제표 본문 ──
    def _raw_fetch(self, y, q, only=None):
        """(y,q) 보고서의 재무제표 원본 (연결 우선, 연결이 없으면 별도). only='OFS'면 별도만. 기준 필터 없음."""
        rc = REPRT_CODE[q]
        try:
            df, info = cached_fetch(
                lambda: _fetch_fs_api(self.corp_code, self.corp_name, y, rc, fs_divs=(only,) if only else ('CFS', 'OFS')),
                self._p('fs_cache'), f'fs_{self.corp_code}_{y}_{rc}' + (f'_{only}' if only else ''))
        except _TransientError as e:            # 재시도해도 안 풀림 → 차단으로 보고 멈춤 (캐시는 남음)
            raise DartBlockedError(f"{_BLOCK_MSG}\n  ({y} {q}Q 재무제표: {e})") from None
        if info['source'] == 'cold':
            time.sleep(self.cfg.sleep)
        return df

    def _basis_of(self):
        """이 회사에 쓸 재무제표 기준 'CFS'(연결) / 'OFS'(별도)."""
        if self.basis is None:
            self._decide_basis()
        return self.basis

    def _basis_word(self):
        return '연결' if self._basis_of() == 'CFS' else '별도'

    def _decide_basis(self):
        """조회 기간 보고서들의 기준을 보고 회사 단위 기준을 정함 — 가장 최근 보고서의 기준.
        (종속회사가 없으면 DART가 연결을 '데이터 없음'으로 답하고 별도만 줌 → 별도 기준)"""
        self.basis, self._basis_dropped, self.basis_notes = 'CFS', set(), []
        got = {}
        for y, q in sorted(set([(y, 4) for y in self.years] + list(self.quarters))):
            df = self._raw_fetch(y, q)
            if df is not None and len(df) and 'fs_div' in df:
                got[(y, q)] = str(df['fs_div'].iloc[0])
        if not got:
            return
        self.basis = got[max(got)]
        lab = lambda p: f'{p[0]}년' if p[1] == 4 else self._qlabel(*p)
        other = sorted(p for p, v in got.items() if v != self.basis)
        if self.basis == 'OFS':
            msg = ('재무제표 기준: 별도 — 연결재무제표가 없는 회사(종속회사 없음)' if not other else
                   '재무제표 기준: 별도 — 가장 최근 보고서가 별도 기준')
            print(f"  ⓘ {msg}")
            self.basis_notes.append(f'ⓘ {msg}')
        if other and self.cfg.strict_consolidated:
            if self.basis == 'OFS':
                # 연결 보고서를 낸 기간도 별도 재무제표는 함께 공시됨 → 별도를 직접 요청
                ok = [p for p in other if self._raw_fetch(*p, only='OFS') is not None]
                if ok:
                    msg = f"ⓘ {', '.join(lab(p) for p in ok)}: 연결 보고서 기간 — 같은 보고서의 별도 재무제표 사용"
                    print('  ' + msg)
                    self.basis_notes.append(msg)
                other = [p for p in other if p not in ok]
            self._basis_dropped = set(other)
            if other:
                ow = '별도' if self.basis == 'CFS' else '연결'
                msg = (f"⚠ {', '.join(lab(p) for p in other)}: {ow} 기준으로만 공시돼 {self._basis_word()} 기준과 섞지 않음 — "
                       f"연간은 다음 연도 사업보고서의 전기({self._basis_word()}) 열로 채우고, 없으면·분기는 빈칸")
                print('  ' + msg)
                self.basis_notes.append(msg)

    def _raw_fs(self, y, q):
        df = self._raw_fetch(y, q)
        if df is not None and self.cfg.strict_consolidated and (df['fs_div'] != self._basis_of()).all():
            # 다른 기준(연결/별도) 보고서 — 섞지 않음. 별도 기준이면 같은 보고서의 별도 재무제표를 직접 요청
            df = self._raw_fetch(y, q, only='OFS') if self.basis == 'OFS' else None
        return df

    def _fs(self, y, q, basis='own'):
        """(y,q) 재무제표. basis='prior': (y+1,q) 보고서의 전기(재작성) 열로 만든 (y,q) 값 — 없으면 None."""
        key = (y, q, basis)
        if key in self._fs_cache:
            return self._fs_cache[key]
        if basis == 'own':
            df = self._raw_fs(y, q)
            df = self._prep_fs(df, q) if df is not None else None
            if df is None and q == 4 and (y, 4) in self._basis_dropped:
                # 이 해 사업보고서는 다른 기준 → 다음 연도 사업보고서의 전기 열(같은 기준으로 공시된 값)
                df = self._fs(y, 4, 'prior')
                if df is not None:
                    msg = (f"ⓘ {y}년: {y + 1}년 사업보고서의 전기({self._basis_word()}) 열로 채움")
                    if msg not in self.basis_notes:
                        print('  ' + msg)
                        self.basis_notes.append(msg)
        else:
            nxt = pd.Timestamp(y + 1 + (q == 4), *( (4, 1) if q == 4 else ({1: 5, 2: 8, 3: 11}[q], 15) ))
            df = self._raw_fs(y + 1, q) if nxt <= pd.Timestamp(self.cfg.as_of) else None
            if df is not None and 'frmtrm_amount' in df:
                df = self._prep_fs(df, q, prefix='frmtrm')
            else:
                df = None
        self._fs_cache[key] = df
        return df

    @staticmethod
    def _prep_fs(df, q, prefix='thstrm'):
        """prefix='thstrm' 당기 / 'frmtrm' 전기(다음 연도 보고서의 재작성 비교 열)."""
        df = df.reset_index(drop=True).copy()
        num = lambda s: pd.to_numeric(s.astype(str).str.replace(',', '', regex=False).str.strip(), errors='coerce')
        amt = num(df[f'{prefix}_amount']) if f'{prefix}_amount' in df else pd.Series(np.nan, index=df.index)
        if q < 4 and f'{prefix}_add_amount' in df:          # 분/반기 손익: 누적금액 사용 (차분은 나중에)
            add = num(df[f'{prefix}_add_amount'])
            is_pl = df['sj_div'].isin(['IS', 'CIS'])
            amt = np.where(is_pl & add.notna(), add, amt)
        df['amt'] = amt
        df['nm'] = df['account_nm'].map(_norm)
        # IFRS 표준 라벨형 공시: '투자활동으로분류된유형자산의취득' → '유형자산의취득' (구간은 위치로 판단)
        cfm = df['sj_div'] == 'CF'
        df.loc[cfm, 'nm'] = df.loc[cfm, 'nm'].str.replace(r'^(영업|투자|재무)활동으로분류된(?=.)', '', regex=True)
        df['ord_n'] = pd.to_numeric(df.get('ord', pd.Series(range(len(df)))), errors='coerce')
        df = df.sort_values(['sj_div', 'ord_n'], kind='stable').reset_index(drop=True)
        df = _cf_total_first(df)
        df = _bs_total_first(df)
        # 표 안 위치(region) 태깅 — 같은 이름 계정(유동/비유동, 영업/투자) 구분용
        rules = {'BS': [(r'^유동자산', 'CA'), (r'^비유동자산', 'NCA'), (r'^유동부채', 'CL'),
                        (r'^비유동부채', 'NCL'), (r'^자본(총계|계|합계)?$|^지배기업', 'EQ')],
                 'CF': [(r'^영업활동', 'OP'), (r'^투자활동', 'INV'), (r'^재무활동', 'FIN'),
                        (_CF_END_NM, 'END')]}
        region, cur, prev_sj = [], None, None
        for sj, nm in zip(df['sj_div'], df['nm']):
            if sj != prev_sj:
                cur, prev_sj = None, sj
            for pat, tag in rules.get(sj, []):
                if re.search(pat, nm):
                    cur = tag; break
            region.append(cur)
        df['region'] = region
        # 자본 계정은 위치와 무관하게 EQ (일부 공시는 API 순서가 어긋나 자본잉여금 등이 자산 구간에 끼어 있음)
        eq = (df['sj_div'] == 'BS') & df['nm'].str.contains(_EQ_NM, regex=True)
        df.loc[eq, 'region'] = 'EQ'
        df = _cf_regions_by_name(df)
        # 영업CF 조정 항목의 '…조정'·'…에 대한 조정' 접미사 제거 ('감가상각비에대한조정' → '감가상각비')
        op = (df['sj_div'] == 'CF') & (df['region'] == 'OP') & df['nm'].str.contains(r'[가-힣\)](에대한)?조정$', regex=True) \
            & ~df['nm'].str.contains(_ADJ_TOTAL_NM, regex=True) & ~df['nm'].str.contains(r'(증가|감소)\)조정$|가감', regex=True)
        df.loc[op, 'nm'] = df.loc[op, 'nm'].str.replace(r'(에대한)?조정$', '', regex=True)
        return _fix_cf_signs(_fix_equity_method_sign(df))

    def _fs_for(self, src, y, q, basis=None):
        """src에 쓸 재무제표: restated_flows면 손익·현금흐름은 다음 연도 보고서의 전기(재작성) 열 우선."""
        if basis is not None:
            d = self._fs(y, q, 'prior') if basis == 'prior' else None
            return d if d is not None else self._fs(y, q)
        if self.cfg.restated_flows and not src.stock:
            df = self._fs(y, q, 'prior')
            if df is not None:
                return df
        return self._fs(y, q)

    def _eval_fs(self, src: FS, y, q, basis=None):
        df = self._fs_for(src, y, q, basis)
        if df is None:
            return None, False
        if src.how == 'rest':
            # 미분류 = 어느 행에도 안 잡힌 '실제 공시 계정'들의 합 (각 계정은 미매핑 계정 시트에 그대로 표시).
            # 공시 합계에서 역산하지 않음 — 매핑 오류가 있으면 검증 시트에 차이로 드러나도록.
            idx = self._rest_members(df, src)
            if idx is None:
                return None, True
            vals = df.loc[idx, 'amt'].dropna()
            return float(vals.sum()) * src.sign, True
        if src.how == 'restmax':
            # '그 외' 계정 중 절대값이 가장 큰 단일 계정 — 주요 항목이 이름 차이로 '기타'에 숨었는지 경고용
            idx = self._rest_members(df, FS(sj=src.sj, region=src.region, how='rest', axis=src.axis))
            if idx is None:
                return None, True
            vals = df.loc[idx, 'amt'].dropna()
            return (float(vals.loc[vals.abs().idxmax()]) if len(vals) else 0.0) * src.sign, True
        hits, neg = _fs_hits(df, src)
        if hits and self.layout:
            drop = self._dup_cache.get(id(df))
            if drop is None:
                raw = set()
                for s_ in self._layout_fs(None):
                    h_, n_ = _fs_hits(df, s_)
                    raw.update(h_); raw.update(n_)
                drop = self._dup_cache[id(df)] = self._dup_drop(df, raw)
            hits = [h for h in hits if h not in drop]
        if (hits or neg) and self.layout and self.cfg.detail == 'core' and src.sj != ('IS', 'CIS'):
            # 핵심 모드: 한 계정은 레이아웃에서 먼저 나오는 행(주요 항목 → 내역 순) 하나에만 집계 — 중복 집계 방지
            own = self._owners(df, getattr(self, '_axis', None))
            hits = [h for h in hits if own.get(h, src) == src]
            neg = [h for h in neg if own.get(h, src) == src]
        vals = df.loc[hits, 'amt'].dropna() if hits else pd.Series(dtype=float)
        nvals = df.loc[neg, 'amt'].dropna() if neg else pd.Series(dtype=float)
        if not len(vals) and not len(nvals):
            return None, True
        if src.how == 'first':
            return float(vals.iloc[0]) * src.sign, True
        return float(vals.sum() - nvals.sum()) * src.sign, True

    def _owners(self, df, axis=None):
        """계정 → 그 계정을 가져가는 첫 레이아웃 FS 소스 (구간 합계·소계 계정은 공유하므로 제외)."""
        key = ('own', id(df), axis)
        if key not in self._claim_cache:
            own = {}
            for s_ in self._layout_fs(axis):
                h_, n_ = _fs_hits(df, s_)
                for i in h_ + n_:
                    if i in own or df.at[i, 'sj_div'] not in ('BS', 'CF') or re.search(_TOTAL_NM, df.at[i, 'nm']):
                        continue
                    own[i] = s_
            self._claim_cache[key] = own
        return self._claim_cache[key]

    # ── 미분류 잔여 (how='rest') ──
    def _claimed(self, df, axis=None):
        """레이아웃 FS 행(검증·rest 제외)이 가져간 계정 인덱스. axis를 주면 그 축('A'/'Q') 블록만 — 연간·분기
        레이아웃의 행 구성이 달라(분기는 일부 행을 합쳐 둠) 축별로 판단해야 미분류가 정확함."""
        key = (id(df), axis)
        if key not in self._claim_cache:
            got = set()
            for src in self._layout_fs(axis):
                h, n = _fs_hits(df, src)
                got.update(h); got.update(n)
            self._claim_cache[key] = got - self._dup_drop(df, got)
        return self._claim_cache[key]

    def _dup_drop(self, df, got):
        """서로 다른 행이 부모 계정과 그 구성(자식) 계정을 함께 가져간 경우 뺄 계정:
        자식이 모두 잡혔으면 부모를, 일부만 잡혔으면 잡힌 자식을 뺀다 (세분류 우선 · 중복 집계 방지)."""
        drop = set()
        # 재무상태표만: 손익·현금흐름은 '매출액 = 매출원가 + 매출총이익' 같은 산술 우연이 부모·자식으로 오인됨
        for sj in (('BS',),):
            for p, kids in _children_cached(df, sj).items():
                if df.at[p, 'region'] is None or re.search(_TOTAL_NM, df.at[p, 'nm']):
                    continue
                if p not in got:
                    continue
                k_in = [k for k in kids if k in got]
                if not k_in:
                    continue
                if len(k_in) == len(kids):
                    drop.add(p)
                else:
                    drop.update(k_in)
        return drop

    def _layout_fs(self, axis=None):
        if getattr(self, '_lay_fs', None) is None:
            self._lay_fs = {}
        if axis not in self._lay_fs:
            out = []

            def walk(o):
                if isinstance(o, FS):
                    if o.how not in ('rest', 'restmax'):
                        out.append(o)
                elif isinstance(o, tuple):
                    for x in o:
                        walk(x)
                elif isinstance(o, F) and o.first is not None:
                    walk(o.first)
            for sh in (self.layout or []):
                if sh.name in ('검증',):
                    continue
                for b in sh.blocks:
                    if axis is not None and b.axis != axis:
                        continue
                    for r in b.rows:
                        walk(r.src)
            self._lay_fs[axis] = list(dict.fromkeys(out))
        return self._lay_fs[axis]

    def _rest_members(self, df, src):
        """src.region 잎 계정 중 어느 행에도 안 잡힌 것 (구간 합계·소계, 이미 잡힌 부모의 자식 계정 제외)."""
        sec = df[df['sj_div'].isin(src.sj) & (df['region'] == src.region)]
        if not len(sec):
            return None
        sec = sec.iloc[1:]                                  # 구간 첫 행 = 구간 합계(머리)
        sec = sec[~sec['nm'].str.contains(_TOTAL_NM, regex=True)]
        claimed = self._claimed(df, src.axis)
        excl = set()
        for parent, kids in _children(sec).items():
            if parent in claimed:
                excl.update(kids)                           # 부모가 이미 잡힘 → 자식 제외
            else:
                excl.add(parent)                            # 부모 미매핑 → 자식 단위로 집계
        return [i for i in sec.index if i not in claimed and i not in excl and pd.notna(df.at[i, 'amt'])]

    def unmapped(self, y, q):
        """(y,q) 보고서의 미매핑 잎 계정 DataFrame — 미분류 행에 들어간 계정 + 손익/영업CF 정보용."""
        df = self._fs(y, q)
        if df is None:
            return None
        rows = []
        for sj, regs in ((('BS',), ('CA', 'NCA', 'CL', 'NCL', 'EQ')), (('CF',), ('INV', 'FIN'))):
            for reg in regs:
                for i in self._rest_members(df, FS(sj=sj, region=reg, how='rest', axis='A' if q == 4 else 'Q')) or []:
                    rows.append((i, '미분류 행에 포함'))
        claimed = self._claimed(df, 'A' if q == 4 else 'Q')
        wc_rows, _, wc_src = self._wc_details(y, q)
        wc_names = {n for n, _ in wc_rows}
        plsj = 'IS' if (df['sj_div'] == 'IS').any() else 'CIS'
        for i, r in df[(df['sj_div'] == plsj) | ((df['sj_div'] == 'CF') & (df['region'] == 'OP'))].iterrows():
            if i in claimed or pd.isna(r['amt']) or r['amt'] == 0 or re.search(_TOTAL_NM, r['nm']) \
                    or re.search(_PL_SKIP, r['nm']) or re.search(_OCI_ID, str(r['account_id'])) \
                    or (r['nm'] in wc_names and wc_src == '본문'):        # 운전자본 세부는 자동분류로 처리됨
                continue
            rows.append((i, '참고(손익/영업CF — 세전·소계 기준으로 합계는 맞음)'))
        out = [{'재무제표': df.at[i, 'sj_div'], '구간': df.at[i, 'region'] or '',
                'account_id': df.at[i, 'account_id'], '계정명': df.at[i, 'account_nm'],
                '구분': k, 'amt': df.at[i, 'amt']} for i, k in rows]
        # 운전자본 세부 중 분류 사전에 없어 '기타'로 간 계정 — _WC_RULES 보강 대상
        out += [{'재무제표': 'CF', '구간': 'OP', 'account_id': f'({wc_src})', '계정명': n,
                 '구분': '운전자본 세부 — 분류 사전에 없음(기타로 집계)', 'amt': v}
                for n, v in wc_rows if _wc_bucket(n) == '기타' and v]
        return pd.DataFrame(out, columns=['재무제표', '구간', 'account_id', '계정명', '구분', 'amt'])

    # ── 수집: 공시 원문 (주석 / 사업의 내용) ──
    def _filing(self, y, q):
        """(y, q) 정기보고서 Filing — 보고서명 '(YYYY.MM)'로 식별, 정정본 포함 최신 접수본."""
        if (y, q) in self._filing_cache:
            return self._filing_cache[(y, q)]
        mm = {1: '03', 2: '06', 3: '09', 4: '12'}[q]
        kind = {1: '분기', 2: '반기', 3: '분기', 4: '사업'}[q]
        def find(refresh=False):
            best = None
            for sy in (y, y + 1):
                for f in self._search(sy, refresh=refresh):
                    nm = getattr(f, 'report_nm', '')
                    if f'{kind}보고서' in nm and f'({y}.{mm})' in nm:
                        if best is None or str(f.rcept_no) > str(best.rcept_no):
                            best = f
            return best
        best = find()
        dl = {1: (0, 5, 16), 2: (0, 8, 15), 3: (0, 11, 15), 4: (1, 4, 1)}[q]
        if best is None and pd.Timestamp(self.cfg.as_of) >= pd.Timestamp(y + dl[0], dl[1], dl[2]):   # 공시 기한이 지났는데 없음
            best = find(refresh=True)                # 캐시된 검색 결과 이후에 나온 공시일 수 있음 → 한 번 새로 검색
        self._filing_cache[(y, q)] = best
        return best

    def _search(self, submit_year, refresh=False):
        """submit_year에 제출된 정기보고서 목록 — 디스크 캐시(search_cache/<연도>.json).
        이미 끝난 해(조회 시점 기준)와 기준일 이후에 조회한 결과는 재사용 → 재실행·이어받기 때 공시검색 요청 없음."""
        if submit_year in self._search_cache and not refresh:
            return self._search_cache[submit_year]
        res = []
        path = self._p(os.path.join('search_cache', f'{submit_year}.json'))
        asof = pd.Timestamp(self.cfg.as_of)
        if os.path.exists(path) and not refresh:
            with open(path, encoding='utf-8') as fp:
                c = json.load(fp)
            got = pd.Timestamp(c.get('fetched_at', '1900-01-01'))
            if submit_year < got.year or got.normalize() >= asof.normalize():
                res = [_FilingRef(**x) for x in c.get('list', [])]
                self._search_cache[submit_year] = res
                return res
        if pd.Timestamp(submit_year, 1, 1) <= pd.Timestamp.today():
            kw = dict(bgn_de=f'{submit_year}0101', end_de=f'{submit_year}1231', pblntf_ty='A')
            ok = False
            for k in range(5):                       # 서버가 연결을 끊으면 대기 후 재시도
                try:
                    try:
                        raw = list(self.corp.search_filings(page_count=100, **kw))
                    except TypeError:
                        raw = list(self.corp.search_filings(**kw))
                    res = [_FilingRef(f.rcept_no, getattr(f, 'report_nm', ''), str(getattr(f, 'rcept_dt', '')))
                           for f in raw]
                    ok = True
                    break
                except Exception as e:
                    if 'NoDataReceived' in type(e).__name__ or '조회된 데이타가 없습니다' in str(e):
                        ok = True                    # 정말로 공시가 없는 해
                        break
                    logger.warning(f"{submit_year} 공시검색 실패({k + 1}/5): {e} — {3 * 2 ** k}초 후 재시도")
                    time.sleep(3 * 2 ** k)
            if not ok:                               # 재시도해도 안 풀림 → 차단으로 보고 멈춤
                raise DartBlockedError(f"{_BLOCK_MSG}\n  ({submit_year}년 공시검색 실패)")
            os.makedirs(os.path.dirname(path), exist_ok=True)
            with open(path, 'w', encoding='utf-8') as fp:
                json.dump({'fetched_at': pd.Timestamp.now().isoformat(),
                           'list': [{'rcept_no': f.rcept_no, 'report_nm': f.report_nm, 'rcept_dt': f.rcept_dt}
                                    for f in res]}, fp, ensure_ascii=False)
        self._search_cache[submit_year] = res
        return res

    def _pages(self, filing):
        """[(title, html)] — 페이지 목록만 먼저 받고, 본문(html)은 실제로 쓰는 페이지만 그때 받아 페이지별로 디스크 캐시.
        DART 원문 뷰어는 요청이 몰리면 연결을 끊으므로 페이지마다 재시도(대기 3→6→12→24→48초)하고,
        받은 페이지는 버리지 않는다 (예전 형식의 통째 캐시 pages/<접수번호>.json도 그대로 사용)."""
        rn = str(filing.rcept_no)
        if rn in self._pages_cache:
            return self._pages_cache[rn]
        old = self._p(os.path.join('pages', f'{rn}.json'))
        if os.path.exists(old):
            with open(old, encoding='utf-8') as fp:
                pages = [tuple(x) for x in json.load(fp)]
            if pages:
                self._pages_cache[rn] = pages
                return pages
        idx_path = self._p(os.path.join('pages', rn, 'index.json'))
        meta = None
        if os.path.exists(idx_path):
            with open(idx_path, encoding='utf-8') as fp:
                meta = json.load(fp) or None
        if meta is None:
            print(f"  [원문] {filing.report_nm} 목차 받는 중...")
            for k in range(5):
                try:
                    raw = filing.extract_pages() if hasattr(filing, 'extract_pages') else filing.pages
                    meta = [{'title': p.title, 'rcp_no': p.rcp_no, 'dcm_no': p.dcm_no, 'ele_id': p.ele_id,
                             'offset': p._offset, 'length': p._length, 'dtd': p._dtd} for p in raw]
                except Exception as e:
                    logger.warning(f"{filing.report_nm} 목차 받기 실패({k + 1}/5): {e}")
                    meta = None
                    if hasattr(filing, 'html'):
                        filing.html = None             # 다음 시도에서 보고서 본문을 다시 받도록
                if meta:
                    break
                time.sleep(3 * 2 ** k)
            if not meta:
                raise DartBlockedError(f"{_BLOCK_MSG}\n  ({filing.report_nm} 원문 목차를 못 받음)")
            os.makedirs(os.path.dirname(idx_path), exist_ok=True)
            with open(idx_path, 'w', encoding='utf-8') as fp:
                json.dump(meta, fp, ensure_ascii=False)
        pages = [_LazyPage(m, os.path.join(os.path.dirname(idx_path), f"{m['ele_id']}.html"), self.cfg.page_interval,
                           filing.report_nm) for m in meta]
        self._pages_cache[rn] = pages
        return pages

    def _doc_tables(self, filing, scope, title_kw):
        """우선순위 순서의 후보 표 목록.
        ① 제목에 title_kw가 든 페이지(주석이면 '연결' 포함 페이지만)
        ② 컨테이너 페이지(연결재무제표 주석 / 사업의 내용) 안에서 title_kw 소제목 뒤 표 6개."""
        ck = (str(filing.rcept_no), scope, title_kw)
        if ck in self._tables_cache:
            return self._tables_cache[ck]
        pages = self._pages(filing)
        if scope == 'note' and self._basis_of() == 'OFS':
            # 별도 기준: '연결'이 없는 재무제표 주석 (연결 회사 보고서라면 별도재무제표 주석)
            container = [p for p in pages if re.search(r'재무제표\s*주석', p[0]) and '연결' not in p[0]]
            direct = [p for p in pages if re.search(title_kw, p[0]) and '연결' not in p[0]
                      and not re.search(r'^\s*\d+-\d+\.\s*(현금흐름표|재무상태표|(포괄)?손익계산서|자본변동표)', p[0])
                      and (re.search(r'^\s*\d+-\d+\.', p[0]) or '주석' in p[0])]
        elif scope == 'note':
            container = [p for p in pages if re.search(r'연결\s*재무제표\s*주석', p[0])]
            if not container and not self.cfg.strict_consolidated:
                container = [p for p in pages if '주석' in p[0]]
            # 재무제표 본문 페이지(예: '2-4. 연결 현금흐름표')는 주석이 아니므로 제외 — 투자·재무 행이 조정 패턴에 걸리는 것 방지
            direct = [p for p in pages if re.search(title_kw, p[0]) and '연결' in p[0]
                      and not re.search(r'^\s*\d+-\d+\.\s*연결\s*(현금흐름표|재무상태표|(포괄)?손익계산서|자본변동표)', p[0])]
        elif scope == 'biz':
            container = [p for p in pages if '사업의 내용' in p[0]]
            direct = [p for p in pages if re.search(title_kw, p[0])]
        else:
            container, direct = [], [p for p in pages if re.search(title_kw, p[0])]
        out, seen = [], set()

        def add(tag, page_unit):
            if id(tag) in seen:
                return
            seen.add(id(tag))
            t = _parse_table(tag, page_unit)
            if t:
                out.append(t)
        for _, html in direct:
            soup = BeautifulSoup(html, 'html.parser')
            pu = _unit_of(soup.get_text()[:1500])
            for t in soup.find_all('table'):
                add(t, pu)
        for _, html in container:
            soup = BeautifulSoup(html, 'html.parser')
            pu = _unit_of(soup.get_text()[:1500])
            for s in soup.find_all(string=re.compile(title_kw)):
                # 소제목만 앵커로: 표 밖 + 짧은 줄 + '12.' '(3)' '가.' 같은 번호로 시작
                # 회계정책 문장 속 언급(예: "2) 기업회계기준서 제1007호 '현금흐름표' 개정")은 소제목이 아님
                if (s.find_parent('table') is not None or len(s.strip()) > 60
                        or not _HEAD_RE.match(s) or re.search(r"기준서|해석서|['‘’\"“”]|니다\.?\s*$", s)):
                    continue
                for t in s.find_all_next('table', limit=6):
                    add(t, pu)
        self._tables_cache[ck] = out
        return out

    def _rev_restated(self, y):
        """다음 연도 사업보고서에서 (y)년 매출액이 재작성됐는지 (합병 등). 그렇다면 사업의 내용 표도
        재작성된 범위라 시트의 (원래) 매출액과 섞이므로, 당해 보고서 표를 쓴다. restated_flows=True면 둘 다 재작성 기준."""
        if y in self._memo.setdefault('_rev_restated', {}):
            return self._memo['_rev_restated'][y]
        rev = is_(r'^매출액$', r'^수익\(매출액\)$', r'^영업수익$', r'^매출$', ids=('ifrs-full_Revenue',))
        own = self._eval_fs(rev, y, 4)[0]
        pri = self._eval_fs(rev, y, 4, basis='prior')[0]
        out = bool(own and pri and abs(own - pri) > 0.005 * abs(own))
        self._memo['_rev_restated'][y] = out
        return out

    def _eval_doc(self, src: Doc, y, q, prior=False, restated=False):
        """prior=True: (y,q) 보고서의 '전기' 열에서 읽음 (다음 연도 보고서로 재작성된 직전 연도 값)."""
        if src.annual_only and q != 4:
            return None, False
        # 사업의 내용(부문 매출 등)은 다음 연도 사업보고서의 전기(재작성) 열을 우선 — 부문 개편이 있어도
        # 최신 부문 정의로 일관되게 비교 가능. 다음 연도 보고서가 없거나 열 판별 불가면 당해 보고서 사용.
        if restated and q == 4 and src.scope in ('biz', 'sales') and not prior and not self._rev_restated(y):
            v, _ = self._eval_doc(src, y + 1, 4, prior=True)
            if v is not None:
                return v, True
        filing = self._filing(y, q)
        if filing is None:
            return None, False
        try:
            if src.scope == 'sales':
                st = self._sales_struct(filing)
                tables = [st['tbl']] if st else []
            else:
                tables = self._doc_tables(filing, src.scope, src.title_kw)
        except DartBlockedError:
            raise
        except Exception as e:
            logger.warning(f"{y} {q}Q 원문 파싱 실패: {e}")
            return None, False
        if src.sig and not any(self._match_rows(t, src, prior) is not None for t in tables):
            tables = tables + self._sig_tables(filing, src.scope, src.sig)
        for tbl in tables:
            v = self._match_rows(tbl, src, prior)
            if v is not None:
                return v * src.sign, True
        return None, True

    def _match_rows(self, tbl, src, prior=False):
        """표 하나에서 src.row_kw 행 값, 없으면 None.
        how='first': 패턴 순서대로 첫 매칭 행 하나 / 'sum': 패턴마다 매칭되는 행을 모두 합산(같은 행은 한 번만)."""
        total, found, used = 0.0, False, set()
        for pat in src.row_kw:
            for k, (label, vals, cells) in enumerate(tbl['rows']):
                if k in used:
                    continue
                # 전체 라벨 또는 마지막 라벨 셀 단독으로 매칭 (XBRL형 표: '성격별비용|급여'처럼 앞에 공통 머리열이 붙음)
                last = _norm(cells[-1]) if cells else label
                if ((re.search(pat, label) or re.search(pat, last))
                        and not (src.exclude and re.search(src.exclude, label))):
                    v = (_pick_prior(tbl, label, vals) if prior else
                         _pick_value(tbl, label, vals, src.stock, src.col_kw))
                    if v is None:
                        continue
                    total += v
                    found = True
                    used.add(k)
                    if src.how == 'first':
                        return total
        return total if found else None

    def _sig_tables(self, filing, scope, sig):
        """연결 주석(또는 scope 범위) 페이지의 표 중 행 라벨에 sig 정규식이 모두 나타나는 표."""
        ck = (str(filing.rcept_no), scope, 'SIG', sig)
        if ck in self._tables_cache:
            return self._tables_cache[ck]
        pages = self._pages(filing)
        if scope == 'note' and self._basis_of() == 'OFS':
            pages = [p for p in pages if re.search(r'재무제표\s*주석', p[0]) and '연결' not in p[0]]
        elif scope == 'note':
            pages = [p for p in pages if re.search(r'연결\s*재무제표\s*주석|\(연결\)', p[0])]
        elif scope == 'biz':
            pages = [p for p in pages if '사업의 내용' in p[0]]
        out = []
        for _, html in pages:
            soup = BeautifulSoup(html, 'html.parser')
            pu = _unit_of(soup.get_text()[:1500])
            for tag in soup.find_all('table'):
                t = _parse_table(tag, pu)
                if t and all(any(re.search(p, lab) for lab, _, _ in t['rows']) for p in sig):
                    out.append(t)
        self._tables_cache[ck] = out
        return out

    # ── 값 계산 (분기 차분 포함) ──
    def _wc_details(self, y, q):
        """(y,q) 보고서의 운전자본 세부 [(계정명, 원값)]과 공시 소계. 본문(API) / 주석 표 중 소계와 더 잘 맞는 쪽.
        반환 (rows, subtotal, source) — 세부를 못 찾으면 rows=[]."""
        key = (y, q)
        if key in self._wc_cache:
            return self._wc_cache[key]
        cands = []
        df = self._fs(y, q)
        sub_fs = None
        if df is not None:
            op = df[(df['sj_div'] == 'CF') & (df['region'] == 'OP') & df['amt'].notna()]
            aid = op['account_id'].astype(str)
            st = op[aid.str.contains('AdjustmentsForAssetsLiabilities') & ~op['nm'].str.contains('창출')
                    | op['nm'].str.contains(_WC_SUBTOTAL, regex=True)]
            sub_fs = float(st['amt'].iloc[0]) if len(st) else None
            # XBRL 운전자본 증감 요소(IncreaseDecrease)는 이름과 무관하게 운전자본 (예: '기타자산의 감소(증가) 조정')
            by_id = (aid.str.contains(r'IncreaseDecrease|DecreaseIncrease|AdjustmentsFor(Increase|Decrease)In')
                     & ~aid.str.contains('CashAndCash|AssetsLiabilities'))
            by_nm = ((op['nm'].str.contains(_WC_NAME, regex=True) & ~op['nm'].str.contains(_WC_NOT, regex=True))
                     | op['nm'].str.contains(_WC_PAIRED, regex=True))
            is_wc = (by_id | by_nm) & ~op.index.isin(st.index) & ~op['nm'].str.endswith(':')
            rows = [(r.nm, float(r.amt)) for r in op[is_wc].itertuples()]
            if rows:
                cands.append(('본문', rows, sub_fs))
        filing = self._filing(y, q) if self.cfg.wc_from_notes else None
        if filing is not None:
            try:
                tables = self._doc_tables(filing, 'note', self.cfg.cf_note_title_kw)
            except DartBlockedError:
                raise
            except Exception:
                tables = []
            for tbl in tables:
                labs = [(lab, _norm(c[-1]) if c else lab, v) for lab, v, c in tbl['rows']]
                si = next((k for k, (lab, last, v) in enumerate(labs) if re.search(_WC_SUBTOTAL, last)), None)
                has_gen = any(re.search(r'창출', last) for _, last, _ in labs)
                pick = lambda k: _pick_value(tbl, labs[k][0], labs[k][2], False, None)
                if si is None and not has_gen:
                    # 운전자본만 따로 담은 표(소계 제목은 표 밖, 맨 아래 '계'): 행의 60% 이상이 운전자본 계정명이면 채택
                    body = [k for k, (lab, last, v) in enumerate(labs) if not re.search(r'^(합계|총계|소계|계)$', last)]
                    n_wc = sum(1 for k in body if re.search(_WC_NAME, labs[k][1]) and not re.search(_WC_NOT, labs[k][1]))
                    if len(body) >= 3 and n_wc >= 0.6 * len(body):
                        tot = [k for k in range(len(labs)) if k not in body]
                        rows = [(labs[k][1], pick(k)) for k in body]
                        rows = [(n, v) for n, v in rows if v is not None]
                        if rows:
                            cands.append(('주석', rows, pick(tot[-1]) if tot else None))
                            break
                    continue
                rows, sub = [], (pick(si) if si is not None else None)
                if si is not None:      # XBRL형: 소계 라벨이 접두어로 붙은 행 = 그 소계의 세부
                    pre = labs[si][0]
                    kids = [k for k in range(len(labs)) if k != si and labs[k][0].startswith(pre)]
                    if not kids:        # 일반형: 소계 다음 행부터 다음 구간 전까지
                        for k in range(si + 1, len(labs)):
                            if re.search(r'창출|^이자|^배당|^법인세|순이익|순손익|^조정|합계$|소계$', labs[k][1]):
                                break
                            kids.append(k)
                    rows = [(labs[k][1], pick(k)) for k in kids if not labs[k][1].endswith(':')]
                else:
                    subs = [k for k, (lab, last, v) in enumerate(labs) if re.search(r'^(소계|합계|계)$', last)]
                    if len(subs) >= 2:  # '조정 … 소계 / 운전자본 … 소계' 처럼 이름 없는 소계 둘(삼성전기 2021~22)
                        rows = [(labs[k][1], pick(k)) for k in range(subs[0] + 1, subs[1])]
                        sub = pick(subs[1])
                    else:               # 소계 없음(SK하이닉스 등): 이름으로 운전자본 계정만
                        rows = [(last, pick(k)) for k, (lab, last, v) in enumerate(labs)
                                if re.search(_WC_NAME, last) and not re.search(_WC_NOT, last)]
                rows = [(n, v) for n, v in rows if v is not None]
                if rows:
                    cands.append(('주석', rows, sub))
                    break
        sub = sub_fs if sub_fs is not None else next((c[2] for c in cands if c[2] is not None), None)
        if sub is not None:      # 세부 부호 정규화 (퇴직금 지급 등 유출을 양수로 싣는 공시)
            cands = [(c[0], _wc_fix_signs(c[1], sub), c[2]) for c in cands]
        if not cands:
            res = ([], sub, None)
        elif sub is not None:
            res = min(cands, key=lambda c: (abs(sum(v for _, v in c[1]) - sub), c[0] != '본문'))
            res = (res[1], sub, res[0])
        else:
            res = (cands[0][1], None, cands[0][0])
        self._wc_cache[key] = res
        return res

    def _eval_wc(self, src, y, q):
        rows, sub, srcname = self._wc_details(y, q)
        if not rows:
            return None, self._fs(y, q) is not None
        if src.bucket == '합계':
            return sum(v for _, v in rows), True
        return sum(v for n, v in rows if _wc_bucket(n) == src.bucket), True

    def _point(self, src, y, q, restated=False, basis=None):
        """보고서 (y,q) 기준 원값(분기 흐름 항목은 연초부터 누적). restated: 연간 열 전용(다음 연도 재작성 값 우선).
        basis: FS 기준 강제('own'/'prior') — 분기 차분 시 두 시점을 같은 기준으로 맞추기 위함."""
        if isinstance(src, FS):
            return self._eval_fs(src, y, q, basis)
        if isinstance(src, WC):
            return self._eval_wc(src, y, q)
        if isinstance(src, SGA):
            return self._eval_sga(src, y, q)
        if isinstance(src, API):
            return self._eval_api(src, y, q)
        return self._eval_doc(src, y, q, restated=restated)

    def value(self, src, axis, period):
        """원 단위 값. src가 튜플이면 폴백 체인."""
        mk = (src, axis, period)
        if mk in self._memo:
            return self._memo[mk]
        self._axis = axis                         # 핵심 모드 계정 소유(_owners)를 축별 레이아웃으로 판단
        if isinstance(src, PX):
            v = self._px_value(src, axis, period)
        elif isinstance(src, tuple):
            # 폴백 체인: 처음 값이 있는 소스. 단 0이면 뒤 소스의 0 아닌 값을 우선 (본문에 계정만 있고 0인 경우 등)
            v = None
            for s_ in src:
                x = self.value(s_, axis, period)
                if x is None:
                    continue
                if v is None:
                    v = x
                if x != 0:
                    v = x
                    break
        elif axis == 'A':
            v = self._point(src, period, 4, restated=True)[0]
        else:
            y, q = period
            stock = src.stock
            basis = None
            if isinstance(src, FS) and self.cfg.restated_flows and not stock:
                basis = 'prior' if self._fs(y, q, 'prior') is not None else 'own'
            v, avail_cur = self._point(src, y, q, basis=basis)
            m3 = self._sga_3m(src, y, q) if isinstance(src, SGA) and q in (2, 3) else None
            if m3 is not None:
                self._memo[mk] = m3
                return m3
            if q > 1 and not stock:
                pv, avail = self._point(src, y, q - 1, basis=basis)
                if v is None and pv and isinstance(src, (FS, WC)) and avail_cur:
                    v = 0.0                       # 직전 누적엔 있던 계정이 이번 보고서엔 없음 → 누적 0 (분기값 = −직전 누적)
            if v is not None and q > 1 and not stock:
                if pv is None and isinstance(src, (FS, WC)) and avail:
                    pv = 0.0                      # 이전 보고서엔 계정 자체가 없었음 → 0
                v = None if pv is None else v - pv
        self._memo[mk] = v
        return v

    # ── 엑셀 작성 ──
    def _periods(self, axis):
        return (self.years, self.est_years) if axis == 'A' else (self.quarters, self.est_quarters)

    def _place(self):
        """블록 위치 계산 + 키 레지스트리."""
        self.pos, self.reg = {}, {}
        for sh in self.layout:
            lane_x, x = {}, 2
            for lane in sorted({b.lane for b in sh.blocks}):
                lane_x[lane] = x
                w = max(1 + len(self._periods(b.axis)[0]) + (len(self._periods(b.axis)[1]) if b.est else 0)
                        for b in sh.blocks if b.lane == lane)
                mirror = any(b.mirror for b in sh.blocks if b.lane == lane)
                x += (w + 1) * (2 if mirror else 1)
            cursor = {ln: 2 for ln in lane_x}
            for b in sh.blocks:
                top = cursor[b.lane]
                self.pos[id(b)] = (lane_x[b.lane], top)
                for i, r in enumerate(b.rows):
                    if r.label is None or r.header:
                        continue
                    k = (sh.name, r.key or r.label)
                    self.reg.setdefault(k, []).append((b, top + 3 + i))
                cursor[b.lane] = top + 3 + len(b.rows) + 2

    def _ref(self, token, sheet, block, idx):
        """'{[시트!]키[@-n|@year]}' → 셀 참조 문자열, 실패 시 None."""
        m = re.fullmatch(r'(?:(.+?)!)?(.+?)(?:@(-\d+|year))?', token)
        tsheet, key, mod = m.group(1) or sheet, m.group(2), m.group(3)
        hits = self.reg.get((tsheet, key))
        if not hits:
            raise KeyError(f"수식 참조 키 없음: '{tsheet}!{key}'")
        if len(hits) > 1:
            raise KeyError(f"수식 참조 키 중복: '{tsheet}!{key}' — Row(key=...)로 구분하세요")
        tb, trow = hits[0]
        acts = self._periods(block.axis)[0]
        if mod == 'year':
            j = self.years.index(acts[idx][0]) if acts[idx][0] in self.years else None
        else:
            if tb.axis != block.axis:
                raise ValueError(f"'{token}': 연간/분기 축이 다르면 @year 필요")
            j = idx + (int(mod) if mod else 0)
        if j is None or j < 0 or j >= len(self._periods(tb.axis)[0]):
            return None
        col = get_column_letter(self.pos[id(tb)][0] + 1 + j)
        prefix = '' if tsheet == sheet else f"'{tsheet}'!"
        return f'{prefix}{col}${trow}'

    def _formula(self, f: F, sheet, block, idx):
        refs = {}
        for tok in set(re.findall(r'\{([^{}]+)\}', f.expr)):
            r = self._ref(tok, sheet, block, idx)
            if r is None:
                return None
            refs[tok] = r
        return '=' + re.sub(r'\{([^{}]+)\}', lambda mm: refs[mm.group(1)], f.expr)

    def build(self):
        """수집 + 엑셀 작성."""
        self._check_fye()
        self._decide_basis()
        if self.cfg.layout:
            self.layout = self.cfg.layout
        else:
            px = self._px_frames() if self.cfg.use_price else {}
            if self.cfg.segments is not None:
                seg, split = self.cfg.segments, (True if self.cfg.segment_split is None else self.cfg.segment_split)
                scope = 'biz'
            else:
                found = self._discover_sales_items()
                if found:
                    (seg, split), scope = found, 'sales'
                else:
                    (seg, split), scope = self._discover_segments(), 'biz'
            self.segments, self.segment_split = seg, split
            print(f"[세그먼트] {'품목별 내수/수출' if split else '품목별 판매'}"
                  f"{' (매출실적 표)' if scope == 'sales' else ''} {list(seg) or '없음(매출 합계만)'}")
            self.layout = build_layout(self.cfg, seg, split, INDEX_NAME.get(self.index_code, '지수'),
                                       price=self.cfg.use_price, seg_scope=scope)
        self._lay_fs, self._claim_cache, self._dup_cache = None, {}, {}
        self._place()
        wb = Workbook()
        wb.remove(wb.active)
        st = _Styles()
        miss = []
        self._has_mark = set()
        val_cols, max_num = set(), 0.0              # 값 열 (열 너비 자동 맞춤용)
        for sh in self.layout:
            ws = wb.create_sheet(sh.name)
            lab_cols = {}
            ws.column_dimensions['A'].width = 2
            for bi, b in enumerate(sh.blocks):
                x0, top = self.pos[id(b)]
                acts, ests = self._periods(b.axis)
                ests = ests if b.est else []
                lab = (lambda p, e=False: self._ylabel(p, e)) if b.axis == 'A' else (lambda p, e=False: self._qlabel(*p, e))
                heads = [lab(p) for p in acts] + [lab(p, True) for p in ests]
                tables = [(x0, 1.0, '')] + ([(x0 + len(heads) + 2, 1e8 / self.div, '(억원)')] if b.mirror else [])
                for tx, _, suffix in tables:
                    tag = ' [별도 재무제표 기준]' if bi == 0 and self.basis == 'OFS' else ''
                    st.title(ws.cell(top, tx, b.title + suffix + tag))
                    st.head(ws.cell(top + 2, tx, '항목'))
                    for j, h in enumerate(heads):
                        st.head(ws.cell(top + 2, tx + 1 + j, h), est=j >= len(acts))
                    ws.column_dimensions[get_column_letter(tx)].width = 26
                    lab_cols.setdefault(get_column_letter(tx), []).extend(r.label for r in b.rows if r.label)
                    for j in range(len(heads)):
                        ws.column_dimensions[get_column_letter(tx + 1 + j)].width = 14
                        val_cols.add((sh.name, get_column_letter(tx + 1 + j)))
                for i, r in enumerate(b.rows):
                    y = top + 3 + i
                    if r.label is None:
                        continue
                    for tx, _, _ in tables:
                        st.label(ws.cell(y, tx, r.label), r)
                    if r.header or r.src is None:
                        continue
                    for j, p in enumerate(acts):
                        c = ws.cell(y, x0 + 1 + j)
                        src = r.src
                        if isinstance(src, F):
                            fx = self._formula(src, sh.name, b, j)
                            if fx is None and src.first is not None:
                                src = src.first
                            else:
                                c.value = fx
                        if not isinstance(src, F):
                            v = self.value(src, b.axis, p)
                            if v is None:
                                miss.append({'시트': sh.name, '표': b.title, '항목': r.label, '기간': heads[j],
                                             '소스': _describe(src)})
                            else:
                                c.value = v / self.div if _is_money(src) else v
                        st.num(c, r)
                    if r.flag is not None and acts:
                        a1 = get_column_letter(x0 + 1)
                        rng = f'{a1}{y}:{get_column_letter(x0 + len(acts))}{y}'
                        ws.conditional_formatting.add(rng, FormulaRule(
                            formula=[f'AND(ISNUMBER({a1}{y}),ABS({a1}{y})>{r.flag})'], fill=st.f_warn,
                            font=Font(bold=True, color='9C0006')))
                    if r.warn and acts:                       # 세부 합 ≠ 공시값 → 바탕 주황 (억원 환산표 포함)
                        conds = []
                        for expr in r.warn:
                            try:
                                refs = {tok: self._ref(tok, sh.name, b, 0) for tok in set(re.findall(r'\{([^{}]+)\}', expr))}
                            except (KeyError, ValueError):
                                continue
                            if all(refs.values()):
                                conds.append(re.sub(r'\{([^{}]+)\}', lambda mm: refs[mm.group(1)], expr))
                        if conds:
                            rule = FormulaRule(formula=[conds[0] if len(conds) == 1 else 'OR(' + ','.join(conds) + ')'],
                                               fill=st.f_mismatch)
                            for tx, _, _ in tables:
                                ws.conditional_formatting.add(
                                    f'{get_column_letter(tx + 1)}{y}:{get_column_letter(tx + len(acts))}{y}', rule)
                    if r.mark and acts:
                        try:
                            cond = self._formula(F(r.mark), sh.name, b, 0)
                        except (KeyError, ValueError):
                            cond = None
                        if cond:
                            a1 = get_column_letter(x0 + 1)
                            rng = f'{a1}{y}:{get_column_letter(x0 + len(acts))}{y}'
                            ws.conditional_formatting.add(rng, FormulaRule(formula=[cond[1:]], fill=st.f_mark))
                            self._has_mark.add(sh.name)
                    if b.mirror and r.fmt == 'amt':          # 억원 환산표 (E열도 IF로 빈칸 유지)
                        mx, mdiv = tables[1][0], tables[1][1]
                        for j in range(len(heads)):
                            s = f'{get_column_letter(x0 + 1 + j)}{y}'
                            st.num(ws.cell(y, mx + 1 + j, f'=IF({s}="","",{s}/{mdiv:g})'), r, mirror=True)
            ws.sheet_view.zoomScale = 85
            # 라벨 열: 가장 긴 항목명에 맞춤 (한글은 2칸으로 계산, 최대 50)
            for col, labels in lab_cols.items():
                w = max((sum(2 if ord(ch) > 0x1100 else 1 for ch in lb) for lb in labels), default=20)
                ws.column_dimensions[col].width = min(50, max(26, w * 0.95 + 2))
            for row in ws.iter_rows():
                for c in row:
                    if isinstance(c.value, (int, float)) and not isinstance(c.value, bool):
                        max_num = max(max_num, abs(c.value))
            if sh.name in self._has_mark:
                c = ws.cell(1, 2, '주황 칸 = 그 기간 세부 항목의 합이 공시 합계와 다름 → 공시 합계가 참값, 세부(내역) 쪽 확인 (검증 시트 참조)')
                c.font = Font(italic=True, color='C55A11')

        # 값 열: 통합문서에서 가장 큰 숫자(쉼표·괄호 포함)가 ###로 안 보이게 너비를 맞춤 — 수식 칸도 같은 규모
        vw = max(14, len(f'{max_num:,.0f}') + 5)
        for name, col in val_cols:
            wb[name].column_dimensions[col].width = vw

        if self.cfg.use_price and self._px_frames():
            self._write_daily_px(wb.create_sheet('주가(일별)'), st)
        if self.cfg.charts:
            self._write_charts(wb, st)
        if self.cfg.raw_sheets:
            for ax, nm in (('A', '원본_연간'), ('Q', '원본_분기')):
                self._write_raw(wb.create_sheet(nm), ax, st)
        self._write_unmapped(wb.create_sheet('미매핑 계정'), st)
        restates = self.basis_notes + self._detect_restatements() + self._big_unmapped()
        self.missing = pd.DataFrame(miss, columns=['시트', '표', '항목', '기간', '소스'])
        if ((self.missing['시트'] == A_MAIN) & (self.missing['항목'] == '매출액')).sum() >= len(self.years):
            print("  ⚠ 매출액을 한 해도 못 찾음 — 금융업(은행·보험·증권) 등 손익 구조가 다른 기업이면 "
                  "ExcelConfig(layout=...)로 전용 레이아웃을 넘기세요. (원본_연간 시트에 전 계정은 수록됨)")
        ws = wb.create_sheet('수집현황')
        ws.append([f'{self.corp_name} ({self.corp_code}) / 기준일 {self.cfg.as_of} / 단위 {self.cfg.unit} / {self._basis_word()} 기준'])
        for msg in restates:
            ws.append([msg])
        ws.append(['못 찾은 항목 — 대부분 그 회사에 해당 계정이 없는 경우(정상). 합계 정합성은 검증 시트, '
                   '어느 행에도 안 잡힌 공시 계정은 미매핑 계정 시트를 보세요.'])
        ws.append(list(self.missing.columns))
        for rec in self.missing.itertuples(index=False):
            ws.append(list(rec))
        for col, w in zip('ABCDE', (22, 12, 34, 12, 80)):
            ws.column_dimensions[col].width = w
        wb.calculation = CalcProperties(fullCalcOnLoad=True)   # 차트·수식 값을 열 때 계산
        os.makedirs(os.path.dirname(os.path.abspath(self.out_path)), exist_ok=True)
        wb.save(self.out_path)
        print(f"[엑셀] 저장 → {self.out_path}  (미수집 {len(self.missing)}칸)")
        return self

    def run(self):
        return self.build()

    # ── 진단 도구 ──
    def show_accounts(self, keyword, y=None, q=4, sj=None):
        """수집된 재무제표 본문에서 계정명 탐색 (정규식 튜닝용)."""
        df = self._fs(y or self.years[-1], q)
        if df is None:
            print("데이터 없음"); return None
        d = df[df['nm'].map(lambda x: bool(re.search(keyword, x)))]
        if sj:
            d = d[d['sj_div'].isin(sj)]
        return d[['sj_div', 'region', 'account_id', 'account_nm', 'amt']]

    def show_tables(self, title_kw, y=None, q=4, scope='note', top=3):
        """공시 원문에서 title_kw 표 후보의 행 라벨 확인 (주석 파싱 튜닝용)."""
        filing = self._filing(y or self.years[-1], q)
        if filing is None:
            print("보고서 없음"); return
        for i, t in enumerate(self._doc_tables(filing, scope, title_kw)[:top]):
            print(f"--- 표 {i} (단위배수 {t['unit']:g}) 헤더: {t['header']}")
            for label, vals, _ in t['rows'][:30]:
                print(f"   {label[:40]:<40} {list(vals.values())[:4]}")


def _describe(src):
    if isinstance(src, tuple):
        return ' → '.join(_describe(s) for s in src)
    return src.describe() if hasattr(src, 'describe') else str(src)


class _Styles:
    def __init__(self):
        thin = Side(style='thin', color='BFBFBF')
        self.b_head = Border(bottom=thin, top=thin)
        self.f_head = PatternFill('solid', fgColor='D9E1F2')
        self.f_est = PatternFill('solid', fgColor='FFF2CC')
        self.f_sec = PatternFill('solid', fgColor='F2F2F2')
        self.f_warn = PatternFill('solid', fgColor='FFC7CE')
        self.f_mark = PatternFill('solid', fgColor='F8CBAD')     # 세부 합 ≠ 공시 합계 (주황)
        self.f_mismatch = PatternFill('solid', fgColor='FCD5B4')   # 세부 합 ≠ 공시값 (주황)

    def title(self, c):
        c.font = Font(bold=True, size=12)

    def head(self, c, est=False):
        c.font = Font(bold=True)
        c.fill = self.f_est if est else self.f_head
        c.alignment = Alignment(horizontal='center')
        c.border = self.b_head

    def label(self, c, r):
        c.font = Font(bold=r.bold or r.header)
        if r.header:
            c.fill = self.f_sec
        if r.fmt == 'pct':
            c.alignment = Alignment(horizontal='left', indent=1)

    def num(self, c, r, mirror=False):
        if r.fmt == 'pct':
            c.number_format = '0.00%'
        elif r.fmt == 'x':
            c.number_format = '0.00'
        elif r.fmt == 'num':
            c.number_format = '#,##0.00'
        else:
            c.number_format = '#,##0.0_);[Red]\\(#,##0.0\\)' if mirror else '#,##0_);[Red]\\(#,##0\\)'
        if r.bold:
            c.font = Font(bold=True)


def _is_money(src):
    if isinstance(src, tuple):
        return _is_money(src[0])
    return getattr(src, 'money', True)


# ──────────────────────────────────────────────────────────────────────────
# 6. KRX (pykrx) 보조 — dart_utils에 없는 시가총액·지수·시장판별
# ──────────────────────────────────────────────────────────────────────────
INDEX_NAME = {'1001': '코스피', '2001': '코스닥'}


def _pykrx_ready(tries=3, wait=15):
    """pykrx는 import 시점에 KRX 로그인을 함 — 일시 장애(빈 응답·중복 로그인)면 예외로 죽으므로 재시도."""
    import importlib
    import sys as _sys
    for k in range(tries):
        try:
            if 'pykrx' in _sys.modules:
                return True
            importlib.import_module('pykrx')
            return True
        except Exception as e:
            for m in [m for m in _sys.modules if m.startswith('pykrx')]:
                del _sys.modules[m]
            logger.warning(f"pykrx 초기화 실패({k + 1}/{tries}): {e}")
            if k + 1 < tries:
                time.sleep(wait)
    return False


def _pykrx_frame(fn):
    try:
        df = fn()
    except Exception as e:
        logger.error(f"pykrx 조회 실패: {e}")
        return None
    if df is None or df.empty:
        return None
    df = df.reset_index()
    df = df.rename(columns={df.columns[0]: 'basDt'})
    df['basDt'] = pd.to_datetime(df['basDt'])
    return df.sort_values('basDt').reset_index(drop=True)


def krx_market_cap(stock_code, begin_date, end_date):
    """일별 시가총액·상장주식수 (basDt, 시가총액, 거래량, 거래대금, 상장주식수)."""
    from pykrx import stock
    return _pykrx_frame(lambda: stock.get_market_cap(begin_date, end_date, stock_code))


def krx_ohlcv_raw(stock_code, begin_date, end_date):
    """KRX 일별 OHLCV 원주가 (수정주가 소스가 막혔을 때 폴백)."""
    from pykrx import stock
    return _pykrx_frame(lambda: stock.get_market_ohlcv(begin_date, end_date, stock_code, adjusted=False))


def krx_index_ohlcv(index_code, begin_date, end_date):
    """지수 일별 OHLCV (index_code: '1001' 코스피 / '2001' 코스닥)."""
    from pykrx import stock
    return _pykrx_frame(lambda: stock.get_index_ohlcv(begin_date, end_date, index_code))


def krx_detect_index(stock_code, date):
    """종목이 속한 시장의 대표지수 코드 ('1001'/'2001'), 못 찾으면 None(코넥스 등)."""
    from pykrx import stock
    for market, idx in (('KOSPI', '1001'), ('KOSDAQ', '2001')):
        try:
            if stock_code in stock.get_market_ticker_list(date, market=market):
                return idx
        except Exception as e:
            logger.warning(f"{market} 종목목록 조회 실패: {e}")
    return None


# ──────────────────────────────────────────────────────────────────────────
# 7. DartExcelPipeline 확장 메서드 (세그먼트 탐지 / KRX / 원본 시트 / 결산월 점검)
# ──────────────────────────────────────────────────────────────────────────
_GENERIC_CELL = (r'^(제품|상품|용역|서비스|기타매출|매출유형|사업부문|부문|품목|주요품목|구분|수출|내수|국내|해외|로컬|'
                 r'합계|소계|총계|계|기타|매출액|비율|비중|-)$')


def _seg_candidates(self, y):
    """(y) 사업보고서 매출 표에서 세그먼트 후보 [(연결매출 일치?, split, [이름], 부문표?, {이름: 품목})]."""
    c = self.cfg
    de = re.compile(rf'^({c.domestic_kw}|{c.export_kw})$')
    f = self._filing(y, 4)
    if f is None:
        return []
    try:
        tables = self._doc_tables(f, 'biz', c.sales_title_kw)
    except DartBlockedError:
        raise
    except Exception as e:
        logger.warning(f"세그먼트 탐지 실패({y}): {e}")
        return []
    rev_src = is_(r'^매출액$', r'^수익\(매출액\)$', r'^영업수익$', r'^매출$', ids=('ifrs-full_Revenue',))
    rev = self._eval_fs(rev_src, y, 4)[0]
    cands = []
    for split in (True, False):
        for t in tables:
            if not split and not re.search(r'제\s*\d+\s*기|\d{4}|당기|당분기', ' '.join(t['header'])):
                continue
            by_div = bool(re.search(r'부\s*문', t['header'][0] if t['header'] else ''))
            rest_of = lambda cells: [x.strip() for x in cells
                                     if not re.match(_GENERIC_CELL, x.strip()) and not re.search(r'합계|소계|총계', x)
                                     and not re.fullmatch(r'[\d\.,\-\(\)%\s]+', x) and len(x.strip()) <= 40]
            if by_div:
                # 부문 아래 품목이 여럿이면(예: 테스트사업 = Wafer Test + PKG Test) 품목 단위로 —
                # 부문 단위로 잡으면 첫 품목 행만 읽히고, 부문 열이 없는 과거 보고서와도 이름이 안 맞음
                dp = {}
                for _, _, cells in t['rows']:
                    r_ = rest_of(cells)
                    if len(r_) >= 2:
                        dp.setdefault(r_[0], set()).add(r_[-1])
                if any(len(v) >= 2 for v in dp.values()):
                    by_div = False
            names, prods, n_de, seg_sum, total = [], {}, 0, 0.0, None
            for label, vals, cells in t['rows']:
                if re.search(r'^(합계|총계|계)$|^(합|총)계', label):
                    if not re.search(rf'{c.domestic_kw}|{c.export_kw}', label):
                        total = _pick_value(t, label, vals, False, None)
                    continue
                has_de = any(de.match(x.strip()) for x in cells)
                n_de += has_de
                if has_de != split or re.search(r'합계|소계|총계', label):
                    continue
                rest = rest_of(cells)
                if rest:
                    nm = rest[0] if by_div else rest[-1]
                    if re.fullmatch(r'(\S\s)+\S', nm):          # '기 타' → '기타'
                        nm = nm.replace(' ', '')
                    if nm not in names:
                        names.append(nm)
                        prods[nm] = rest[-1]
                    seg_sum += _pick_value(t, label, vals, False, None)
            if (split and n_de >= 2 and names) or (not split and 2 <= len(names) <= 20):
                tot = total if total is not None else seg_sum
                ok = bool(rev) and abs(tot - rev) <= 0.03 * abs(rev)
                cands.append((ok, split, names, by_div, prods))
    return cands


_ITEM_GENERIC = r'^(상품|제품|용역|서비스|기타.*|제[ㆍ·]?상품.*|상품매출|제품매출|부문간.*|내부거래.*|연결조정.*|조정.*)$'
_TOTAL_CELL = r'합계|소계|총계|^계$|^합$|^총$'


def _sales_struct(self, filing):
    """'II. 사업의 내용 → 가. 매출실적' 표를 품목 행으로 정리.
    반환 {'tbl': 표(라벨 '품목|D'(내수)·'품목|E'(수출)·'품목|'(구분 없음)), 'items': [(키, 표시명)], 'split', 'total'} 또는 None.
    · 품목: 헤더 '품목' 열 (그 열이 'TV, 모니터, …' 같은 설명 목록이면 맨 앞 구분 열 = 부문)
            '품목' 헤더가 없으면 내수/수출 칸 바로 앞 라벨 칸.
    · 상품·기타·내부거래 제거 같은 행과 소계·합계 행은 품목에서 뺌 → 시트의 '[차액] 매출액 − 세그먼트 합'에 들어감."""
    ck = (str(filing.rcept_no), 'SALES')
    if ck in self._tables_cache:
        return self._tables_cache[ck]
    c = self.cfg
    dom_re, exp_re = re.compile(rf'^({c.domestic_kw})$'), re.compile(rf'^({c.export_kw})$')
    pages = self._pages(filing)
    cand = ([p for p in pages if re.search(r'매출', p[0]) and not re.search(r'채권|매출액|원가|주석|재무', p[0])]
            + [p for p in pages if '사업의 내용' in p[0]])
    out = None
    for _, html in cand:
        soup = BeautifulSoup(html, 'html.parser')
        pu = _unit_of(soup.get_text()[:1500])
        heads = [s for s in soup.find_all(string=re.compile(r'매\s*출\s*실\s*적'))
                 if s.find_parent('table') is None and len(s.strip()) <= 40]
        for h in heads:
            for tag in h.find_all_next('table', limit=4):
                out = _sales_from_table(tag, pu, dom_re, exp_re)
                if out:
                    break
            if out:
                break
        if out:
            break
    self._tables_cache[ck] = out
    return out


def _sales_from_table(tag, pu, dom_re, exp_re):
    base = _parse_table(tag, pu)
    if not base or len(base['rows']) < 2:
        return None
    grid = _grid(tag)
    width = max(len(r) for r in grid)
    grid = [r + [''] * (width - len(r)) for r in grid]
    n_head = 0
    for r in grid[:4]:
        if any(_to_num(x) is not None and x.strip() not in ('-',) for x in r[1:]):
            break
        n_head += 1
    hdr_n = [re.sub(r'\s+', '', h) for h in base['header']]
    item_col = next((j for j, h in enumerate(hdr_n) if '품목' in h), None)
    body = [r for r in grid[n_head:] if any(_to_num(x) is not None for j, x in enumerate(r) if j > 0)]
    if item_col is not None:
        descr = [r[item_col] for r in body if r[item_col].strip() and _to_num(r[item_col]) is None]
        if descr and sum(1 for x in descr if ',' in x or '，' in x or len(x) > 25) >= 0.5 * len(descr):
            item_col = 0                       # 품목 칸이 설명 목록 → 맨 앞 구분(부문) 열
    rows, items, split, total = [], [], False, None
    for r in body:
        vals = {j: _to_num(x) for j, x in enumerate(r) if j > 0 and _to_num(x) is not None}
        labs = [(j, x.strip()) for j, x in enumerate(r) if x.strip() and _to_num(x) is None]
        ln = [(j, re.sub(r'\s+', '', x)) for j, x in labs]
        de = next(('D' if dom_re.match(n) else 'E' for _, n in ln if dom_re.match(n) or exp_re.match(n)), '')
        if any(re.search(_TOTAL_CELL, n) for _, n in ln):
            if ln and re.search(_TOTAL_CELL, ln[0][1]) and not de:
                total = _pick_value(base, '', vals, False, None)     # 맨 앞 칸이 합계 = 표 전체 합계
            continue
        if item_col is not None:
            item = r[item_col].strip() if item_col < len(r) else ''
        else:
            rest = [x for (j, x), (_, n) in zip(labs, ln)
                    if not dom_re.match(n) and not exp_re.match(n) and not re.match(_GENERIC_CELL, n)]
            item = rest[-1] if rest else ''
        key = re.sub(r'\s+', '', item)
        if not key or _to_num(item) is not None or re.match(_ITEM_GENERIC, key) or dom_re.match(key) or exp_re.match(key):
            continue
        split = split or bool(de)
        rows.append((f'{key}|{de}', vals, [key, de]))
        if key not in [k for k, _ in items]:
            items.append((key, re.sub(r'\s+', ' ', item)))
    if not items:
        return None
    return {'tbl': {'header': base['header'], 'rows': rows, 'unit': base['unit']},
            'items': items, 'split': split, 'total': total}


def _discover_sales_items(self):
    """조회 기간 사업보고서들의 '가. 매출실적' 표에서 품목 목록 (최신 보고서 순서 + 과거에만 있는 품목)."""
    items, split, latest = [], None, None
    for y in reversed(self.years):
        f = self._filing(y, 4)
        if f is None:
            continue
        try:
            st = self._sales_struct(f)
        except DartBlockedError:
            raise
        except Exception as e:
            logger.warning(f"매출실적 표 파싱 실패({y}): {e}")
            st = None
        if not st:
            continue
        if split is None:
            split, latest = st['split'], (y, st)
        for k, d in st['items']:
            if k not in [x[0] for x in items]:
                items.append((k, d))
    if not items:
        return None
    y, st = latest
    rev_src = is_(r'^매출액$', r'^수익\(매출액\)$', r'^영업수익$', r'^매출$', ids=('ifrs-full_Revenue',))
    rev = self._eval_fs(rev_src, y, 4)[0]
    if st['total'] is not None and rev and abs(st['total'] - rev) > 0.03 * abs(rev):
        print(f"  ⚠ {y}년 매출실적 표 합계({st['total'] / 1e8:,.0f}억)가 매출액({rev / 1e8:,.0f}억)과 3% 넘게 다름 — "
              "차이는 '[차액]' 행에 표시")
    return {d: [k] for k, d in items}, bool(split)


def _discover_segments(self):
    """최신 사업보고서 '매출실적' 표에서 품목(세그먼트) 자동 탐지.
    ① 내수/수출 구분 행이 있으면 품목별 내수·수출 분리  ② 없으면 품목별 합계 행.
    · 후보 표가 여럿이면 '합계' 행(없으면 세그먼트 합)이 연결 매출액과 ±3% 이내인 표를 우선
      (별도 기준 내수/수출 표가 연결 부문별 표보다 먼저 잡히는 문제 방지).
    · 과거 보고서의 부문명이 바뀐 경우(예: 광학통신솔루션→광학솔루션) 품목 설명이 겹치는 1:1 대응이면 별칭 추가."""
    for i, y in enumerate(reversed(self.years)):
        cands = self._seg_candidates(y)
        hit = next((x for x in cands if x[0]), None)
        if not hit:
            if cands:
                print(f"  ⚠ {y}년 매출 표 중 합계가 연결 매출액과 맞는 표가 없음 — 세그먼트 생략"
                      " (필요하면 ExcelConfig(segments=...)로 지정)")
            continue
        ok, split, names, by_div, prods = hit
        pre = '^' if by_div else ''     # 부문 열이 맨 앞인 표는 라벨 시작에 고정 ('기타'가 '…기타매출'에 걸리는 것 방지)
        segs = {n: [pre + re.escape(_norm(n))] for n in names}
        toks = lambda p: {t for t in re.split(r'[,/ㆍ·\s]+|등$', _norm(p)) if len(t) >= 2}
        for oy in [yy for yy in self.years if yy < y]:
            old = next((x for x in self._seg_candidates(oy) if x[0] and x[1] == split and x[3] == by_div), None)
            if not old:
                continue
            gone = [o for o in old[2] if o not in names]
            new_only = [n for n in names if n not in old[2]]
            link = {(n, o) for n in new_only for o in gone if toks(prods[n]) & toks(old[4][o])}
            for n, o in link:
                if sum(1 for x in link if x[0] == n) == 1 and sum(1 for x in link if x[1] == o) == 1:
                    alias = pre + re.escape(_norm(o))
                    if alias not in segs[n]:
                        segs[n].append(alias)
                        print(f"  [세그먼트 별칭] {oy}년 '{o}' → '{n}'")
        return segs, split
    return {}, True


def _check_fye(self):
    """12월 결산이 아니면 경고 (분기 매핑이 달라짐)."""
    names = [getattr(f, 'report_nm', '') for f in self._search(self.years[-1] + 1)]
    annual = [n for n in names if '사업보고서' in n]
    if annual and not any('.12)' in n for n in annual):
        print(f"  ⚠ 12월 결산이 아닌 것으로 보임({annual[0]}) — 이 모듈은 12월 결산 기준. 연간·분기 값이 비거나 어긋날 수 있음")


def _px_frames(self):
    """KRX 일별 프레임 {'ohlcv','cap','fund','index'} (parquet 캐시). 캐시가 다 있으면 KRX 로그인 없이 사용."""
    if getattr(self, '_pxf', None) is not None:
        return self._pxf
    self._pxf, self.index_code = {}, self.cfg.index_code
    if not self.cfg.use_price or not _ensure_krx_login():
        if self.cfg.use_price:
            print("  ⚠ KRX 로그인 정보(KRX_ID/KRX_PW) 없음 — 주가 생략")
        return self._pxf
    code = str(self.cfg.stock_code).zfill(6)
    y0 = min([self.years[0]] + [y for y, _ in self.quarters[:1]])
    last = max([pd.Timestamp(self.years[-1], 12, 31)] +
               [pd.Timestamp(y, 3 * q, 1) + pd.offsets.MonthEnd(0) for y, q in self.quarters[-1:]])
    b, e = f'{y0}0101', min(pd.Timestamp(self.cfg.as_of), last).strftime('%Y%m%d')
    cdir = self._p('px_cache')
    os.makedirs(cdir, exist_ok=True)
    have = lambda key: os.path.exists(os.path.join(cdir, key + '.parquet'))
    idx_file = os.path.join(cdir, f'index_code_{code}.json')
    if self.index_code is None and os.path.exists(idx_file):
        self.index_code = json.load(open(idx_file)).get('index_code')
    need_login = (self.index_code is None
                  or not (have(f'krx_ohlcv_{code}_{b}_{e}') or have(f'krx_ohlcv_{code}_{b}_{e}_raw'))
                  or not have(f'krx_cap_{code}_{b}_{e}') or not have(f'krx_fund_{code}_{b}_{e}')
                  or not have(f'krx_index_{self.index_code}_{b}_{e}'))
    if need_login and not _pykrx_ready():
        print("  ⚠ KRX 로그인/pykrx 초기화 실패(3회 재시도 — KRX 점검 시간일 수 있음) — 주가 시트 생략")
        return self._pxf
    if self.index_code is None:
        self.index_code = krx_detect_index(code, e)
        if self.index_code:
            json.dump({'index_code': self.index_code}, open(idx_file, 'w'))
    fetch = {'ohlcv': lambda: get_adjusted_ohlcv_krx(code, b, e),
             'cap': lambda: krx_market_cap(code, b, e),
             'fund': lambda: get_fundamental_krx(b, e, code)}
    if self.index_code:
        fetch['index'] = lambda: krx_index_ohlcv(self.index_code, b, e)
    for kind, fn in fetch.items():
        key = f"krx_{kind}_{self.index_code if kind == 'index' else code}_{b}_{e}"
        if kind == 'ohlcv' and not have(key) and have(key + '_raw'):
            key += '_raw'                                    # 이전 실행에서 원주가로 폴백해 둔 캐시
        df, info = cached_fetch(fn, cdir, key)
        if (df is None or not len(df)) and kind == 'ohlcv':
            # 수정주가는 pykrx가 네이버 차트(fchart.stock.naver.com)에서 받음 → 막히면 KRX 원주가로 폴백
            print("  ⚠ 수정주가 조회 실패 — KRX 원주가(adjusted=False)로 대체 (기간 중 액면분할·무상증자 있으면 왜곡)")
            df, info = cached_fetch(lambda: krx_ohlcv_raw(code, b, e), cdir, key + '_raw')
        elif kind == 'ohlcv' and key.endswith('_raw'):
            print("  ⚠ 주가는 KRX 원주가(수정주가 아님) 캐시 사용")
        if df is not None and len(df):
            self._pxf[kind] = df.assign(basDt=pd.to_datetime(df['basDt'])).set_index('basDt').sort_index()
        else:
            print(f"  ⚠ KRX {kind} 데이터 없음")
        if info.get('source') == 'cold':
            time.sleep(self.cfg.sleep)
    print(f"[KRX] {code} {b}~{e} / 지수 {INDEX_NAME.get(self.index_code, '없음')} / 수집 {list(self._pxf)}")
    return self._pxf


def _px_value(self, src, axis, period):
    df = self._px_frames().get(src.kind)
    if df is None or src.col not in df:
        return None
    if axis == 'A':
        end = pd.Timestamp(period, 12, 31)
    else:
        y, q = period
        end = pd.Timestamp(y, 3 * q, 1) + pd.offsets.MonthEnd(0)
    s = df.loc[(df.index <= end) & (df.index > end - pd.Timedelta(days=20)), src.col].dropna()
    return float(s.iloc[-1]) if len(s) else None


def _write_daily_px(self, ws, st):
    f = self._pxf
    parts = []
    if 'ohlcv' in f:
        parts.append(f['ohlcv'][[c for c in ('시가', '고가', '저가', '종가', '거래량') if c in f['ohlcv']]])
    if 'cap' in f:
        parts.append(f['cap'][[c for c in ('시가총액', '상장주식수') if c in f['cap']]])
    if 'index' in f and '종가' in f['index']:
        parts.append(f['index'][['종가']].rename(columns={'종가': f"{INDEX_NAME.get(self.index_code, '지수')}"}))
    if 'fund' in f:
        parts.append(f['fund'][[c for c in ('EPS', 'PER', 'BPS', 'PBR', 'DPS', 'DIV') if c in f['fund']]])
    if not parts:
        return
    df = pd.concat(parts, axis=1).sort_index()
    ws.append([f'{self.corp_name} KRX 일별 시세 (수정주가, 원 / 시가총액 원)'])
    ws.append(['일자'] + list(df.columns))
    for c in ws[2]:
        st.head(c)
    for dt, row in df.iterrows():
        ws.append([dt.to_pydatetime()] + [None if pd.isna(v) else float(v) for v in row.values])
    for r in ws.iter_rows(min_row=3):
        r[0].number_format = 'yyyy-mm-dd'
        for c in r[1:]:
            c.number_format = '#,##0.00' if ws.cell(2, c.column).value in ('PER', 'PBR', 'DIV') else '#,##0'
    ws.column_dimensions['A'].width = 12
    for j in range(2, len(df.columns) + 2):
        ws.column_dimensions[get_column_letter(j)].width = 16
    ws.freeze_panes = 'B3'


def _raw_period(self, y, q):
    """보고서 하나의 계정 → {키: (계정명, 원값)} (같은 키 반복은 순번으로 구분)."""
    df = self._fs(y, q)
    if df is None:
        return None
    out, seen = {}, {}
    for r in df[df['sj_div'] != 'SCE'].itertuples():
        aid = str(r.account_id)
        base = (r.sj_div, r.region or '', aid if not aid.startswith('-') else 'nm:' + r.nm)
        n = seen.get(base, 0)
        seen[base] = n + 1
        out[base + (n,)] = (r.account_nm, aid, None if pd.isna(r.amt) else float(r.amt))
    return out


def _write_raw(self, ws, axis, st):
    """공시된 전 계정(자본변동표 제외) × 기간. 분기 손익·현금흐름은 누적 차분한 분기값."""
    periods = self.years if axis == 'A' else self.quarters
    cols = {}
    for p in periods:
        if axis == 'A':
            cur = self._raw_period(p, 4)
        else:
            y, q = p
            cur = self._raw_period(y, q)
            if cur is not None and q > 1:
                prev = self._raw_period(y, q - 1)
                for k, (nm, aid, v) in list(cur.items()):
                    if k[0] == 'BS' or v is None:
                        continue
                    if prev is None:
                        cur[k] = (nm, aid, None)
                    else:
                        pv = prev.get(k, (None, None, 0.0))[2]
                        cur[k] = (nm, aid, v - (pv or 0.0))
        cols[p] = cur or {}
    order, meta = [], {}
    for p in reversed(periods):                     # 최신 보고서 계정 순서 우선
        for k, (nm, aid, _) in cols[p].items():
            if k not in meta:
                order.append(k)
                meta[k] = (nm, aid)
    sj_rank = {'BS': 0, 'IS': 1, 'CIS': 2, 'CF': 3}
    order.sort(key=lambda k: sj_rank.get(k[0], 9))  # stable: 보고서 내 순서 유지
    lab = (lambda p: self._ylabel(p)) if axis == 'A' else (lambda p: self._qlabel(*p))
    ws.append([f'{self.corp_name} 공시 전 계정 ({"연간" if axis == "A" else "분기, 손익·현금흐름은 분기값"}) / 단위 {self.cfg.unit} / {self._basis_word()}'])
    ws.append(['재무제표', '구분', 'account_id', '계정명'] + [lab(p) for p in periods])
    for c in ws[2]:
        st.head(c)
    for k in order:
        nm, aid = meta[k]
        vals = [cols[p].get(k, (None, None, None))[2] for p in periods]
        ws.append([k[0], k[1], aid, nm] + [None if v is None else v / self.div for v in vals])
    for r in ws.iter_rows(min_row=3, min_col=5):
        for c in r:
            c.number_format = '#,##0_);[Red]\\(#,##0\\)'
    for col, w in zip('ABCD', (8, 6, 44, 34)):
        ws.column_dimensions[col].width = w
    for j in range(5, len(periods) + 5):
        ws.column_dimensions[get_column_letter(j)].width = 14
    ws.freeze_panes = 'E3'


def _write_unmapped(self, ws, st):
    """레이아웃 어느 행에도 안 잡힌 공시 잎 계정 × 기간 (연간 = 사업보고서, 분기 = 각 보고서의 누적/잔액 원값)."""
    periods = [(y, 4, self._ylabel(y)) for y in self.years] + \
              [(y, q, self._qlabel(y, q) + ('' if q == 4 else ' 누적')) for y, q in self.quarters if q != 4]
    data, meta, order = {}, {}, []
    for y, q, lab in periods:
        u = self.unmapped(y, q)
        if u is None or not len(u):
            continue
        for r in u.itertuples(index=False):
            k = (r.재무제표, r.구간, r.account_id if not str(r.account_id).startswith('-') else 'nm:' + _norm(r.계정명))
            if k not in meta:
                meta[k] = (r.계정명, r.구분); order.append(k)
            data[(k, lab)] = r.amt
    ws.append([f'{self.corp_name} 미매핑 계정 — 어느 레이아웃 행에도 안 잡힌 공시 계정 / 단위 {self.cfg.unit}'])
    ws.append(['BS·투자·재무CF 계정은 각 구간 「미분류」 행에 합산되어 합계는 맞음. 금액이 크거나 자주 나오면 '
               '레이아웃 패턴에 추가하세요. 분기는 보고서 원값(손익·CF 누적).'])
    labs = [p[2] for p in periods]
    ws.append(['재무제표', '구간', 'account_id', '계정명', '구분'] + labs)
    for c in ws[3]:
        st.head(c)
    rank = {'BS': 0, 'IS': 1, 'CIS': 1, 'CF': 2}
    order.sort(key=lambda k: (rank.get(k[0], 9), k[1] or ''))
    for k in order:
        nm, kind = meta[k]
        vals = [data.get((k, l)) for l in labs]
        ws.append([k[0], k[1], k[2] if not k[2].startswith('nm:') else '-', nm, kind] +
                  [None if v is None or pd.isna(v) else v / self.div for v in vals])
    for r in ws.iter_rows(min_row=4, min_col=6):
        for c in r:
            c.number_format = '#,##0_);[Red]\\(#,##0\\)'
    for col, w in zip('ABCDE', (8, 6, 40, 34, 22)):
        ws.column_dimensions[col].width = w
    for j in range(6, len(labs) + 6):
        ws.column_dimensions[get_column_letter(j)].width = 14
    ws.freeze_panes = 'F4'


def _note_split(self, kind, y, q):
    """(y,q) 보고서 주석 표(판관비 내역 / 비용의 성격별 분류) → {묶음키: 금액} (누적·원 단위).
    한 표에서 모든 묶음을 읽음. 표 항목 합이 손익계산서 대응 값과 맞는 표를 우선, 없으면 합계가 가장 가까운 표(±50%)."""
    ck = ('split', kind, y, q)
    if ck in self._tables_cache:
        return self._tables_cache[ck]
    title_attr, groups, rnd_key, tgt_labels, sig, skip_re, rnd_parts = NOTE_SPLITS[kind]
    res = None
    filing = self._filing(y, q)
    tv = []
    for lab in tgt_labels:
        src_ = next((r.src for sh in self.layout if sh.name == A_MAIN for b in sh.blocks for r in b.rows
                     if r.label == lab), None)
        tv.append(self._eval_fs(src_, y, q)[0] if isinstance(src_, FS) else None)
    target = sum(v for v in tv if v is not None) if any(v is not None for v in tv) else None
    if filing is not None and target:
        try:
            tables = self._doc_tables(filing, 'note', getattr(self.cfg, title_attr))
            if sig:
                tables = tables + self._sig_tables(filing, 'note', sig)
        except DartBlockedError:
            raise
        except Exception as e:
            logger.warning(f"{y} {q}Q {kind} 주석 파싱 실패: {e}")
            tables = []
        tol = max(abs(target) * 0.002, 1e6)
        best = None
        for t in tables:
            rows = []
            # XBRL형 계층 표: 하위 행이 있는 상위 행(예: '종업원급여' 아래 급여·퇴직급여·복리후생비)은 빼고 하위만 집계
            parents = {_norm(c[-2]) for _, v_, c in t['rows'] if v_ and c and len(c) >= 2}
            # '종업원급여비용합계'처럼 인건비 총액만 있는 표: 이름에 '합계'가 있어도 비용 항목 (급여·퇴직 등 하위 행이 따로 있으면 제외)
            pay_parts = any(re.search(r'^(급여|급료|임금|상여|퇴직|복리후생)', _norm(c[-1]) if c else l)
                            for l, v_, c in t['rows'] if v_)
            for label, vals, cells in t['rows']:
                if not vals:
                    continue
                if cells and len(cells) >= 1 and _norm(cells[-1]) in parents and \
                        (len(cells) < 2 or _norm(cells[-2]) != _norm(cells[-1])):
                    continue
                last = _norm(cells[-1]) if cells else label
                last = re.sub(r'(\((\*|주|注)?\s*\d*\)|\*\d*)+$', '', last) or last      # 각주 표시 '계(*)'·'급여(주1)' 제거
                last = re.sub(r',?\(?판(매비와)?관(리)?비\)?$', '', last) or last     # '서비스비, 판관비' → '서비스비'
                if re.search(skip_re, last) and (pay_parts or not re.search(r'^종업원급여(비용)?합계$', last)):
                    continue
                rows.append((label, last, _pick_value(t, label, vals, False, None), _pick_3m(t, label, vals)))
            if not rows:
                continue
            hit = lambda pat, r: bool(re.search(pat, r[1]) or re.search(pat, r[0]))
            # 연구개발비: 경상분 행 하나, 없으면 총지출+자산화 구성 행의 합
            rnd_i = next((i for pat in _SGA_RND for i, r in enumerate(rows) if hit(pat, r)), None)
            parts = [i for i, r in enumerate(rows) if rnd_parts and re.search(_SGA_RND_PART, r[1]) and i != rnd_i]
            assign = {}                                       # 행 → 묶음 (한 행은 한 묶음)
            for i in ([rnd_i] if rnd_i is not None else parts):
                assign[i] = rnd_key
            for _, key, pats in groups:
                for i, r in enumerate(rows):
                    if i not in assign and i not in parts and any(hit(p, r) for p in pats):
                        assign[i] = key

            def split(col):
                if any(rows[i][col] is None for i in range(len(rows)) if i not in parts or rnd_i is None):
                    return None
                o = {k: None for k in [rnd_key] + [g[1] for g in groups]}   # 표에 해당 행이 없으면 빈칸(별도 공시 없음)
                for i, k in assign.items():
                    o[k] = (o[k] or 0.0) + rows[i][col]
                skip = set(parts) if rnd_i is not None else set()
                o['합계'] = sum(r[col] for i, r in enumerate(rows) if i not in skip)
                tot_i = [i for i, r in enumerate(rows) if re.search(r'총지출', r[1])]
                o[rnd_key + '총지출'] = sum(rows[i][col] for i in tot_i) if tot_i else None
                # 인건비 하위(급여·퇴직·복리후생) — 총액 행('종업원급여')만 있으면 하위 구분 불가 → 빈칸
                pay = next(g[1] for g in groups if g[1].endswith('_인건비'))
                pay_i = [i for i, k in assign.items() if k == pay]
                agg = any(re.search(_PAY_AGG, rows[i][1]) for i in pay_i)
                for sub, _ in _PAY_SUB:
                    o[f'{pay}_{sub}'] = None if agg or not pay_i else 0.0
                if pay_i and not agg:
                    for i in pay_i:
                        sub = next(sb for sb, pat in reversed(_PAY_SUB) if re.search(pat, rows[i][1]))
                        o[f'{pay}_{sub}'] += rows[i][col]
                return o
            out = split(2)
            if not out or not out['합계']:
                continue
            gap = abs(out['합계'] - target)
            m3 = split(3) if q in (2, 3) else None
            if m3:
                out = dict(out, _3m=m3)                      # 2·3분기: 같은 표의 '3개월' 열을 분기값으로
            if gap <= tol:                                   # 표 항목 합 = 손익계산서 대응 값 → 바로 채택
                res = out
                break
            # 일치하는 표가 없으면 합계가 가장 가까운 표(±50% 이내)를 쓰고, 차이는 시트에서 주황색으로 표시
            if len(assign) >= 3 and gap <= 0.5 * abs(target) and (best is None or gap < best[0]):   # 내역 표다운 표만
                best = (gap, out)
        if res is None and best is not None:
            res = best[1]
    self._tables_cache[ck] = res
    return res


def _eval_sga(self, src, y, q):
    if self._filing(y, q) is None:
        return None, False
    d = self._note_split(src.kind, y, q)
    return (None if d is None else d.get(src.bucket)), True


def _sga_3m(self, src, y, q):
    """2·3분기 보고서 표의 '3개월' 열 값 — 보고서마다 계정 구분이 달라도 분기값이 일관되게."""
    d = self._note_split(src.kind, y, q) if self._filing(y, q) is not None else None
    return d['_3m'].get(src.bucket) if d and '_3m' in d else None


def _eval_api(self, src, y, q):
    """API 소스 값 (원 단위·주 단위). 배당(alotMatter)은 사업보고서만."""
    if src.endpoint == 'alotMatter' and q != 4:
        return None, False
    rc = REPRT_CODE[q]
    try:
        df, _ = cached_fetch(lambda: _fetch_dart_list(src.endpoint, self.corp_code, self.corp_name, y, rc),
                             self._p('api_cache'), f'{src.endpoint}_{self.corp_code}_{y}_{rc}')
    except _TransientError as e:
        raise DartBlockedError(f"{_BLOCK_MSG}\n  ({y} {q}Q {src.endpoint}: {e})") from None
    if df is None or 'se' not in df:
        return None, True
    d = df[df['se'].astype(str).map(_norm).str.contains(src.row, regex=True)]
    if len(d) > 1:                              # '(연결)당기순이익'·'(별도)당기순이익'처럼 둘 다 있으면 이 회사 기준 쪽
        pref = d[d['se'].astype(str).str.contains(self._basis_word())]
        d = pref if len(pref) else d
    if src.knd and 'stock_knd' in d:
        d = d[d['stock_knd'].astype(str).map(_norm).str.contains(src.knd, regex=True)]
    if not len(d) or src.field not in d:
        return None, True
    raw = str(d[src.field].iloc[0]).replace(',', '').strip()
    try:
        v = float(raw)
    except ValueError:
        return None, True                       # '-' 등 = 해당 없음
    return v * src.mult, True


def _big_unmapped(self):
    """최근 사업보고서에서 '그 외'(미매핑) 계정 중 총자산의 warn_single을 넘는 것 → 콘솔·수집현황 알림."""
    msgs = []
    for y in self.years[-1:]:
        df, u = self._fs(y, 4), self.unmapped(y, 4)
        if df is None or u is None or not len(u):
            continue
        a = df[df['account_id'] == 'ifrs-full_Assets']['amt']
        assets = abs(float(a.iloc[0])) if len(a) and pd.notna(a.iloc[0]) else None
        if not assets:
            continue
        big = u[(u['구분'] == '미분류 행에 포함') & (u['amt'].abs() > self.cfg.warn_single * assets)]
        for r in big.itertuples(index=False):
            msgs.append(f"⚠ 확인 필요: {y} {r.재무제표}/{r.구간} '{r.계정명}' {r.amt / self.div:,.0f}{self.cfg.unit} "
                        f"(총자산의 {abs(r.amt) / assets:.1%}) — 어느 주요 행에도 안 잡혀 '기타'에 포함됨")
    for m_ in msgs:
        print('  ' + m_)
    return msgs


def _detect_restatements(self, tol=0.005):
    """다음 연도 사업보고서의 전기 열이 당해 보고서 값과 다르면(재작성) 알림."""
    keys = {'매출액': r'ifrs-full_Revenue$', '영업이익': r'dart_OperatingIncomeLoss$', '당기순이익': r'ifrs-full_ProfitLoss$'}
    msgs = []
    for y in self.years:
        a, b = self._fs(y, 4), self._fs(y, 4, 'prior')
        if a is None or b is None:
            continue
        diffs = []
        for nm, pat in keys.items():
            va = a[a['account_id'].astype(str).str.contains(pat) & a['sj_div'].isin(['IS', 'CIS'])]['amt'].dropna()
            vb = b[b['account_id'].astype(str).str.contains(pat) & b['sj_div'].isin(['IS', 'CIS'])]['amt'].dropna()
            if len(va) and len(vb) and va.iloc[0] and abs(vb.iloc[0] - va.iloc[0]) > tol * abs(va.iloc[0]):
                diffs.append(f"{nm} {va.iloc[0] / 1e8:,.0f}→{vb.iloc[0] / 1e8:,.0f}억")
        if diffs:
            msgs.append(f"⚠ {y}년 수치가 {y + 1}년 사업보고서에서 재작성됨: {', '.join(diffs)}"
                        + ('' if self.cfg.restated_flows else ' — 기간 비교는 ExcelConfig(restated_flows=True) 권장'))
    for m in msgs:
        print('  ' + m)
    return msgs


def _cell_ref(self, sheet, key, axis, j):
    """레이아웃 키의 (축, j번째 기간) 셀 참조 문자열 "'시트'!C12", 없으면 None."""
    hits = [h for h in self.reg.get((sheet, key), []) if h[0].axis == axis]
    if not hits:
        return None
    b, row = hits[0]
    return f"'{sheet}'!{get_column_letter(self.pos[id(b)][0] + 1 + j)}{row}"


def _write_charts(self, wb, st):
    """'차트' 탭: 당기순이익·영업활동현금흐름(연간/분기, 억원) 막대 차트 + 일별 주가 선 차트.
    차트 데이터는 실적 시트 셀을 참조하는 수식(값은 엑셀이 열 때 계산)."""
    ws = wb.create_sheet('차트', index=0)
    ws['A1'] = f'{self.corp_name} — 당기순이익 · 영업활동현금흐름 · 주가'
    ws['A1'].font = Font(bold=True, size=14)
    ws['A2'] = f'단위: 억원 (주가: 원) / 기간 {self._ylabel(self.years[0])}~' + \
        (self._qlabel(*self.quarters[-1]) if self.quarters else self._ylabel(self.years[-1]))
    mdiv = 1e8 / self.div
    anchor_row = 4
    for axis, sheet, title, periods, lab in (
            ('A', A_MAIN, '연간', self.years, lambda p: self._ylabel(p)),
            ('Q', Q_MAIN, '분기', self.quarters, lambda p: self._qlabel(*p))):
        if not periods:
            continue
        top = anchor_row
        hdr = ['기간', '당기순이익', '영업활동현금흐름']
        for c, h in enumerate(hdr):
            st.head(ws.cell(top, 1 + c, h))
        for j, p in enumerate(periods):
            r = top + 1 + j
            ws.cell(r, 1, lab(p))
            for c, key in ((2, '당기순이익'), (3, '영업활동현금흐름')):
                ref = self._cell_ref(sheet, key, axis, j)
                cell = ws.cell(r, c, f'=IF({ref}="","",{ref}/{mdiv:g})' if ref else None)
                cell.number_format = '#,##0_);[Red]\\(#,##0\\)'
        last = top + len(periods)
        ch = BarChart()
        ch.type, ch.grouping = 'col', 'clustered'
        ch.title = f'{title} 순이익 · 영업현금흐름 (억원)'
        ch.legend.position = 'b'
        ch.add_data(Reference(ws, min_col=2, max_col=3, min_row=top, max_row=last), titles_from_data=True)
        ch.set_categories(Reference(ws, min_col=1, min_row=top + 1, max_row=last))
        ch.height, ch.width = 8, 22
        ch.x_axis.delete = ch.y_axis.delete = False
        ch.y_axis.number_format = '#,##0'
        ch.y_axis.majorGridlines = None
        ws.add_chart(ch, f'E{top}')
        anchor_row = max(last + 2, top + 17)
    # 주가 (일별 수정종가 — 주가(일별) 시트)
    if '주가(일별)' in wb.sheetnames:
        px = wb['주가(일별)']
        cols = {px.cell(2, c).value: c for c in range(1, px.max_column + 1)}
        if '종가' in cols and px.max_row > 3:
            ch = LineChart()
            ch.title = f'{self.corp_name} 주가 (원, 일별 종가)'
            ch.add_data(Reference(px, min_col=cols['종가'], min_row=2, max_row=px.max_row), titles_from_data=True)
            ch.set_categories(Reference(px, min_col=1, min_row=3, max_row=px.max_row))
            ch.x_axis.number_format = 'yyyy-mm'
            n = px.max_row - 2
            ch.x_axis.tickLblSkip = ch.x_axis.tickMarkSkip = max(1, n // 12)   # 라벨 약 12개
            ch.x_axis.delete = ch.y_axis.delete = False
            ch.y_axis.number_format = '#,##0'
            ch.y_axis.majorGridlines = None
            ch.legend = None
            ch.series[0].graphicalProperties.line.width = 12000
            ch.height, ch.width = 8, 22
            ws.add_chart(ch, f'E{anchor_row}')
    else:
        ws.cell(anchor_row, 5, '주가 데이터 없음 (KRX 로그인 정보 없음/점검 또는 use_price=False)')
    ws.column_dimensions['A'].width = 14
    for c in 'BC':
        ws.column_dimensions[c].width = 16
    ws.sheet_view.zoomScale = 85


# ──────────────────────────────────────────────────────────────────────────
# 8. 진입점 — 기업과 기간만 주면 엑셀 생성
# ──────────────────────────────────────────────────────────────────────────
class _CorpList:
    """dart_fss corp_list 대용 — corp_code로 Corp 객체만 만들어 줌 (전체 기업목록 로딩 불필요)."""
    def find_by_corp_code(self, corp_code):
        from dart_fss.corp import Corp
        return Corp(corp_code=corp_code)


def _load_env(env_file=None):
    """DART_API_KEY 등 로드: env_file → ./API.env.local → 이미 설정된 환경변수."""
    try:
        from dotenv import load_dotenv
    except ImportError:
        load_dotenv = None
    for f in [env_file, 'API.env.local', os.path.join(os.path.dirname(os.path.abspath(__file__)), 'API.env.local')]:
        if f and os.path.exists(f) and load_dotenv:
            load_dotenv(f)
            break
    key = os.getenv('DART_API_KEY')
    if not key:
        raise RuntimeError("DART_API_KEY가 없음 — 환경변수 또는 API.env.local(env_file)에 설정하세요")
    import dart_fss as dart
    dart.set_api_key(api_key=key)
    return key


def corp_map(cache_dir, refresh_days=30):
    """DART 고유번호 목록(상장사) DataFrame[corp_code, corp_name, stock_code] — corpCode.xml을 내려받아 캐시."""
    import io, zipfile, requests
    import xml.etree.ElementTree as ET
    os.makedirs(cache_dir, exist_ok=True)
    path = os.path.join(cache_dir, 'corp_map.csv')
    if os.path.exists(path) and time.time() - os.path.getmtime(path) < refresh_days * 86400:
        return pd.read_csv(path, dtype=str)
    for k in range(5):                                       # 서버가 연결을 끊으면 대기 후 재시도
        try:
            _dart_gate('opendart')
            r = requests.get('https://opendart.fss.or.kr/api/corpCode.xml',
                             params={'crtfc_key': os.environ['DART_API_KEY']}, timeout=120)
            r.raise_for_status()
            break
        except Exception as e:
            if k == 4:
                raise
            logger.warning(f"상장사 목록(corpCode) 받기 실패({k + 1}/5): {e} — {3 * 2 ** k}초 후 재시도")
            time.sleep(3 * 2 ** k)
    xml = zipfile.ZipFile(io.BytesIO(r.content)).read('CORPCODE.xml')
    rows = [(e.findtext('corp_code'), e.findtext('corp_name'), (e.findtext('stock_code') or '').strip())
            for e in ET.fromstring(xml).iter('list')]
    df = pd.DataFrame([x for x in rows if x[2]], columns=['corp_code', 'corp_name', 'stock_code'])
    df.to_csv(path, index=False, encoding='utf-8-sig')
    return df


def resolve_company(company, cache_dir):
    """종목코드(6자리) / DART 고유번호(8자리) / 회사명 → (stock_code, corp_code, corp_name)."""
    s = str(company).strip()
    if re.fullmatch(r'\d{1,5}', s):                            # 5930 → '005930' (숫자로 넘긴 종목코드)
        s = s.zfill(6)
    m = corp_map(cache_dir)
    if re.fullmatch(r'\d{8}', s):
        hit = m[m['corp_code'] == s]
    elif re.fullmatch(r'[0-9A-Z]{6}', s.upper()):
        hit = m[m['stock_code'] == s.upper()]
    else:
        norm = lambda x: re.sub(r'\s|\(주\)|㈜|주식회사', '', str(x))
        names = m['corp_name'].map(norm)
        hit = m[names == norm(s)]
        if not len(hit):
            hit = m[names.str.contains(re.escape(norm(s)))]
        if len(hit) > 1:
            raise ValueError(f"'{s}'에 해당하는 상장사가 여러 개: "
                             f"{', '.join(hit['corp_name'] + '(' + hit['stock_code'] + ')')} — 종목코드로 지정하세요")
    if not len(hit):
        raise ValueError(f"'{s}'를 상장사 목록에서 찾지 못함 — 종목코드(6자리) 또는 DART 고유번호(8자리)로 지정하세요")
    r = hit.iloc[0]
    return r['stock_code'], r['corp_code'], r['corp_name']


def build_excel(company, start=None, end=None, out_dir='.', *, as_of=None, unit='천원', use_price=True,
                charts=True, env_file=None, cache_dir=None, out_name=None, **cfg_kw):
    """기업과 기간만 주면 실적 엑셀을 만들어 경로를 반환.

    company : 종목코드('005930') / DART 고유번호('00126380') / 회사명('삼성전자')
    start, end : 기간 범위. 'YYYY' / 'YYYYQn'·'YYYYnQ' (예: '2021', '2023Q1', '20231Q') / 날짜 YYYYMMDD (예: 20230101).
                 날짜는 start=그 날짜가 속한 분기부터, end=그 날짜까지 끝난 분기까지. 생략 시 최근 5년·3년 분기.
    out_dir : 엑셀 저장 폴더. cache_dir(기본 out_dir/.dart_cache)에 API·원문 캐시를 둬서 재실행이 빠름.
    as_of : 기준일 (기본 오늘) — 이날까지 공시 기한이 지난 보고서만 사용.
    unit : '천원'/'백만원'/'억원'/'원'.  use_price : KRX 주가(KRX_ID/KRX_PW 필요).  charts : '차트' 탭.
    cfg_kw : 그 밖의 ExcelConfig 항목 (예: segments=..., restated_flows=True, n_est_years=0).
    """
    _load_env(env_file)
    cache_dir = cache_dir or os.path.join(out_dir, '.dart_cache')
    stock_code, corp_code, corp_name = resolve_company(company, cache_dir)
    tag = _period_tag(start, end)
    cfg = ExcelConfig(stock_code=stock_code, corp_code=corp_code, corp_name=corp_name,
                      base_path=os.path.join(cache_dir, stock_code), start=start, end=end, unit=unit,
                      use_price=use_price, charts=charts,
                      out_path=os.path.join(out_dir, out_name or f'{corp_name}_실적_{tag}.xlsx'),
                      **({'as_of': as_of} if as_of else {}), **cfg_kw)
    return DartExcelPipeline(cfg, _CorpList()).run().out_path


def _period_tag(start, end):
    return f"{start or ''}~{end or ''}".strip('~') or 'latest'


def build_many(companies, start=None, end=None, out_dir='.', *, skip_existing=True, env_file=None, cache_dir=None,
               **kw):
    """여러 기업을 차례로 엑셀로 — 중간에 끊겨도 재실행하면 이어서 진행 (momentum_model.fetch_many_cached와 같은 방식).

    · 이미 만든 엑셀이 있으면 건너뜀(skip_existing=True). 받은 데이터는 회사별 캐시에 남으므로 재실행이 빠름.
    · 한 회사가 데이터 문제로 실패하면 기록하고 다음 회사로 진행.
    · DART 차단(DartBlockedError)이면 즉시 멈춤 — 차단이 풀린 뒤 같은 코드를 다시 실행하면 남은 회사부터 이어서.
    · 진행 현황은 out_dir/작업현황_<기간>.csv 에 매번 저장.
    kw : build_excel 옵션 (as_of, unit, use_price, detail, page_interval ...)
    반환 : 현황 DataFrame [회사, 종목코드, 상태, 파일, 소요(초), 메시지]
    """
    _load_env(env_file)
    cache_dir = cache_dir or os.path.join(out_dir, '.dart_cache')
    os.makedirs(out_dir, exist_ok=True)
    log_path = os.path.join(out_dir, f'작업현황_{_period_tag(start, end)}.csv')
    rows = []

    def save():
        pd.DataFrame(rows, columns=['회사', '종목코드', '상태', '파일', '소요(초)', '메시지']).to_csv(
            log_path, index=False, encoding='utf-8-sig')

    for n, company in enumerate(companies, 1):
        t0 = time.time()
        try:
            stock_code, _, corp_name = resolve_company(company, cache_dir)
        except Exception as e:
            rows.append([str(company), '', '실패', '', 0, f'기업 찾기 실패: {e}']); save()
            print(f"[{n}/{len(companies)}] {company}: 기업 찾기 실패 — {e}")
            continue
        path = os.path.join(out_dir, f'{corp_name}_실적_{_period_tag(start, end)}.xlsx')
        if skip_existing and os.path.exists(path):
            rows.append([corp_name, stock_code, '건너뜀(기존 파일)', path, 0, '']); save()
            print(f"[{n}/{len(companies)}] {corp_name}: 이미 있음 — 건너뜀")
            continue
        print(f"[{n}/{len(companies)}] {corp_name}({stock_code}) 시작")
        try:
            p = build_excel(stock_code, start, end, out_dir, env_file=env_file, cache_dir=cache_dir, **kw)
            rows.append([corp_name, stock_code, '완료', p, round(time.time() - t0), ''])
        except DartBlockedError as e:
            rows.append([corp_name, stock_code, '중단(DART 차단)', '', round(time.time() - t0), str(e).splitlines()[-1]])
            for c in companies[n:]:
                rows.append([str(c), '', '대기', '', 0, '차단이 풀린 뒤 재실행하면 이어서 진행'])
            save()
            print(f"\n⚠ {_BLOCK_MSG}\n  남은 {len(companies) - n + 1}개 회사는 재실행 시 이어서 진행 (현황: {log_path})")
            break
        except Exception as e:
            rows.append([corp_name, stock_code, '실패', '', round(time.time() - t0), f'{type(e).__name__}: {e}'])
            print(f"  ✗ {corp_name} 실패: {type(e).__name__}: {e}")
        save()
    res = pd.DataFrame(rows, columns=['회사', '종목코드', '상태', '파일', '소요(초)', '메시지'])
    print(res['상태'].value_counts().to_string())
    return res


def main(argv=None):
    import argparse
    ap = argparse.ArgumentParser(description='DART 공시 → 실적 엑셀 (기업·기간만 지정)')
    ap.add_argument('company', help="종목코드(005930) / DART 고유번호(00126380) / 회사명(삼성전자)")
    ap.add_argument('--start', help="시작 기간 'YYYY' 또는 'YYYYQn' (예: 2021, 2023Q1)")
    ap.add_argument('--end', help="끝 기간 'YYYY' 또는 'YYYYQn' (예: 2025, 2026Q3)")
    ap.add_argument('--out', default='.', help='저장 폴더 (기본: 현재 폴더)')
    ap.add_argument('--as-of', help='기준일 YYYY-MM-DD (기본: 오늘)')
    ap.add_argument('--unit', default='천원', choices=list(UNIT_MULT))
    ap.add_argument('--no-price', action='store_true', help='주가(KRX) 생략')
    ap.add_argument('--no-charts', action='store_true', help='차트 탭 생략')
    ap.add_argument('--no-estimates', action='store_true', help='(E) 예측 빈 열 생략')
    ap.add_argument('--restated', action='store_true', help='손익·CF를 재작성(다음 연도 보고서 전기) 값으로')
    ap.add_argument('--detail', default='core', choices=['core', 'full'],
                    help="세부항목 수준: core(기본, 주요 항목 + 기타 한 줄) / full(기타를 세부 계정으로 펼침)")
    ap.add_argument('--env', help='API 키 파일 (기본: ./API.env.local)')
    ap.add_argument('--cache', help='캐시 폴더 (기본: 저장폴더/.dart_cache) — 재실행 시 API·원문 재사용')
    a = ap.parse_args(argv)
    kw = {'n_est_years': 0, 'n_est_quarters': 0} if a.no_estimates else {}
    path = build_excel(a.company, a.start, a.end, a.out, as_of=a.as_of, unit=a.unit, use_price=not a.no_price,
                       charts=not a.no_charts, env_file=a.env, cache_dir=a.cache, restated_flows=a.restated, detail=a.detail, **kw)
    print(path)
    return path


for _f in (_sales_struct, _discover_sales_items, _cell_ref, _write_charts, _write_unmapped, _note_split, _eval_sga, _sga_3m, _eval_api, _big_unmapped, _detect_restatements, _seg_candidates, _discover_segments, _check_fye, _px_frames, _px_value, _write_daily_px, _raw_period, _write_raw):
    setattr(DartExcelPipeline, _f.__name__, _f)


if __name__ == '__main__':
    main()
