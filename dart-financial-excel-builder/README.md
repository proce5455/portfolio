# Financial Data Excel Builder

**기업 코드와 기간만 넣으면, DART 공시(재무제표·주석·사업보고서)와 KRX 주가를 모아 정해진 양식의 실적 분석 엑셀을 자동으로 만들어 주는 도구입니다.**

파이썬 파이프라인(주피터에서 함수 하나로 호출)과, 이를 브라우저에서 쓰는 웹 화면(React + FastAPI)으로 구성되어 있습니다.

![데모: 기업·기간 입력 → 수집·작성 → 내려받기](docs/images/demo.gif)

> [English summary](#english-summary) is at the bottom.

---

## 무엇을 하나

- **입력:** 기업(종목코드·회사명)과 기간(`2023Q1`~`2025Q4`, `2023`, `20230101` 등)
- **출력:** 엑셀 파일 1개 (13개 시트). 연간·분기 실적, 세부항목, 재무비율, 주가, 차트, 검증 시트
- **원칙:** 값이 들어간 칸은 모두 **공시된 숫자 그대로**이고, 나머지는 전부 **엑셀 수식**입니다. 추정·보간·끼워 맞추기를 하지 않고, 공시끼리 맞지 않는 곳은 고치지 않고 표시합니다.

| 손익계산서 (연간 실적 시트) | 비율 분석 시트 |
|---|---|
| ![연간 실적](docs/images/excel_is.png) | ![비율 분석](docs/images/excel_ratio.png) |

## 주요 기능

**데이터 수집·정리 (파이프라인)**
- DART OpenAPI(재무제표·주식 총수·배당)와 공시 원문 주석 표를 함께 읽어, 회사마다 다른 계정명을 공통 양식으로 매핑합니다.
- **품목별 매출:** 사업보고서 'II. 사업의 내용 → 가. 매출실적' 표에서 품목별 매출을 읽습니다. 표에 내수·수출 구분이 있으면 품목마다 나누고, 없으면 품목별 '판매' 한 줄로 보여 줍니다. 상품·기타·부문간 내부거래 제거처럼 품목이 아닌 행은 '[차액] 매출액 − 품목 합'으로 남깁니다.
- **영업비용 성격별 분해**(원재료·인건비·감가상각·외주가공 등)와 **판관비 분해**를 매출대비%·YoY%와 함께 보여 줍니다. 주석 표의 항목 합을 손익계산서 값과 대조한 뒤에만 씁니다.
- **재무비율 시트**에는 EPS·BPS·DPS, PER·PBR·EV/EBITDA, ROE·ROIC, 성장률, 부채비율·이자보상배율, FCF 마진 등을 담았습니다. 분기 블록은 최근 4분기 합(TTM)으로 계산합니다.
- **core / full 모드:** core는 주요 항목은 따로, 나머지는 '기타 = 공시 합계 − 주요 항목' 한 줄로 묶습니다. full은 세부 계정을 모두 펼칩니다.

**정확성 장치**
- **검증 시트:** 공시 합계와 시트 수식 합계의 차이, 기타 내역 정합, 미분류 비중을 기간마다 'OK / 확인 필요'로 판정합니다.
- **주황 칸:** 세부 항목의 합이 공시 합계와 다른 기간은 해당 칸을 주황색으로 칠합니다. 공시 합계를 참값으로 보고, 세부 쪽을 확인하라는 표시입니다.
- **중복 집계 방지:** 한 계정은 한 행에만 들어가도록 소유권을 정하고, 상위·하위 계정이 함께 공시되면 하위만 집계합니다.
- **연결·별도 기준을 섞지 않음:** 회사마다 가장 최근 보고서의 기준(연결 또는 별도)을 하나 정해 씁니다. 종속회사가 없는 회사는 별도 기준으로 채웁니다. 별도 기준인데 연결 보고서를 낸 해가 있으면 같은 보고서의 별도 재무제표를 씁니다. 연결 기준인데 별도만 공시한 해는 다음 해 사업보고서의 전기 열(연결로 공시된 값)로 채우고, 그것도 없으면 빈칸으로 둡니다.

**안정적인 수집**
- **요청 속도 제한:** DART는 요청이 몰리면 연결을 끊습니다. 모든 요청이 한 관문을 거치게 해서 최소 간격, 분당 상한, 무작위 지연을 둡니다.
- **필요한 것만 받기:** 원문은 목차를 먼저 받고, 실제로 읽는 페이지만 받습니다. 보고서 한 건당 전체 페이지의 약 1/3입니다.
- **캐시와 이어받기:** 받은 데이터는 즉시 캐시에 저장합니다. 차단이 감지되면 빈칸 엑셀을 만들지 않고 멈추고, 다시 실행하면 못 받은 부분부터 이어서 받습니다.

**웹 화면**
- 입력 → 진행 상황(경과 시간·실행 로그) → 내려받기를 한 화면에서 합니다. 폴더 설정, 옵션별 설명 팝업, 한국어·영어 전환이 있습니다.
- API 키는 서버만 읽고 브라우저로 보내지 않습니다.

| 옵션 설명 팝업 | 영어 화면 |
|---|---|
| ![설명 팝업](docs/images/tooltip.png) | ![영어 화면](docs/images/builder_en.png) |

## 구조

```mermaid
flowchart LR
    U[브라우저<br/>React · Vite :3010] -- "/api/* (JSON)" --> S[파이썬 서버<br/>FastAPI :8000]
    S -- "build_excel()" --> P[파이프라인<br/>dart_excel_pipeline.py]
    P -- 재무제표·주식총수·배당 API --> D[(DART OpenAPI)]
    P -- 공시 원문 주석·사업의 내용 --> V[(DART 원문 뷰어)]
    P -- 주가·시가총액 --> K[(KRX)]
    P -- 캐시 --> C[(output/.dart_cache)]
    P -- 엑셀 --> X[[output/*.xlsx]]
    S -- 진행 상황·파일 목록 --> U
```

- **비동기 작업:** 엑셀 작성은 수십 초에서 수십 분이 걸려서, 서버가 작업번호를 바로 돌려주고 백그라운드 스레드에서 실행합니다. 화면은 1초마다 진행 상황을 조회합니다.
- **자세한 흐름:** 화면·서버·파이프라인이 어떻게 이어지는지는 [docs/how-it-works.md](docs/how-it-works.md)에 단계별로 정리했습니다.

## 검증 결과

**배치 검증:** 대형주 50개사와 무작위 코스닥 50개사의 2025년 3·4분기 보고서로 매핑 정확도를 점검했습니다(금융지주 제외).

| 기준 | 대형주 (98건) | 코스닥 (98건) |
|---|---|---|
| 재무상태표·현금흐름 구간별 미분류 3% 이하 | 97 | 89 |
| 영업이익 재구성 오차 0.1% 이하 | 98 | 92 |
| 세전 영업외 미분류 1% 이하 (매출 대비) | 94 | 95 |

**공시값 대조:** 시트에서 계산한 EPS와 DART 공시 EPS를 비교했습니다. 차이는 주식수 기준(기말 유통주식수 vs 가중평균 주식수)에서 오는 정도입니다.
- 삼성전자 2025년: 6,676원 vs 6,605원
- 클래시스: 1,494원 vs 1,517원

기준과 남은 한계는 [docs/validation.md](docs/validation.md)에 있습니다.

## 빠른 시작 (Windows)

1. **설치할 것:** Python 3.10 이상(Anaconda 가능), Node.js LTS
2. **키 파일:** 저장소 루트의 `API.env.local.example`을 복사해 `API.env.local`로 이름을 바꾸고, DART 인증키(필수)와 KRX 로그인(선택)을 넣습니다.
3. **실행:**
   - `excel_builder_web\make_shortcut.ps1`을 마우스 오른쪽 클릭 → **PowerShell에서 실행**하면 바탕화면에 바로가기가 생깁니다.
   - 바로가기를 더블클릭하면 처음 한 번 패키지를 자동으로 설치하고, 브라우저가 `http://localhost:3010`으로 열립니다.

명령으로 직접 실행하려면 다음 순서입니다.

```bash
pip install -r requirements.txt
```

```bash
cd excel_builder_web
npm install
npm run dev
```

저장소 구조 그대로 두면 키 파일·모듈·저장 폴더를 자동으로 찾습니다. 다른 곳에 두었다면 화면의 **폴더 설정** 탭에서 지정합니다.

### 파이썬에서 바로 쓰기 (주피터)

```python
import sys
sys.path.insert(0, 'model_package')
from dart_excel_pipeline import build_excel

path = build_excel('005930', start='2023Q1', end='2025Q4', out_dir='output', env_file='API.env.local')
```

옵션은 `unit='백만원'`, `use_price=False`, `detail='full'`, 그리고 요청 속도 조절용 `page_interval=3.0` 등이 있습니다. 여러 회사를 이어받기로 처리하는 `build_many([...])`도 있습니다.

## 엑셀 구성

| 시트 | 내용 |
|---|---|
| 차트 | 당기순이익·영업활동현금흐름(연간·분기), 일별 주가 |
| 연간 실적 / 분기별 실적 | 손익·재무상태·현금흐름 주요 항목 (+ 억원 환산표) |
| 연간 / 분기별 실적 세부항목 | 품목별 매출(내수·수출 또는 판매), 영업비용 성격별, 판관비, 재무상태표·현금흐름 기타 내역 |
| 비율 분석 | 주당지표·주가배수·수익성·성장성·재무건전성·자산자본구조·현금흐름 |
| 주가 / 주가(일별) | KRX 시세·시가총액·지수·KRX 밸류지표 |
| 검증 | 기간별 판정, 공시 대비 차이, 기타 내역 정합, 커버리지 |
| 원본_연간 / 원본_분기 | 공시된 모든 계정 원값 |
| 미매핑 계정 · 수집현황 | 어느 행에도 안 잡힌 계정, 못 찾은 항목·재작성 감지 |

샘플 ([`samples/`](samples/)):

| 회사 | 재무제표 기준 | 품목별 매출 | 비고 |
|---|---|---|---|
| 삼성전자 | 연결 | DX·DS·SDC·Harman 부문별 판매 (내수·수출 구분 없음) | 주가 포함 |
| 리노공업 | 별도 (종속회사 없음) | LEENO PIN 류·IC TEST SOCKET류·의료기기 부품류 × 내수·수출 | 주가 제외, 전 기간 검증 OK |
| 두산테스나 | 별도 (2024년만 연결 보고서 → 같은 보고서의 별도 재무제표 사용) | Wafer Test·PKG Test·Die Preparation × 내수·수출 | 주가 제외. 2023년 현금흐름은 공시 XBRL 계정 문제로 '확인 필요' 표시 (숫자를 맞추지 않고 드러낸 예) |

| 영업비용 성격별 (세부항목 시트) | 검증 시트의 판정 |
|---|---|
| ![영업비용 성격별](docs/images/excel_cost.png) | ![검증 판정](docs/images/excel_check.png) |

## 폴더 구조

```
├─ model_package/
│  ├─ dart_excel_pipeline.py   # 파이프라인 (수집·매핑·검증·엑셀 작성)
│  └─ dart_utils.py            # DART·KRX 공통 유틸리티
├─ excel_builder_web/
│  ├─ server.py                # FastAPI 서버 (작업 실행·진행 조회·파일 제공·폴더 설정)
│  ├─ src/App.jsx, App.css     # React 화면 (EN/KO)
│  ├─ vite.config.js           # 화면 서버(:3010) + /api 프록시
│  ├─ start_excel_builder.ps1  # 더블클릭 실행 스크립트
│  └─ make_shortcut.ps1        # 바탕화면 바로가기 만들기
├─ samples/                    # 샘플 엑셀
├─ docs/                       # 동작 원리·검증 문서, 화면 이미지
├─ API.env.local.example       # 키 파일 템플릿
└─ requirements.txt
```

## 기술 스택

- **데이터:** Python, pandas, dart-fss, pykrx, BeautifulSoup, openpyxl
- **서버:** FastAPI, uvicorn
- **화면:** React 18, Vite
- **실행 도구:** PowerShell

## 한계

- **금융업:** 은행·보험·증권·금융지주는 재무제표 구조가 달라 기본 레이아웃에 맞지 않습니다.
- **DART 차단:** DART 원문 뷰어는 요청 제한이 엄격합니다. 처음 받는 대형사는 수십 분이 걸릴 수 있고, 차단되면 시간이 지난 뒤 이어서 받아야 합니다.
- **주석 표:** 주석 표의 양식은 회사·연도마다 달라서, 맞는 표를 찾지 못한 기간의 세부항목은 빈칸으로 둡니다. 숫자를 지어내지 않기 위해서입니다.

---

## English summary

**Financial Data Excel Builder** turns a company code and a period into a formatted financial-analysis workbook built from Korea's DART disclosures (financial statements, notes, business reports) and KRX market data.

- **Disclosed numbers only.** Every value cell is a disclosed figure; everything else is an Excel formula. Mismatches between disclosures are flagged, never patched.
- **One accounting basis per company.** Consolidated or separate statements, decided by the latest report and never mixed across periods. Companies without subsidiaries are filled on the separate basis.
- **Built-in verification.** A check sheet compares every subtotal with the disclosure and gives each period an *OK / needs review* verdict. Detail rows whose sum differs from the disclosed total are highlighted in orange.
- **Revenue by product** from the business report's sales table, split into domestic and export sales where disclosed. Rows that are not products (merchandise, eliminations) stay in an explicit difference row.
- **Operating-cost and SG&A breakdowns** from note tables, reconciled to the income statement. A **ratio sheet** covers per-share figures, valuation multiples, profitability, growth and leverage, with TTM for quarters.
- **Robust collection.** A shared rate gate (minimum interval, per-minute cap, jitter) protects against DART blocking. Only the note pages that are actually needed are downloaded. Everything is cached, and a blocked run stops cleanly and resumes on the next run.
- **Web UI** built with React + Vite on top of a FastAPI server that runs the Python pipeline as a background job with progress polling. It includes folder settings, option tooltips and an EN/KO toggle. API keys stay on the server.
- **Validated** on 100 companies (50 large caps, 50 random KOSDAQ). Operating income was reconstructed within 0.1% for 98/98 and 92/98 reports.

Quick start: copy `API.env.local.example` to `API.env.local`, add your DART key, then run `excel_builder_web\make_shortcut.ps1` (or `pip install -r requirements.txt`, then `npm install && npm run dev` in `excel_builder_web`).
