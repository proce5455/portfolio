# 파이썬 코드를 브라우저 프로그램으로 만드는 방법

`excel_builder_web` 폴더가 어떻게 동작하는지 단계별로 정리한 문서입니다.

## 한눈에 보기

```
브라우저 화면 (Vite + React, localhost:3010)
      │  ① 입력값을 JSON으로 보냄          ④ 진행 상황·파일 목록을 받아 화면에 표시
      ▼                                          ▲
파이썬 API 서버 (FastAPI, 127.0.0.1:8000)  ──────┘
      │  ② 받은 값으로 build_excel(...) 실행
      ▼
dart_excel_pipeline → DART/KRX에서 데이터 수집 → ③ 엑셀 파일 저장(output 폴더)
```

브라우저는 파이썬을 직접 실행하지 못합니다. 그래서 '화면(브라우저)'과 '일하는 쪽(파이썬)'을 나누고, 둘이 HTTP 요청(주소 + JSON)으로 대화하게 만듭니다. 이것이 전체 원리입니다.

## Step 1: 파이썬 코드를 '입력 → 결과' 함수 하나로 정리한다

- 브라우저에서 부를 기능은 "값을 넣으면 결과가 나오는" 함수 하나로 만들어 둡니다. 아래 함수는 엑셀을 만들고 파일 경로를 돌려줍니다.

  ```python
  build_excel(company, start, end, out_dir, unit=..., use_price=..., detail=...)
  ```

- 화면의 입력칸 하나가 이 함수의 파라미터 하나입니다(Company code → `company`, Start date → `start` …).
- 이 함수는 주피터에서 쓰던 것과 똑같고, 웹용으로 따로 고치지 않습니다. 웹은 이 함수를 '부르기만' 합니다.

## Step 2: 함수를 '웹 주소(API)'로 감싼다 — `server.py` (FastAPI)

FastAPI는 "이 주소로 요청이 오면 이 파이썬 함수를 실행하라"를 정해 주는 도구입니다.

| 주소 | 하는 일 |
|---|---|
| `POST /api/build` | 엑셀 만들기 시작 |
| `GET /api/jobs/{id}` | 진행 상황·로그 조회 |
| `GET /api/files` | 만든 엑셀 목록 |
| `GET /api/files/{name}` | 엑셀 파일 내려받기 |
| `GET /api/status` | 키·모듈을 찾았는지, 현재 폴더 설정 |
| `POST /api/settings` | 폴더 설정 저장 |
| `POST /api/pick-folder` | Windows 폴더 선택 창 띄우기 |

입력 형식은 클래스로 정해 둡니다. 브라우저가 보낸 JSON이 자동으로 이 형식으로 바뀝니다.

```python
class BuildRequest(BaseModel):
    company: str
    start: str = ''
    end: str = ''
    ...
```

- **응답:** 파이썬 dict를 `return`하면 자동으로 JSON이 되어 브라우저로 갑니다.
- **실행:** `python server.py`를 실행하면 uvicorn이 `127.0.0.1:8000`에서 요청을 기다립니다.

## Step 3: 오래 걸리는 작업은 '백그라운드 + 작업번호' 방식으로 처리한다

엑셀 만들기는 수십 초에서 수십 분이 걸립니다. 요청 하나가 그동안 응답을 붙잡고 있으면 브라우저가 기다리다 끊깁니다. 그래서 `/api/build`는 다음 순서로 동작합니다.

1. 작업번호(`job_id`)를 만듭니다.
2. `build_excel`을 별도 스레드(`threading.Thread`)에서 실행합니다.
3. 작업번호만 즉시 돌려줍니다.

그다음은 다음과 같이 이어집니다.

- **폴링:** 브라우저는 1초마다 `/api/jobs/{job_id}`를 물어봐서 상태를 받습니다. 상태는 `running`(진행 중), `done`(완료), `blocked`(DART 차단), `error`(실패) 중 하나입니다.
- **실시간 로그:** 진행 메시지(print·경고)는 `redirect_stdout`으로 가로채 작업 로그에 쌓고, 폴링 응답에 함께 실어 보냅니다. 그래서 화면에 실시간 로그로 보입니다.
- **한 번에 한 작업:** DART 요청 제한 때문에 잠금(`threading.Lock`)을 걸어 작업이 하나씩만 돌게 합니다.

## Step 4: 비밀값(API 키)과 경로는 서버만 갖는다

- **API 키:** 서버가 `API.env.local`에서 읽습니다. 브라우저로는 보내지 않고, 키를 찾았는지만 ✓로 알려 줍니다. 브라우저에 키를 두면 화면이나 기록에 남을 수 있기 때문입니다.
- **폴더 경로:** API 키 폴더, 모듈 폴더, 엑셀 저장 폴더는 화면에서 입력받아 서버 폴더의 `settings.json`에 저장합니다. 다음 실행 때도 그대로 유지됩니다.
- **폴더 선택 창:** 브라우저는 보안상 '폴더 선택' 창에서 고른 실제 경로(`C:\...`)를 웹페이지에 주지 않습니다. 그래서 '찾아보기'를 누르면 파이썬 서버가 tkinter로 Windows 폴더 선택 창을 대신 띄우고, 고른 경로를 돌려줍니다. 서버가 내 PC에서 돌기 때문에 가능한 방식입니다.

## Step 5: 화면을 만든다 — Vite + React (`src` 폴더)

| 파일 | 내용 |
|---|---|
| `index.html` | 빈 페이지 + `<div id="root">` 하나. 여기에 화면이 그려집니다. |
| `src/main.jsx` | React를 시작해서 `App`을 root에 그립니다. |
| `src/App.jsx` | 실제 화면과 동작 |
| `src/App.css` | 모양(어두운 테마, 3단 배치, 버튼 등). 맨 위 `:root`의 색 변수만 바꿔도 전체 색이 바뀝니다. |

`App.jsx`는 다음과 같이 동작합니다.

- **입력값:** `useState`로 입력값(company, start, end, 옵션)을 기억합니다.
- **시작:** '엑셀 만들기'를 누르면 `fetch('/api/build', {method: 'POST', body: JSON})`로 보냅니다.
- **진행 상황:** 받은 `job_id`로 1초마다 `fetch('/api/jobs/…')`를 불러 진행 상태와 로그를 갱신합니다. 로그는 접어 두었다가 펼쳐 볼 수 있습니다.
- **파일 목록:** `fetch('/api/files')`로 목록을 받아 Name | 만든 시각 | Download 표를 그립니다.
- **내려받기:** Download는 `<a href="/api/files/파일명" download>` 링크입니다. 누르면 서버가 파일을 보냅니다.
- **화면 문구:** `App.jsx` 맨 위 `T` 객체에 EN/KO로 나뉘어 있고, 오른쪽 위 EN/KO 버튼으로 전환합니다.

## Step 6: 화면과 서버를 연결한다 — `vite.config.js`의 proxy

- **문제:** 화면은 `localhost:3010`(Vite), 서버는 `127.0.0.1:8000`(파이썬)으로 주소가 다릅니다. 주소가 다르면 브라우저가 보안 규칙(CORS) 때문에 요청을 막을 수 있습니다.
- **해결:** Vite에 "`/api`로 시작하는 요청은 8000번 파이썬 서버로 넘겨라"라고 설정합니다.

  ```js
  server: { port: 3010, proxy: { '/api': 'http://127.0.0.1:8000' } }
  ```

- **화면 코드:** `fetch('/api/…')`처럼 같은 주소인 것처럼 쓰면 됩니다.

## Step 7: 명령 한 줄로 둘 다 실행한다 — `npm run dev`

`package.json`의 scripts는 다음과 같습니다.

```json
"api": "python server.py",
"web": "vite",
"dev": "concurrently ... npm:api npm:web"
```

- **동시 실행:** `npm run dev` 한 번이면 두 서버가 같이 뜨고 브라우저가 열립니다. `[api]`로 시작하는 줄은 파이썬, `[web]`으로 시작하는 줄은 Vite 메시지입니다.
- **처음 한 번 설치:** `pip install -r requirements.txt`, `npm install`
- **더블클릭 실행:** `start_excel_builder.ps1`이 다음 순서로 동작합니다.
  1. 파이프라인에 필요한 패키지가 있는 파이썬을 찾습니다.
  2. 처음 한 번 필요한 패키지를 설치합니다.
  3. `npm run dev`를 실행합니다.

  `make_shortcut.ps1`은 이 스크립트를 여는 바탕화면 바로가기를 만듭니다.

## Step 8: 버튼 한 번에 일어나는 일 (전체 흐름)

1. 사용자가 `005930`, `2023Q1`, `2025Q4`를 넣고 '엑셀 만들기'를 클릭합니다.
2. 브라우저가 `POST /api/build {"company":"005930","start":"2023Q1","end":"2025Q4",...}`를 보냅니다.
3. Vite가 이 요청을 파이썬 서버(8000)로 넘깁니다.
4. 서버가 작업번호를 발급하고, 스레드에서 `build_excel("005930", "2023Q1", "2025Q4", ...)`를 시작합니다. 응답은 즉시 `{"job_id": "a1b2c3d4"}`입니다.
5. 브라우저는 1초마다 `GET /api/jobs/a1b2c3d4`를 보내 진행 로그와 경과 시간을 표시합니다.
6. `build_excel`이 끝나면 엑셀이 output 폴더에 저장되고 작업 상태가 `done`이 됩니다.
7. 브라우저는 `done`을 받으면 `GET /api/files`로 목록을 새로고침하고, 새 파일이 표에 나타납니다.
8. ⬇를 클릭하면 `GET /api/files/삼성전자_실적_2023Q1~2025Q4.xlsx`가 가고, 서버가 파일을 보내(`FileResponse`) 브라우저가 내려받습니다.

## Step 9: 안전장치

- **접속 범위:** 서버는 `127.0.0.1`(내 PC)에서만 열립니다. 같은 네트워크의 다른 사람이 접속할 수 없습니다.
- **내려받기 제한:** 저장 폴더 안의 `.xlsx` 파일 이름만 허용합니다. 다른 폴더의 파일을 빼낼 수 없습니다.
- **한 번에 한 작업:** DART 요청이 몰려 차단되는 것을 막습니다.
- **차단 시 이어받기:** DART 차단이 감지되면 `blocked` 상태로 멈추고, 받은 데이터는 캐시에 남습니다. 나중에 같은 값으로 다시 누르면 이어서 진행합니다.

## Step 10: 기능을 늘리고 싶을 때 (예: 새 옵션 추가)

'예측(E) 열 생략' 옵션을 화면에 추가하는 경우를 예로 듭니다.

1. **`server.py` (입력 형식):** `BuildRequest`에 필드를 추가합니다: `no_estimates: bool = False`
2. **`server.py` (실행):** `_run()`에서 `no_estimates`일 때 `build_excel`에 `n_est_years=0, n_est_quarters=0`을 넘깁니다.
3. **`App.jsx`:** form 초기값에 `no_estimates: false`를 추가하고, '옵션'에 체크박스를 하나 추가합니다.

입력칸 하나가 파라미터 하나이므로, 이 세 군데만 고치면 됩니다. 반영 방법은 고친 파일에 따라 다릅니다.

- **화면 파일:** `npm run dev` 중에도 브라우저에 바로 반영됩니다.
- **`server.py`:** `Ctrl + C`로 끈 뒤 `npm run dev`로 다시 실행해야 합니다.

## 파일 지도

| 파일 (`excel_builder_web/`) | 역할 |
|---|---|
| `server.py` | 파이썬 API 서버 (Step 2~4, 9) |
| `requirements.txt` | 파이썬 쪽 설치 목록 |
| `package.json` | npm 명령·설치 목록 (Step 7) |
| `vite.config.js` | 화면 서버 설정(포트 3010) + `/api` 연결 (Step 6) |
| `start_excel_builder.ps1` | 더블클릭 실행용 스크립트 (Step 7) |
| `make_shortcut.ps1` | 바탕화면 바로가기 만들기 (Step 7) |
| `index.html` | 빈 페이지 틀 |
| `src/main.jsx` | React 시작점 |
| `src/App.jsx` | 화면과 동작 (Step 5, 8) |
| `src/App.css` | 화면 모양 |
| `settings.json` | 폴더 설정 (화면에서 저장하면 생김, 저장소에는 올리지 않음) |
