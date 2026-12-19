# excel_builder_web (브라우저 화면)

기업 코드와 기간을 입력하면 `build_excel`로 실적 엑셀을 만들고, 목록에서 바로 내려받는 화면입니다.

- **화면:** Vite + React (`http://localhost:3010`)
- **엑셀 작성:** 파이썬 FastAPI 서버 (`127.0.0.1:8000`)
- **실행:** `npm run dev` 한 번으로 둘 다 실행됩니다.

설치와 실행은 [저장소 README](../README.md#빠른-시작-windows), 동작 원리는 [docs/how-it-works.md](../docs/how-it-works.md)를 보세요.

## 폴더 설정

저장소 구조 그대로 두면 설정 없이 동작합니다. 키 파일은 저장소 루트의 `API.env.local`을, 모듈은 `model_package/`를 읽고, 엑셀은 `output/`에 저장합니다. 다른 곳에 두었다면 화면의 **폴더 설정** 탭에서 지정합니다.

| 칸 | 넣을 폴더 |
|---|---|
| API 키 폴더 | `API.env.local`이 있는 폴더 |
| 모듈 폴더 | `dart_excel_pipeline.py`가 들어 있는 폴더 (예: `model_package`). `dart_utils.py`는 같은 폴더나 그 상위 폴더에 있으면 됩니다. |
| 엑셀 저장 폴더 | 비우면 모듈 폴더의 상위 폴더 아래 `output` (캐시는 그 아래 `.dart_cache`) |

- **찾아보기:** 누르면 Windows 폴더 선택 창이 뜹니다. 브라우저는 보안상 실제 경로를 알 수 없어서, 파이썬 서버가 대신 창을 띄웁니다. 경로를 직접 붙여 넣어도 됩니다.
- **저장 위치:** 설정은 이 폴더의 `settings.json`에 저장됩니다(내 PC 경로가 들어가므로 `.gitignore`에 포함).
- **재시작이 필요한 경우:** 엑셀을 한 번 만든 뒤 모듈 폴더를 바꾸면 서버를 다시 시작해야 합니다(`Ctrl + C` 후 `npm run dev`).

## 더블클릭 실행

1. `make_shortcut.ps1`을 마우스 오른쪽 클릭 → **PowerShell에서 실행**하면 바탕화면에 바로가기가 생깁니다.
2. 바로가기를 더블클릭하면 처음 한 번 패키지를 자동으로 설치하고, 브라우저가 열립니다.

`start_excel_builder.ps1`은 pandas·dart_fss가 설치된 파이썬을 자동으로 찾습니다. 못 찾으면 파일 맨 위 `$PythonPath`에 경로를 넣으세요. 주피터 셀에서 `import sys; print(sys.executable)`를 실행하면 경로가 나옵니다.

## API 키

키는 서버만 읽고 브라우저로는 보내지 않습니다. 화면에는 키를 불러왔는지만 ✓로 표시됩니다. KRX 로그인 정보가 없으면 주가 관련 시트와 행만 빠집니다.
