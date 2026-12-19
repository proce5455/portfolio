# Financial Data Excel Builder — 실행 스크립트 (화면 서버 + 파이썬 서버)
# 바탕화면에 바로가기를 만들어 두고 쓰시면 됩니다. (make_shortcut.ps1을 한 번 실행하면 자동으로 만들어 줌)
#   바로가기 대상: powershell.exe -ExecutionPolicy Bypass -File "<이 파일의 전체 경로>"

# ── 파이썬 경로 (비워 두면 자동으로 찾음) ─────────────────────────────────
# 자동으로 못 찾거나 다른 파이썬을 쓰고 싶으면 주피터에서 쓰는 파이썬 경로를 넣으세요.
#   예: $PythonPath = "C:\Users\<사용자>\anaconda3\python.exe"
#   (주피터 셀에서 import sys; print(sys.executable) 를 실행하면 경로가 나옵니다)
$PythonPath = ""

Set-Location -Path $PSScriptRoot
$Host.UI.RawUI.WindowTitle = "Financial Data Excel Builder"

# 한글 진행 메시지가 깨지지 않도록 출력 인코딩을 UTF-8로
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new()
$OutputEncoding = [System.Text.UTF8Encoding]::new()
$env:PYTHONIOENCODING = "utf-8"
$env:PYTHONUTF8 = "1"

function Stop-WithMessage($msg) {
    Write-Host ""
    Write-Host $msg -ForegroundColor Red
    Read-Host "엔터를 누르면 창이 닫힙니다"
    exit 1
}

# ── Node.js 확인 ────────────────────────────────────────────────────────
if (-not (Get-Command npm -ErrorAction SilentlyContinue)) {
    Stop-WithMessage "Node.js(npm)를 찾을 수 없습니다. https://nodejs.org 에서 LTS 버전을 설치한 뒤 다시 실행하세요."
}

# ── 파이썬 찾기: 파이프라인 패키지(pandas, dart_fss)가 설치된 파이썬을 고름 ─────
function Test-Python($exe) {
    if (-not $exe) { return $false }
    try {
        & $exe -c "import pandas, dart_fss" 2>$null
        return ($LASTEXITCODE -eq 0)
    } catch { return $false }
}

$candidates = @()
if ($PythonPath) { $candidates += $PythonPath }
$onPath = Get-Command python -ErrorAction SilentlyContinue
if ($onPath -and $onPath.Source -notlike "*WindowsApps*") { $candidates += $onPath.Source }   # MS Store 바로가기(가짜 python) 제외
$candidates += @(
    "$env:USERPROFILE\anaconda3\python.exe",
    "$env:USERPROFILE\miniconda3\python.exe",
    "$env:LOCALAPPDATA\anaconda3\python.exe",
    "$env:ProgramData\anaconda3\python.exe",
    "$env:ProgramData\Anaconda3\python.exe"
)
$candidates += (Get-ChildItem "$env:LOCALAPPDATA\Programs\Python\Python3*\python.exe" -ErrorAction SilentlyContinue |
                Sort-Object FullName -Descending | ForEach-Object { $_.FullName })

$Python = $null
foreach ($c in $candidates) {
    if ((Test-Path $c) -and (Test-Python $c)) { $Python = $c; break }
}
if (-not $Python) {
    Stop-WithMessage ("pandas·dart_fss가 설치된 파이썬을 찾지 못했습니다.`n" +
        "이 파일(start_excel_builder.ps1)을 메모장으로 열어 맨 위 `$PythonPath 에 주피터에서 쓰는 파이썬 경로를 넣어 주세요.`n" +
        "(주피터 셀에서 import sys; print(sys.executable) 를 실행하면 경로가 나옵니다)")
}

# 고른 파이썬이 'python' 명령으로 실행되도록 PATH 맨 앞에 추가 (Anaconda는 DLL 폴더도 함께)
$pyDir = Split-Path $Python
$env:Path = "$pyDir;$pyDir\Library\bin;$pyDir\Scripts;$env:Path"
Write-Host "파이썬: $Python" -ForegroundColor DarkGray

# ── 최초 1회만 의존성 설치 (이 단계에서만 인터넷 필요) ─────────────────────
& $Python -c "import fastapi, uvicorn, dotenv" 2>$null
if ($LASTEXITCODE -ne 0) {
    Write-Host ""
    Write-Host "[최초 1회] 파이썬 서버용 패키지를 설치합니다. 이 단계에서만 인터넷이 필요합니다." -ForegroundColor Yellow
    Write-Host ""
    & $Python -m pip install -r requirements.txt
    if ($LASTEXITCODE -ne 0) { Stop-WithMessage "파이썬 패키지 설치에 실패했습니다. 인터넷 연결을 확인해 주세요." }
}

if (-not (Test-Path "node_modules")) {
    Write-Host ""
    Write-Host "[최초 1회] 화면 서버용 패키지를 설치합니다. 이 단계에서만 인터넷이 필요합니다." -ForegroundColor Yellow
    Write-Host ""
    npm install
    if ($LASTEXITCODE -ne 0) { Stop-WithMessage "설치에 실패했습니다. 인터넷 연결과 Node.js 설치 상태를 확인해 주세요." }
}

Write-Host ""
Write-Host "개발 서버를 시작합니다. 준비되면 브라우저가 자동으로 열립니다 (http://localhost:3010)." -ForegroundColor Cyan
Write-Host "종료하려면 이 창에서 Ctrl+C 를 누르세요."
Write-Host ""

# 브라우저는 Vite 가 서버 준비를 마친 뒤 직접 엽니다 (vite.config.js 의 server.open)
# Start-Process 를 먼저 호출하면 서버가 뜨기 전에 열려서 연결 거부 화면이 뜹니다.
npm run dev

# 서버가 오류로 끝났을 때 창이 바로 닫히지 않게
if ($LASTEXITCODE -ne 0) {
    Write-Host ""
    Read-Host "서버가 종료되었습니다. 엔터를 누르면 창이 닫힙니다"
}
