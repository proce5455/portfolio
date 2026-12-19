# 바탕화면에 'Financial Data Excel Builder' 바로가기를 만듭니다. (한 번만 실행)
# 실행: 이 파일을 마우스 오른쪽 클릭 → 'PowerShell에서 실행'
#   (막히면 PowerShell 창에서: powershell -ExecutionPolicy Bypass -File ".\make_shortcut.ps1")

$target  = Join-Path $PSScriptRoot "start_excel_builder.ps1"
$desktop = [Environment]::GetFolderPath("Desktop")          # OneDrive 바탕화면도 자동으로 찾음
$lnkPath = Join-Path $desktop "Financial Data Excel Builder.lnk"

$shell = New-Object -ComObject WScript.Shell
$lnk = $shell.CreateShortcut($lnkPath)
$lnk.TargetPath       = "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe"
$lnk.Arguments        = "-ExecutionPolicy Bypass -File `"$target`""
$lnk.WorkingDirectory = $PSScriptRoot
$lnk.Description      = "Financial Data Excel Builder 실행"
$lnk.IconLocation     = "$env:SystemRoot\System32\imageres.dll,170"
$lnk.Save()

Write-Host "바로가기를 만들었습니다: $lnkPath" -ForegroundColor Green
Write-Host "대상: powershell.exe $($lnk.Arguments)"
Read-Host "엔터를 누르면 창이 닫힙니다"
