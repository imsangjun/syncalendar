# 네이버 캘린더 위젯 - exe 빌드 스크립트
# 사용법:  PowerShell 에서  .\build.ps1   (결과물: dist\NaverCalendarWidget.exe)
param(
    [string]$Venv = (Join-Path $PSScriptRoot ".venv")
)
$ErrorActionPreference = "Stop"
Set-Location $PSScriptRoot

if (-not (Test-Path "$Venv\Scripts\python.exe")) {
    Write-Host "가상환경 생성: $Venv"
    python -m venv $Venv
}
$py = "$Venv\Scripts\python.exe"

& $py -m pip install --upgrade pip | Out-Null
& $py -m pip install -r requirements.txt pyinstaller

# 아이콘 생성
& $py -c "import naver_calendar_widget as w; img=w.make_icon_image(256); img.save('app.ico', sizes=[(16,16),(32,32),(48,48),(256,256)])"

& $py -m PyInstaller --noconfirm --onefile --windowed `
    --name NaverCalendarWidget `
    --icon app.ico `
    --hidden-import keyring.backends.Windows `
    --hidden-import pystray._win32 `
    --collect-data recurring_ical_events `
    naver_calendar_widget.py

Write-Host ""
Write-Host "완료: $(Join-Path $PSScriptRoot 'dist\NaverCalendarWidget.exe')"
