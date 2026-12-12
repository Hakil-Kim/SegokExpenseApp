$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$OutputEncoding = [System.Text.Encoding]::UTF8

$AppRoot = Split-Path -Parent $PSScriptRoot
$Port = 8765
$Url = "http://127.0.0.1:$Port"
$LogFile = Join-Path $AppRoot "app_run.log"
$RestartFlag = Join-Path $AppRoot ".restart_requested"

Write-Host "==================================================" -ForegroundColor Cyan
Write-Host " 세곡사랑의교회 유치부 경비지출 자동화 웹 앱" -ForegroundColor Cyan
Write-Host "==================================================" -ForegroundColor Cyan
Write-Host "설치 폴더: $AppRoot"
Write-Host "접속 주소: $Url"
Write-Host "종료하려면 이 창을 닫거나 Ctrl+C 를 누르세요."
Write-Host "==================================================" -ForegroundColor Cyan
Write-Host ""

try {
    $venvPy = Join-Path $AppRoot ".venv\Scripts\python.exe"
    if (-not (Test-Path -LiteralPath $venvPy)) {
        Write-Host "[안내] 실행 환경(.venv)이 없어 초기 설정을 진행합니다..." -ForegroundColor Yellow
        $setupPs1 = Join-Path $PSScriptRoot "post_install_setup.ps1"
        if (-not (Test-Path -LiteralPath $setupPs1)) {
            throw "초기 설정 스크립트를 찾을 수 없습니다: $setupPs1"
        }
        & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $setupPs1 -InstallDir $AppRoot
        if ($LASTEXITCODE -ne 0 -or -not (Test-Path -LiteralPath $venvPy)) {
            throw "초기 실행 환경(.venv) 설정에 실패했습니다."
        }
    }

    # 이미 8765 포트가 실행 중인지 확인
    $portBusy = $false
    try {
        $tcp = New-Object System.Net.Sockets.TcpClient
        $ar = $tcp.BeginConnect("127.0.0.1", $Port, $null, $null)
        if ($ar.AsyncWaitHandle.WaitOne(300, $false)) {
            $tcp.EndConnect($ar)
            $portBusy = $true
        }
        $tcp.Close()
    } catch {}

    if ($portBusy) {
        Write-Host "[안내] 서버가 이미 실행 중입니다. 브라우저를 엽니다..." -ForegroundColor Green
        Start-Process $Url
        Write-Host "창을 닫으려면 아무 키나 누르세요..."
        $null = $Host.UI.RawUI.ReadKey("NoEcho,IncludeKeyDown")
        exit 0
    }

    Set-Location -LiteralPath $AppRoot
    $env:SEGOK_LAUNCHER_MANAGED = "1"
    $isFirstRun = $true

    while ($true) {
        if (Test-Path -LiteralPath $RestartFlag) {
            Remove-Item -LiteralPath $RestartFlag -Force -ErrorAction SilentlyContinue
        }

        if ($isFirstRun) {
            # 최초 실행 시에만 2초 후 기본 브라우저 자동 열기 (업데이트 재시작 시에는 기존 탭이 자동 새로고침됨)
            Start-Process -FilePath "powershell.exe" -ArgumentList "-NoProfile -WindowStyle Hidden -Command `"Start-Sleep -Seconds 2; Start-Process '$Url'`"" -WindowStyle Hidden
            Write-Host "[시작] 웹 서버를 시작합니다..." -ForegroundColor Green
            $isFirstRun = $false
        } else {
            Write-Host ""
            Write-Host "[재시작] 업데이트가 적용되어 웹 서버를 다시 시작합니다..." -ForegroundColor Cyan
        }
        Write-Host ""

        # uvicorn은 정상 INFO 로그를 stderr로 출력하므로 ErrorActionPreference를 Continue로 전환
        $ErrorActionPreference = "Continue"
        & $venvPy -m uvicorn app.server:app --host 127.0.0.1 --port $Port
        $exitCode = $LASTEXITCODE
        $ErrorActionPreference = "Stop"

        $wantRestart = ($exitCode -eq 42) -or (Test-Path -LiteralPath $RestartFlag)
        if ($wantRestart) {
            if (Test-Path -LiteralPath $RestartFlag) {
                Remove-Item -LiteralPath $RestartFlag -Force -ErrorAction SilentlyContinue
            }
            Start-Sleep -Milliseconds 700
            continue
        }

        Write-Host ""
        if ($exitCode -ne 0) {
            Write-Host "[오류] 서버가 비정상 종료되었습니다. (종료 코드: $exitCode)" -ForegroundColor Red
            Write-Host "상세 로그가 저장되었습니다: $LogFile" -ForegroundColor Yellow
        } else {
            Write-Host "[안내] 서버가 종료되었습니다." -ForegroundColor Yellow
        }
        break
    }
}
catch {
    $errMsg = $_.Exception.Message
    Write-Host ""
    Write-Host "[오류] $errMsg" -ForegroundColor Red
    try {
        "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] $errMsg" | Out-File -FilePath $LogFile -Encoding utf8 -Append
    } catch {}
}

Write-Host ""
Write-Host "창을 닫으려면 아무 키나 누르세요..."
$null = $Host.UI.RawUI.ReadKey("NoEcho,IncludeKeyDown")
