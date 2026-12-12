$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$OutputEncoding = [System.Text.Encoding]::UTF8

$SrcDir = Split-Path -Parent $PSScriptRoot
$BuildDir = Join-Path $env:TEMP "SegokBuild"

Write-Host "==================================================" -ForegroundColor Cyan
Write-Host " 세곡사랑의교회 경비지출 - 단일 Setup.exe 빌드 도구" -ForegroundColor Cyan
Write-Host "==================================================" -ForegroundColor Cyan
Write-Host "소스 폴더: $SrcDir"
Write-Host ""

function Find-Iscc {
    $candidates = @(
        (Join-Path $env:LOCALAPPDATA "Programs\Inno Setup 6\ISCC.exe"),
        "C:\Program Files (x86)\Inno Setup 6\ISCC.exe",
        "C:\Program Files\Inno Setup 6\ISCC.exe"
    )
    foreach ($p in $candidates) {
        if (Test-Path -LiteralPath $p) { return $p }
    }
    $cmd = Get-Command iscc -ErrorAction SilentlyContinue
    if ($null -ne $cmd) { return $cmd.Source }
    return $null
}

try {
    # 1. Inno Setup 6 탐색 및 미설치 시 자동 설치
    $iscc = Find-Iscc
    if ($null -eq $iscc) {
        Write-Host "[안내] Inno Setup 6가 설치되어 있지 않아 자동 설치를 시도합니다..." -ForegroundColor Yellow
        $winget = Get-Command winget -ErrorAction SilentlyContinue
        if ($null -ne $winget) {
            & winget install --id JRSoftware.InnoSetup -e --source winget --accept-package-agreements --accept-source-agreements
            $iscc = Find-Iscc
        }
    }

    if ($null -eq $iscc) {
        throw "Inno Setup 6(ISCC.exe)를 찾을 수 없습니다. https://jrsoftware.org/isdl.php 에서 설치 후 다시 실행해 주세요."
    }

    Write-Host "[확인] Inno Setup 컴파일러: $iscc" -ForegroundColor Green

    # 2. 한국어 언어 파일 확인
    $isccDir = Split-Path -Parent $iscc
    $isccArgs = @()
    if (Test-Path -LiteralPath (Join-Path $isccDir "Languages\Korean.isl")) {
        $isccArgs += "/DUSE_KOREAN"
        Write-Host "[확인] 한국어 설치 마법사 UI 적용" -ForegroundColor Green
    } else {
        Write-Host "[안내] Korean.isl이 없어 기본 언어 UI로 빌드합니다." -ForegroundColor Yellow
    }

    # 3. 순수 영문 로컬 임시 폴더로 소스 복사 (Google Drive / 한글 경로 충돌 원천 방지)
    Write-Host ""
    Write-Host "[준비 중] 로컬 임시 폴더($BuildDir)로 파일을 복사하는 중..."
    if (Test-Path -LiteralPath $BuildDir) {
        Remove-Item -LiteralPath $BuildDir -Recurse -Force
    }
    New-Item -ItemType Directory -Path $BuildDir -Force | Out-Null
    New-Item -ItemType Directory -Path (Join-Path $BuildDir "app\data") -Force | Out-Null
    New-Item -ItemType Directory -Path (Join-Path $BuildDir "installer") -Force | Out-Null
    New-Item -ItemType Directory -Path (Join-Path $BuildDir "dist") -Force | Out-Null

    # app 필수 파일 복사
    $srcApp = Join-Path $SrcDir "app"
    $dstApp = Join-Path $BuildDir "app"
    foreach ($f in @("__init__.py", "excel_gen.py", "ocr.py", "pdf_gen.py", "server.py", "updater.py", "win_ocr.ps1", "xlsx_to_pdf.ps1")) {
        $fp = Join-Path $srcApp $f
        if (Test-Path -LiteralPath $fp) {
            Copy-Item -LiteralPath $fp -Destination (Join-Path $dstApp $f) -Force
        }
    }
    Copy-Item -LiteralPath (Join-Path $srcApp "static") -Destination (Join-Path $dstApp "static") -Recurse -Force
    $cfgPath = Join-Path $srcApp "data\config.json"
    if (Test-Path -LiteralPath $cfgPath) {
        Copy-Item -LiteralPath $cfgPath -Destination (Join-Path $dstApp "data\config.json") -Force
    }

    # installer 폴더 복사 (LiteralPath는 와일드카드 미지원이므로 Get-ChildItem으로 안전 복사)
    Get-ChildItem -LiteralPath (Join-Path $SrcDir "installer") | ForEach-Object {
        Copy-Item -LiteralPath $_.FullName -Destination (Join-Path $BuildDir "installer") -Recurse -Force
    }

    # requirements.txt, version.json 및 엑셀 템플릿 복사
    Copy-Item -LiteralPath (Join-Path $SrcDir "requirements.txt") -Destination (Join-Path $BuildDir "requirements.txt") -Force
    $verPath = Join-Path $SrcDir "version.json"
    if (Test-Path -LiteralPath $verPath) {
        Copy-Item -LiteralPath $verPath -Destination (Join-Path $BuildDir "version.json") -Force
    }
    Get-ChildItem -LiteralPath $SrcDir -Filter "*.xlsx" -File | ForEach-Object {
        if (-not $_.Name.StartsWith("~$")) {
            Copy-Item -LiteralPath $_.FullName -Destination (Join-Path $BuildDir $_.Name) -Force
        }
    }

    # 4. ISCC 컴파일 실행 (순수 영문 절대 경로 직접 전달)
    $issPath = Join-Path $BuildDir "installer\setup.iss"
    if (-not (Test-Path -LiteralPath $issPath)) {
        throw "임시 폴더에 setup.iss가 복사되지 않았습니다: $issPath"
    }

    Write-Host "[빌드 중] SegokExpenseApp_Setup.exe 를 생성하고 있습니다..."
    $isccArgs += $issPath

    & $iscc @isccArgs
    if ($LASTEXITCODE -ne 0) {
        throw "ISCC.exe 빌드 실패 (종료 코드: $LASTEXITCODE)"
    }

    # 5. 결과물 복사 및 임시 폴더 정리
    $builtExe = Join-Path $BuildDir "dist\SegokExpenseApp_Setup.exe"
    if (-not (Test-Path -LiteralPath $builtExe)) {
        throw "빌드 결과 파일이 생성되지 않았습니다: $builtExe"
    }

    $dstDist = Join-Path $SrcDir "dist"
    New-Item -ItemType Directory -Path $dstDist -Force | Out-Null
    $finalExe = Join-Path $dstDist "SegokExpenseApp_Setup.exe"
    Copy-Item -LiteralPath $builtExe -Destination $finalExe -Force

    Remove-Item -LiteralPath $BuildDir -Recurse -Force -ErrorAction SilentlyContinue

    Write-Host ""
    Write-Host "==================================================" -ForegroundColor Green
    Write-Host " 빌드 완료!" -ForegroundColor Green
    Write-Host " 배포 파일: $finalExe" -ForegroundColor Green
    Write-Host "==================================================" -ForegroundColor Green
    Write-Host "이제 위 .exe 파일 1개만 일반 사용자에게 배포하면 됩니다!"
    Write-Host ""

    Start-Process explorer.exe -ArgumentList "`"$dstDist`""
    Write-Host "아무 키나 누르면 창이 닫힙니다..."
    $null = $Host.UI.RawUI.ReadKey("NoEcho,IncludeKeyDown")
    exit 0
}
catch {
    Write-Host ""
    Write-Host "[오류] $($_.Exception.Message)" -ForegroundColor Red
    Write-Host "아무 키나 누르면 창이 닫힙니다..."
    $null = $Host.UI.RawUI.ReadKey("NoEcho,IncludeKeyDown")
    exit 1
}
