param(
    [Parameter(Mandatory = $true)]
    [string]$InstallDir
)

$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$OutputEncoding = [System.Text.Encoding]::UTF8

$InstallDir = $InstallDir.TrimEnd('\', '/')

Write-Host "==================================================" -ForegroundColor Cyan
Write-Host " 세곡사랑의교회 경비지출 자동화 - 실행 환경 설정" -ForegroundColor Cyan
Write-Host "==================================================" -ForegroundColor Cyan
Write-Host "설치 위치: $InstallDir"
Write-Host ""

function Find-ValidPython {
    $candidates = @()

    try {
        $pyOut = & py -3 -c "import sys; print(sys.executable); print(sys.version_info.major); print(sys.version_info.minor); print(sys.version.split()[0])" 2>$null
        if ($LASTEXITCODE -eq 0 -and $pyOut.Count -ge 4) {
            $candidates += @{ Path = $pyOut[0].Trim(); Major = [int]$pyOut[1]; Minor = [int]$pyOut[2]; Version = $pyOut[3].Trim() }
        }
    } catch {}

    try {
        $pyOut = & python -c "import sys; print(sys.executable); print(sys.version_info.major); print(sys.version_info.minor); print(sys.version.split()[0])" 2>$null
        if ($LASTEXITCODE -eq 0 -and $pyOut.Count -ge 4) {
            $exePath = $pyOut[0].Trim()
            if ($exePath -notmatch "WindowsApps\\python\.exe$") {
                $candidates += @{ Path = $exePath; Major = [int]$pyOut[1]; Minor = [int]$pyOut[2]; Version = $pyOut[3].Trim() }
            }
        }
    } catch {}

    $searchRoots = @(
        (Join-Path $env:LOCALAPPDATA "Programs\Python"),
        "C:\Program Files",
        "C:\Python313",
        "C:\Python312",
        "C:\Python311",
        "C:\Python310"
    )
    foreach ($root in $searchRoots) {
        if (-not (Test-Path -LiteralPath $root)) { continue }
        $exeList = @()
        $direct = Join-Path $root "python.exe"
        if (Test-Path -LiteralPath $direct) { $exeList += $direct }
        try {
            $subExes = Get-ChildItem -LiteralPath $root -Directory -Filter "Python3*" -ErrorAction SilentlyContinue | ForEach-Object {
                $p = Join-Path $_.FullName "python.exe"
                if (Test-Path -LiteralPath $p) { $p }
            }
            if ($subExes) { $exeList += $subExes }
        } catch {}

        foreach ($exe in $exeList) {
            try {
                $pyOut = & $exe -c "import sys; print(sys.executable); print(sys.version_info.major); print(sys.version_info.minor); print(sys.version.split()[0])" 2>$null
                if ($LASTEXITCODE -eq 0 -and $pyOut.Count -ge 4) {
                    $candidates += @{ Path = $pyOut[0].Trim(); Major = [int]$pyOut[1]; Minor = [int]$pyOut[2]; Version = $pyOut[3].Trim() }
                }
            } catch {}
        }
    }

    foreach ($c in $candidates) {
        if ($c.Major -eq 3 -and $c.Minor -ge 10) {
            return $c
        }
    }
    return $null
}

function Install-PythonAutomatically {
    Write-Host "[1/3] Python 3.10 이상이 감지되지 않아 Python 3.12를 자동 설치합니다..." -ForegroundColor Yellow

    $winget = Get-Command winget -ErrorAction SilentlyContinue
    if ($null -ne $winget) {
        Write-Host "  - Windows 패키지 관리자(winget)로 설치 시도 중..."
        $p = Start-Process -FilePath "winget" -ArgumentList "install --id Python.Python.3.12 -e --source winget --accept-package-agreements --accept-source-agreements --silent" -Wait -PassThru -NoNewWindow
        if ($p.ExitCode -eq 0) {
            $found = Find-ValidPython
            if ($null -ne $found) { return $found }
        }
        Write-Host "  - winget 설치 확인 실패, 공식 설치 파일 다운로드를 시도합니다..."
    }

    $pyUrl = "https://www.python.org/ftp/python/3.12.8/python-3.12.8-amd64.exe"
    $tmpInstaller = Join-Path $env:TEMP "python-3.12.8-amd64.exe"
    Write-Host "  - python.org에서 Python 3.12 설치 파일 다운로드 중..."
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
    Invoke-WebRequest -Uri $pyUrl -OutFile $tmpInstaller -UseBasicParsing

    Write-Host "  - Python 3.12 무인 설치 진행 중... (약 1분 소요)"
    $proc = Start-Process -FilePath $tmpInstaller -ArgumentList "/quiet InstallAllUsers=0 PrependPath=1 Include_test=0" -Wait -PassThru
    Remove-Item -LiteralPath $tmpInstaller -Force -ErrorAction SilentlyContinue

    if ($proc.ExitCode -ne 0) {
        throw "Python 자동 설치 실패 (code $($proc.ExitCode)). https://www.python.org/downloads/ 에서 직접 설치해 주세요."
    }

    $found = Find-ValidPython
    if ($null -eq $found) {
        throw "Python 설치는 완료되었으나 실행 경로를 찾지 못했습니다."
    }
    return $found
}

function Find-IeumOfficeCli {
    $launcherFile = Join-Path $env:USERPROFILE ".ieumoffice\launcher"
    if (Test-Path -LiteralPath $launcherFile) {
        $dir = (Get-Content -LiteralPath $launcherFile -Raw -ErrorAction SilentlyContinue).Trim()
        if ($dir) {
            $c = Join-Path $dir "ieumoffice.cmd"
            if (Test-Path -LiteralPath $c) { return $c }
        }
    }
    $candidates = @(
        (Join-Path $env:LOCALAPPDATA "Programs\IeumOffice\resources\cli\ieumoffice.cmd"),
        "C:\Program Files\IeumOffice\resources\cli\ieumoffice.cmd"
    )
    foreach ($p in $candidates) {
        if (Test-Path -LiteralPath $p) { return $p }
    }
    return $null
}

function Install-IeumOfficeAutomatically {
    Write-Host "[4/4] 엑셀→PDF 변환용 IeumOffice를 자동 설치하는 중..." -ForegroundColor Yellow
    try {
        [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
        $headers = @{ "User-Agent" = "SegokExpenseApp-Installer" }
        $release = Invoke-RestMethod -Uri "https://api.github.com/repos/pblsketch/ieumoffice/releases/latest" -Headers $headers -TimeoutSec 20
        $asset = $release.assets | Where-Object { $_.name -match "^IeumOffice-Setup-.*\.exe$" } | Select-Object -First 1
        if ($null -eq $asset) {
            throw "GitHub 릴리스에서 Windows용 IeumOffice 설치 파일을 찾지 못했습니다."
        }

        $tmpExe = Join-Path $env:TEMP $asset.name
        Write-Host "  - 다운로드 중: $($asset.name)..."
        Invoke-WebRequest -Uri $asset.browser_download_url -OutFile $tmpExe -UseBasicParsing

        Write-Host "  - IeumOffice 무인 설치 진행 중... (약 30초~1분 소요)"
        $proc = Start-Process -FilePath $tmpExe -ArgumentList "/S" -Wait -PassThru
        Remove-Item -LiteralPath $tmpExe -Force -ErrorAction SilentlyContinue

        $cli = Find-IeumOfficeCli
        if ($null -ne $cli) {
            Write-Host "[4/4] IeumOffice 설치 완료: $cli" -ForegroundColor Green
            return
        }
        Write-Host "[안내] IeumOffice 설치 완료 후 CLI 경로를 자동 확인하지 못했습니다. (종료 코드: $($proc.ExitCode))" -ForegroundColor Yellow
    }
    catch {
        Write-Host "[안내] IeumOffice 자동 설치를 건너뛰었습니다: $($_.Exception.Message)" -ForegroundColor Yellow
        Write-Host "  - 필요 시 수동 설치: https://github.com/pblsketch/ieumoffice/releases" -ForegroundColor Yellow
    }
}

try {
    $pyInfo = Find-ValidPython
    if ($null -eq $pyInfo) {
        $pyInfo = Install-PythonAutomatically
    }
    Write-Host "[1/4] Python 확인 완료: $($pyInfo.Version) ($($pyInfo.Path))" -ForegroundColor Green

    $venvDir = Join-Path $InstallDir ".venv"
    $venvPy = Join-Path $venvDir "Scripts\python.exe"
    if (-not (Test-Path -LiteralPath $venvPy)) {
        Write-Host "[2/4] 독립 가상환경(.venv)을 생성하는 중..."
        & $pyInfo.Path -m venv $venvDir
        if ($LASTEXITCODE -ne 0 -or -not (Test-Path -LiteralPath $venvPy)) {
            throw "가상환경(.venv) 생성에 실패했습니다."
        }
    } else {
        Write-Host "[2/4] 기존 가상환경(.venv)을 확인했습니다." -ForegroundColor Green
    }

    $reqPath = Join-Path $InstallDir "requirements.txt"
    Write-Host "[3/4] 필수 패키지(FastAPI, openpyxl, Pillow 등) 설치 중... (약 30초~1분 소요)"
    & $venvPy -m pip install --disable-pip-version-check -r $reqPath
    if ($LASTEXITCODE -ne 0) {
        throw "필수 패키지 설치에 실패했습니다. 인터넷 연결을 확인해 주세요."
    }

    $ieumCli = Find-IeumOfficeCli
    if ($null -ne $ieumCli) {
        Write-Host "[4/4] IeumOffice 설치 확인됨: $ieumCli" -ForegroundColor Green
    } else {
        Install-IeumOfficeAutomatically
    }

    Write-Host ""
    Write-Host "모든 실행 환경 설정이 완료되었습니다!" -ForegroundColor Green
    exit 0
}
catch {
    Write-Host ""
    Write-Host "[오류] $($_.Exception.Message)" -ForegroundColor Red
    Write-Host "아무 키나 누르면 창이 닫힙니다..."
    $null = $Host.UI.RawUI.ReadKey("NoEcho,IncludeKeyDown")
    exit 1
}
