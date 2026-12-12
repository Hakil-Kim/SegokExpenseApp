param(
    [Parameter(Mandatory = $true)]
    [string]$SourceDir
)

$ErrorActionPreference = "Stop"

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

$SourceDir = $SourceDir.TrimEnd('\', '/')
$AppName = "세곡사랑의교회 경비지출"
$DefaultInstallDir = "C:\SegokExpenseApp"

# ---------------------------------------------------------
# Python 3.10+ 탐색 함수
# ---------------------------------------------------------
function Find-ValidPython {
    $candidates = @()

    # 1) py 런처
    try {
        $pyOut = & py -3 -c "import sys; print(sys.executable); print(sys.version_info.major); print(sys.version_info.minor); print(sys.version.split()[0])" 2>$null
        if ($LASTEXITCODE -eq 0 -and $pyOut.Count -ge 4) {
            $candidates += @{
                Path = $pyOut[0].Trim()
                Major = [int]$pyOut[1]
                Minor = [int]$pyOut[2]
                Version = $pyOut[3].Trim()
            }
        }
    } catch {}

    # 2) PATH 상의 python
    try {
        $pyOut = & python -c "import sys; print(sys.executable); print(sys.version_info.major); print(sys.version_info.minor); print(sys.version.split()[0])" 2>$null
        if ($LASTEXITCODE -eq 0 -and $pyOut.Count -ge 4) {
            $exePath = $pyOut[0].Trim()
            if ($exePath -notmatch "WindowsApps\\python\.exe$") {
                $candidates += @{
                    Path = $exePath
                    Major = [int]$pyOut[1]
                    Minor = [int]$pyOut[2]
                    Version = $pyOut[3].Trim()
                }
            }
        }
    } catch {}

    # 3) 일반 설치 경로 직접 탐색 (방금 설치 직후 PATH 반영 전 대응)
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
                    $candidates += @{
                        Path = $pyOut[0].Trim()
                        Major = [int]$pyOut[1]
                        Minor = [int]$pyOut[2]
                        Version = $pyOut[3].Trim()
                    }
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

# ---------------------------------------------------------
# 바로가기(.lnk) 생성 헬퍼
# ---------------------------------------------------------
function New-Shortcut {
    param(
        [string]$ShortcutPath,
        [string]$TargetPath,
        [string]$WorkingDir,
        [string]$Description,
        [string]$IconLocation = ""
    )
    $parent = Split-Path -Parent $ShortcutPath
    if (-not (Test-Path -LiteralPath $parent)) {
        New-Item -ItemType Directory -Path $parent -Force | Out-Null
    }
    $shell = New-Object -ComObject WScript.Shell
    $sc = $shell.CreateShortcut($ShortcutPath)
    $sc.TargetPath = $TargetPath
    $sc.WorkingDirectory = $WorkingDir
    $sc.Description = $Description
    if ($IconLocation) {
        $sc.IconLocation = $IconLocation
    }
    $sc.Save()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($shell) | Out-Null
}

# ---------------------------------------------------------
# GUI 폼 구성
# ---------------------------------------------------------
$form = New-Object System.Windows.Forms.Form
$form.Text = "$AppName - Windows 설치 마법사"
$form.Size = New-Object System.Drawing.Size(580, 520)
$form.StartPosition = "CenterScreen"
$form.FormBorderStyle = "FixedDialog"
$form.MaximizeBox = $false
$form.Font = New-Object System.Drawing.Font("Malgun Gothic", 9.5)
$form.BackColor = [System.Drawing.Color]::White

# 상단 타이틀 배너
$headerPanel = New-Object System.Windows.Forms.Panel
$headerPanel.Location = New-Object System.Drawing.Point(0, 0)
$headerPanel.Size = New-Object System.Drawing.Size(580, 68)
$headerPanel.BackColor = [System.Drawing.Color]::FromArgb(37, 99, 235)
$form.Controls.Add($headerPanel)

$titleLabel = New-Object System.Windows.Forms.Label
$titleLabel.Text = "세곡사랑의교회 경비지출 자동화 설치"
$titleLabel.ForeColor = [System.Drawing.Color]::White
$titleLabel.Font = New-Object System.Drawing.Font("Malgun Gothic", 13, [System.Drawing.FontStyle]::Bold)
$titleLabel.Location = New-Object System.Drawing.Point(20, 12)
$titleLabel.AutoSize = $true
$headerPanel.Controls.Add($titleLabel)

$subTitleLabel = New-Object System.Windows.Forms.Label
$subTitleLabel.Text = "Antigravity 없이 Windows 11에서 단독 실행되는 로컬 웹 서버를 설치합니다."
$subTitleLabel.ForeColor = [System.Drawing.Color]::FromArgb(219, 234, 254)
$subTitleLabel.Font = New-Object System.Drawing.Font("Malgun Gothic", 8.5)
$subTitleLabel.Location = New-Object System.Drawing.Point(21, 41)
$subTitleLabel.AutoSize = $true
$headerPanel.Controls.Add($subTitleLabel)

# 1. 설치 위치 그룹
$pathLabel = New-Object System.Windows.Forms.Label
$pathLabel.Text = "1. 설치 위치 지정"
$pathLabel.Font = New-Object System.Drawing.Font("Malgun Gothic", 9.5, [System.Drawing.FontStyle]::Bold)
$pathLabel.Location = New-Object System.Drawing.Point(20, 84)
$pathLabel.AutoSize = $true
$form.Controls.Add($pathLabel)

$pathBox = New-Object System.Windows.Forms.TextBox
$pathBox.Text = $DefaultInstallDir
$pathBox.Location = New-Object System.Drawing.Point(20, 108)
$pathBox.Size = New-Object System.Drawing.Size(430, 26)
$form.Controls.Add($pathBox)

$browseBtn = New-Object System.Windows.Forms.Button
$browseBtn.Text = "찾아보기..."
$browseBtn.Location = New-Object System.Drawing.Point(458, 106)
$browseBtn.Size = New-Object System.Drawing.Size(86, 28)
$browseBtn.Add_Click({
    $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
    $dlg.Description = "프로그램을 설치할 폴더를 선택하세요."
    $dlg.SelectedPath = $pathBox.Text
    if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        $pathBox.Text = $dlg.SelectedPath
    }
})
$form.Controls.Add($browseBtn)

# 2. Python 상태 표시
$pyTitleLabel = New-Object System.Windows.Forms.Label
$pyTitleLabel.Text = "2. Python 설치 상태"
$pyTitleLabel.Font = New-Object System.Drawing.Font("Malgun Gothic", 9.5, [System.Drawing.FontStyle]::Bold)
$pyTitleLabel.Location = New-Object System.Drawing.Point(20, 148)
$pyTitleLabel.AutoSize = $true
$form.Controls.Add($pyTitleLabel)

$pyStatusLabel = New-Object System.Windows.Forms.Label
$pyStatusLabel.Text = "Python 설치 상태를 확인하는 중..."
$pyStatusLabel.Location = New-Object System.Drawing.Point(24, 172)
$pyStatusLabel.Size = New-Object System.Drawing.Size(520, 22)
$form.Controls.Add($pyStatusLabel)

# 3. 바로가기 및 제거 옵션
$optTitleLabel = New-Object System.Windows.Forms.Label
$optTitleLabel.Text = "3. 바로가기 및 제거 옵션"
$optTitleLabel.Font = New-Object System.Drawing.Font("Malgun Gothic", 9.5, [System.Drawing.FontStyle]::Bold)
$optTitleLabel.Location = New-Object System.Drawing.Point(20, 206)
$optTitleLabel.AutoSize = $true
$form.Controls.Add($optTitleLabel)

$chkDesktop = New-Object System.Windows.Forms.CheckBox
$chkDesktop.Text = "바탕화면 바로가기 만들기"
$chkDesktop.Checked = $true
$chkDesktop.Location = New-Object System.Drawing.Point(24, 230)
$chkDesktop.AutoSize = $true
$form.Controls.Add($chkDesktop)

$chkStartMenu = New-Object System.Windows.Forms.CheckBox
$chkStartMenu.Text = "시작 메뉴 바로가기 만들기"
$chkStartMenu.Checked = $true
$chkStartMenu.Location = New-Object System.Drawing.Point(240, 230)
$chkStartMenu.AutoSize = $true
$form.Controls.Add($chkStartMenu)

$chkUninstall = New-Object System.Windows.Forms.CheckBox
$chkUninstall.Text = "프로그램 제거(Uninstall) 스크립트 및 제거 바로가기 함께 만들기"
$chkUninstall.Checked = $true
$chkUninstall.Location = New-Object System.Drawing.Point(24, 256)
$chkUninstall.AutoSize = $true
$form.Controls.Add($chkUninstall)

# 4. 진행률 & 로그
$progressBar = New-Object System.Windows.Forms.ProgressBar
$progressBar.Location = New-Object System.Drawing.Point(20, 292)
$progressBar.Size = New-Object System.Drawing.Size(524, 20)
$progressBar.Minimum = 0
$progressBar.Maximum = 100
$form.Controls.Add($progressBar)

$logBox = New-Object System.Windows.Forms.TextBox
$logBox.Multiline = $true
$logBox.ReadOnly = $true
$logBox.ScrollBars = "Vertical"
$logBox.BackColor = [System.Drawing.Color]::FromArgb(249, 250, 251)
$logBox.Font = New-Object System.Drawing.Font("Malgun Gothic", 8.5)
$logBox.Location = New-Object System.Drawing.Point(20, 320)
$logBox.Size = New-Object System.Drawing.Size(524, 102)
$form.Controls.Add($logBox)

# 하단 버튼
$installBtn = New-Object System.Windows.Forms.Button
$installBtn.Text = "설치 시작"
$installBtn.BackColor = [System.Drawing.Color]::FromArgb(37, 99, 235)
$installBtn.ForeColor = [System.Drawing.Color]::White
$installBtn.FlatStyle = "Flat"
$installBtn.Font = New-Object System.Drawing.Font("Malgun Gothic", 9.5, [System.Drawing.FontStyle]::Bold)
$installBtn.Location = New-Object System.Drawing.Point(354, 434)
$installBtn.Size = New-Object System.Drawing.Size(100, 34)
$form.Controls.Add($installBtn)

$closeBtn = New-Object System.Windows.Forms.Button
$closeBtn.Text = "닫기"
$closeBtn.Location = New-Object System.Drawing.Point(462, 434)
$closeBtn.Size = New-Object System.Drawing.Size(82, 34)
$closeBtn.Add_Click({ $form.Close() })
$form.Controls.Add($closeBtn)

function Add-Log([string]$Message, [int]$Percent = -1) {
    $timestamp = (Get-Date).ToString("HH:mm:ss")
    $logBox.AppendText("[$timestamp] $Message`r`n")
    if ($Percent -ge 0 -and $Percent -le 100) {
        $progressBar.Value = $Percent
    }
    [System.Windows.Forms.Application]::DoEvents()
}

# 초기 Python 검사
$script:DetectedPython = $null
$form.Add_Shown({
    [System.Windows.Forms.Application]::DoEvents()
    $script:DetectedPython = Find-ValidPython
    if ($null -ne $script:DetectedPython) {
        $pyStatusLabel.Text = "✓ Python $($script:DetectedPython.Version) 설치 확인됨 ($($script:DetectedPython.Path))"
        $pyStatusLabel.ForeColor = [System.Drawing.Color]::FromArgb(22, 163, 74)
    } else {
        $pyStatusLabel.Text = "⚠ Python 3.10 이상이 미설치 상태입니다. '설치 시작' 시 Python 3.12를 자동 설치합니다."
        $pyStatusLabel.ForeColor = [System.Drawing.Color]::FromArgb(217, 119, 6)
    }
})

# ---------------------------------------------------------
# Python 자동 설치 함수
# ---------------------------------------------------------
function Install-PythonAutomatically {
    Add-Log "Python 3.12 자동 설치를 시작합니다..." 12

    # 1순위: winget
    $winget = Get-Command winget -ErrorAction SilentlyContinue
    if ($null -ne $winget) {
        Add-Log "Windows 패키지 관리자(winget)로 Python 3.12 설치 중..." 16
        $p = Start-Process -FilePath "winget" -ArgumentList "install --id Python.Python.3.12 -e --source winget --accept-package-agreements --accept-source-agreements --silent" -Wait -PassThru -NoNewWindow
        if ($p.ExitCode -eq 0) {
            $found = Find-ValidPython
            if ($null -ne $found) {
                Add-Log "winget으로 Python $($found.Version) 설치 완료!" 25
                return $found
            }
        }
        Add-Log "winget 설치 결과가 확인되지 않아 공식 설치 파일 다운로드를 시도합니다..." 18
    }

    # 2순위: python.org 공식 설치 파일 다운로드 후 무인 설치
    $pyUrl = "https://www.python.org/ftp/python/3.12.8/python-3.12.8-amd64.exe"
    $tmpInstaller = Join-Path $env:TEMP "python-3.12.8-amd64.exe"
    Add-Log "python.org에서 공식 설치 파일 다운로드 중..." 20
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
    Invoke-WebRequest -Uri $pyUrl -OutFile $tmpInstaller -UseBasicParsing

    Add-Log "Python 3.12 설치 진행 중... (약 1분 소요)" 24
    $proc = Start-Process -FilePath $tmpInstaller -ArgumentList "/quiet InstallAllUsers=0 PrependPath=1 Include_test=0" -Wait -PassThru
    Remove-Item -LiteralPath $tmpInstaller -Force -ErrorAction SilentlyContinue

    if ($proc.ExitCode -ne 0) {
        throw "Python 자동 설치 실패 (종료 코드: $($proc.ExitCode)). https://www.python.org/downloads/ 에서 직접 설치해 주세요."
    }

    $found = Find-ValidPython
    if ($null -eq $found) {
        throw "Python 설치는 완료되었으나 실행 경로를 찾지 못했습니다. PC를 재시작하거나 새 창에서 다시 실행해 주세요."
    }
    Add-Log "Python $($found.Version) 설치 완료!" 28
    return $found
}

# ---------------------------------------------------------
# 설치 시작 버튼 이벤트
# ---------------------------------------------------------
$installBtn.Add_Click({
    $installDir = $pathBox.Text.Trim().TrimEnd('\', '/')
    if ([string]::IsNullOrWhiteSpace($installDir)) {
        [System.Windows.Forms.MessageBox]::Show("설치 위치를 입력해 주세요.", "알림", "OK", "Warning") | Out-Null
        return
    }

    $installBtn.Enabled = $false
    $browseBtn.Enabled = $false
    $pathBox.Enabled = $false
    $chkDesktop.Enabled = $false
    $chkStartMenu.Enabled = $false
    $chkUninstall.Enabled = $false
    $closeBtn.Enabled = $false

    try {
        Add-Log "설치를 시작합니다. 대상 경로: $installDir" 5

        # 1단계: Python 확인 및 필요 시 자동 설치
        $pyInfo = $script:DetectedPython
        if ($null -eq $pyInfo) {
            $pyInfo = Find-ValidPython
        }
        if ($null -eq $pyInfo) {
            $pyInfo = Install-PythonAutomatically
            $pyStatusLabel.Text = "✓ Python $($pyInfo.Version) 설치 완료 ($($pyInfo.Path))"
            $pyStatusLabel.ForeColor = [System.Drawing.Color]::FromArgb(22, 163, 74)
        } else {
            Add-Log "기존 Python $($pyInfo.Version) 사용: $($pyInfo.Path)" 25
        }

        # 2단계: 설치 폴더 생성 및 프로그램 파일 복사
        Add-Log "프로그램 파일을 설치 위치로 복사하는 중..." 35
        New-Item -ItemType Directory -Path $installDir -Force | Out-Null
        New-Item -ItemType Directory -Path (Join-Path $installDir "app\data") -Force | Out-Null
        New-Item -ItemType Directory -Path (Join-Path $installDir "app\uploads") -Force | Out-Null
        New-Item -ItemType Directory -Path (Join-Path $installDir "영수증") -Force | Out-Null
        New-Item -ItemType Directory -Path (Join-Path $installDir "output") -Force | Out-Null

        # app 내부 코드 복사 (사용자 data/config.json, draft.json, uploads 보존)
        $srcApp = Join-Path $SourceDir "app"
        $dstApp = Join-Path $installDir "app"
        foreach ($fname in @("__init__.py", "excel_gen.py", "ocr.py", "pdf_gen.py", "server.py", "win_ocr.ps1", "xlsx_to_pdf.ps1")) {
            $s = Join-Path $srcApp $fname
            if (Test-Path -LiteralPath $s) {
                Copy-Item -LiteralPath $s -Destination (Join-Path $dstApp $fname) -Force
            }
        }

        $srcStatic = Join-Path $srcApp "static"
        $dstStatic = Join-Path $dstApp "static"
        if (Test-Path -LiteralPath $srcStatic) {
            if (Test-Path -LiteralPath $dstStatic) {
                Remove-Item -LiteralPath $dstStatic -Recurse -Force
            }
            Copy-Item -LiteralPath $srcStatic -Destination $dstStatic -Recurse -Force
        }

        # config.json은 대상에 없을 때만 복사 (기존 설정 보존)
        $srcCfg = Join-Path $srcApp "data\config.json"
        $dstCfg = Join-Path $dstApp "data\config.json"
        if ((Test-Path -LiteralPath $srcCfg) -and -not (Test-Path -LiteralPath $dstCfg)) {
            Copy-Item -LiteralPath $srcCfg -Destination $dstCfg -Force
        }

        # requirements.txt 및 엑셀 템플릿 복사
        Copy-Item -LiteralPath (Join-Path $SourceDir "requirements.txt") -Destination (Join-Path $installDir "requirements.txt") -Force
        Get-ChildItem -LiteralPath $SourceDir -Filter "*.xlsx" -File | ForEach-Object {
            if (-not $_.Name.StartsWith("~$")) {
                $dstXlsx = Join-Path $installDir $_.Name
                if (-not (Test-Path -LiteralPath $dstXlsx)) {
                    Copy-Item -LiteralPath $_.FullName -Destination $dstXlsx -Force
                }
            }
        }
        Add-Log "파일 복사 완료!" 48

        # 3단계: 가상환경(.venv) 생성 및 패키지 설치
        $venvDir = Join-Path $installDir ".venv"
        $venvPy = Join-Path $venvDir "Scripts\python.exe"
        if (-not (Test-Path -LiteralPath $venvPy)) {
            Add-Log "독립 실행 환경(.venv)을 생성하는 중..." 55
            $pVenv = Start-Process -FilePath $pyInfo.Path -ArgumentList "-m venv `"$venvDir`"" -Wait -PassThru -NoNewWindow
            if ($pVenv.ExitCode -ne 0 -or -not (Test-Path -LiteralPath $venvPy)) {
                throw "Python 가상환경(.venv) 생성에 실패했습니다."
            }
        }

        Add-Log "필수 패키지(FastAPI, openpyxl, Pillow 등) 설치 중... (약 30초~1분 소요)" 68
        $reqPath = Join-Path $installDir "requirements.txt"
        $pPip = Start-Process -FilePath $venvPy -ArgumentList "-m pip install --disable-pip-version-check -r `"$reqPath`"" -Wait -PassThru -NoNewWindow
        if ($pPip.ExitCode -ne 0) {
            throw "필수 패키지 설치에 실패했습니다. 인터넷 연결을 확인해 주세요."
        }
        Add-Log "패키지 설치 완료!" 85

        # 4단계: 실행기(run_app.bat) 및 제거기(uninstall.bat) 생성
        $runBatPath = Join-Path $installDir "run_app.bat"
        $runBatContent = @"
@echo off
chcp 65001 >nul
cd /d "%~dp0"
set "PORT=8765"
set "URL=http://127.0.0.1:%PORT%"
echo ==================================================
echo  세곡사랑의교회 유치부 경비지출 자동화 웹 앱
echo  주소: %URL%
echo  종료하려면 이 창을 닫거나 Ctrl+C 를 누르세요.
echo ==================================================
start "" /b cmd /c "timeout /t 2 /nobreak >nul && start %URL%"
"%~dp0.venv\Scripts\python.exe" -m uvicorn app.server:app --host 127.0.0.1 --port %PORT%
if errorlevel 1 (
    echo.
    echo [오류] 서버 실행 중 문제가 발생했습니다.
    pause
)
"@
        [System.IO.File]::WriteAllText($runBatPath, $runBatContent, (New-Object System.Text.UTF8Encoding($false)))

        $desktopPath = [Environment]::GetFolderPath("Desktop")
        $startMenuDir = Join-Path ([Environment]::GetFolderPath("Programs")) $AppName
        $desktopLnk = Join-Path $desktopPath "$AppName.lnk"
        $startMenuLnk = Join-Path $startMenuDir "$AppName.lnk"
        $uninstallLnk = Join-Path $startMenuDir "$AppName 제거.lnk"

        if ($chkUninstall.Checked) {
            $uninstallBatPath = Join-Path $installDir "uninstall.bat"
            $uninstallBatContent = @"
@echo off
chcp 65001 >nul
echo ==================================================
echo  세곡사랑의교회 경비지출 자동화 프로그램 제거
echo ==================================================
echo.
echo 설치 폴더: %~dp0
echo *(주의: 영수증/output 폴더의 파일이 필요하면 먼저 백업해 주세요!)*
echo.
set /p CONFIRM="정말로 프로그램을 제거하시겠습니까? (Y/N): "
if /i not "%CONFIRM%"=="Y" (
    echo 제거가 취소되었습니다.
    pause
    exit /b 0
)
if exist "$desktopLnk" del /f /q "$desktopLnk"
if exist "$startMenuDir" rmdir /s /q "$startMenuDir"
echo 바로가기를 삭제했습니다.
echo 잠시 후 설치 폴더를 정리합니다...
start "" /b cmd /c "timeout /t 2 /nobreak >nul && rmdir /s /q `"%~dp0`""
exit /b 0
"@
            [System.IO.File]::WriteAllText($uninstallBatPath, $uninstallBatContent, (New-Object System.Text.UTF8Encoding($false)))
            Add-Log "제거 스크립트(uninstall.bat) 생성 완료" 90
        }

        # 5단계: 바로가기 생성
        if ($chkDesktop.Checked) {
            New-Shortcut -ShortcutPath $desktopLnk -TargetPath $runBatPath -WorkingDir $installDir -Description "$AppName 실행" -IconLocation "%SystemRoot%\System32\shell32.dll,13"
            Add-Log "바탕화면 바로가기 생성 완료" 94
        }

        if ($chkStartMenu.Checked) {
            New-Shortcut -ShortcutPath $startMenuLnk -TargetPath $runBatPath -WorkingDir $installDir -Description "$AppName 실행" -IconLocation "%SystemRoot%\System32\shell32.dll,13"
            if ($chkUninstall.Checked) {
                $uninstallBatPath = Join-Path $installDir "uninstall.bat"
                New-Shortcut -ShortcutPath $uninstallLnk -TargetPath $uninstallBatPath -WorkingDir $installDir -Description "$AppName 제거" -IconLocation "%SystemRoot%\System32\shell32.dll,31"
            }
            Add-Log "시작 메뉴 바로가기 생성 완료" 98
        }

        Add-Log "모든 설치가 성공적으로 완료되었습니다!" 100

        $ans = [System.Windows.Forms.MessageBox]::Show(
            "설치가 완료되었습니다!`n`n설치 위치: $installDir`n`n지금 바로 프로그램을 실행하시겠습니까?",
            "설치 완료",
            [System.Windows.Forms.MessageBoxButtons]::YesNo,
            [System.Windows.Forms.MessageBoxIcon]::Information
        )
        if ($ans -eq [System.Windows.Forms.DialogResult]::Yes) {
            Start-Process -FilePath $runBatPath -WorkingDirectory $installDir
        }
        $form.Close()
    }
    catch {
        Add-Log "[오류] $($_.Exception.Message)"
        [System.Windows.Forms.MessageBox]::Show(
            "설치 중 오류가 발생했습니다:`n`n$($_.Exception.Message)",
            "설치 오류",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Error
        ) | Out-Null
        $installBtn.Enabled = $true
        $browseBtn.Enabled = $true
        $pathBox.Enabled = $true
        $chkDesktop.Enabled = $true
        $chkStartMenu.Enabled = $true
        $chkUninstall.Enabled = $true
        $closeBtn.Enabled = $true
    }
})

[void]$form.ShowDialog()
