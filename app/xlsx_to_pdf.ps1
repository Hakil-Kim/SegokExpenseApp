param(
    [Parameter(Mandatory = $true)]
    [string]$XlsxPath,
    [Parameter(Mandatory = $true)]
    [string]$PdfPath
)

$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

# Microsoft 공식 COM IMessageFilter 등록 (RPC_E_CALL_REJECTED 자동 대기/재시도)
$comFilterCode = @"
using System;
using System.Runtime.InteropServices;

public class OleMessageFilter : IOleMessageFilter
{
    public static void Register()
    {
        IOleMessageFilter newFilter = new OleMessageFilter();
        IOleMessageFilter oldFilter = null;
        CoRegisterMessageFilter(newFilter, out oldFilter);
    }

    public static void Revoke()
    {
        IOleMessageFilter oldFilter = null;
        CoRegisterMessageFilter(null, out oldFilter);
    }

    int IOleMessageFilter.HandleInComingCall(int dwCallType, IntPtr hTaskCaller, int dwTickCount, IntPtr lpInterfaceInfo)
    {
        return 0; // SERVERCALL_ISHANDLED
    }

    int IOleMessageFilter.RetryRejectedCall(IntPtr hTaskCallee, int dwTickCount, int dwRejectType)
    {
        if (dwRejectType == 2) // SERVERCALL_RETRYLATER
        {
            return 250; // 250ms 후 자동 재시도
        }
        return -1;
    }

    int IOleMessageFilter.MessagePending(IntPtr hTaskCallee, int dwTickCount, int dwPendingType)
    {
        return 2; // PENDINGMSG_WAITDEFPROCESS
    }

    [DllImport("Ole32.dll")]
    private static extern int CoRegisterMessageFilter(IOleMessageFilter newFilter, out IOleMessageFilter oldFilter);
}

[ComImport(), Guid("00000016-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
public interface IOleMessageFilter
{
    [PreserveSig]
    int HandleInComingCall(int dwCallType, IntPtr hTaskCaller, int dwTickCount, IntPtr lpInterfaceInfo);

    [PreserveSig]
    int RetryRejectedCall(IntPtr hTaskCallee, int dwTickCount, int dwRejectType);

    [PreserveSig]
    int MessagePending(IntPtr hTaskCallee, int dwTickCount, int dwPendingType);
}
"@

if (-not ("OleMessageFilter" -as [type])) {
    Add-Type -TypeDefinition $comFilterCode -Language CSharp
}

function Invoke-WithComRetry {
    param(
        [scriptblock]$Action,
        [int]$MaxRetries = 12,
        [int]$DelayMs = 400
    )
    for ($attempt = 1; $attempt -le $MaxRetries; $attempt++) {
        try {
            return (& $Action)
        }
        catch {
            $msg = $_.Exception.Message
            $hresult = if ($_.Exception.InnerException) { $_.Exception.InnerException.HResult } else { $_.Exception.HResult }
            $isBusy = (
                $msg -match "RPC_E_CALL_REJECTED|0x80010001|RPC_E_SERVERCALL_RETRYLATER|0x8001010A|Call was rejected by callee" -or
                $hresult -eq -2147418111 -or
                $hresult -eq -2147417846
            )
            if ($isBusy -and $attempt -lt $MaxRetries) {
                Start-Sleep -Milliseconds $DelayMs
                continue
            }
            throw
        }
    }
}

$fullXlsx = (Resolve-Path -LiteralPath $XlsxPath).Path
$pdfDir = Split-Path -Parent $PdfPath
if (-not (Test-Path -LiteralPath $pdfDir)) {
    New-Item -ItemType Directory -Path $pdfDir -Force | Out-Null
}
$fullPdf = [System.IO.Path]::GetFullPath($PdfPath)
if (Test-Path -LiteralPath $fullPdf) {
    Remove-Item -LiteralPath $fullPdf -Force -ErrorAction SilentlyContinue
}

$excel = $null
$workbook = $null

try {
    [OleMessageFilter]::Register()

    $excel = New-Object -ComObject Excel.Application
    Start-Sleep -Milliseconds 300

    Invoke-WithComRetry {
        $excel.Visible = $false
        $excel.DisplayAlerts = $false
        try { $excel.AutomationSecurity = 3 } catch {}
    }

    # Open(Filename, UpdateLinks=0, ReadOnly=$true)
    $workbook = Invoke-WithComRetry {
        $excel.Workbooks.Open($fullXlsx, 0, $true)
    }
    Start-Sleep -Milliseconds 200

    # 1차 시도: 숨김 상태에서 명시적 5개 인자로 PDF 내보내기
    $exported = $false
    try {
        Invoke-WithComRetry -MaxRetries 6 -DelayMs 350 -Action {
            # Type=0(xlTypePDF), Filename, Quality=0(xlQualityStandard), IncludeDocProperties=$true, IgnorePrintAreas=$false
            $workbook.ExportAsFixedFormat(0, $fullPdf, 0, $true, $false)
        }
        $exported = $true
    }
    catch {
        # 2차 폴백: 일부 Excel 365 빌드에서 숨김 창 PDF 컨텍스트 제한 우회 (최소화 창으로 전환 후 재시도)
        Invoke-WithComRetry -MaxRetries 6 -DelayMs 350 -Action {
            $excel.Visible = $true
            $excel.WindowState = -4140 # xlMinimized
        }
        Start-Sleep -Milliseconds 300
        Invoke-WithComRetry -MaxRetries 8 -DelayMs 400 -Action {
            $workbook.ExportAsFixedFormat(0, $fullPdf, 0, $true, $false)
        }
        $exported = $true
    }

    if (-not $exported -or -not (Test-Path -LiteralPath $fullPdf)) {
        throw "PDF 파일이 생성되지 않았습니다: $fullPdf"
    }
}
finally {
    if ($null -ne $workbook) {
        try { Invoke-WithComRetry -MaxRetries 5 -DelayMs 200 -Action { $workbook.Close($false) } } catch {}
        try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($workbook) | Out-Null } catch {}
    }
    if ($null -ne $excel) {
        try { Invoke-WithComRetry -MaxRetries 5 -DelayMs 200 -Action { $excel.Quit() } } catch {}
        try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null } catch {}
    }
    try { [OleMessageFilter]::Revoke() } catch {}
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
