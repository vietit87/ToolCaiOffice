param([switch]$SkipTests, [switch]$SkipSign)
$ErrorActionPreference = 'Stop'
Set-Location $PSScriptRoot

$compiler = Join-Path $env:windir 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
if (!(Test-Path -LiteralPath $compiler)) {
    throw "Không tìm thấy trình biên dịch csc.exe tại: $compiler"
}

$sources = Get-ChildItem -LiteralPath (Join-Path $PSScriptRoot 'src') -Filter '*.cs' | ForEach-Object { $_.FullName }
if ($sources.Count -eq 0) {
    throw 'Không tìm thấy tệp mã nguồn C# trong thư mục src.'
}

$refs = @(
    '/r:System.dll',
    '/r:System.Core.dll',
    '/r:System.Drawing.dll',
    '/r:System.Windows.Forms.dll',
    '/r:System.Net.Http.dll',
    '/r:System.Xml.dll',
    '/r:System.Xml.Linq.dll'
)

$commonArgs = @(
    '/nologo',
    '/platform:x64',
    '/optimize+',
    '/codepage:65001'
) + $refs

# 1. Chạy tự kiểm thử (build bản console tạm thời không cần UAC manifest)
if (-not $SkipTests) {
    $testExe = Join-Path $env:TEMP ("CaiOfficeSelfTest_" + [guid]::NewGuid().ToString('N') + '.exe')
    try {
        & $compiler @commonArgs /target:exe "/out:$testExe" @sources
        if ($LASTEXITCODE -ne 0) { throw "Biên dịch kiểm thử thất bại (mã $LASTEXITCODE)." }

        & $testExe --self-test
        if ($LASTEXITCODE -ne 0) { throw "Kiểm thử tự động thất bại (mã $LASTEXITCODE)." }
    }
    finally {
        if (Test-Path -LiteralPath $testExe) { Remove-Item -LiteralPath $testExe -Force -ErrorAction SilentlyContinue }
    }
}

# 2. Biên dịch file EXE chính thức với icon và manifest yêu cầu quyền Admin
$outName = 'ToolCaiOffice_v2.0.exe'
$target = Join-Path $PSScriptRoot $outName
$stage = Join-Path $PSScriptRoot ("build-" + [guid]::NewGuid().ToString('N') + '.exe')

try {
    & $compiler @commonArgs /target:winexe "/win32icon:$(Join-Path $PSScriptRoot 'o.ico')" "/win32manifest:$(Join-Path $PSScriptRoot 'app.manifest')" "/out:$stage" @sources
    if ($LASTEXITCODE -ne 0) { throw "Biên dịch thất bại (mã $LASTEXITCODE)." }

    # 3. Ký số (nếu có chứng chỉ CN=Le Quoc Viet và SignTool)
    $signStatus = 'CHƯA KÝ'
    if (-not $SkipSign) {
        $signTool = Get-ChildItem "${env:ProgramFiles(x86)}\Windows Kits\10\bin\*\x64\signtool.exe" -ErrorAction SilentlyContinue |
            Sort-Object FullName -Descending | Select-Object -First 1
        $now = Get-Date
        $cert = Get-ChildItem Cert:\CurrentUser\My -ErrorAction SilentlyContinue | Where-Object {
            $_.Subject -match '(?:^|,\s*)CN=Le Quoc Viet(?:,|$)' -and $_.HasPrivateKey -and $_.NotBefore -le $now -and $_.NotAfter -gt $now -and
            ($_.EnhancedKeyUsageList.ObjectId.Value -contains '1.3.6.1.5.5.7.3.3')
        } | Sort-Object NotAfter -Descending | Select-Object -First 1

        if ($cert -and $signTool) {
            $signed = $false
            foreach ($server in 'http://timestamp.digicert.com', 'http://timestamp.sectigo.com', '') {
                $argsSign = @('sign', '/sha1', $cert.Thumbprint, '/s', 'My', '/fd', 'SHA256', '/d', '"ToolCaiOffice v2.0"')
                if ($server) { $argsSign += @('/tr', $server, '/td', 'SHA256') }
                $proc = Start-Process $signTool.FullName -ArgumentList ($argsSign + @($stage)) -WindowStyle Hidden -PassThru
                if (!$proc.WaitForExit(30000)) { $proc.Kill(); continue }
                if ($proc.ExitCode -eq 0) { $signed = $true; break }
            }
            if ($signed) {
                $sig = Get-AuthenticodeSignature $stage
                $signStatus = "Đã ký ($($cert.Thumbprint), trạng thái: $($sig.Status))"
            } else {
                $signStatus = 'Ký số thất bại'
            }
        } else {
            $signStatus = 'CHƯA KÝ (không tìm thấy chứng chỉ CN=Le Quoc Viet hoặc SignTool)'
        }
    }

    if (Test-Path -LiteralPath $target) {
        Remove-Item -LiteralPath $target -Force
    }
    Move-Item -LiteralPath $stage -Destination $target -Force

    $hash = (Get-FileHash -LiteralPath $target -Algorithm SHA256).Hash
    Write-Host "Build thành công: $target"
    Write-Host "Kích thước     : $((Get-Item -LiteralPath $target).Length) bytes"
    Write-Host "Ký số          : $signStatus"
    Write-Host "SHA-256        : $hash"
}
finally {
    if (Test-Path -LiteralPath $stage) { Remove-Item -LiteralPath $stage -Force -ErrorAction SilentlyContinue }
}
