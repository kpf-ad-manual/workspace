#requires -Version 5.1
param(
    [Parameter(Mandatory)][string]$Runtime,
    [Parameter(Mandatory)][ValidateSet('AMD64','ARM64')][string]$Architecture,
    [Parameter(Mandatory)][string]$Certificate
)
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

function Install-WorkspacePython {
    $version = '3.14.10'
    $platform = @{
        AMD64 = @{ Suffix = 'amd64'; Hash = '92480239264744fe0386a1bd8275786fefa126e3129e56a68e22b52c73329965' }
        ARM64 = @{ Suffix = 'arm64'; Hash = '5b9547e4edae2f6fb2fbfec5e26cf91b4ea191e3b07f7727d5a2c5c2cca93ed3' }
    }[$Architecture]

    $python = $null
    foreach ($hive in 'HKCU:', 'HKLM:') {
        $key = Get-Item -LiteralPath "$hive\SOFTWARE\Python\PythonCore\3.14\InstallPath" -ErrorAction SilentlyContinue
        if (!$key) { continue }
        $candidate = $key.GetValue('ExecutablePath')
        if (!$candidate -and $key.GetValue('')) { $candidate = Join-Path ($key.GetValue('')) 'python.exe' }
        if ($candidate -and (Test-Path -LiteralPath $candidate -PathType Leaf)) {
            $reported = & $candidate -I -c 'import sys; print(sys.version_info[:2] == (3, 14))'
            if ($LASTEXITCODE -eq 0 -and $reported -eq 'True') { $python = $candidate; break }
        }
    }
    if (!$python) {
        $file = "python-$version-$($platform.Suffix).exe"
        $installer = Join-Path $Runtime $file
        $location = Join-Path $env:LOCALAPPDATA "Programs/Python/KpfMixPython314-$($platform.Suffix)"
        $installerLog = Join-Path $Runtime 'python-install.log'
        try {
            Invoke-WebRequest -UseBasicParsing -Uri "https://www.python.org/ftp/python/$version/$file" -OutFile $installer
            if ((Get-FileHash -LiteralPath $installer -Algorithm SHA256).Hash -ne $platform.Hash) {
                throw 'Python 설치 파일의 SHA256이 공식 배포값과 다릅니다.'
            }
            $arguments = @(
                '/quiet', '/log', ('"{0}"' -f $installerLog),
                'InstallAllUsers=0', 'Include_launcher=0', 'InstallLauncherAllUsers=0',
                'PrependPath=0', 'AppendPath=0', 'AssociateFiles=0', 'Shortcuts=0',
                'Include_test=0', 'Include_doc=0', 'Include_pip=1',
                ('TargetDir="{0}"' -f $location)
            )
            $process = Start-Process -FilePath $installer -ArgumentList $arguments -WindowStyle Hidden -Wait -PassThru
            if ($process.ExitCode -ne 0) { throw "Python 설치 실패. 종료 코드 $($process.ExitCode)" }
            $python = Join-Path $location 'python.exe'
            if (!(Test-Path -LiteralPath $python -PathType Leaf)) { throw '사용자 Python 실행 파일이 없습니다.' }
        } finally {
            if (Test-Path -LiteralPath $installer) { Remove-Item -LiteralPath $installer }
        }
    }

    $venv = Join-Path $Runtime 'python-env'
    $workspacePython = Join-Path $venv 'Scripts/python.exe'
    $baseHasPip = $false
    try {
        & $python -I -m pip --version 2>$null | Out-Null
        $baseHasPip = $LASTEXITCODE -eq 0
    } catch {
        # A Python distribution without pip can bootstrap it in the workspace venv.
    }
    $hasWorkspacePython = Test-Path -LiteralPath $workspacePython -PathType Leaf
    if (!$hasWorkspacePython -or !$baseHasPip) {
        $venvOptions = @()
        if ($baseHasPip) { $venvOptions += '--without-pip' }
        & $python -I -m venv @venvOptions $venv
        if ($LASTEXITCODE -ne 0) { throw 'Python 작업 폴더 환경을 만들지 못했습니다.' }
    }
    $pipPython = $workspacePython
    $pipOptions = @()
    if ($baseHasPip) {
        $pipPython = $python
        $pipOptions = @('--python', $workspacePython)
    }
    & $pipPython -I -m pip @pipOptions --isolated --disable-pip-version-check install --index-url https://pypi.org/simple --cert $Certificate --cache-dir (Join-Path $Runtime 'pip-cache') --only-binary ':all:' 'python-pptx==1.0.2' 'openpyxl==3.1.5' 'PyMuPDF==1.28.0'
    if ($LASTEXITCODE -ne 0) { throw 'PPT·엑셀 Python 라이브러리 설치에 실패했습니다.' }
    & $workspacePython -I -c 'import pymupdf; from io import BytesIO; from pptx import Presentation; from openpyxl import Workbook, load_workbook; p = Presentation(); p.slides.add_slide(p.slide_layouts[6]); a = BytesIO(); p.save(a); w = Workbook(); w.active.cell(1, 1, 42); b = BytesIO(); w.save(b); assert len(Presentation(a).slides) == 1 and load_workbook(b).active.cell(1, 1).value == 42'
    if ($LASTEXITCODE -ne 0) { throw 'PPT·엑셀 Python 라이브러리 읽기·쓰기 시험에 실패했습니다.' }
    Write-Output 'Python PPTX·XLSX 읽기·쓰기 통과'
}

function Test-RegisteredFont([string]$DisplayName) {
    foreach ($hive in 'HKCU:', 'HKLM:') {
        $key = Get-Item -LiteralPath "$hive\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts" -ErrorAction SilentlyContinue
        if (!$key) { continue }
        $path = $key.GetValue($DisplayName)
        if (!$path -or [IO.Path]::GetExtension($path) -ine '.ttf') { continue }
        if (![IO.Path]::IsPathRooted($path)) { $path = Join-Path $env:WINDIR "Fonts/$path" }
        if (Test-Path -LiteralPath $path -PathType Leaf) { return $true }
    }
    return $false
}

function Install-Pretendard {
    $weights = 'Thin','ExtraLight','Light','Regular','Medium','SemiBold','Bold','ExtraBold','Black'
    $missing = @($weights | Where-Object { !(Test-RegisteredFont "Pretendard $_ (TrueType)") })
    if (!$missing.Count) { Write-Output '프리텐다드 TTF 9종 설치 확인'; return }
    $archive = Join-Path $Runtime 'Pretendard-1.3.9.zip'
    $hash = '04BE351A74D6BF7D60C480A3087E51D185485D35A52023142AF1DF19EB8C428A'
    $zip = $null
    try {
        Invoke-WebRequest -UseBasicParsing -Uri 'https://github.com/orioncactus/pretendard/releases/download/v1.3.9/Pretendard-1.3.9.zip' -OutFile $archive
        if ((Get-FileHash -LiteralPath $archive -Algorithm SHA256).Hash -ne $hash) {
            throw '프리텐다드 ZIP의 SHA256이 검증값과 다릅니다.'
        }
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        if (!('KpfFontRegistration' -as [type])) {
            Add-Type @'
using System;
using System.Runtime.InteropServices;
public static class KpfFontRegistration {
    [DllImport("gdi32.dll", CharSet = CharSet.Unicode)]
    public static extern int AddFontResource(string fileName);
    [DllImport("user32.dll")]
    public static extern IntPtr SendMessageTimeout(IntPtr window, uint message, UIntPtr wParam,
        IntPtr lParam, uint flags, uint timeout, out UIntPtr result);
}
'@
        }
        $zip = [IO.Compression.ZipFile]::OpenRead($archive)
        $fonts = Join-Path $env:LOCALAPPDATA 'Microsoft/Windows/Fonts'
        $registry = 'HKCU:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts'
        New-Item -ItemType Directory -Path $fonts -Force | Out-Null
        if (!(Test-Path -LiteralPath $registry)) { New-Item -Path $registry | Out-Null }
        foreach ($weight in $missing) {
            $file = "Pretendard-$weight.ttf"
            $entry = $zip.GetEntry("public/static/alternative/$file")
            if (!$entry) { throw "배포본에 글꼴이 없습니다. $file" }
            $target = Join-Path $fonts $file
            if (!(Test-Path -LiteralPath $target)) {
                [IO.Compression.ZipFileExtensions]::ExtractToFile($entry, $target)
            }
            if ([KpfFontRegistration]::AddFontResource($target) -eq 0) {
                throw "Windows에서 글꼴을 읽지 못했습니다. $file"
            }
            New-ItemProperty -LiteralPath $registry -Name "Pretendard $weight (TrueType)" -Value $target -PropertyType String -Force | Out-Null
        }
        $result = [UIntPtr]::Zero
        [KpfFontRegistration]::SendMessageTimeout([IntPtr]0xffff, 0x001d, [UIntPtr]::Zero, [IntPtr]::Zero, 2, 1000, [ref]$result) | Out-Null
        Write-Output "프리텐다드 TTF $($missing.Count)종 사용자 계정에 등록"
    } finally {
        if ($zip) { $zip.Dispose() }
        if (Test-Path -LiteralPath $archive) { Remove-Item -LiteralPath $archive }
    }
}

$originalTemp = $env:TEMP
$originalTmp = $env:TMP
$temporary = Join-Path $Runtime 'temp'
New-Item -ItemType Directory -Path $temporary -Force | Out-Null
try {
    $env:TEMP = $temporary
    $env:TMP = $temporary
    Install-WorkspacePython
    Install-Pretendard
} finally {
    $env:TEMP = $originalTemp
    $env:TMP = $originalTmp
}
