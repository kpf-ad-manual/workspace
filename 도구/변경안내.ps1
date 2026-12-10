#requires -Version 5.1
param([string]$Target = (Split-Path -Parent $PSScriptRoot), [version]$Previous, [version]$Announced, [switch]$Prepare)
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path -LiteralPath $Target).ProviderPath
$current = [version][IO.File]::ReadAllText((Join-Path $root 'VERSION')).Trim()
$personal = Join-Path $root '내정보'
New-Item -ItemType Directory -Path $personal -Force | Out-Null
$guide = Join-Path $personal '안내.md'
if (!(Test-Path -LiteralPath $guide)) {
    [IO.File]::Copy((Join-Path $PSScriptRoot '개인설정안내.md'), $guide, $false)
}
$marker = Join-Path $personal '.알린버전'
$baseline = Join-Path $root '도구/.runtime/안내시작판'
if ($Previous -and !(Test-Path -LiteralPath $baseline)) {
    New-Item -ItemType Directory -Path (Split-Path -Parent $baseline) -Force | Out-Null
    [IO.File]::WriteAllText($baseline, $Previous.ToString())
}
# Prepare may run from a newer release before its files have been installed.
$defaultForm = Join-Path $root '도구/기본메일양식.md'
$form = Join-Path $personal '메일양식.md'
$formMarker = Join-Path $personal '.알린메일양식'
$formChanged = $false
if (Test-Path -LiteralPath $defaultForm -PathType Leaf) {
    $hash = (Get-FileHash -LiteralPath $defaultForm -Algorithm SHA256).Hash
    if (!(Test-Path -LiteralPath $form)) {
        [IO.File]::Copy($defaultForm, $form, $false)
    }
    if (Test-Path -LiteralPath $formMarker) {
        $formChanged = [IO.File]::ReadAllText($formMarker).Trim() -ne $hash
    } else {
        [IO.File]::WriteAllText($formMarker, $hash)
    }
}
if ($Prepare) { return }
if ($Announced) {
    if ($Announced -ne $current) { throw '안내한 버전과 설치된 버전이 다릅니다.' }
    [IO.File]::WriteAllText($marker, $Announced.ToString())
    if ($formChanged) { [IO.File]::WriteAllText($formMarker, $hash) }
    return
}
$last = [version]'0.0'
foreach ($path in $marker,$baseline) {
    if (Test-Path -LiteralPath $path) {
        $last = [version][IO.File]::ReadAllText($path).Trim()
        break
    }
}
if ($formChanged) { Write-Output "설치판 $current 새 기본 메일 양식이 있습니다. 내 양식은 유지했습니다. 원하면 기본 양식으로 되돌려 달라고 말씀하세요." }
if ($last -ge $current) { return }
$log = [IO.File]::ReadAllText((Join-Path $root 'CHANGELOG.md'))
$entries = [regex]::Matches($log, '(?ms)^## (\d+\.\d+\.\d+\.\d+)[ \t]*\r?\n.*?(?=^## |\z)')
$pending = @($entries | Where-Object { [version]$_.Groups[1].Value -gt $last -and [version]$_.Groups[1].Value -le $current })
if (!($pending | Where-Object { [version]$_.Groups[1].Value -eq $current })) {
    Write-Warning "설치판 $current 변경 기록이 없어 업데이트 안내를 건너뜁니다."
    return
}
foreach ($entry in $pending) { Write-Output $entry.Value.Trim() }
