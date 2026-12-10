#requires -Version 5.1
param(
    [Parameter(Mandatory)][string]$Target,
    [string]$RepositoryUrl
)
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
$encoding = New-Object System.Text.UTF8Encoding($false)
$source = Split-Path -Parent $PSScriptRoot
$root = (Resolve-Path -LiteralPath $Target).ProviderPath
if ($RepositoryUrl -and $RepositoryUrl -cnotmatch '^https://github\.com/[A-Za-z0-9-]+/[A-Za-z0-9_.-]+/?$') {
    throw '공개 GitHub 저장소 주소를 입력해 주세요.'
}

[void][IO.Directory]::CreateDirectory((Join-Path $root '다운로드'))
$files = @(
    '.gitignore', '.gitattributes', 'AGENTS.md', 'README.md', 'CHANGELOG.md', '도구/변경안내.ps1', '도구/개인설정안내.md', '도구/기본메일양식.md', 'VERSION',
    '.agents/skills/mix/SKILL.md', '.agents/skills/hwp-docs/SKILL.md',
    '.agents/skills/ppt/SKILL.md', '.agents/skills/ppt/assets/master.pptx', '.agents/skills/ppt/assets/cover.xml',
    '.agents/skills/ppt/scripts/workbook.py', '.agents/skills/ppt/scripts/proposal.py',
    '.agents/skills/ppt/scripts/export.ps1',
    '.agents/skills/kpf-ppt/SKILL.md',
    '.agents/skills/kpf-ppt/theme.json',
    '.agents/skills/kpf-ppt/DESIGN-SYSTEM.md',
    '.agents/skills/kpf-ppt/GATES.md',
    '.agents/skills/kpf-ppt/package.json',
    '.agents/skills/kpf-ppt/package-lock.json',
    '.agents/skills/kpf-ppt/assets/Background_kpf.jpg',
    '.agents/skills/kpf-ppt/templates/kpf-ppt-template.js',
    '.agents/skills/kpf-ppt/templates/chat-slide-template.js',
    '.agents/skills/kpf-ppt/scripts/build_ppt.py',
    '.agents/skills/kpf-ppt/scripts/kpf_lint.py',
    '.agents/skills/kpf-ppt/scripts/ppt_lint.py',
    '.agents/skills/kpf-ppt/scripts/fix-slidenum.py',
    '도구/설치.ps1', '도구/최신판.ps1', '도구/사용자설치.ps1', '도구/corp-ca.pem',
    '도구/package.json', '도구/package-lock.json', '도구/표본.hwpx', '도구/표본.pdf'
)
foreach ($relative in $files) {
    $from = Join-Path $source $relative
    $to = Join-Path $root $relative
    if (!(Test-Path -LiteralPath $from -PathType Leaf)) { throw "설치 파일 누락 $relative" }
    if ((Test-Path -LiteralPath $to) -and
        (Get-FileHash -LiteralPath $from).Hash -ne (Get-FileHash -LiteralPath $to).Hash) {
        throw "이미 다른 파일이 있습니다. 기존 파일을 확인해 주세요. $relative"
    }
}

$config = Join-Path $root '.codex/config.toml'
$marker = '(?ms)^# kpf-mix-workspace kordoc begin\r?\n.*?^# kpf-mix-workspace kordoc end(?:\r?\n|$)'
$previous = ''
if (Test-Path -LiteralPath $config) { $previous = [IO.File]::ReadAllText($config) }
$otherConfig = [regex]::Replace($previous, $marker, '')
if ($otherConfig -match '(?m)^\s*\[+\s*mcp_servers\s*\.\s*["'']?kordoc["'']?\s*[.\]]') {
    throw '이미 별도 kordoc MCP 설정이 있습니다. 기존 설정을 확인해 주세요.'
}

foreach ($relative in $files) {
    $to = Join-Path $root $relative
    if (Test-Path -LiteralPath $to) { continue }
    New-Item -ItemType Directory -Path (Split-Path -Parent $to) -Force | Out-Null
    Copy-Item -LiteralPath (Join-Path $source $relative) -Destination $to
}
$toolsDir = Join-Path $root '도구'
$runtime = Join-Path $toolsDir '.runtime'
$nodeRoot = Join-Path $toolsDir 'node'
New-Item -ItemType Directory -Path $runtime,$nodeRoot -Force | Out-Null
& (Join-Path $toolsDir '변경안내.ps1') -Target $root -Prepare -Previous ([version][IO.File]::ReadAllText((Join-Path $root 'VERSION')).Trim())
$architecture = $env:PROCESSOR_ARCHITECTURE
if ($env:PROCESSOR_ARCHITEW6432) { $architecture = $env:PROCESSOR_ARCHITEW6432 }
$nodeHashes = @{
    AMD64 = @{ Name = 'x64'; Hash = '0ae68406b42d7725661da979b1403ec9926da205c6770827f33aac9d8f26e821' }
    ARM64 = @{ Name = 'arm64'; Hash = 'f274669adb93b1fd0fbf8f21fd078609e9dcc84333d4f2718d2dde3f9a161a01' }
}
$platform = $nodeHashes[$architecture]
if (!$platform) { throw "지원하는 Windows CPU는 x64와 ARM64입니다. 현재 $architecture" }
$nodeVersion = 'v24.18.0'
$bundle = "node-$nodeVersion-win-$($platform.Name)"
$portable = Join-Path $nodeRoot $bundle
$node = Join-Path $portable 'node.exe'
$npm = Join-Path $portable 'node_modules/npm/bin/npm-cli.js'
$verified = Join-Path $runtime "$bundle.sha256"
$deps = Join-Path $runtime 'kordoc'
$certificate = Join-Path $toolsDir 'corp-ca.pem'

if (!(Test-Path -LiteralPath $verified) -or [IO.File]::ReadAllText($verified) -ne $platform.Hash -or
    !(Test-Path -LiteralPath $node) -or !(Test-Path -LiteralPath $npm)) {
    $zip = Join-Path $runtime "$bundle.zip"
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
    try {
        Invoke-WebRequest -UseBasicParsing -Uri "https://nodejs.org/dist/$nodeVersion/$bundle.zip" -OutFile $zip
        if ((Get-FileHash -LiteralPath $zip -Algorithm SHA256).Hash -ne $platform.Hash) {
            throw 'Node.js ZIP의 SHA256이 공식 배포값과 다릅니다.'
        }
        Expand-Archive -LiteralPath $zip -DestinationPath $nodeRoot -Force
        [IO.File]::WriteAllText($verified, $platform.Hash, $encoding)
    } finally {
        if (Test-Path -LiteralPath $zip) { Remove-Item -LiteralPath $zip }
    }
}

New-Item -ItemType Directory -Path $deps -Force | Out-Null
foreach ($name in 'package.json','package-lock.json') {
    Copy-Item -LiteralPath (Join-Path $toolsDir $name) -Destination (Join-Path $deps $name) -Force
}
$originalPath = $env:Path
$originalCerts = $env:NODE_EXTRA_CA_CERTS
$cli = Join-Path $deps 'node_modules/kordoc/dist/cli.js'
$mcp = Join-Path $deps 'node_modules/kordoc/dist/mcp.js'
$lockHash = (Get-FileHash -LiteralPath (Join-Path $deps 'package-lock.json')).Hash
$installedLock = Join-Path $runtime 'kordoc-lock.sha256'
$dependencyVersion = "$bundle/$lockHash"
try {
    $env:Path = "$portable;$originalPath"
    $env:NODE_EXTRA_CA_CERTS = $certificate
    if (!(Test-Path -LiteralPath $installedLock) -or [IO.File]::ReadAllText($installedLock) -ne $dependencyVersion -or
        !(Test-Path -LiteralPath $cli) -or !(Test-Path -LiteralPath $mcp)) {
        if (Test-Path -LiteralPath $installedLock) { Remove-Item -LiteralPath $installedLock }
        & $node $npm ci --prefix $deps --cache (Join-Path $runtime 'npm-cache') --registry https://registry.npmjs.org/ --no-audit --no-fund
        if ($LASTEXITCODE -ne 0) { throw 'kordoc 설치에 실패했습니다.' }
    }
    if (!(Test-Path -LiteralPath $mcp)) { throw 'kordoc MCP 실행 파일을 찾지 못했습니다.' }
    foreach ($sample in @{ File = '표본.hwpx'; Marker = 'KPF_DOC_SMOKE' }, @{ File = '표본.pdf'; Marker = 'KPF_PDF_SMOKE' }) {
        $output = & $node $cli --silent (Join-Path $toolsDir $sample.File)
        if ($LASTEXITCODE -ne 0 -or ($output -join "`n").Replace('\_', '_') -notmatch $sample.Marker) {
            throw "kordoc 표본 읽기 실패 $($sample.File)"
        }
        Write-Output "kordoc 표본 읽기 통과 $($sample.File)"
    }
    [IO.File]::WriteAllText($installedLock, $dependencyVersion, $encoding)
} finally {
    $env:Path = $originalPath
    $env:NODE_EXTRA_CA_CERTS = $originalCerts
}

function ConvertTo-TomlPath([string]$Path) {
    ConvertTo-Json -InputObject ($Path.Replace('\', '/')) -Compress
}

$block = @"
# kpf-mix-workspace kordoc begin
[mcp_servers.kordoc]
command = $(ConvertTo-TomlPath $node)
args = [$(ConvertTo-TomlPath $mcp)]
cwd = $(ConvertTo-TomlPath $root)
startup_timeout_sec = 30

[mcp_servers.kordoc.env]
NODE_EXTRA_CA_CERTS = $(ConvertTo-TomlPath $certificate)
# kpf-mix-workspace kordoc end
"@
New-Item -ItemType Directory -Path (Split-Path -Parent $config) -Force | Out-Null
$newConfig = $block + "`r`n"
if ($otherConfig.Trim()) { $newConfig = $otherConfig.TrimEnd() + "`r`n`r`n" + $newConfig }
[IO.File]::WriteAllText($config, $newConfig, $encoding)
if ($RepositoryUrl) {
    [IO.File]::WriteAllText((Join-Path $runtime 'repository.txt'), $RepositoryUrl, $encoding)
}

& (Join-Path $toolsDir '사용자설치.ps1') -Runtime $runtime -Architecture $architecture -Certificate $certificate
Write-Output 'Codex에서 이 폴더로 새 채팅을 열고 kordoc을 확인하세요.'
Write-Output '기록장 연결은 새 채팅에서 광고 상품을 조회해 확인합니다. 미연결 상태면 설정에서 미디어믹스 기록장 앱을 연결하세요.'
