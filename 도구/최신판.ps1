#requires -Version 5.1
param([string]$Source, [string]$Target, [version]$PreviousVersion)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
if ($Target) { $root = (Resolve-Path -LiteralPath $Target).ProviderPath }
$runtime = Join-Path $root '도구/.runtime'
$installedVersion = Join-Path $root 'VERSION'
$current = [version][IO.File]::ReadAllText($installedVersion).Trim()
[void][IO.Directory]::CreateDirectory((Join-Path $root '다운로드'))
$pptPaths = @(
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
    '.agents/skills/kpf-ppt/scripts/fix-slidenum.py'
)
$needsPpt = @($pptPaths | Where-Object { !(Test-Path -LiteralPath (Join-Path $root $_) -PathType Leaf) }).Count -gt 0
$noticeFiles = @('CHANGELOG.md', '도구/변경안내.ps1', '도구/개인설정안내.md', '도구/기본메일양식.md')
$needsNotice = @($noticeFiles | Where-Object { !(Test-Path -LiteralPath (Join-Path $root $_) -PathType Leaf) }).Count -gt 0
function Show-Pending {
    if (!$needsNotice) { & (Join-Path $root '도구/변경안내.ps1') -Target $root }
}
$scratch = $null
try {
    if ($Source) {
        $release = (Resolve-Path -LiteralPath $Source).ProviderPath
        $next = [version][IO.File]::ReadAllText((Join-Path $release 'VERSION')).Trim()
    } else {
        $saved = Join-Path $runtime 'repository.txt'
        if (!(Test-Path -LiteralPath $saved)) {
            Write-Output "현재 판 $current. 등록된 배포 주소가 없습니다."
            Show-Pending
            return
        }
        $repo = [IO.File]::ReadAllText($saved).Trim()
        if ($repo -cnotmatch '^https://github\.com/([A-Za-z0-9-]+/[A-Za-z0-9_.-]+)/?$') {
            throw '등록된 공개 GitHub 주소를 확인해 주세요.'
        }
        $slug = $Matches[1] -creplace '\.git$',''
        [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
        $next = [version](Invoke-WebRequest -UseBasicParsing -Uri "https://raw.githubusercontent.com/$slug/main/VERSION").Content.Trim()
        if ($next -lt $current -or ($next -eq $current -and !$needsPpt -and !$needsNotice)) { Write-Output "현재 판 $current."; Show-Pending; return }

        $scratch = Join-Path $runtime ('update-' + [guid]::NewGuid().ToString('N'))
        New-Item -ItemType Directory -Path $scratch | Out-Null
        $archive = Join-Path $scratch 'source.zip'
        $unpacked = Join-Path $scratch 'source'
        Invoke-WebRequest -UseBasicParsing -Uri "https://codeload.github.com/$slug/zip/refs/heads/main" -OutFile $archive
        Expand-Archive -LiteralPath $archive -DestinationPath $unpacked
        $directories = @(Get-ChildItem -LiteralPath $unpacked -Directory)
        if ($directories.Count -ne 1) { throw '배포 ZIP의 맨 위 폴더를 확인해 주세요.' }
        $release = $directories[0].FullName
        if ([version][IO.File]::ReadAllText((Join-Path $release 'VERSION')).Trim() -ne $next) {
            throw '다운로드 도중 배포판이 바뀌었습니다. 최신판 확인을 다시 실행해 주세요.'
        }
    }
    if ($next -lt $current -or ($next -eq $current -and !$needsPpt -and !$needsNotice)) { Write-Output "현재 판 $current."; Show-Pending; return }

    $paths = @('AGENTS.md', '.agents/skills/mix/SKILL.md', '.agents/skills/hwp-docs/SKILL.md') +
        $pptPaths + $noticeFiles + @('README.md', '도구/설치.ps1', '도구/최신판.ps1', 'VERSION')
    foreach ($relative in $paths) {
        if (!(Test-Path -LiteralPath (Join-Path $release $relative) -PathType Leaf)) {
            throw "배포 파일 누락 $relative"
        }
    }
    $baseline = $current
    if ($needsNotice -and $next -eq $current) {
        # An older updater already replaced VERSION but did not install the change log.
        $baseline = if ($PreviousVersion -and $PreviousVersion -lt $current) { $PreviousVersion } else { [version]'0.0' }
    }
    & (Join-Path $release '도구/변경안내.ps1') -Target $root -Prepare -Previous $baseline
    foreach ($relative in $paths) {
        $destination = Join-Path $root $relative
        New-Item -ItemType Directory -Path (Split-Path -Parent $destination) -Force | Out-Null
        Copy-Item -LiteralPath (Join-Path $release $relative) -Destination $destination -Force
    }
    & (Join-Path $root '도구/변경안내.ps1') -Target $root
    Write-Output "$current → $next 규칙과 스킬을 갱신했습니다. 새 채팅에서 변경된 규칙이 적용됩니다."
} finally {
    if ($scratch -and (Test-Path -LiteralPath $scratch)) {
        $resolvedScratch = (Resolve-Path -LiteralPath $scratch).ProviderPath
        $resolvedRuntime = (Resolve-Path -LiteralPath $runtime).ProviderPath
        if ((Split-Path -Parent $resolvedScratch) -eq $resolvedRuntime -and
            (Split-Path -Leaf $resolvedScratch) -match '^update-[a-f0-9]{32}$') {
            [IO.Directory]::Delete($resolvedScratch, $true)
        }
    }
}
