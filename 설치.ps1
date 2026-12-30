# 실습 스킬을 설치한다. 기존 스킬은 지우지 않고 백업한다.
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)
$root = Join-Path $HOME '.aerogravity'
$dest = Join-Path $root 'skills'
$backup = Join-Path $root ('skills_backup_' + (Get-Date -Format 'yyyyMMdd_HHmmss'))
[void](New-Item -ItemType Directory -Path $dest -Force)
foreach ($skill in Get-ChildItem -LiteralPath (Join-Path $PSScriptRoot 'skills') -Directory) {
    $target = Join-Path $dest $skill.Name
    if (Test-Path -LiteralPath $target) {
        [void](New-Item -ItemType Directory -Path $backup -Force)
        Copy-Item -LiteralPath $target -Destination $backup -Recurse
    }
    [void](New-Item -ItemType Directory -Path $target -Force)
    Copy-Item -Path (Join-Path $skill.FullName '*') -Destination $target -Recurse -Force
    Get-ChildItem -LiteralPath $target -Recurse -Filter *.ps1 | Unblock-File
    "설치: $($skill.Name)"
}
# 아이템 브레인스토밍 스킬은 원본 저장소에서 git 으로 내려받는다 (GPL-3.0, 패키지에 넣지 않는다)
$name = 'gov-grant-ideation-brainstormer'
$url = "https://github.com/Daehyun04225768/$name.git"
$target = Join-Path $dest $name
if (!(Get-Command git -ErrorAction SilentlyContinue)) {
    "브레인스토밍 스킬 설치 실패: Git이 없습니다. 가이드 1단계에서 Git을 설치하고 Aerogravity를 껐다 켠 뒤 다시 실행하세요."
} else {
    # 스킬 폴더에 바로 clone 하면 감시 중인 프로그램 때문에 'Permission denied'가 나므로 임시 폴더를 거친다
    $temp = Join-Path ([IO.Path]::GetTempPath()) ($name + '-' + (Get-Date -Format 'yyyyMMdd_HHmmss_fff'))
    git clone --depth 1 --quiet $url $temp
    if ($LASTEXITCODE -eq 0 -and (Test-Path -LiteralPath (Join-Path $temp 'SKILL.md'))) {
        if (Test-Path -LiteralPath $target) {
            [void](New-Item -ItemType Directory -Path $backup -Force)
            Copy-Item -LiteralPath $target -Destination $backup -Recurse -Force
        }
        [void](New-Item -ItemType Directory -Path $target -Force)
        Get-ChildItem -LiteralPath $temp -Force | Where-Object Name -ne '.git' | Copy-Item -Destination $target -Recurse -Force
        "설치: $name"
        # Aerogravity는 작업 폴더 밖의 파일을 열지 못하므로, 참조 파일까지 읽도록 작업 폴더에도 복사한다
        $local = Join-Path $PSScriptRoot '브레인스토밍'
        [void](New-Item -ItemType Directory -Path $local -Force)
        Get-ChildItem -LiteralPath $temp -Force | Where-Object Name -ne '.git' | Copy-Item -Destination $local -Recurse -Force
    } else { "브레인스토밍 스킬 설치 실패: 인터넷 연결을 확인하고 다시 실행하세요." }
    if (Test-Path -LiteralPath $temp) { Remove-Item -LiteralPath $temp -Recurse -Force -ErrorAction SilentlyContinue }
}
# 시장 자료 조사 스킬(MIT). 화면에 Chrome을 띄워 검색하고 원문과 출처를 저장한다
$name = 'visible-browse'
$url = "https://github.com/Daehyun04225768/$name.git"
$target = Join-Path $dest $name
$python = $false
if (Get-Command python -ErrorAction SilentlyContinue) {
    $version = (& python --version 2>&1 | Out-String)
    $python = $version -match 'Python 3\.(1\d)'
}
if (!(Get-Command git -ErrorAction SilentlyContinue) -or !$python) {
    "조사 스킬 설치 실패: Git과 Python 3.10 이상이 필요합니다. 가이드 1단계로 설치하고 Aerogravity를 껐다 켠 뒤 다시 실행하세요."
} else {
    $temp = Join-Path ([IO.Path]::GetTempPath()) ($name + '-' + (Get-Date -Format 'yyyyMMdd_HHmmss_fff'))
    git clone --depth 1 --quiet $url $temp
    if ($LASTEXITCODE -eq 0 -and (Test-Path -LiteralPath (Join-Path $temp 'scripts/visible_browse.py'))) {
        if (Test-Path -LiteralPath $target) {
            [void](New-Item -ItemType Directory -Path $backup -Force)
            Copy-Item -LiteralPath $target -Destination $backup -Recurse -Force
        }
        [void](New-Item -ItemType Directory -Path $target -Force)
        $local = Join-Path $PSScriptRoot '웹조사'
        [void](New-Item -ItemType Directory -Path $local -Force)
        foreach ($to in $target, $local) {
            Get-ChildItem -LiteralPath $temp -Force | Where-Object Name -ne '.git' | Copy-Item -Destination $to -Recurse -Force
        }
        python -m pip install --quiet --disable-pip-version-check -r (Join-Path $target 'requirements.txt')
        $pip = $LASTEXITCODE
        python (Join-Path $target 'install.py') | Out-Null
        if ($pip -eq 0 -and $LASTEXITCODE -eq 0) { "설치: $name" } else { "조사 스킬 설치 실패: Python 패키지를 설치하지 못했습니다. 인터넷 연결을 확인하고 다시 실행하세요." }
    } else { "조사 스킬 설치 실패: 인터넷 연결을 확인하고 다시 실행하세요." }
    if (Test-Path -LiteralPath $temp) { Remove-Item -LiteralPath $temp -Recurse -Force -ErrorAction SilentlyContinue }
}
'설치 완료'
