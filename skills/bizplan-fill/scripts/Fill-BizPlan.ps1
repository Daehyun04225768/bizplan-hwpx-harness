#requires -Version 7
# 내용.md(키: 값)를 누름틀 HWPX 템플릿의 복사본에 채운다. 템플릿과 내용 파일은 수정하지 않는다.
[CmdletBinding()]
param(
    [string]$Template = '양식_누름틀.hwpx',
    [string]$Content = '내용*.md',
    [string]$MappingSource = '누름틀_목록.md',
    [string]$Guidance = '사업계획서_점선박스_작성안내.md'
)
$ErrorActionPreference = 'Stop'
$PSStyle.OutputRendering = 'PlainText'
[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)
Add-Type -AssemblyName System.IO.Compression.FileSystem
$skills = Split-Path (Split-Path $PSScriptRoot -Parent) -Parent
$writer = Join-Path $skills 'hwpx-business-plan-writer\scripts'
$fields = Join-Path $skills 'hwpx-clickhere-fields\scripts'
foreach ($f in $Template, $MappingSource, $Guidance) {
    if (!(Test-Path -LiteralPath $f)) { throw "파일이 없습니다: $f" }
}
$contentFiles = @(Get-ChildItem -Path $Content -File | Where-Object Name -notlike '내용_양식*' | Sort-Object Name)
if (!$contentFiles.Count) { throw "내용 파일이 없습니다: $Content" }
$templateHash = (Get-FileHash -LiteralPath $Template).Hash
# 방금 만든 파일을 백신·동기화 프로그램이 잠깐 잡고 있으면 '닫은 뒤 실행' 오류가 난다. 잠시 뒤 다시 시도
function Invoke-Step([scriptblock]$Step) {
    for ($try = 1; ; $try++) {
        try { return & $Step }
        catch { if ($try -ge 8 -or "$_" -notmatch '닫은 뒤|다른 프로세스|being used') { throw }; Start-Sleep -Milliseconds (400 * $try) }
    }
}

# 1) 내용 읽기: "키: 값" 줄만 사용. 목록 기호·굵게·백틱·값 앞의 ◦ - • 제거
$values = [ordered]@{}
foreach ($line in $contentFiles | ForEach-Object { Get-Content -LiteralPath $_.FullName -Encoding UTF8 }) {
    $clean = ($line -replace '^\s*([-*•]\s+)?', '') -replace '\*\*|`', ''
    if ($clean -notmatch '^\s*([\p{L}\p{N}_]+)\s*[:：]\s*(.*)$') { continue }
    $key = $Matches[1]
    $value = ($Matches[2] -replace '^\s*[◦•\-]\s*', '').Trim()
    if ($value) { $values[$key] = $value }
}
if (!$values.Count) { throw "$Content 에서 '키: 값' 줄을 찾지 못했습니다." }

# 2) 새 결과 폴더에 작업 복사본 생성
$out = Join-Path (Get-Location) ('결과_' + (Get-Date -Format 'yyyyMMdd_HHmmss_fff'))
[void](New-Item -ItemType Directory -Path $out)
$work = Join-Path $out '작업.hwpx'
$map = Join-Path $out '작업_누름틀_목록.md'
Copy-Item -LiteralPath $Template -Destination $work
Copy-Item -LiteralPath $MappingSource -Destination $map
(Get-Item -LiteralPath $work).IsReadOnly = $false

# 3) 표 행 확장 (내용의 번호가 기본 행 수보다 클 때만)
$tables = @(
    @{ Name = '일반현황'; Base = 4; Keys = '직위|담당업무|보유역량|상태' }
    @{ Name = '협약기간일정'; Base = 5; Keys = '추진내용|추진기간|세부내용' }
    @{ Name = '1단계사업비'; Base = 5; Keys = '1단계비목|1단계근거|1단계금액' }
    @{ Name = '2단계사업비'; Base = 5; Keys = '2단계비목|2단계근거|2단계금액' }
    @{ Name = '전체사업일정'; Base = 5; Keys = '전체추진내용|전체추진기간|전체세부내용' }
    @{ Name = '팀구성'; Base = 3; Keys = '팀직위|팀업무|팀역량|팀상태' }
    @{ Name = '협력기관'; Base = 3; Keys = '파트너명|파트너역량|협업방안|협력시기' }
)
foreach ($t in $tables) {
    $max = 0
    foreach ($k in $values.Keys) { if ($k -match "^(?:$($t.Keys))(\d+)$") { $max = [Math]::Max($max, [int]$Matches[1]) } }
    if ($max -gt 30) { throw "$($t.Name) 행 번호가 너무 큽니다: $max" }
    # 사업비 표는 합계가 필요하므로 행을 늘릴 때 금액 값은 채우기 단계에서 다시 계산한다
    if ($max -gt $t.Base) {
        Invoke-Step { & (Join-Path $writer 'Expand-HwpxTableFields.ps1') -DocumentPath $work -MappingPath $map -TableName $t.Name -RowCount $max } | Out-Null
    }
}

# 4) 본문 소제목·내용 확장
$sections = @(
    @{ P = '문제인식'; S = '1. 문제 인식(Problem)_창업 아이템의 필요성'; E = '2. 실현 가능성(Solution)_창업 아이템의 개발 계획' }
    @{ P = '실현가능성'; S = '2. 실현 가능성(Solution)_창업 아이템의 개발 계획'; E = '< 사업추진 일정(협약기간 내) >' }
    @{ P = '성장전략'; S = '3. 성장전략(Scale-up)_사업화 추진 전략'; E = '< 사업추진 일정(전체 사업단계) >' }
    @{ P = '팀구성'; S = '4. 팀 구성(Team)_대표자 및 팀원 구성 계획'; E = '< 팀 구성(안) >' }
)
foreach ($s in $sections) {
    $have = @{}; $want = @{}; $titles = @{}
    foreach ($line in Get-Content -LiteralPath $map -Encoding UTF8) {
        if ($line -match "^$($s.P)소제목(\d+):") { $titles[[int]$Matches[1]] = $true }
        if ($line -match "^$($s.P)내용(\d+)_(\d+):") { $g = [int]$Matches[1]; $have[$g] = [Math]::Max([int]$have[$g], [int]$Matches[2]) }
    }
    foreach ($k in $values.Keys) {
        if ($k -match "^$($s.P)내용(\d+)_(\d+)$") { $g = [int]$Matches[1]; $want[$g] = [Math]::Max([int]$want[$g], [int]$Matches[2]) }
        elseif ($k -match "^$($s.P)소제목(\d+)$") { $g = [int]$Matches[1]; if (!$titles[$g]) { $want[$g] = [Math]::Max([int]$want[$g], 1) } }
    }
    $groups = (@($have.Keys) + @($want.Keys) | Measure-Object -Maximum).Maximum
    $grow = $false
    $counts = @(for ($g = 1; $g -le $groups; $g++) {
        if ([int]$want[$g] -gt [int]$have[$g]) { $grow = $true }
        [Math]::Max(1, [Math]::Max([int]$have[$g], [int]$want[$g]))
    })
    if (($counts | Measure-Object -Maximum).Maximum -gt 10 -or $groups -gt 10) { throw "$($s.P) 소제목/내용 번호가 너무 큽니다." }
    if ($grow) {
        Invoke-Step { & (Join-Path $fields 'Set-HwpxBodyFields.ps1') -DocumentPath $work -MappingPath $map -StartHeading $s.S -EndHeading $s.E -KeyPrefix $s.P -ContentCounts $counts } | Out-Null
    }
}

# 5) 키 정리, 사업비 합계 계산
$mapKeys = @(Get-Content -LiteralPath $map -Encoding UTF8 | Where-Object { $_ -match ':' } | ForEach-Object { ($_ -split ':', 2)[0] })
$ignored = @($values.Keys | Where-Object { $_ -notin $mapKeys })
foreach ($k in $ignored) { $values.Remove($k) }
foreach ($stage in 1, 2) {
    $sum = [long]0; $n = 0
    foreach ($k in @($values.Keys)) {
        if ($k -notmatch "^${stage}단계금액\d+$") { continue }
        $digits = $values[$k] -replace '[,\s원]', ''
        if ($digits -notmatch '^\d+$') { throw "금액은 숫자로 쓰세요: $k = $($values[$k])" }
        $values[$k] = '{0:N0}' -f [long]$digits
        $sum += [long]$digits; $n++
    }
    if ($n) { $values["${stage}단계합계"] = '{0:N0}' -f $sum }
}
# 검사: 구성 상태, 산출 근거(수량×단가)와 금액의 일치. 값은 바꾸지 않고 알려 주기만 한다
$warnings = @()
foreach ($k in @($values.Keys)) {
    if ($k -match '^(?:팀)?상태\d+$' -and $values[$k] -notmatch "^(완료|예정(\s*\(.+\))?)$") { $warnings += "$k 는 완료 또는 예정: $($values[$k])" }
    if ($k -match '^([12])단계근거(\d+)$') {
        $amountKey = "$($Matches[1])단계금액$($Matches[2])"
        $m = [regex]::Match($values[$k], '([\d,]+)\s*[^\d×xX*]{0,4}[×xX*]\s*([\d,]+)\s*원')
        if (!$m.Success) { $warnings += "$k 에 수량×단가원 이 없음: $($values[$k])"; continue }
        $product = [long]($m.Groups[1].Value -replace ',') * [long]($m.Groups[2].Value -replace ',')
        $amount = [long]($values[$amountKey] -replace '\D')
        if ($product -ne $amount) { $warnings += "$k 계산값 $('{0:N0}' -f $product) ≠ $amountKey $('{0:N0}' -f $amount)" }
    }
}
foreach ($stage in 1, 2) {
    $total = $values["${stage}단계합계"]
    if ($total -and $total -ne '20,000,000') { $warnings += "${stage}단계합계가 20,000,000원이 아님: $total" }
}
$json = Join-Path $out '입력값.json'
$values | ConvertTo-Json | Set-Content -LiteralPath $json -Encoding utf8

# 6) 채우기 → 안내 상자 제거(있을 때만) → 마무리
$filled = Join-Path $out '입력완료.hwpx'
$fill = Invoke-Step { & (Join-Path $writer 'Set-HwpxFieldValues.ps1') -DocumentPath $work -MappingPath $map -ValuesPath $json -OutputPath $filled -AllowPartial }

$zip = [IO.Compression.ZipFile]::OpenRead($filled)
try {
    $reader = [IO.StreamReader]::new($zip.GetEntry('Contents/section0.xml').Open())
    try { $xml = $reader.ReadToEnd() } finally { $reader.Dispose() }
} finally { $zip.Dispose() }
$boxIds = [regex]::Matches((Get-Content -LiteralPath $Guidance -Raw -Encoding UTF8), '<!-- HWPX table ID: (\d+) -->') | ForEach-Object { $_.Groups[1].Value }
$present = @($boxIds | Where-Object { $xml -match "<hp:tbl id=`"$_`"" })
$source = $filled
if ($present.Count) {
    $source = Join-Path $out '안내박스제거.hwpx'
    Invoke-Step { & (Join-Path $writer 'Remove-HwpxGuidanceBoxes.ps1') -DocumentPath $filled -GuidancePath $Guidance -OutputPath $source } | Out-Null
}
$final = Join-Path $out '최종사업계획서.hwpx'
Invoke-Step { & (Join-Path $writer 'Finalize-HwpxPlan.ps1') -DocumentPath $source -GuidancePath $Guidance -OutputPath $final -CompactCaptionSpacing } | Out-Null

if ((Get-FileHash -LiteralPath $Template).Hash -ne $templateHash) { throw '템플릿이 변경되었습니다.' }
$missing = @($mapKeys | Where-Object { $_ -notin $values.Keys })
"완료: $final"
"누름틀 $($fill.FieldCount)개 중 $($fill.FilledCount)개 입력"
"빈 칸 $($missing.Count)개: $($missing -join ', ')"
"무시한 키 $($ignored.Count)개: $($ignored -join ', ')"
"템플릿 원본 변경 없음: $Template"
"확인 필요 $($warnings.Count)건"
$warnings
