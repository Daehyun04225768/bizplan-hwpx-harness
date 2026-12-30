#requires -Version 7
# 사업계획서 하네스: 한 번 실행할 때마다 (1) 초안을 검사하고 (2) 모델에게 다음 작업 하나를 지시한다.
# 모든 작업이 통과하면 템플릿 복사본에 채운다. 모델은 지시받은 파일만 쓰고, 글자 수 검사는 여기서 한다.
[CmdletBinding()]
param([string]$Item = '아이템.md', [int]$MaxAttempts = 3, [int]$Batch = 3)
$ErrorActionPreference = 'Stop'
$PSStyle.OutputRendering = 'PlainText'
[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)
if (!$PSBoundParameters.ContainsKey('Item')) {
    # 모델이 파일 이름을 바꿔 저장하기도 하므로 가장 최근에 저장한 것을 쓴다
    $latest = Get-Item -LiteralPath '아이템.md', 'items.md', 'item.md' -ErrorAction SilentlyContinue | Sort-Object LastWriteTime | Select-Object -Last 1
    if ($latest) { $Item = $latest.Name }
}
if (!(Test-Path -LiteralPath $Item)) { throw "$Item 파일이 없습니다. 시작 프롬프트대로 먼저 만드세요." }
$info = (Get-Content -LiteralPath $Item -Raw -Encoding UTF8).Trim()
# 양식의 [ ] 안내 글을 그대로 둔 칸이 있으면 받지 않는다 (출처 표시 같은 다른 대괄호는 괜찮다)
$blank = '\[\s*(서비스나 제품|누가 무엇|확인한 사실|주 고객|어떻게 해결|협약기간에 만들|돈을 버는|대표의 경험|역할과 인원|진행 정도|설치·제작 장비|소모 재료|외주 개발할 것|온라인 이용료|홍보물|추가 재료|부착 부품|개선할 것|시험·인증|홍보 행사)[^\]\r\n]*\]'
if ($info.Length -lt 100 -or $info -match "【|】|$blank") { throw "$Item 에 내 아이템 정보를 100자 이상 적으세요. [ ] 나 【 】 안내 글은 괄호까지 지우고 내 내용으로 바꿉니다." }
# '100만원', '1만5천', '1,000개' 같은 표기를 숫자로. 읽을 수 없으면 $null
function ConvertTo-Number([string]$text) {
    $t = $text -replace '[,\s]', ''
    $unit = @{ '' = 1; '십' = 10; '백' = 100; '천' = 1000; '만' = 10000; '십만' = 100000; '백만' = 1000000; '천만' = 10000000; '억' = 100000000 }
    if ($t -notmatch '^(\d+(\.\d+)?(천만|백만|십만|억|만|천|백|십)?)+[\p{L}]{0,3}$') { return $null }
    $sum = [double]0
    foreach ($m in [regex]::Matches($t, '(\d+(?:\.\d+)?)(천만|백만|십만|억|만|천|백|십)?')) { $sum += [double]$m.Groups[1].Value * $unit[$m.Groups[2].Value] }
    return [long]$sum
}
# 학생이 적은 사업비 줄: '품목1_1: 이름' 또는 '품목1_1: 이름 | 수량 | 단위 | 단가'
$fixed = @{}; $problems = @()
foreach ($line in $info -split "`n") {
    if ($line -notmatch '^\s*[-*]?\s*(품목[12]_[1-5])\s*[:：]\s*(.+)$') { continue }
    $key = $Matches[1]; $text = $Matches[2].Trim()
    if ($text -match '\|') {
        $part = @($text -split '\|' | ForEach-Object { $_.Trim() })
        if ($part.Count -ne 4 -or !$part[0] -or !(ConvertTo-Number $part[1]) -or !$part[2] -or !(ConvertTo-Number $part[3])) {
            $problems += "$key : $text"; continue
        }
    }
    $fixed[$key] = $text
}
if ($problems.Count) { throw "$Item 의 사업비 줄을 '이름 | 수량 | 단위 | 단가' 네 칸으로 고치세요. 잘못된 줄 -> $($problems -join ' / ')" }

# 전체 일정 기간은 모델에 맡기면 협약기간을 베끼므로 정해 둔다
$periods = '2027년 상반기', '2027년 하반기', '2028년 상반기', '2028년 하반기', '2029년'
foreach ($i in 1..5) { $fixed["전체추진기간$i"] = $periods[$i - 1] }
# 협약기간 6단계의 기간도 모델에 맡기면 벗어나므로 정해 둔다
$months = '3~4월', '4~5월', '6~7월', '8월', '9~10월', '11월'
foreach ($i in 1..6) { $fixed["추진기간$i"] = "2027년 $($months[$i - 1])" }
# 팀 현황표: 내 정보의 '팀:' 줄에 적은 채용 인원보다 많은 자리는 채우게 하지 않는다
if ($info -match '(?m)^\s*[-*]?\s*팀\s*[:：](.+)$') {
    $hire = 0; $teamLine = $Matches[1]
    foreach ($m in [regex]::Matches(($Matches[1] -replace '대표\s*\d+\s*명', ''), '(\d+)\s*명')) { $hire += [int]$m.Groups[1].Value }
    # 직위만 정하면 업무·역량이 다른 역할의 글이 되므로 세 칸을 함께 정한다
    $duty = @{ '개발' = '제품·서비스 개발과 기능 구현'; '디자인' = '제품·화면 디자인과 홍보물 제작'; '마케팅' = '홍보와 고객 확보'; '영업' = '판로 개척과 고객 상담'; '생산' = '제품 생산과 품질 관리' }
    $present = if ($teamLine -match '지금\s*함께하는\s*팀원\s*[:：]([^/]*)') { $Matches[1] } else { '' }
    $seat = 1
    foreach ($m in [regex]::Matches($teamLine, '([가-힣A-Za-z]+)\s*(\d+)\s*명')) {
        if ($m.Groups[1].Value -eq '대표') { continue }
        $role = $m.Groups[1].Value
        $task = if ($duty[$role]) { $duty[$role] } else { "$role 관련 업무" }
        $skill = if ($present.Contains($m.Value)) { "$role 분야 실무 담당" } else { "$role 역량을 갖춘 인력 채용 예정" }
        foreach ($n in 1..[int]$m.Groups[2].Value) { if ($seat -le 4) { $fixed["직위$seat"] = "$role 담당"; $fixed["담당업무$seat"] = $task; $fixed["보유역량$seat"] = $skill; $seat++ } }
    }
    if ($hire -ge 1 -and $hire -lt 4) {
        foreach ($i in ($hire + 1)..4) { $fixed["직위$i"] = '추후 채용 검토'; $fixed["담당업무$i"] = '사업 단계에 따라 결정'; $fixed["보유역량$i"] = '채용 시 확정' }
    }
}

[void](New-Item -ItemType Directory -Path '초안' -Force)
# 아이템 설명이 바뀌면 옛 초안을 옮겨 두고 새로 시작한다 (사업비·상태 줄만 바꾼 것은 유지)
$core = (($info -split "`n" | Where-Object { $_ -notmatch '품목[12]_|상태[1-4]|^\s*#|^\s*\[' }) -join '') -replace '[^\p{L}\p{N}]', ''
$mark = Join-Path '초안' '.아이템'
$old = if (Test-Path -LiteralPath $mark) { (Get-Content -LiteralPath $mark -Raw -Encoding UTF8).Trim() }
if ($old -and $old -ne $core -and (Get-ChildItem -Path '초안' -Filter *.md -File)) {
    $keep = '초안_이전_' + (Get-Date -Format 'yyyyMMdd_HHmmss_fff')
    Move-Item -LiteralPath '초안' -Destination $keep
    [void](New-Item -ItemType Directory -Path '초안')
    "[알림] 아이템 설명이 바뀌어 이전 초안을 $keep 폴더로 옮기고 새로 시작합니다."
}
Set-Content -LiteralPath $mark -Value $core -Encoding utf8

function New-Task($Id, $Title, $Guide, $Keys, $Min) {
    [pscustomobject]@{ Id = $Id; Title = $Title; Guide = $Guide; Keys = @($Keys); Min = $Min }
}
$tasks = @(
    New-Task 'T01' '목차 요약 1' '현황=지금 벌어지는 일, 개요=서비스가 무엇인지, 시장현황=누가 얼마나 쓰는 시장인지, 필요성=왜 지금 필요한지. 각각 한 줄' @('현황','개요','시장현황','필요성') 18
    New-Task 'T02' '목차 요약 2' '각 항목을 한 줄로 요약' @('개발계획','경쟁력전략','사업비계획','시장진입전략') 18
    New-Task 'T03' '목차 요약 3' '각 항목을 한 줄로 요약' @('수익모델','투자유치전략','사업로드맵','대표자역량','팀원역량') 18
    New-Task 'T04' '기본 정보' '짧은 낱말로. 산출물은 종류와 수량' @('창업아이템명','산출물','직업','기업명','아이템명칭','아이템범주') 2
    New-Task 'T05' '아이템 요약' '누구의 어떤 문제를 어떤 방법으로 풀고 무엇이 좋아지는지 두세 문장 분량' @('아이템요약','문제인식요약') 90
    New-Task 'T06' '계획 요약' '무엇을, 어떤 순서로, 어떤 목표로 하는지 두세 문장 분량' @('실현가능성요약','성장전략요약','팀구성요약') 90
    New-Task 'T07' '그림 설명' '넣을 그림의 제목' @('이미지1','이미지2','사진제목1','사진제목2') 6
)
$people = foreach ($i in 1..4) { "직위$i", "담당업무$i", "보유역량$i" }
$tasks += New-Task 'T08' '팀 현황표' '대표를 뺀 팀원 4자리. 아직 없는 사람은 채용할 역할' $people 2
$n = 9
$sections = @(
    @{ P = '문제인식'; T = '문제 인식'; G = @('시장 현황과 고객이 겪는 상황', '문제의 원인과 기존 해결 방법의 한계', '창업 아이템이 필요한 이유와 목표 고객') }
    @{ P = '실현가능성'; T = '실현 가능성'; G = @('제품·서비스의 구성과 핵심 기능', '협약기간 개발 방법과 검증 계획', '차별성과 경쟁력 확보 전략') }
    @{ P = '성장전략'; T = '성장전략'; G = @('경쟁 분석과 목표 시장 진입 전략', '수익 모델과 투자 유치 계획', '전체 로드맵과 환경·사회·윤리경영 계획') }
    @{ P = '팀구성'; T = '팀 구성'; G = @('대표자의 보유 역량과 준비 정도', '팀원 역할과 채용 계획', '장비·시설과 협력 파트너 활용') }
)
foreach ($s in $sections) {
    foreach ($g in 1..3) {
        $keys = @("$($s.P)소제목$g") + @(1..4 | ForEach-Object { "$($s.P)내용${g}_$_" })
        $tasks += New-Task ('T{0:00}' -f $n) "$($s.T) - $($s.G[$g-1])" '소제목은 명사구 하나. 내용 4줄은 차례로 대상·상황, 방법, 숫자 목표, 기대 효과를 다루되 이름표 없이 문장만 쓴다. 한 줄은 80자 이상이며 "누구의 무엇을 / 어떤 방법으로 / 얼마만큼 / 그래서 어떻게"가 모두 들어간다. 길이 예시(내용은 베끼지 않는다): 평일 점심시간에 교내 식당을 이용하는 학생을 대상으로 QR 대여 절차를 3단계로 줄이고, 첫 학기 시범 운영에서 회수율 80% 이상 달성을 목표로 점주의 확인 부담까지 완화' $keys 65
        $n++
    }
}
$tasks += New-Task 'T21' '협약기간 일정' '6단계의 기간은 차례로 3~4월, 4~5월, 6~7월, 8월, 9~10월, 11월로 정해져 있다. 그 기간에 할 일을 쓰고, 추진내용과 세부내용에는 연도·월·날짜를 쓰지 않는다' @(foreach ($i in 1..6) { "추진내용$i", "추진기간$i", "세부내용$i" }) 3
$tasks += New-Task 'T22' '전체 사업 일정' '협약기간 월별 일정을 베끼지 않는다. 추진기간은 차례로 2027년 상반기, 2027년 하반기, 2028년 상반기, 2028년 하반기, 2029년. 각 기간의 사업 확장 단계를 쓴다' @(foreach ($i in 1..5) { "전체추진내용$i", "전체추진기간$i", "전체세부내용$i" }) 3
$tasks += New-Task 'T23' '팀 구성표' '팀원 3명의 역할. 직위, 맡은 일, 필요한 역량. 내 정보에 없는 학위·경력 연수는 쓰지 않는다' @(foreach ($i in 1..3) { "팀직위$i", "팀업무$i", "팀역량$i" }) 2
$tasks += New-Task 'T24' '협력 기관' '실제 이름 대신 기관 유형. 협업은 아직 예정' @(foreach ($i in 1..3) { "파트너명$i", "파트너역량$i", "협업방안$i", "협력시기$i" }) 3
$tasks += New-Task 'T25' '사업비 품목 이름' '돈을 쓰는 품목 이름만 짧게. 품목1_1 설치 장비, 품목1_2 소모 물품, 품목1_3 개발할 것, 품목1_4 온라인 이용료, 품목1_5 홍보물, 품목2_1 추가 물품, 품목2_2 부착 부품, 품목2_3 개선할 것, 품목2_4 시험·인증, 품목2_5 홍보 행사' @(foreach ($s in 1, 2) { foreach ($i in 1..5) { "품목${s}_$i" } }) 2

# 초안 읽기: 같은 키는 조건을 만족하는 최신 값, 없으면 가장 긴 값
$history = @{}
# 정보에 없는 특허 보유·출원 주장 (목표·예정으로 쓴 것은 제외)
$claim = '특허(를|권을|권)?\s*((출원|등록)\s*)*(출원 ?중|출원|보유|등록 ?완료|등록|확보|완료)(?!\s*(을|를)?\s*(예정|목표|계획|추진|검토|준비))(인|한|된|하여|했[다음]?)?'
# 두 문장이 얼마나 겹치는지(0~1): 글자 3개 묶음 가운데 짧은 쪽이 겹치는 비율
function Get-Gram([string]$v) {
    $t = $v -replace '[^\p{L}\p{N}]', ''
    $set = [Collections.Generic.HashSet[string]]::new()
    for ($i = 0; $i -le $t.Length - 3; $i++) { [void]$set.Add($t.Substring($i, 3)) }
    return , $set
}
function Get-Overlap($a, $b) {
    if (!$a.Count -or !$b.Count) { return 0 }
    $hit = 0; foreach ($g in $a) { if ($b.Contains($g)) { $hit++ } }
    return $hit / [Math]::Min($a.Count, $b.Count)
}
# 작성 지시의 항목 이름표와, 실적이 없는데 이미 했다고 쓴 말은 고쳐서 살린다
# 제목 줄과 상태 줄의 '완료'는 안내 문구이므로 실적으로 보지 않는다
$facts = ($info -split "`n" | Where-Object { $_ -notmatch '^\s*#|상태[1-4]' }) -join "`n"
$idea = $info -match '실적\s*(은|이)?\s*(없|무)|아이디어\s*단계'
function Repair-Claim([string]$v) {
    $v = $v -replace '(대상과\s*상황|구체적\s*방법|숫자가\s*든\s*목표|기대\s*효과)\s*[:：]\s*', ''
    if ($info -notmatch '연구실|대학') { $v = $v -replace '대학(원)?\s*연구실', '외부 전문 기관' }
    if ($info -notmatch '자문|멘토') { $v = $v -replace '자문\s*위원(\s*(및|·|,)\s*멘토(진)?)?|멘토(진)?', '외부 전문가(섭외 예정)' }
    if ($info -match '채용\s*예정') {
        $v = [regex]::Replace($v, '(경험|역량|전공)이\s*있는\s*((파트\s*타임|아웃\s*소싱)\s*)?(개발자|개발\s*인력|디자이너|디자인\s*인력|파트너|인력)', { param($m) if ($info.Contains($m.Value)) { $m.Value } else { "$($m.Groups[1].Value)을 갖춘 $($m.Groups[4].Value)(채용 예정)" } })
    }
    if (!$idea) { return $v }
    # 과거형(했다, 하였으며)은 어디에 있든, 명사형은 말끝에 있을 때만 고친다
    $done = '((팀\s*구성|인력(\s*\d+\s*명)?|시제품\s*(제작|개발)|검증|계약(\s*체결)?|조사\s*결과)\s*(을|를|이|가)?\s*(완료|확보))(?<end>\s*(하였|했|되었|됐)(?<tail>[가-힣]*)|\s*(한|된)\s*상태|\s*(상태|함|됨)?(?=\s*($|[,.)])))'
    $v = [regex]::Replace($v, $done, { param($m) if ($info.Contains($m.Value)) { $m.Value } else { $m.Groups[1].Value + ' 예정' + $(switch -Regex ($m.Groups['tail'].Value) { '^(으나|지만)' { '이나'; break } '^(으며|고)' { '이며' } }) } })
    $v = [regex]::Replace($v, '(테스트|검증|조사|협의|개발)(를|을)?\s*진행\s*중(?=(이며|임)?\s*($|[,.)]))(임)?', { param($m) if ($info.Contains($m.Value)) { $m.Value } else { $m.Groups[1].Value + ' 진행 예정' } })
    # 말끝이나 '및' 앞의 '완료'·'성공'은 아직 하지 않은 일이다 ('완료 후', '완료 목표'는 그대로)
    $v = [regex]::Replace($v, '완료(?=\s*($|[,.)]|및\s|와\s|과\s))', { param($m) if ($facts.Contains('완료')) { $m.Value } else { '예정' } })
    $v = $v -replace '목표\s*달성에\s*성공(?=\s*($|[,.)]|및\s))', '목표 달성 추진'
    $v = $v -replace '(에)?\s*성공(?=\s*($|[,.)]|및\s))', ' 목표'
    $v = $v -replace '(?<=(유치|발표|런칭|출시)\s*)성공(?![가-힣])', '목표'
    return $v
}
$names = @($tasks.Keys | Sort-Object Length -Descending | ForEach-Object { [regex]::Escape($_) }) -join '|'
$splitKeys = "(?<=\S)\s*[,;/]?\s*(?<![\p{L}\p{N}_])(?=(?:$names)(?:_더)?\s*[:：])"
foreach ($file in Get-ChildItem -Path '초안' -Filter *.md -File | Sort-Object LastWriteTime) {
    foreach ($line in (Get-Content -LiteralPath $file.FullName -Encoding UTF8 | ForEach-Object { [regex]::Split($_, $splitKeys) })) {
        $clean = ($line -replace '^\s*([-*•]\s+)?', '') -replace '\*\*|`', ''
        if ($clean -notmatch '^\s*([\p{L}\p{N}_]+)\s*[:：]\s*(.*)$') { continue }
        $k = $Matches[1]; $v = ($Matches[2] -replace '^\s*[◦•\-]\s*', '').Trim()
        # 흔한 흠은 버리지 않고 고쳐서 살린다
        $v = $v -replace '_(?=[A-Za-z])', ' '
        $v = Repair-Claim $v
        $v = $v -replace '\((의|를|을|는|은)\)', '$1'
        # 받침 뒤의 '와'는 '과'로 (통합와 -> 통합과)
        $v = [regex]::Replace($v, '([가-힣])와(?=[\s,.]|$)', { param($m) if (([int][char]$m.Groups[1].Value - 0xAC00) % 28) { $m.Groups[1].Value + '과' } else { $m.Value } })
        if ($info -notmatch '특허') { $v = $v -replace $claim, '특허 출원 예정' }
        # 받침 뒤의 '를'은 '을' (도입를 -> 도입을), 같은 낱말 연속은 하나로
        $v = [regex]::Replace($v, '([가-힣])를(?=[\s,.]|$)', { param($m) if (([int][char]$m.Groups[1].Value - 0xAC00) % 28) { $m.Groups[1].Value + '을' } else { $m.Value } })
        $v = $v -replace '(?<![가-힣])([가-힣]{2,}) \1(?![가-힣])', '$1'
        # 내 정보에 없는 통계·금액·AI 기술은 지어낸 것이므로 뺀다
        $v = [regex]::Replace($v, '\d+\s*명\s*중\s*\d+\s*명(\s*이상)?', { param($m) if ($info.Contains($m.Value)) { $m.Value } else { '상당수' } })
        $v = [regex]::Replace($v, '(월|연|주|하루)\s*평균\s*\d+\s*(본|회|건|개)(\s*이상)?(의)?', { param($m) if ($info.Contains($m.Value)) { $m.Value } else { '반복적인' } })
        if ($k -eq '사업비계획') { $v = [regex]::Replace($v, '(연간\s*|월\s*)?\d[\d,.]*\s*(천|백|십)?\s*(만|억)\s*원', { param($m) if ($info.Contains($m.Value)) { $m.Value } else { '사업비 표 기준 금액' } }) }
        if ($info -notmatch 'AI|인공지능') { $v = $v -replace '(AI|인공지능)\s*(기반\s*)?', '' }
        if (!$v -or $v -match '^<.*>$') { continue }
        # 지시문의 길이 예시를 베낀 문장은 버린다 (내 정보에 있는 말이면 그대로 둔다)
        $copied = [regex]::Match($v, '점심시간|식당\s*이용|QR\s*대여|점주')
        if ($copied.Success -and !$info.Contains($copied.Value)) { continue }
        if ($v -match '순우리말|영어\s*용어|개조식|하네스') { continue }
        if ($k -match '^(.+)_더$') {
            $k = $Matches[1]; $add = $v
            if (!$history[$k] -or $add.Length -lt 10 -or $add -match '[\u4E00-\u9FFF\uFFFD]') { continue }
            $base = $history[$k][$history[$k].Count - 1]
            if ($base.Contains($add)) { continue }
            # 모델이 앞 문장까지 다시 쓴 경우는 그대로 쓴다
            $same = $add.Contains($base) -or ($base.Length -ge 10 -and $add.StartsWith($base.Substring(0, 10)))
            # 앞 문장과 거의 같은 말을 덧붙이면 반복이므로 둘 중 긴 것만 쓴다
            if (!$same -and (Get-Overlap (Get-Gram $base) (Get-Gram $add)) -ge 0.6) { $v = if ($add.Length -gt $base.Length) { $add } else { $base } }
            else { $v = if ($same) { $add } else { $base.TrimEnd(' ', '.', ',') + ', ' + $add } }
        }
        if (!$history[$k]) { $history[$k] = [Collections.Generic.List[string]]::new() }; $history[$k].Add($v)
    }
}
# 품질 검사: 한자·엉뚱한 영어 단어, 정보에 없는 특허·계약 주장
function Get-Defect([string]$v) {
    if ($v -match '[\u4E00-\u9FFF]') { return '한자가 섞임' }
    if ($v.Contains([char]0xFFFD)) { return '깨진 글자' }
    foreach ($w in [regex]::Matches($v, '[A-Za-z]{3,}')) {
        if ($w.Value -cnotmatch '^([A-Z]{2,6}|React|Node|SaaS|IoT|App|Web)$' -and $info -notmatch [regex]::Escape($w.Value)) { return "영어 단어 '$($w.Value)'" }
    }
}
# 끝까지 고치지 못한 글은 한자·영어를 지우고, 남는 내용이 없으면 직접 쓰라고 표시한다
function Repair-Text([string]$v) {
    $v = $v -replace '[\u4E00-\u9FFF\uFFFD]+', ''
    $v = [regex]::Replace($v, '[A-Za-z]{3,}', { param($m) if (Get-Defect $m.Value) { '' } else { $m.Value } })
    $v = ($v -replace '\(\s*\)', '' -replace '\s{2,}', ' ').Trim(' ', ',', '-', '·')
    if (($v -replace '[^\p{L}\p{N}]', '').Length -lt 2) { return '직접 작성 필요' }
    return $v
}
function Get-Min($task, $key) { if ($key -match '소제목') { 6 } else { $task.Min } }
$values = [ordered]@{}; $pending = @(); $weak = @()
$used = [Collections.Generic.HashSet[string]]::new()   # 긴 문장을 두 칸에 똑같이 쓰면 반려
$grams = [Collections.Generic.List[object]]::new()     # 본문(65자 이상 칸)은 거의 같게 써도 반려
$similar = @{}
function Test-Similar([string]$v) {
    $mine = Get-Gram $v
    foreach ($g in $grams) { if ((Get-Overlap $mine $g) -ge 0.7) { return $true } }
    return $false
}
foreach ($task in $tasks) {
    $bad = @()
    foreach ($k in $task.Keys) {
        if ($fixed[$k]) { $values[$k] = $fixed[$k]; continue }
        $all = @($history[$k]); $min = Get-Min $task $k
        $good = @($all | Where-Object { $_ -and $_.Length -ge $min -and !(Get-Defect $_) -and !(($min -ge 18 -or $k -like '전체*') -and $used.Contains($_)) })
        if ($good.Count -and $min -ge 65) {
            $fresh = @($good | Where-Object { !(Test-Similar $_) })
            if (!$fresh.Count) { $similar[$k] = $true }
            $good = $fresh
        }
        if ($good.Count) { $values[$k] = $good[-1]; [void]$used.Add($good[-1]); if ($min -ge 65) { $grams.Add((Get-Gram $good[-1])) } }
        else {
            $bad += $k
            $best = $all | Where-Object { $_ } | Sort-Object { !(Get-Defect $_) }, Length | Select-Object -Last 1
            if ($best) { $values[$k] = $best }
        }
    }
    $drafts = @(Get-ChildItem -Path '초안' -Filter "$($task.Id)_*.md" -File)
    # 빈 틀만 저장한 파일은 재시도 횟수에서 뺀다(계속 비우면 6번에서 멈춤)
    $attempts = @($drafts | Where-Object { (Get-Content -LiteralPath $_.FullName -Raw -Encoding UTF8) -match '(?m)^[\p{L}\p{N}_]+\s*[:：][ \t]*[^<\s]' }).Count
    if ($bad.Count) {
        if ($attempts -ge $MaxAttempts -or $drafts.Count -ge 6) { $weak += "$($task.Id) $($task.Title): $($bad -join ', ')" }
        else { $pending += [pscustomobject]@{ Task = $task; Bad = $bad; Attempt = $drafts.Count + 1 } }
    }
}

if ($pending.Count) {
    $now = @($pending | Select-Object -First $Batch)
    "[작업지시] 사용자가 위임한 작업이다. 설명하거나 되묻지 말고 지금 바로 write_file 도구를 호출해 아래 파일 $($now.Count)개를 차례로 만든다. 다른 파일은 읽지 않는다. (남은 작업 $($pending.Count)/$($tasks.Count))"
    "줄마다 서로 다른 내용을 쓴다. 같은 문장을 되풀이하지 않는다. 글자 수를 세거나 다시 검토하지 않는다. 검사는 하네스가 한다. 모든 줄은 한글 개조식(명사형 끝맺음), 확인 안 된 실적은 '목표' 또는 '예정', 사람·학교·회사 실명 금지. 영어 문장·한자 금지(QR, API 같은 약어만 허용). 내 정보에 없는 특허·계약·실적은 있다고 쓰지 않고 '예정'으로 쓴다."
    "하지 않은 조사·시험을 결과로 쓰지 않는다. '채용 예정'인 사람은 아직 없는 사람이다. 내 정보에 없는 제품 기능·장치·협력처·인력을 새로 만들지 않는다. 파일의 각 줄은 반드시 아래에 적힌 이름과 콜론(예: 현황: )으로 시작한다. 그 콜론 뒤의 문장에는 '대상과 상황:' 같은 말머리를 붙이지 않는다."
    ""
    "내 아이템 정보:"
    $info
    foreach ($p in $now) {
        $t = $p.Task
        ""
        "■ 파일: 초안/$($t.Id)_$($p.Attempt).md"
        "주제: $($t.Title). $($t.Guide)."
        # 흠은 없고 짧기만 한 긴 문장은 이어 붙이기, 나머지는 다시 쓰기
        $grow = @($p.Bad | Where-Object { $m = Get-Min $t $_; $m -ge 65 -and $values[$_] -and $values[$_].Length -ge 15 -and $values[$_].Length -lt $m -and !(Get-Defect $values[$_]) })
        $write = @($p.Bad | Where-Object { $_ -notin $grow })
        $old = @($write | Where-Object { $values[$_] })
        if ($old.Count) {
            "이전 문장이 짧거나 겹치거나 틀렸다. 아래 문장을 방법, 숫자 목표, 기대 효과를 갖춘 서로 다른 한글 문장으로 다시 쓴다."
            $old | ForEach-Object { $d = Get-Defect $values[$_]; if (!$d -and $similar[$_]) { $d = '다른 칸과 거의 같음. 관점과 내용을 바꿔 쓴다' }; "(이전) ${_} = $($values[$_])$(if ($d) { "  ← 고칠 점: $d" })" }
        }
        if ($grow.Count) {
            "아래 문장은 짧다. 다시 쓰지 말고 뒤에 이어 붙일 말만 '이름_더' 줄에 40자 이상 쓴다. 방법, 숫자 목표, 기대 효과 중 빠진 것을 쓴다."
            $grow | ForEach-Object { "(현재) ${_} = $($values[$_])" }
        }
        "파일에는 아래 줄만 쓴다. <내용> 자리를 실제 한글 문장으로 바꾼다. 비워 두거나 <내용>을 그대로 두면 안 된다."
        $write | ForEach-Object { "${_}: <내용>" }
        $grow | ForEach-Object { "${_}_더: <내용>" }
    }
    ""
    "[다음 행동] 위 파일을 모두 만든 뒤 run_command 로 pwsh -NoProfile -File 하네스.ps1 을 실행한다."
    return
}

# 내 정보에 없는 학위·경력 연수는 팀원 역량에 남기지 않는다
function Remove-Career([string]$key, [string]$v) {
    if ($key -notmatch '^(보유역량|팀역량)\d$') { return $v }
    foreach ($m in [regex]::Matches($v, '석사|박사|학사|\d+\s*년(\s*이상)?(\s*의)?(\s*(경력|경험))?')) {
        if (!$info.Contains($m.Value.Trim())) { return '관련 분야 전공·실무 역량 보유자 확보 목표' }
    }
    return $v
}
# 모두 통과: 끝까지 흠이 남은 글을 정리하고, 사업비와 상태 값을 구성한 뒤 채운다
foreach ($k in @($values.Keys)) { if (!$fixed[$k] -and (Get-Defect $values[$k])) { $values[$k] = Repair-Text $values[$k] }; $values[$k] = Remove-Career $k $values[$k] }
$stage = @{
    '전체추진내용' = '제품 개발과 시범 검증', '정식 출시와 초기 고객 확보', '판매 채널과 구독 고객 확대', '서비스 고도화와 협력 확대', '사업 규모 확장과 신규 시장 진출'
    '전체세부내용' = '시제품 제작, 시범 사용자 모집, 개선 사항 반영', '판매 시작, 온라인 홍보, 고객 의견 수집', '판매처 확대, 구독 서비스 운영, 재구매 관리', '기능 개선, 협력 기관 연계, 운영 체계 정비', '추가 제품 기획, 투자 유치 검토, 시장 확대'
}
$short = @(foreach ($i in 1..6) { $values["추진내용$i"]; $values["세부내용$i"] })
foreach ($name in '전체추진내용', '전체세부내용') { foreach ($i in 1..5) { if ($values["$name$i"] -in $short) { $values["$name$i"] = $stage[$name][$i - 1] } } }
# 기간은 '추진기간' 칸에 따로 있으므로 내용 앞에 적은 연도·월은 지운다 (다르게 적으면 표가 어긋난다)
$year = '(?:20\d\d\s*년\s*)?'
$date = "^\s*[\(\[]?\s*(?:$year(?:\d{1,2}\s*월?\s*[~∼～\-–]\s*)?$year\d{1,2}\s*월|20\d\d\s*년\s*(?:[상하]반기)?)(?:\s*[~∼～\-–]\s*$year\d{1,2}\s*월)?\s*[\)\]]?\s*(?:(?:까지|부터|중에?|에는?|에)(?=\s)|[:,·])?\s*"
foreach ($k in @($values.Keys | Where-Object { $_ -match '^(전체)?(추진|세부)내용\d$' })) {
    $rest = $values[$k] -replace $date, ''
    if ($rest.Length -ge 3) { $values[$k] = $rest }
}
$budget = @{
    1 = @(@('재료비', 3, '개', 1000000), @($null, 500, '개', 8000), @('외주용역비', 1, '식', 8000000), @('지급수수료', 10, '개월', 200000), @('광고선전비', 1000, '부', 3000))
    2 = @(@('재료비', 500, '개', 8000), @($null, 1000, '개', 1000), @('외주용역비', 1, '식', 9000000), @('지급수수료', 4, '건', 500000), @('광고선전비', 2, '회', 2000000))
}
foreach ($s in 1, 2) {
    foreach ($i in 1..5) {
        $row = $budget[$s][$i - 1]; $name = $values["품목${s}_$i"]; if (!$name) { $name = '품목' }
        $name = $name -replace '\s*(구입비|구매비|제작비|이용료|수수료|비용|비)$', ''
        if ($name -match '\|') {   # 학생이 '이름 | 수량 | 단위 | 단가'로 적은 경우 (형식은 시작할 때 검사함)
            $part = @($name -split '\|' | ForEach-Object { $_.Trim().Trim('[', ']').Trim() })
            $name = $part[0]; $row = @($row[0], (ConvertTo-Number $part[1]), $part[2], (ConvertTo-Number $part[3]))
        }
        if ($row[0]) { $values["${s}단계비목$i"] = $row[0] }
        $values["${s}단계근거$i"] = '{0} {1:N0}{2}×{3:N0}원' -f $name, $row[1], $row[2], $row[3]
        $values["${s}단계금액$i"] = [string]($row[1] * $row[3])
        $values.Remove("품목${s}_$i")
    }
}
# 구성 상태는 지어내지 않는다: 학생이 '완료'라고 적은 자리만 완료
foreach ($i in 1..4) { $values["상태$i"] = '예정' }
foreach ($i in 1..3) { $values["팀상태$i"] = '예정' }
foreach ($line in $info -split "`n") { if ($line -match '^\s*[-*]?\s*((팀)?상태[1-4])\s*[:：]\s*(완료|예정)') { $values[$Matches[1]] = $Matches[3] } }
($values.Keys | ForEach-Object { "${_}: $($values[$_])" }) | Set-Content -LiteralPath '내용_최종.md' -Encoding utf8
"[하네스] 모든 작업 완료. 템플릿 복사본에 채운다."
& (Join-Path $PSScriptRoot 'Fill-BizPlan.ps1') -Content '내용_최종.md'
"본문 글자 수: $(($values.Values | Measure-Object Length -Sum).Sum)"
if ($weak.Count) { "짧게 남은 항목(직접 보완):"; $weak }
"끝. 더 실행할 것이 없다. 위 출력을 사용자에게 보여준다."
