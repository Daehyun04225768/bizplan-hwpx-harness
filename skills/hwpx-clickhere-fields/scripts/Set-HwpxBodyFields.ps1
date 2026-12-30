# Preserve a section's bullet hierarchy and fill or extend its native click-here fields.
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$DocumentPath,
    [Parameter(Mandatory)][string]$MappingPath,
    [Parameter(Mandatory)][string]$StartHeading,
    [Parameter(Mandatory)][string]$EndHeading,
    [Parameter(Mandatory)][ValidatePattern('^[\p{L}\p{N}_-]+$')][string]$KeyPrefix,
    [ValidateRange(0,100)][int[]]$ContentCounts,
    [switch]$ExactCounts
)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem
$utf8 = [Text.UTF8Encoding]::new($false)
$hp = 'http://www.hancom.co.kr/hwpml/2011/paragraph'
$hh = 'http://www.hancom.co.kr/hwpml/2011/head'

function Read-Xml($Entry) {
    $reader = [IO.StreamReader]::new($Entry.Open())
    try {
        $xml = [Xml.XmlDocument]::new()
        $xml.PreserveWhitespace = $true
        $xml.LoadXml($reader.ReadToEnd())
        return ,$xml
    } finally { $reader.Dispose() }
}

function New-Namespace($Xml, $Prefix, $Uri) {
    $manager = [Xml.XmlNamespaceManager]::new($Xml.NameTable)
    $manager.AddNamespace($Prefix, $Uri)
    return ,$manager
}

function Get-Heading($Paragraph, $Ns) {
    $table = $Paragraph.SelectSingleNode('hp:run/hp:tbl', $Ns)
    if ($table) {
        $caption = $table.SelectSingleNode('hp:caption', $Ns)
        if ($caption -and $caption.InnerText.Trim()) { return ($caption.InnerText -replace '\s+', ' ').Trim() }
        return ($table.InnerText -replace '\s+', ' ').Trim()
    }
    return (($Paragraph.SelectNodes('hp:run/hp:t', $Ns) | ForEach-Object InnerText) -join '' -replace '\s+', ' ').Trim()
}

function Get-Marker($Paragraph, $Ns) {
    $first = $Paragraph.SelectSingleNode('hp:run/hp:t', $Ns)
    if ($first -and $first.InnerText.Trim() -in @('◦','-')) { return $first.InnerText.Trim() }
    return ''
}

function New-Marker($Template, $Ns) {
    # Hancom can merge the marker, field controls and filled value into one run on save.
    # Clone only the marker text and its run attributes, never the existing field.
    $p = $Template.CloneNode($false)
    $p.SetAttribute('id', '0')
    $sourceRun = $Template.SelectSingleNode('hp:run', $Ns)
    if (!$sourceRun) { throw '복제할 기호 또는 빈 문단의 글자 모양이 없습니다.' }
    $run = $sourceRun.CloneNode($false)
    $text = $sourceRun.SelectSingleNode('hp:t', $Ns)
    if ($text) {
        if ($text.InnerText.Trim() -notin @('◦','-','')) { throw '복제할 문단의 기호를 확인하십시오.' }
        [void]$run.AppendChild($text.CloneNode($true))
    }
    [void]$p.AppendChild($run)
    return ,$p
}

function Test-BlankParagraph($Paragraph, $Ns) {
    if (!$Paragraph -or $Paragraph.LocalName -ne 'p' -or $Paragraph.pageBreak -eq '1' -or $Paragraph.columnBreak -eq '1') {return $false}
    return !$Paragraph.InnerText.Trim() -and !$Paragraph.SelectSingleNode('hp:run/*[not(self::hp:t)] | hp:run/hp:t/*', $Ns)
}

function Remove-MarkerParagraph($Paragraph, $Key, $Ns, $Existing, $MapKeys) {
    if ($Paragraph.pageBreak -eq '1' -or $Paragraph.columnBreak -eq '1' -or $Paragraph.SelectSingleNode('hp:run/*[not(self::hp:t or self::hp:ctrl)] | hp:run/hp:ctrl/*[not(self::hp:fieldBegin or self::hp:fieldEnd)]',$Ns)) {
        throw "삭제할 문단에 보존해야 할 개체 또는 쪽 나누기가 있습니다: $Key"
    }
    $fields=@($Paragraph.SelectNodes('hp:run/hp:ctrl/hp:fieldBegin',$Ns))
    $ends=@($Paragraph.SelectNodes('hp:run/hp:ctrl/hp:fieldEnd',$Ns))
    if ($fields.Count -ne 1 -or $fields[0].name -ne $Key -or $fields[0].type -ne 'CLICK_HERE' -or $ends.Count -ne 1 -or $ends[0].beginIDRef -ne $fields[0].id) {throw "삭제할 누름틀의 이름 또는 경계가 일치하지 않습니다: $Key"}
    $nodes=@($Paragraph.SelectNodes('hp:run/*',$Ns))
    $beginIndex=[array]::IndexOf($nodes,$fields[0].ParentNode)
    $endIndex=[array]::IndexOf($nodes,$ends[0].ParentNode)
    if ($beginIndex -lt 0 -or $endIndex -le $beginIndex) {throw "삭제할 필드 경계 오류: $Key"}
    $prefix=($nodes | Select-Object -First $beginIndex | ForEach-Object InnerText) -join ''
    $suffix=($nodes | Select-Object -Skip ($endIndex+1) | ForEach-Object InnerText) -join ''
    if ($prefix.Trim() -notin @('◦','-') -or $suffix.Trim()) {throw "누름틀 밖의 작성 내용이 있습니다: $Key"}
    if (!$Existing.Remove($Key) -or !$MapKeys.Remove($Key)) {throw "문서 또는 Markdown에서 삭제할 키를 찾지 못했습니다: $Key"}
    $parent=$Paragraph.ParentNode;$next=$Paragraph.NextSibling
    [void]$parent.RemoveChild($Paragraph)
    $removed=1
    while (Test-BlankParagraph $next $Ns) {
        $following=$next.NextSibling
        [void]$parent.RemoveChild($next)
        $removed++;$next=$following
    }
    return $removed
}

function Add-Field($Paragraph, $Key, $Xml, $Ns, $Normal, $Prompt, $Ids, $Existing) {
    $field = $Paragraph.SelectSingleNode('hp:run/hp:ctrl/hp:fieldBegin', $Ns)
    if ($field) {
        if ($field.name -ne $Key -or $field.type -ne 'CLICK_HERE') { throw "기존 필드 불일치: $Key" }
        return
    }
    if ($Existing.Contains($Key)) { throw "문서에 이미 키가 있습니다: $Key" }
    $runs = @($Paragraph.SelectNodes('hp:run', $Ns))
    if ($runs.Count -ne 1 -or !$runs[0].SelectSingleNode('hp:t', $Ns) -or $runs[0].InnerText.Trim() -notin @('◦','-')) {
        throw "표시 기호 이외의 내용이 있는 문단입니다: $Key"
    }
    $id = [string](Get-Random -Minimum 100000000 -Maximum 2000000000)
    while (!$Ids.Add($id)) { $id = [string](Get-Random -Minimum 100000000 -Maximum 2000000000) }
    $fieldId = '627272811'
    $payload = "Direction:wstring:$($Key.Length):$Key HelpState:wstring:0: "
    $command = "Clickhere:set:$($payload.Length):$payload "
    $fragment = $Xml.CreateDocumentFragment()
    $fragment.InnerXml = @"
<wrapper xmlns:hp="$hp"><hp:run charPrIDRef="$Normal"><hp:ctrl><hp:fieldBegin id="$id" type="CLICK_HERE" name="$Key" editable="1" dirty="0" zorder="-1" fieldid="$fieldId" metaTag=""><hp:parameters cnt="3" name=""><hp:integerParam name="Prop">9</hp:integerParam><hp:stringParam name="Command" xml:space="preserve">$command</hp:stringParam><hp:stringParam name="Direction">$Key</hp:stringParam></hp:parameters></hp:fieldBegin></hp:ctrl></hp:run><hp:run charPrIDRef="$Prompt"><hp:t>$Key</hp:t></hp:run><hp:run charPrIDRef="$Normal"><hp:ctrl><hp:fieldEnd beginIDRef="$id" fieldid="$fieldId"/></hp:ctrl><hp:t/></hp:run></wrapper>
"@
    $anchor = $Paragraph.SelectSingleNode('hp:linesegarray', $Ns)
    foreach ($newRun in @($fragment.FirstChild.ChildNodes)) { [void]$Paragraph.InsertBefore($newRun, $anchor) }
    [void]$Existing.Add($Key)
}

$doc = (Get-Item -LiteralPath $DocumentPath).FullName
$mapping = [IO.Path]::GetFullPath($MappingPath)
if ($ExactCounts -and (!$PSBoundParameters.ContainsKey('ContentCounts') -or !$ContentCounts.Count)) {throw 'ExactCounts에는 최소 하나의 소제목과 각 소제목의 내용 개수가 필요합니다.'}
if ([IO.Path]::GetExtension($doc) -ne '.hwpx' -or $doc -eq $mapping) { throw 'HWPX 및 별도 Markdown 경로를 지정하십시오.' }
try { $lock=[IO.File]::Open($doc,'Open','ReadWrite','None');$lock.Dispose() } catch { throw '수정본을 저장하고 한글에서 닫은 뒤 실행하십시오.' }
$lines = @()
$hadMapping = Test-Path -LiteralPath $mapping
if ($hadMapping) { $lines = @(Get-Content -LiteralPath $mapping -Encoding UTF8) }
$mapKeys = [Collections.Generic.HashSet[string]]::new()
foreach ($line in $lines) {
    if ($line -match '^([^:]+):' -and !$mapKeys.Add($Matches[1])) { throw "Markdown 키 중복: $($Matches[1])" }
}
$tempDoc = Join-Path ([IO.Path]::GetTempPath()) ([IO.Path]::GetRandomFileName())
$tempMap = Join-Path ([IO.Path]::GetTempPath()) ([IO.Path]::GetRandomFileName())
$backupDoc = "$tempDoc.backup"
$backupMap = "$tempMap.backup"
Copy-Item -LiteralPath $doc -Destination $tempDoc
Copy-Item -LiteralPath $doc -Destination $backupDoc
if ($hadMapping) { Copy-Item -LiteralPath $mapping -Destination $backupMap }
try {
    $zip = [IO.Compression.ZipFile]::Open($tempDoc,'Update')
    try {
        $header = Read-Xml $zip.GetEntry('Contents/header.xml')
        $hn = New-Namespace $header 'hh' $hh
        $font = $header.SelectSingleNode('//hh:fontface[@lang="HANGUL"]/hh:font[@face="휴먼명조"]',$hn)
        $styles = @($header.SelectNodes('//hh:charPr[@height="1200"]',$hn) | Where-Object { $_.fontRef.hangul -eq $font.id })
        $normal = $styles | Where-Object { $_.textColor -eq '#000000' -and !$_.SelectSingleNode('hh:bold|hh:italic',$hn) } | Select-Object -First 1
        $prompt = $styles | Where-Object { $_.textColor -eq '#FF0000' -and $_.SelectSingleNode('hh:italic',$hn) } | Select-Object -First 1
        if (!$normal) { throw '휴먼명조 12pt 일반 글자 모양이 없습니다.' }
        if (!$prompt) { $prompt=$normal }
        $ids = [Collections.Generic.HashSet[string]]::new()
        $existing = [Collections.Generic.HashSet[string]]::new()
        $sectionCandidates = @()
        foreach ($entry in @($zip.Entries | Where-Object FullName -match '^Contents/section\d+\.xml$')) {
            $xml = Read-Xml $entry
            $pn = New-Namespace $xml 'hp' $hp
            foreach ($node in $xml.SelectNodes('//*[@id]')) { [void]$ids.Add($node.GetAttribute('id')) }
            foreach ($field in $xml.SelectNodes('//hp:fieldBegin[@type="CLICK_HERE"]',$pn)) {
                if (!$existing.Add($field.name)) { throw "문서에 중복된 누름틀 이름이 있습니다: $($field.name)" }
            }
            $ps = @($xml.DocumentElement.SelectNodes('hp:p',$pn))
            $start = @($ps | Where-Object { (Get-Heading $_ $pn) -ceq ($StartHeading -replace '\s+',' ').Trim() })
            $end = @($ps | Where-Object { (Get-Heading $_ $pn) -ceq ($EndHeading -replace '\s+',' ').Trim() })
            if ($start.Count -eq 1 -and $end.Count -eq 1) {
                $sectionCandidates += [pscustomobject]@{ Entry=$entry; Xml=$xml; Ns=$pn; Start=$start[0]; End=$end[0] }
            }
        }
        if ($sectionCandidates.Count -ne 1) { throw '시작 및 다음 제목을 한 섹션에서 고유하게 식별하지 못했습니다.' }
        $m=$sectionCandidates[0]; $xml=$m.Xml; $pn=$m.Ns; $root=$xml.DocumentElement
        $groups=@(); $group=$null; $p=$m.Start.NextSibling
        while ($p -and $p -ne $m.End) {
            if ($p.LocalName -eq 'p') {
                $mark = Get-Marker $p $pn
                if ($mark -eq '◦') { $group=[pscustomobject]@{Title=$p;Contents=@()};$groups+=$group }
                elseif ($mark -eq '-' -and $group) { $group.Contents+=,$p }
            }
            $p=$p.NextSibling
        }
        if ($p -ne $m.End -or !$groups.Count) { throw '본문 소제목 표시 기호를 확인하십시오.' }
        $titleTemplate=$groups[0].Title
        $contentGroup=$groups | Where-Object {$_.Contents.Count} | Select-Object -First 1
        $contentTemplate=if ($contentGroup) {$contentGroup.Contents[0]} else {
            $root.SelectNodes('hp:p',$pn) | Where-Object {(Get-Marker $_ $pn) -eq '-'} | Select-Object -First 1
        }
        $spacer=$titleTemplate.NextSibling
        if (!$spacer -or $spacer.LocalName -ne 'p' -or $spacer.InnerText.Trim() -or $spacer.SelectSingleNode('hp:run/*[not(self::hp:t)]',$pn)) { $spacer=$null }
        $removedKeys=@();$removedParagraphs=0
        if ($ExactCounts) {
            for ($i=$groups.Count-1; $i -ge 0; $i--) {
                $group=$groups[$i]
                $keep=if ($i -lt $ContentCounts.Count) {$ContentCounts[$i]} else {0}
                for ($j=$group.Contents.Count-1; $j -ge $keep; $j--) {
                    $key="${KeyPrefix}내용$($i+1)_$($j+1)"
                    $removedParagraphs+=Remove-MarkerParagraph $group.Contents[$j] $key $pn $existing $mapKeys
                    $removedKeys+=$key
                }
                $group.Contents=@($group.Contents|Select-Object -First $keep)
                if ($i -ge $ContentCounts.Count) {
                    $key="${KeyPrefix}소제목$($i+1)"
                    $removedParagraphs+=Remove-MarkerParagraph $group.Title $key $pn $existing $mapKeys
                    $removedKeys+=$key
                }
            }
            $groups=@($groups|Select-Object -First $ContentCounts.Count)
            $lines=@($lines|Where-Object {$_ -notmatch '^([^:]+):' -or $Matches[1] -notin $removedKeys})
        }
        $desiredGroups=if ($ExactCounts) {$ContentCounts.Count} else {[Math]::Max($groups.Count,$ContentCounts.Count)}
        for ($i=0; $i -lt $desiredGroups; $i++) {
            if ($i -ge $groups.Count) {
                $newTitle=New-Marker $titleTemplate $pn
                [void]$root.InsertBefore($newTitle,$m.End)
                if ($spacer) { [void]$root.InsertBefore((New-Marker $spacer $pn),$m.End) }
                $groups += [pscustomobject]@{Title=$newTitle;Contents=@()}
            }
            $group=$groups[$i]
            $count=$group.Contents.Count
            if ($i -lt $ContentCounts.Count) { $count=[Math]::Max($count,$ContentCounts[$i]) }
            $anchor=$m.End
            if ($i+1 -lt $groups.Count) { $anchor=$groups[$i+1].Title }
            while ($group.Contents.Count -lt $count) {
                if (!$contentTemplate) {throw '하위 내용의 기호·서식을 복제할 문단이 없습니다.'}
                $newContent=New-Marker $contentTemplate $pn
                [void]$root.InsertBefore($newContent,$anchor)
                if ($spacer) { [void]$root.InsertBefore((New-Marker $spacer $pn),$anchor) }
                $group.Contents+=,$newContent
            }
        }
        $resultKeys=@()
        for ($i=0; $i -lt $groups.Count; $i++) {
            $group=$groups[$i]; $titleKey="${KeyPrefix}소제목$($i+1)"
            Add-Field $group.Title $titleKey $xml $pn $normal.id $prompt.id $ids $existing
            $resultKeys+=$titleKey
            for ($j=0; $j -lt $group.Contents.Count; $j++) {
                $contentKey="${KeyPrefix}내용$($i+1)_$($j+1)"
                Add-Field $group.Contents[$j] $contentKey $xml $pn $normal.id $prompt.id $ids $existing
                $resultKeys+=$contentKey
            }
        }
        foreach ($key in $resultKeys) { if ($mapKeys.Add($key)) { $lines+="${key}:" } }
        $entryName=$m.Entry.FullName; $m.Entry.Delete()
        $writer=[IO.StreamWriter]::new($zip.CreateEntry($entryName).Open(),$utf8)
        try { $xml.Save($writer) } finally { $writer.Dispose() }
    } finally { $zip.Dispose() }
    [IO.File]::WriteAllLines($tempMap,[string[]]$lines,$utf8)
    $docHash=(Get-FileHash -LiteralPath $tempDoc).Hash
    $mapHash=(Get-FileHash -LiteralPath $tempMap).Hash
    try { Copy-Item -LiteralPath $tempDoc -Destination $doc -Force; Copy-Item -LiteralPath $tempMap -Destination $mapping -Force }
    catch {
        if (!(Test-Path -LiteralPath $mapping) -or (Get-FileHash -LiteralPath $doc).Hash -ne $docHash -or (Get-FileHash -LiteralPath $mapping).Hash -ne $mapHash) {
            Copy-Item -LiteralPath $backupDoc -Destination $doc -Force
            if ($hadMapping) { Copy-Item -LiteralPath $backupMap -Destination $mapping -Force }
            elseif (Test-Path -LiteralPath $mapping) { Remove-Item -LiteralPath $mapping }
            throw
        }
    }
    if ((Get-FileHash -LiteralPath $doc).Hash -ne $docHash -or (Get-FileHash -LiteralPath $mapping).Hash -ne $mapHash) { throw '저장 결과 검증 실패.' }
    [pscustomobject]@{Document=$doc;Mapping=$mapping;Groups=$groups.Count;ContentCounts=($groups|ForEach-Object {$_.Contents.Count});Keys=$resultKeys;RemovedKeys=$removedKeys;RemovedParagraphs=$removedParagraphs}
} finally {
    foreach ($path in @($tempDoc,$tempMap,$backupDoc,$backupMap)) { if (Test-Path -LiteralPath $path) { Remove-Item -LiteralPath $path } }
}
