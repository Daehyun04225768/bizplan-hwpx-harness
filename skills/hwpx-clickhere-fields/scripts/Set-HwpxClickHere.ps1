# Convert an unambiguous HWPX paragraph or table cell to a native click-here field.
[CmdletBinding(DefaultParameterSetName='Text')]
param(
    [Parameter(Mandatory)][string]$DocumentPath,
    [Parameter(Mandatory)][string]$MappingPath,
    [Parameter(Mandatory, ParameterSetName='Text')][string]$TargetText,
    [Parameter(Mandatory, ParameterSetName='Cell')][ValidatePattern('^\d+$')][string]$TableId,
    [Parameter(Mandatory, ParameterSetName='Cell')][ValidateRange(0,65535)][int]$Row,
    [Parameter(Mandatory, ParameterSetName='Cell')][ValidateRange(0,65535)][int]$Column,
    [Parameter(ParameterSetName='Cell')][ValidateRange(0,65535)][int]$ParagraphIndex,
    [Parameter(ParameterSetName='Cell')][ValidateRange(0,65535)][int]$SequenceColumn,
    [Parameter(ParameterSetName='Cell')][ValidateRange(0,65535)][int]$SequenceStartRow,
    [Parameter(Mandatory)][ValidatePattern('^[\p{L}\p{N}_-]+$')][string]$Key,
    [string]$OutputPath,
    [string]$MapValue,
    [switch]$RemoveBullet
)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem
$utf8 = [Text.UTF8Encoding]::new($false)
$paragraphNs = 'http://www.hancom.co.kr/hwpml/2011/paragraph'
$headerNs = 'http://www.hancom.co.kr/hwpml/2011/head'
$cellMode = $PSCmdlet.ParameterSetName -eq 'Cell'
$hasParagraphIndex = $PSBoundParameters.ContainsKey('ParagraphIndex')
$fillSequence = $PSBoundParameters.ContainsKey('SequenceColumn')
if ($fillSequence -ne $PSBoundParameters.ContainsKey('SequenceStartRow')) {
    throw 'SequenceColumn과 SequenceStartRow를 함께 지정하십시오.'
}
if ($fillSequence -and ($Row -lt $SequenceStartRow -or $Column -eq $SequenceColumn)) {
    throw '순번 열과 입력 열은 달라야 하며 데이터 행은 시작 행 이후여야 합니다.'
}

function Read-ZipXml($Entry) {
    $reader = [IO.StreamReader]::new($Entry.Open())
    try {
        $doc = [Xml.XmlDocument]::new()
        $doc.PreserveWhitespace = $true
        $doc.LoadXml($reader.ReadToEnd())
        return ,$doc
    } finally { $reader.Dispose() }
}

function Get-NamespaceManager($Xml, $Prefix, $Namespace) {
    $manager = [Xml.XmlNamespaceManager]::new($Xml.NameTable)
    $manager.AddNamespace($Prefix, $Namespace)
    return ,$manager
}

function Write-ZipXml($Archive, $Entry, $Xml) {
    $name = $Entry.FullName
    $Entry.Delete()
    $writer = [IO.StreamWriter]::new($Archive.CreateEntry($name).Open(), $utf8)
    try { $Xml.Save($writer) } finally { $writer.Dispose() }
}

function Publish-File($Temporary, $Destination, $Backup, $Replace) {
    $expected = (Get-FileHash -LiteralPath $Temporary).Hash
    try {
        if ($Replace) { [IO.File]::Replace($Temporary, $Destination, $Backup) }
        else { [IO.File]::Move($Temporary, $Destination) }
    } catch {
        # A sync provider can report a failure after the rename already succeeded.
        if (!(Test-Path -LiteralPath $Destination) -or (Get-FileHash -LiteralPath $Destination).Hash -ne $expected) {
            if ($Replace -and (Test-Path -LiteralPath $Backup)) { [IO.File]::Copy($Backup, $Destination, $true) }
            throw
        }
    }
    if ((Get-FileHash -LiteralPath $Destination).Hash -ne $expected) { throw "저장된 파일 검증 실패: $Destination" }
}

$source = (Get-Item -LiteralPath $DocumentPath).FullName
if ([IO.Path]::GetExtension($source) -ne '.hwpx') { throw 'HWPX 파일을 지정하십시오.' }
$destination = $source
if ($OutputPath) { $destination = [IO.Path]::GetFullPath($OutputPath) }
$mapping = [IO.Path]::GetFullPath($MappingPath)
if ($destination -ne $source -and (Test-Path -LiteralPath $destination)) {
    throw '출력 파일이 이미 존재합니다. 이어서 수정하려면 DocumentPath로 지정하십시오.'
}
if ($destination -eq $source) {
    # Detect a live editing session before preparing a replacement.
    try { $lock = [IO.File]::Open($source, 'Open', 'ReadWrite', 'None'); $lock.Dispose() }
    catch { throw '문서가 열려 있습니다. 수정본을 저장하고 닫은 뒤 다시 실행하십시오.' }
}
if ($mapping -eq $source -or $mapping -eq $destination) { throw 'Markdown과 HWPX 경로는 달라야 합니다.' }
$target = ''
if (!$cellMode) {
    $target = $TargetText.Trim() -replace '^\s*[-◦•]\s*', ''
    if (!$target) { throw '대상 설명을 지정하십시오.' }
}
$hasMapValue = $PSBoundParameters.ContainsKey('MapValue')
if ($hasMapValue -and $MapValue -match '[\r\n]') { throw '목록 값은 한 줄이어야 합니다.' }

$lines = @()
if (Test-Path -LiteralPath $mapping) { $lines = @(Get-Content -LiteralPath $mapping -Encoding UTF8) }
if ($lines | Where-Object { $_ -match ('^' + [regex]::Escape($Key) + ':') }) {
    throw "Markdown에 이미 키 '$Key'가 있습니다. 기존 항목을 확인하십시오."
}

$tempDoc = Join-Path ([IO.Path]::GetDirectoryName($destination)) ([IO.Path]::GetRandomFileName())
$tempMap = Join-Path ([IO.Path]::GetDirectoryName($mapping)) ([IO.Path]::GetRandomFileName())
$backupDoc = "$tempDoc.backup"
$backupMap = "$tempMap.backup"
$committedDoc = $false
$committedMap = $false
$hadMapping = Test-Path -LiteralPath $mapping
try {
    # A separate output can be generated from a readable but locked source.
    $inputStream = [IO.File]::Open($source, 'Open', 'Read', 'ReadWrite')
    try {
        $outputStream = [IO.File]::Create($tempDoc)
        try { $inputStream.CopyTo($outputStream) } finally { $outputStream.Dispose() }
    } finally { $inputStream.Dispose() }

    $archive = [IO.Compression.ZipFile]::Open($tempDoc, 'Update')
    try {
        $header = Read-ZipXml $archive.GetEntry('Contents/header.xml')
        $hn = Get-NamespaceManager $header 'hh' $headerNs
        $font = $header.SelectSingleNode('//hh:fontface[@lang="HANGUL"]/hh:font[@face="휴먼명조"]', $hn)
        if (!$font) { throw '휴먼명조 글꼴 정의가 없습니다. 한글에서 휴먼명조 12pt 서식을 준비하십시오.' }
        $styles = @($header.SelectNodes('//hh:charPr[@height="1200"]', $hn) | Where-Object { $_.fontRef.hangul -eq $font.id })
        $normalStyles = @($styles | Where-Object { $_.textColor -eq '#000000' -and !$_.SelectSingleNode('hh:bold|hh:italic', $hn) })
        if (!$normalStyles.Count) { throw '휴먼명조 12pt 일반 글자 모양이 없습니다. 한글에서 해당 서식을 준비하십시오.' }
        $promptStyles = @($styles | Where-Object { $_.textColor -eq '#FF0000' -and $_.SelectSingleNode('hh:italic', $hn) })

        $candidates = @()
        $usedIds = [Collections.Generic.HashSet[string]]::new()
        $sections = @($archive.Entries | Where-Object FullName -match '^Contents/section\d+\.xml$')
        foreach ($entry in $sections) {
            $xml = Read-ZipXml $entry
            $pn = Get-NamespaceManager $xml 'hp' $paragraphNs
            foreach ($field in $xml.SelectNodes('//hp:fieldBegin', $pn)) {
                if ($field.name -eq $Key) { throw "문서에 이미 키 '$Key'가 있습니다." }
            }
            foreach ($node in $xml.SelectNodes('//*[@id]')) { [void]$usedIds.Add($node.GetAttribute('id')) }
            if ($cellMode) {
                $tables = @($xml.SelectNodes('//hp:tbl[@id="'+$TableId+'"]', $pn))
                foreach ($table in $tables) {
                    $cell = $table.SelectSingleNode('hp:tr/hp:tc[hp:cellAddr[@rowAddr="'+$Row+'" and @colAddr="'+$Column+'"]]', $pn)
                    if (!$cell) { throw "표 $TableId 의 셀 ($Row,$Column)이 없습니다." }
                    $paragraphs = @($cell.SelectNodes('hp:subList/hp:p', $pn))
                    if (!$paragraphs.Count) { throw '셀에 문단이 없습니다.' }
                    if ($hasParagraphIndex) {
                        if ($ParagraphIndex -ge $paragraphs.Count) { throw '지정한 문단 번호가 셀 범위를 벗어납니다.' }
                        $paragraphs = @($paragraphs[$ParagraphIndex])
                    }
                    foreach ($p in $paragraphs) {
                        if ($p.SelectSingleNode('hp:run/*[not(self::hp:t)] | hp:run/hp:t/*[not(self::hp:fwSpace)]', $pn)) {
                            throw '대상 셀 문단에 표·그림·필드 등 개체가 있습니다. 안전한 텍스트 문단만 ParagraphIndex로 지정하십시오.'
                        }
                    }
                    $first = $paragraphs[0]
                    $text = (@($paragraphs | ForEach-Object { ($_.SelectNodes('hp:run/hp:t', $pn) | ForEach-Object InnerText) -join '' }) -join ' ')
                    $candidates += [pscustomobject]@{ Entry=$entry; Xml=$xml; Paragraph=$first; Runs=@($first.SelectNodes('hp:run', $pn)); Text=$text; ExtraParagraphs=@($paragraphs | Select-Object -Skip 1); Table=$table; Namespace=$pn }
                }
                continue
            }
            foreach ($p in $xml.SelectNodes('//hp:p', $pn)) {
                $runs = @($p.SelectNodes('hp:run', $pn))
                if (!$runs.Count) { continue }
                # Only plain text runs, with optional full-width spacing, are eligible.
                if ($p.SelectSingleNode('hp:run/*[not(self::hp:t)] | hp:run/hp:t/*[not(self::hp:fwSpace)]', $pn)) { continue }
                $text = ($runs | ForEach-Object { $_.InnerText }) -join ''
                if (($text.Trim() -replace '^\s*[-◦•]\s*', '') -ceq $target) {
                    $candidates += [pscustomobject]@{ Entry=$entry; Xml=$xml; Paragraph=$p; Runs=$runs; Text=$text; ExtraParagraphs=@() }
                }
            }
        }
        if ($candidates.Count -ne 1) { throw "대상 문단 일치 수: $($candidates.Count). 정확한 항목을 확인하십시오." }
        $match = $candidates[0]
        $value = $match.Text.Trim() -replace '^\s*[-◦•]\s*', ''
        if ($hasMapValue) { $value = $MapValue }
        if ($value -match '[\r\n]') { throw '목록 값은 한 줄이어야 합니다.' }
        $normal = $null
        if ($match.Runs.Count) { $normal = $normalStyles | Where-Object { $_.id -eq $match.Runs[0].charPrIDRef } | Select-Object -First 1 }
        if (!$normal) { $normal = $normalStyles[0] }
        $prompt = $promptStyles | Select-Object -First 1
        if (!$prompt) { $prompt = $normal }
        $id = [string](Get-Random -Minimum 100000000 -Maximum 2000000000)
        while ($usedIds.Contains($id)) { $id = [string](Get-Random -Minimum 100000000 -Maximum 2000000000) }
        # %clk is the Hancom click-here control type identifier, shared by fields.
        $fieldId = '627272811'
        $payload = "Direction:wstring:$($Key.Length):$Key HelpState:wstring:0: "
        $command = "Clickhere:set:$($payload.Length):$payload "
        $escapedKey = [Security.SecurityElement]::Escape($Key)
        $escapedCommand = [Security.SecurityElement]::Escape($command)
        $prefix = ''
        if (!$RemoveBullet -and $match.Text -match '^(\s*[-◦•]\s*)') {
            $prefix = '<hp:run charPrIDRef="' + $normal.id + '"><hp:t>' + [Security.SecurityElement]::Escape($Matches[1]) + '</hp:t></hp:run>'
        }
        $fragment = $match.Xml.CreateDocumentFragment()
        $fragment.InnerXml = @"
<wrapper xmlns:hp="$paragraphNs">$prefix<hp:run charPrIDRef="$($normal.id)"><hp:ctrl><hp:fieldBegin id="$id" type="CLICK_HERE" name="$escapedKey" editable="1" dirty="0" zorder="-1" fieldid="$fieldId" metaTag=""><hp:parameters cnt="3" name=""><hp:integerParam name="Prop">9</hp:integerParam><hp:stringParam name="Command" xml:space="preserve">$escapedCommand</hp:stringParam><hp:stringParam name="Direction">$escapedKey</hp:stringParam></hp:parameters></hp:fieldBegin></hp:ctrl></hp:run><hp:run charPrIDRef="$($prompt.id)"><hp:t>$escapedKey</hp:t></hp:run><hp:run charPrIDRef="$($normal.id)"><hp:ctrl><hp:fieldEnd beginIDRef="$id" fieldid="$fieldId"/></hp:ctrl><hp:t/></hp:run></wrapper>
"@
        $anchor = $match.Runs | Select-Object -First 1
        if (!$anchor) { $anchor = $match.Paragraph.FirstChild }
        foreach ($newRun in @($fragment.FirstChild.ChildNodes)) {
            [void]$match.Paragraph.InsertBefore($newRun, $anchor)
        }
        foreach ($run in $match.Runs) { [void]$match.Paragraph.RemoveChild($run) }
        foreach ($p in $match.ExtraParagraphs) { [void]$p.ParentNode.RemoveChild($p) }
        if ($fillSequence) {
            $pn = $match.Namespace
            $seqCell = $match.Table.SelectSingleNode('hp:tr/hp:tc[hp:cellAddr[@rowAddr="'+$Row+'" and @colAddr="'+$SequenceColumn+'"]]', $pn)
            if (!$seqCell) { throw '지정한 행의 순번 셀이 없습니다.' }
            $seqParagraphs = @($seqCell.SelectNodes('hp:subList/hp:p', $pn))
            if ($seqParagraphs.Count -ne 1 -or $seqCell.SelectSingleNode('hp:subList/hp:p/hp:run/*[not(self::hp:t)]', $pn)) { throw '순번 셀은 일반 텍스트 한 문단이어야 합니다.' }
            $seqText = $seqCell.InnerText.Trim()
            $number = [string]($Row - $SequenceStartRow + 1)
            if ($seqText -match '^(\.{2,}|…)?$') {
                $seqRuns = @($seqParagraphs[0].SelectNodes('hp:run', $pn))
                if ($seqRuns.Count -ne 1) { throw '순번 셀의 글자 모양을 확인하십시오.' }
                $seqRun = $seqRuns[0]
                $textNode = $seqRun.SelectSingleNode('hp:t', $pn)
                if (!$textNode) { $textNode = $match.Xml.CreateElement('hp', 't', $paragraphNs); [void]$seqRun.AppendChild($textNode) }
                $textNode.InnerText = $number
            } elseif ($seqText -ne $number) { throw "순번 $seqText 와 예상 순번 $number 가 일치하지 않습니다. 표의 시작 행을 확인하십시오." }
        }
        Write-ZipXml $archive $match.Entry $match.Xml
    } finally { $archive.Dispose() }

    [IO.File]::WriteAllLines($tempMap, [string[]]($lines + "${Key}:$value"), $utf8)

    Publish-File $tempDoc $destination $backupDoc ($destination -eq $source)
    $committedDoc = $true
    Publish-File $tempMap $mapping $backupMap $hadMapping
    $committedMap = $true

    [pscustomobject]@{ Document=$destination; Mapping=$mapping; Key=$Key; Value=$value; Font='휴먼명조'; Points=12; FieldId=$id }
} catch {
    if ($committedDoc -and !$committedMap) {
        if ($destination -eq $source) { [IO.File]::Copy($backupDoc, $destination, $true) }
        else { [IO.File]::Delete($destination) }
    }
    throw
} finally {
    foreach ($file in @($tempDoc, $tempMap, $backupDoc, $backupMap)) {
        if (Test-Path -LiteralPath $file) { Remove-Item -LiteralPath $file }
    }
}
