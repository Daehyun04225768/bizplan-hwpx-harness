[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$DocumentPath,
    [Parameter(Mandatory)][string]$MappingPath,
    [Parameter(Mandatory)][string]$ValuesPath,
    [Parameter(Mandatory)][string]$OutputPath,
    [switch]$AllowPartial
)

$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem
$source=(Resolve-Path -LiteralPath $DocumentPath).Path
$output=$ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputPath)
if ($source -eq $output -or (Test-Path -LiteralPath $output)) {throw '기존 파일과 다른 출력 경로를 지정하십시오.'}
$values=Get-Content -LiteralPath $ValuesPath -Raw -Encoding UTF8 | ConvertFrom-Json -AsHashtable
if ($values -isnot [System.Collections.IDictionary] -or !$values.Count) {throw 'ValuesPath는 키와 문자열 값으로 구성된 JSON 객체여야 합니다.'}
$mapKeys=@(Get-Content -LiteralPath $MappingPath -Encoding UTF8 | Where-Object {$_ -match ':'} | ForEach-Object {($_ -split ':',2)[0]})
if ($mapKeys | Group-Object | Where-Object Count -gt 1) {throw 'Markdown 키가 중복됩니다.'}
foreach ($key in $values.Keys) {
    if ($key -notin $mapKeys -or $values[$key] -isnot [string] -or !$values[$key].Trim()) {throw "누름틀 키 또는 값 오류: $key"}
}
if (!$AllowPartial -and (Compare-Object $mapKeys @($values.Keys))) {throw '전체 입력 모드에서는 Markdown의 모든 키에 값이 필요합니다.'}

function Read-Xml($entry) {
    $r=[IO.StreamReader]::new($entry.Open())
    try {$x=[Xml.XmlDocument]::new();$x.PreserveWhitespace=$true;$x.LoadXml($r.ReadToEnd());return ,$x}
    finally {$r.Dispose()}
}

function Get-FieldTextNodes($field) {
    $ctrl=$field.ParentNode;$paragraph=$ctrl.ParentNode.ParentNode
    $nodes=@($paragraph.SelectNodes('./*[local-name()="run"]/*'))
    $begin=[array]::IndexOf($nodes,$ctrl)
    if ($begin -lt 0) {throw "필드 시작 위치 오류: $($field.name)"}
    $textNodes=@()
    for ($i=$begin+1;$i -lt $nodes.Count;$i++) {
        $node=$nodes[$i]
        if ($node.SelectSingleNode('./*[local-name()="fieldEnd" and @beginIDRef="'+$field.id+'"]')) {
            if (!$textNodes.Count) {throw "필드 입력 텍스트 없음: $($field.name)"}
            return $textNodes
        }
        if ($node.LocalName -ne 't') {throw "필드 내부에 별도 개체가 있습니다: $($field.name)"}
        $textNodes+=$node
    }
    throw "필드 종료를 찾을 수 없습니다: $($field.name)"
}

function Read-FieldValue($field) {
    $parts=foreach ($node in @(Get-FieldTextNodes $field)) {
        foreach ($child in $node.ChildNodes) {
            if ($child.LocalName -eq 'lineBreak') {"`n"} else {$child.InnerText}
        }
    }
    return ($parts -join '')
}

$stream=[IO.File]::Open($source,'Open','Read','ReadWrite')
try {$target=[IO.File]::Open($output,'CreateNew');try{$stream.CopyTo($target)}finally{$target.Dispose()}}
finally {$stream.Dispose()}
$keys=@();$written=@()
try {
    $archive=[IO.Compression.ZipFile]::Open($output,'Update')
    try {
        $header=Read-Xml $archive.GetEntry('Contents/header.xml')
        foreach ($entry in @($archive.Entries | Where-Object FullName -match '^Contents/section\d+\.xml$')) {
            $xml=Read-Xml $entry;$changed=$false
            foreach ($field in @($xml.SelectNodes('//*[local-name()="fieldBegin" and @type="CLICK_HERE"]'))) {
                $key=[string]$field.name;$keys+=$key
                if (!$values.Contains($key)) {continue}
                $beginRun=$field.ParentNode.ParentNode;$paragraph=$beginRun.ParentNode
                $styleId=[string]$beginRun.charPrIDRef
                $style=$header.SelectSingleNode('//*[local-name()="charPr" and @id="'+$styleId+'"]')
                if (!$style -or $style.height -ne '1200' -or $style.textColor -ne '#000000' -or $style.SelectSingleNode('./*[local-name()="italic"]')) {throw "입력 글자 모양 확인 필요: $key"}
                $fontId=$style.SelectSingleNode('./*[local-name()="fontRef"]').hangul
                $font=$header.SelectSingleNode('//*[local-name()="fontface" and @lang="HANGUL"]/*[local-name()="font" and @id="'+$fontId+'"]')
                if (!$font -or $font.face -notmatch '휴먼\s*명조') {throw "휴먼명조 글꼴 확인 필요: $key"}
                $textNodes=@(Get-FieldTextNodes $field)
                if ($key -match '^[12]단계근거\d+$') {
                    # The original blank budget row can lack the bullet used by the other grounds cells.
                    $prefixNodes=@($paragraph.SelectNodes('./*[local-name()="run"]/*'))
                    $prefixEnd=[array]::IndexOf($prefixNodes,$field.ParentNode)
                    $prefix=($prefixNodes | Select-Object -First $prefixEnd | Where-Object LocalName -eq 't' | ForEach-Object InnerText) -join ''
                    if (!$prefix.Trim()) {
                        $bullet=$xml.CreateElement('hp','t',$beginRun.NamespaceURI)
                        $bullet.InnerText=' • '
                        [void]$beginRun.InsertBefore($bullet,$field.ParentNode)
                    }
                }
                foreach ($node in $textNodes) {
                    $node.ParentNode.SetAttribute('charPrIDRef',$styleId)
                    while ($node.FirstChild) {[void]$node.RemoveChild($node.FirstChild)}
                }
                $expected=$values[$key] -replace '\r\n?',"`n"
                $lines=$expected.Split("`n")
                for ($i=0;$i -lt $lines.Count;$i++) {
                    if ($i -gt 0) {[void]$textNodes[0].AppendChild($xml.CreateElement('hp','lineBreak',$textNodes[0].NamespaceURI))}
                    [void]$textNodes[0].AppendChild($xml.CreateTextNode($lines[$i]))
                }
                $field.SetAttribute('dirty','1')
                if ((Read-FieldValue $field) -cne $expected) {throw "입력값 검증 실패: $key"}
                foreach ($cache in @($paragraph.SelectNodes('./*[local-name()="linesegarray"]'))) {[void]$paragraph.RemoveChild($cache)}
                $written+=$key;$changed=$true
            }
            if ($changed) {
                $name=$entry.FullName;$entry.Delete()
                $writer=[IO.StreamWriter]::new($archive.CreateEntry($name).Open(),[Text.UTF8Encoding]::new($false))
                try {$xml.Save($writer)} finally {$writer.Dispose()}
            }
        }
        if (($keys | Group-Object | Where-Object Count -gt 1) -or (Compare-Object $mapKeys $keys) -or (Compare-Object @($values.Keys) $written)) {throw 'HWPX, Markdown, JSON 키 검증 실패.'}
    } finally {$archive.Dispose()}
} catch {Remove-Item -LiteralPath $output;throw}
[pscustomobject]@{Output=$output;FieldCount=$keys.Count;FilledCount=$written.Count}
