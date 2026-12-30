[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$DocumentPath,
    [Parameter(Mandatory)][string]$GuidancePath,
    [Parameter(Mandatory)][string]$OutputPath
)

$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem
$source=(Resolve-Path -LiteralPath $DocumentPath).Path
$output=$ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputPath)
if ($source -eq $output -or (Test-Path -LiteralPath $output)) { throw '기존 파일과 다른 새 출력 경로를 지정하십시오.' }
$guidance=Get-Content -LiteralPath $GuidancePath -Raw -Encoding UTF8
$saved=@{}
foreach ($match in [regex]::Matches($guidance,'(?ms)<!-- HWPX table ID: (\d+) -->\s*(.*?)(?=^## |\z)')) {
    $saved[$match.Groups[1].Value]=($match.Groups[2].Value -replace '\s','')
}
if (!$saved.Count) { throw '안내 목록에 표 ID와 원문이 없습니다.' }

function Read-Xml($entry) {
    $reader=[IO.StreamReader]::new($entry.Open())
    try { $xml=[Xml.XmlDocument]::new(); $xml.PreserveWhitespace=$true; $xml.LoadXml($reader.ReadToEnd()); return ,$xml }
    finally { $reader.Dispose() }
}

function Get-Text($node) {
    return (($node.SelectNodes('.//*[local-name()="t"]') | ForEach-Object InnerText) -join '')
}

$stream=[IO.File]::Open($source,'Open','Read','ReadWrite')
try { $target=[IO.File]::Open($output,'CreateNew'); try {$stream.CopyTo($target)} finally {$target.Dispose()} }
finally {$stream.Dispose()}
$removed=@()
try {
    $archive=[IO.Compression.ZipFile]::Open($output,'Update')
    try {
        $header=Read-Xml $archive.GetEntry('Contents/header.xml')
        $dashed=@($header.SelectNodes('//*[local-name()="borderFill"]') | Where-Object {
            $sides=@($_.ChildNodes | Where-Object LocalName -in @('leftBorder','rightBorder','topBorder','bottomBorder'))
            $sides.Count -eq 4 -and @($sides | Where-Object type -ne 'DASH').Count -eq 0
        } | ForEach-Object id)
        foreach ($entry in @($archive.Entries | Where-Object FullName -match '^Contents/section\d+\.xml$')) {
            $xml=Read-Xml $entry
            $originalFields=@($xml.SelectNodes('//*[local-name()="fieldBegin"]') | ForEach-Object OuterXml)
            $tables=@($xml.SelectNodes('//*[local-name()="tbl"]'))
            $changed=$false
            foreach ($table in $tables) {
                $id=[string]$table.id
                if (!$saved.ContainsKey($id)) {continue}
                $cells=@($table.SelectNodes('./*[local-name()="tr"]/*[local-name()="tc"]'))
                if ($cells.Count -ne 1 -or ($cells[0].borderFillIDRef -notin $dashed -and $table.borderFillIDRef -notin $dashed)) {throw "점선 안내 표 구조 변경: $id"}
                if ($table.SelectSingleNode('.//*[local-name()="fieldBegin" or local-name()="pic" or local-name()="tbl"]')) {throw "안내 박스에 보존할 개체가 포함됨: $id"}
                if (((Get-Text $table) -replace '\s','') -ne $saved[$id]) {throw "안내 원문과 Markdown 불일치: $id"}
                $run=$table.ParentNode; $paragraph=$run.ParentNode
                [void]$run.RemoveChild($table)
                if ($paragraph.LocalName -eq 'p') {
                    $content=@($paragraph.SelectNodes('./*[local-name()="run"]/*') | Where-Object { $_.LocalName -ne 't' -or $_.InnerText.Trim() })
                    $siblings=@($paragraph.ParentNode.SelectNodes('./*[local-name()="p"]'))
                    if (!$content.Count -and $siblings.Count -gt 1 -and $paragraph.pageBreak -ne '1' -and $paragraph.columnBreak -ne '1') {
                        [void]$paragraph.ParentNode.RemoveChild($paragraph)
                    } else {
                        foreach ($cache in @($paragraph.SelectNodes('./*[local-name()="linesegarray"]'))) {[void]$paragraph.RemoveChild($cache)}
                    }
                }
                $removed+=$id; $changed=$true
            }
            if ($changed) {
                $afterFields=@($xml.SelectNodes('//*[local-name()="fieldBegin"]') | ForEach-Object OuterXml)
                if (Compare-Object $originalFields $afterFields) {throw '기존 필드 변경 감지'}
                $name=$entry.FullName; $entry.Delete()
                $writer=[IO.StreamWriter]::new($archive.CreateEntry($name).Open(),[Text.UTF8Encoding]::new($false))
                try {$xml.Save($writer)} finally {$writer.Dispose()}
            }
        }
        if (Compare-Object @($saved.Keys) $removed) {throw '기록된 안내 박스를 모두 찾지 못했습니다.'}
    } finally {$archive.Dispose()}
} catch {
    Remove-Item -LiteralPath $output
    throw
}
[pscustomobject]@{Output=$output;RemovedBoxes=$removed.Count;TableIds=$removed}
