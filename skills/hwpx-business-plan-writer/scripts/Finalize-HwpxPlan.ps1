[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$DocumentPath,
    [Parameter(Mandatory)][string]$GuidancePath,
    [Parameter(Mandatory)][string]$OutputPath,
    [switch]$CompactCaptionSpacing,
    [string[]]$CaptionPageBreak,
    [string[]]$CaptionFlow
)

$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem
$source=(Resolve-Path -LiteralPath $DocumentPath).Path
$output=$ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputPath)
if ($source -eq $output -or (Test-Path -LiteralPath $output)) {throw '새 출력 경로를 지정하십시오.'}
$captionTargets=@($CaptionPageBreak | Where-Object {$_}) + @($CaptionFlow | Where-Object {$_})
if ($captionTargets | Group-Object | Where-Object Count -gt 1) {throw '캡션 쪽 나누기 설정이 중복됩니다.'}
$guidance=Get-Content -LiteralPath $GuidancePath -Raw -Encoding UTF8
$privacyMatch=[regex]::Match($guidance,'(?ms)<!-- HWPX guidance paragraph: team-privacy -->\s*(.*?)(?=^## |\z)')
if (!$privacyMatch.Success) {throw 'Markdown에 팀 구성 개인정보 작성 안내 원문이 필요합니다.'}
$privacy=$privacyMatch.Groups[1].Value -replace '\s',''

function Read-Xml($entry) {
    $reader=[IO.StreamReader]::new($entry.Open())
    try {$xml=[Xml.XmlDocument]::new();$xml.PreserveWhitespace=$true;$xml.LoadXml($reader.ReadToEnd());return ,$xml}
    finally {$reader.Dispose()}
}

function Get-ParagraphText($paragraph) {
    return (($paragraph.SelectNodes('./*[local-name()="run"]/*[local-name()="t"]') | ForEach-Object InnerText) -join '')
}

function Test-EmptyParagraph($paragraph) {
    if (!$paragraph -or $paragraph.LocalName -ne 'p' -or $paragraph.pageBreak -eq '1' -or $paragraph.columnBreak -eq '1') {return $false}
    return !($paragraph.SelectNodes('./*[local-name()="run"]/*') | Where-Object { $_.LocalName -ne 't' -or $_.InnerText.Trim() -or $_.SelectSingleNode('./*') })
}

$stream=[IO.File]::Open($source,'Open','Read','ReadWrite')
try {$target=[IO.File]::Open($output,'CreateNew');try{$stream.CopyTo($target)}finally{$target.Dispose()}}
finally {$stream.Dispose()}
$removedPrivacy=0;$removedBlank=0;$movedCaptions=@()
try {
    $archive=[IO.Compression.ZipFile]::Open($output,'Update')
    try {
        foreach ($entry in @($archive.Entries | Where-Object FullName -match '^Contents/section\d+\.xml$')) {
            $xml=Read-Xml $entry
            $beforeFields=@($xml.SelectNodes('//*[local-name()="fieldBegin" or local-name()="fieldEnd"]') | ForEach-Object OuterXml)
            $beforeTables=@($xml.SelectNodes('//*[local-name()="tbl"]') | ForEach-Object OuterXml)
            $changed=$false
            foreach ($p in @($xml.DocumentElement.SelectNodes('./*[local-name()="p"]'))) {
                $text=(Get-ParagraphText $p) -replace '\s',''
                if ($text -ne $privacy) {continue}
                if ($p.SelectSingleNode('./*[local-name()="run"]/*[not(local-name()="t")]') -or $p.pageBreak -eq '1' -or $p.columnBreak -eq '1') {throw '개인정보 안내 문단 안에 보존할 개체 또는 쪽 나누기가 있습니다.'}
                [void]$p.ParentNode.RemoveChild($p);$removedPrivacy++;$changed=$true
            }
            if ($CompactCaptionSpacing) {
                # Trim extra empty top-level paragraphs immediately before standalone table captions or a table with its own caption.
                foreach ($p in @($xml.DocumentElement.SelectNodes('./*[local-name()="p"]'))) {
                    $text=(Get-ParagraphText $p).Trim()
                    $table=$p.SelectSingleNode('./*[local-name()="run"]/*[local-name()="tbl"]')
                    $captionTable=$table -and $table.SelectSingleNode('./*[local-name()="caption"]')
                    if ($text -notmatch '^<\s*(사업추진 일정|[12]단계 정부지원사업비|팀 구성|협력 기관 현황)' -and !$captionTable) {continue}
                    $blank=$p.PreviousSibling
                    if (!(Test-EmptyParagraph $blank)) {continue}
                    $previous=$blank.PreviousSibling
                    while (Test-EmptyParagraph $previous) {
                        $next=$previous.PreviousSibling
                        [void]$previous.ParentNode.RemoveChild($previous);$removedBlank++;$changed=$true
                        $previous=$next
                    }
                }
            }
            # Only captions confirmed by page inspection receive a page-flow adjustment.
            foreach ($p in @($xml.DocumentElement.SelectNodes('./*[local-name()="p"]'))) {
                $text=(Get-ParagraphText $p).Trim()
                if ($text -notin $captionTargets) {continue}
                $next=$p.NextSibling
                while (Test-EmptyParagraph $next) {$next=$next.NextSibling}
                if ($text -notmatch '^<.+>$' -or !$next -or !$next.SelectSingleNode('./*[local-name()="run"]/*[local-name()="tbl"]')) {throw "표 바로 앞 캡션 확인 실패: $text"}
                $pageBreak=if ($text -in $CaptionPageBreak) {'1'} else {'0'}
                $p.SetAttribute('pageBreak',$pageBreak)
                foreach ($cache in @($p.SelectNodes('./*[local-name()="linesegarray"]'))) {[void]$p.RemoveChild($cache)}
                $movedCaptions+=$text;$changed=$true
            }
            if ($changed) {
                if ((Compare-Object $beforeFields @($xml.SelectNodes('//*[local-name()="fieldBegin" or local-name()="fieldEnd"]') | ForEach-Object OuterXml)) -or
                    (Compare-Object $beforeTables @($xml.SelectNodes('//*[local-name()="tbl"]') | ForEach-Object OuterXml))) {throw '필드 또는 데이터 표 변경 감지.'}
                $name=$entry.FullName;$entry.Delete()
                $writer=[IO.StreamWriter]::new($archive.CreateEntry($name).Open(),[Text.UTF8Encoding]::new($false))
                try {$xml.Save($writer)} finally {$writer.Dispose()}
            }
        }
        if ($captionTargets.Count -and (Compare-Object $captionTargets @($movedCaptions))) {throw '캡션 쪽 나누기 대상 불일치.'}
    } finally {$archive.Dispose()}
} catch {Remove-Item -LiteralPath $output;throw}
[pscustomobject]@{Output=$output;RemovedPrivacy=$removedPrivacy;RemovedBlankParagraphs=$removedBlank;MovedCaptions=$movedCaptions}
