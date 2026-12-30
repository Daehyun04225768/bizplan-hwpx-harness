# Grow an existing business-plan input table and install unique fields in added rows.
[CmdletBinding(DefaultParameterSetName='Count')]
param(
    [Parameter(Mandatory)][string]$DocumentPath,
    [Parameter(Mandatory)][string]$MappingPath,
    [Parameter(Mandatory)][ValidateSet('일반현황','협약기간일정','1단계사업비','2단계사업비','전체사업일정','팀구성','협력기관')][string]$TableName,
    [Parameter(Mandatory, ParameterSetName='Count')][ValidateRange(1,1000)][int]$RowCount,
    [Parameter(Mandatory, ParameterSetName='Data')][string]$RowsJson,
    [ValidatePattern('^\d+$')][string]$TableId,
    [switch]$ExactRows
)

$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem
$hp='http://www.hancom.co.kr/hwpml/2011/paragraph'
$utf8=[Text.UTF8Encoding]::new($false)
$schema=@{
    '일반현황'=@{Id='1761661176'; Start=5; Footer=0; Sequence=0; Columns=[ordered]@{'1'='직위';'2'='담당업무';'4'='보유역량';'7'='상태'}}
    '협약기간일정'=@{Id='1767036817'; Start=1; Footer=0; Sequence=0; Columns=[ordered]@{'1'='추진내용';'2'='추진기간';'3'='세부내용'}}
    '1단계사업비'=@{Id='1768558204'; Start=1; Footer=1; Sequence=$null; Bullet=1; Columns=[ordered]@{'0'='1단계비목';'1'='1단계근거';'2'='1단계금액'}; Total='1단계합계'}
    '2단계사업비'=@{Id='1768558206'; Start=1; Footer=1; Sequence=$null; Bullet=1; Columns=[ordered]@{'0'='2단계비목';'1'='2단계근거';'2'='2단계금액'}; Total='2단계합계'}
    '전체사업일정'=@{Id='1761661208'; Start=1; Footer=0; Sequence=0; Columns=[ordered]@{'1'='전체추진내용';'2'='전체추진기간';'3'='전체세부내용'}}
    '팀구성'=@{Id='1761661213'; Start=1; Footer=0; Sequence=0; Columns=[ordered]@{'1'='팀직위';'2'='팀업무';'3'='팀역량';'4'='팀상태'}}
    '협력기관'=@{Id='1761661215'; Start=1; Footer=0; Sequence=0; Columns=[ordered]@{'1'='파트너명';'2'='파트너역량';'3'='협업방안';'4'='협력시기'}}
}[$TableName]
if (!$TableId) { $TableId=$schema.Id }
if ($PSCmdlet.ParameterSetName -eq 'Data') {
    $records=ConvertFrom-Json -InputObject $RowsJson -NoEnumerate
    if ($records -isnot [array] -or $records.Count -lt 1 -or $records.Count -gt 1000) { throw 'RowsJson에는 1~1000개의 행 데이터 배열을 지정하십시오.' }
    $RowCount=$records.Count
}

function Read-Xml($Entry) {
    $reader=[IO.StreamReader]::new($Entry.Open())
    try { $xml=[Xml.XmlDocument]::new();$xml.PreserveWhitespace=$true;$xml.LoadXml($reader.ReadToEnd());return ,$xml }
    finally { $reader.Dispose() }
}

function Get-Ns($Xml) {
    $manager=[Xml.XmlNamespaceManager]::new($Xml.NameTable)
    $manager.AddNamespace('hp',$hp)
    return ,$manager
}

function Find-Cell($Table,$Row,$Column,$Ns) {
    return ,$Table.SelectSingleNode('hp:tr/hp:tc[hp:cellAddr[@rowAddr="'+$Row+'" and @colAddr="'+$Column+'"]]',$Ns)
}

function Set-Sequence($Cell,$Number,$Ns,$Xml) {
    if (!$Cell) { throw '순번 셀을 찾지 못했습니다.' }
    $paragraphs=@($Cell.SelectNodes('hp:subList/hp:p',$Ns))
    if ($paragraphs.Count -ne 1 -or $paragraphs[0].SelectSingleNode('hp:run/*[not(self::hp:t)]',$Ns)) { throw '순번 셀이 일반 텍스트 한 문단이 아닙니다.' }
    $run=$paragraphs[0].SelectSingleNode('hp:run',$Ns)
    if (!$run) { throw '순번 글자 모양이 없습니다.' }
    $text=$run.SelectSingleNode('hp:t',$Ns)
    if (!$text) { $text=$Xml.CreateElement('hp','t',$hp);[void]$run.AppendChild($text) }
    $text.InnerText=[string]$Number
}

function Reset-InputCell($Cell,$Prefix,$Ns,$Xml) {
    # Only the cloned row is cleared. Its field's normal text style is retained.
    $fields=@($Cell.SelectNodes('hp:subList/hp:p/hp:run/hp:ctrl/hp:fieldBegin[@type="CLICK_HERE"]',$Ns))
    if ($fields.Count -ne 1) { throw '복제할 입력 셀에 고유 누름틀 하나가 필요합니다.' }
    $normal=$fields[0].ParentNode.ParentNode.charPrIDRef
    $paragraph=$fields[0].ParentNode.ParentNode.ParentNode.CloneNode($false)
    $paragraph.SetAttribute('id','0')
    $paragraph.SetAttribute('pageBreak','0')
    $run=$Xml.CreateElement('hp','run',$hp)
    $run.SetAttribute('charPrIDRef',$normal)
    if ($Prefix) { $text=$Xml.CreateElement('hp','t',$hp);$text.InnerText=$Prefix;[void]$run.AppendChild($text) }
    [void]$paragraph.AppendChild($run)
    $list=$Cell.SelectSingleNode('hp:subList',$Ns)
    foreach ($old in @($list.SelectNodes('hp:p',$Ns))) { [void]$list.RemoveChild($old) }
    [void]$list.AppendChild($paragraph)
}

function Get-FieldTextNodes($Field,$Ns) {
    $nodes=@($Field.ParentNode.ParentNode.ParentNode.SelectNodes('hp:run/*',$Ns))
    $start=[array]::IndexOf($nodes,$Field.ParentNode)
    $texts=@()
    for($i=$start+1;$i -lt $nodes.Count;$i++) {
        if($nodes[$i].SelectSingleNode('hp:fieldEnd[@beginIDRef="'+$Field.id+'"]',$Ns)){return $texts}
        if($nodes[$i].LocalName -ne 't'){throw "필드 내용 구조 오류: $($Field.name)"}
        $texts+=$nodes[$i]
    }
    throw "필드 종료 누락: $($Field.name)"
}

function Update-BudgetTotal($Table,$Schema,$Count,$Ns) {
    $total=[decimal]0
    for($i=1;$i -le $Count;$i++){
        $cell=Find-Cell $Table ($Schema.Start+$i-1) 2 $Ns
        $field=$cell.SelectSingleNode('.//hp:fieldBegin[@name="'+$Schema.Columns['2']+$i+'"]',$Ns)
        if(!$field){throw '금액 누름틀 누락'}
        if($field.dirty -eq '0'){continue}
        $value=(@(Get-FieldTextNodes $field $Ns)|ForEach-Object InnerText)-join ''
        if($value -notmatch '^\s*(\d+|\d{1,3}(,\d{3})+)\s*$'){throw "금액 형식 확인 필요: $value"}
        $total+=[decimal]($value -replace '[,\s]','')
    }
    $field=$Table.SelectSingleNode('.//hp:fieldBegin[@name="'+$Schema.Total+'"]',$Ns)
    $texts=@(Get-FieldTextNodes $field $Ns)
    if(!$texts.Count){throw '합계 입력란이 없습니다.'}
    foreach($node in $texts){$node.InnerText='';$node.ParentNode.SetAttribute('charPrIDRef',$field.ParentNode.ParentNode.charPrIDRef)}
    $texts[0].InnerText=$total.ToString('N0',[Globalization.CultureInfo]::InvariantCulture)
    $field.SetAttribute('dirty','1')
    $p=$field.ParentNode.ParentNode.ParentNode
    foreach($cache in @($p.SelectNodes('hp:linesegarray',$Ns))){[void]$p.RemoveChild($cache)}
    return $texts[0].InnerText
}

$doc=(Get-Item -LiteralPath $DocumentPath).FullName
$mapping=(Get-Item -LiteralPath $MappingPath).FullName
if ([IO.Path]::GetExtension($doc) -ne '.hwpx' -or $doc -eq $mapping) { throw '기존 누름틀 HWPX과 별도 Markdown 파일을 지정하십시오.' }
try { $lock=[IO.File]::Open($doc,'Open','ReadWrite','None');$lock.Dispose() } catch { throw '문서를 저장하고 한글에서 닫은 뒤 실행하십시오.' }
$folder=Join-Path ([IO.Path]::GetTempPath()) ('hwpx-row-expansion-'+[guid]::NewGuid())
[void](New-Item -ItemType Directory -Path $folder)
$stage=Join-Path $folder 'stage.hwpx'
$stageMap=Join-Path $folder 'stage.md'
$backup=Join-Path $folder 'original.hwpx'
$backupMap=Join-Path $folder 'original.md'
$skillRoot=Split-Path (Split-Path $PSScriptRoot -Parent) -Parent
$cellScript=Join-Path $skillRoot 'hwpx-clickhere-fields/scripts/Set-HwpxClickHere.ps1'
if (!(Test-Path -LiteralPath $cellScript)) { throw '누름틀 설치 스킬(hwpx-clickhere-fields)이 같은 skills 폴더에 필요합니다.' }
try {
    Copy-Item -LiteralPath $doc -Destination $stage
    Copy-Item -LiteralPath $doc -Destination $backup
    Copy-Item -LiteralPath $mapping -Destination $stageMap
    Copy-Item -LiteralPath $mapping -Destination $backupMap
    $archive=[IO.Compression.ZipFile]::Open($stage,'Update')
    try {
        $candidates=@();$oldKeys=@()
        foreach ($entry in @($archive.Entries | Where-Object FullName -match '^Contents/section\d+\.xml$')) {
            $xml=Read-Xml $entry; $ns=Get-Ns $xml
            $oldKeys+=@($xml.SelectNodes('//hp:fieldBegin[@type="CLICK_HERE"]',$ns) | ForEach-Object name)
            foreach ($table in $xml.SelectNodes('//hp:tbl[@id="'+$TableId+'"]',$ns)) { $candidates+=[pscustomobject]@{Entry=$entry;Xml=$xml;Ns=$ns;Table=$table} }
        }
        if ($candidates.Count -ne 1) { throw '대상 표 ID를 고유하게 찾을 수 없습니다. 실제 표 ID를 확인하십시오.' }
        if ($oldKeys | Group-Object | Where-Object Count -gt 1) { throw '기존 문서의 누름틀 키가 중복됩니다.' }
        $m=$candidates[0];$xml=$m.Xml;$ns=$m.Ns;$table=$m.Table;$rows=@($table.SelectNodes('hp:tr',$ns))
        if ($rows.Count -ne [int]$table.rowCnt) { throw '표 행 수와 구조가 일치하지 않습니다.' }
        $oldCount=$rows.Count-$schema.Start-$schema.Footer
        if ($oldCount -lt 1) { throw '기존 입력 행이 없습니다.' }
        $newCount=if($ExactRows){$RowCount}else{[Math]::Max($oldCount,$RowCount)}
        $added=[Math]::Max(0,$newCount-$oldCount);$removed=[Math]::Max(0,$oldCount-$newCount);$removedKeys=@();$tasks=@();$totalValue=$null
        if (!$added -and !$ExactRows) { [pscustomobject]@{Table=$TableName;PreviousRows=$oldCount;Rows=$oldCount;Added=0;NewKeys=@()};return }
        $insert=$schema.Start+$oldCount
        if($ExactRows -and !$added){
            $cut=$schema.Start+$newCount
            $deletedHeight=0;$rowHeights=@{}
            for($i=$cut;$i -lt $insert;$i++){
                $row=$rows[$i];$cells=@($row.SelectNodes('hp:tc',$ns))
                if($cells|Where-Object {$_.SelectSingleNode('hp:cellSpan',$ns).rowSpan -ne '1'}){throw '삭제 행에 세로 병합 시작 셀이 있습니다.'}
                $rowHeights[$i]=($cells|ForEach-Object {[int]$_.SelectSingleNode('hp:cellSz',$ns).height}|Measure-Object -Maximum).Maximum
                $deletedHeight+=$rowHeights[$i]
                foreach($f in $row.SelectNodes('.//hp:fieldBegin[@type="CLICK_HERE"]',$ns)){
                    if($f.name -notin @($schema.Columns.Values|ForEach-Object {$_+($i-$schema.Start+1)})){throw "예상하지 못한 삭제 키: $($f.name)"}
                    $removedKeys+=$f.name
                }
                [void]$table.RemoveChild($row)
            }
            if($removed){
                foreach($cell in $table.SelectNodes('hp:tr/hp:tc',$ns)){
                    $addr=$cell.SelectSingleNode('hp:cellAddr',$ns);$span=$cell.SelectSingleNode('hp:cellSpan',$ns);$start=[int]$addr.rowAddr
                    if($start -ge $insert){$addr.SetAttribute('rowAddr',[string]($start-$removed))}
                    elseif($start+[int]$span.rowSpan -gt $cut){
                        $overlapHeight=0
                        for($rowIndex=$cut;$rowIndex -lt $start+[int]$span.rowSpan;$rowIndex++){$overlapHeight+=$rowHeights[$rowIndex]}
                        $span.SetAttribute('rowSpan',[string]($cut-$start))
                        $size=$cell.SelectSingleNode('hp:cellSz',$ns);$size.SetAttribute('height',[string]([int]$size.height-$overlapHeight))
                    }
                }
                $table.SetAttribute('rowCnt',[string]($rows.Count-$removed))
                $size=$table.SelectSingleNode('hp:sz',$ns);$size.SetAttribute('height',[string]([int]$size.height-$deletedHeight))
                $lines=@(Get-Content -LiteralPath $stageMap -Encoding UTF8|Where-Object {($_ -split ':',2)[0] -notin $removedKeys})
                [IO.File]::WriteAllLines($stageMap,[string[]]$lines,$utf8)
            }
            if($null -ne $schema.Sequence){for($i=0;$i -lt $newCount;$i++){Set-Sequence (Find-Cell $table ($schema.Start+$i) $schema.Sequence $ns) ($i+1) $ns $xml}}
            if($schema.Footer){$totalValue=Update-BudgetTotal $table $schema $newCount $ns}
        }else{
        $template=$rows[$insert-1]
        $mergedBudgetTemplate=$schema.Footer -and $oldCount -eq 2 -and !(Find-Cell $table ($insert-1) 0 $ns)
        if($mergedBudgetTemplate){$template=$rows[$schema.Start]}
        $templateCells=@($template.SelectNodes('hp:tc',$ns))
        if (!$mergedBudgetTemplate -and ($templateCells | Where-Object { $_.SelectSingleNode('hp:cellSpan',$ns).rowSpan -ne '1' })) { throw '마지막 데이터 행의 세로 병합 때문에 안전하게 복제할 수 없습니다.' }
        # Check the existing template keys to prevent mistakenly expanding a different table.
        foreach ($col in $schema.Columns.Keys) {
            $templateIndex=if($mergedBudgetTemplate){$schema.Start}else{$insert-1}
            $expectedNumber=if($mergedBudgetTemplate){1}else{$oldCount}
            $cell=Find-Cell $table $templateIndex $col $ns
            $f=if($cell){$cell.SelectSingleNode('hp:subList/hp:p/hp:run/hp:ctrl/hp:fieldBegin',$ns)}
            if (!$f -or $f.name -ne ($schema.Columns[$col]+$expectedNumber)) { throw "마지막 행의 키가 스키마와 다릅니다: $col" }
        }
        if ($schema.Footer) {
            $sum=$rows[$insert].SelectSingleNode('.//hp:fieldBegin[@name="'+$schema.Total+'"]',$ns)
            if (!$sum) { throw '합계 행을 확인하지 못했습니다.' }
        }
        if ($null -ne $schema.Sequence) {
            for ($i=0;$i -lt $oldCount;$i++) {
                $serial=Find-Cell $table ($schema.Start+$i) $schema.Sequence $ns
                if (!$serial) { throw '기존 순번 열이 없습니다.' }
                $number=$serial.InnerText.Trim()
                if ($number -match '^(\.{2,}|…)?$') { Set-Sequence $serial ($i+1) $ns $xml }
                elseif ($number -ne [string]($i+1)) { throw '기존 순번을 확인하십시오.' }
            }
        }
        # Shift footer addresses; the footer object, fields and values remain the same.
        $anchor=$null
        if ($schema.Footer) {
            $anchor=$rows[$insert]
            foreach ($footerRow in ($rows | Select-Object -Skip $insert)) {
                foreach ($addr in $footerRow.SelectNodes('hp:tc/hp:cellAddr',$ns)) { $addr.SetAttribute('rowAddr',[string]([int]$addr.rowAddr+$added)) }
            }
        }
        $templateHeight=($templateCells | Where-Object {$_.SelectSingleNode('hp:cellSpan',$ns).rowSpan -eq '1'} | ForEach-Object { [int]$_.SelectSingleNode('hp:cellSz',$ns).height } | Measure-Object -Maximum).Maximum
        $tasks=@()
        for ($i=0;$i -lt $added;$i++) {
            $rowIndex=$insert+$i;$number=$oldCount+$i+1
            $newRow=$template.CloneNode($true)
            foreach ($cell in $newRow.SelectNodes('hp:tc',$ns)) {
                $addr=$cell.SelectSingleNode('hp:cellAddr',$ns)
                $addr.SetAttribute('rowAddr',[string]$rowIndex)
                if($mergedBudgetTemplate){$cell.SelectSingleNode('hp:cellSpan',$ns).SetAttribute('rowSpan','1');$cell.SelectSingleNode('hp:cellSz',$ns).SetAttribute('height',[string]$templateHeight)}
                $col=[string]$addr.colAddr
                if ($null -ne $schema.Sequence -and [int]$col -eq $schema.Sequence) { Set-Sequence $cell $number $ns $xml; continue }
                if (!$schema.Columns.Contains($col)) { throw "예상하지 못한 입력 열: $col" }
                $prefix=''
                if ($null -ne $schema.Bullet -and [int]$col -eq $schema.Bullet) { $prefix=' • ' }
                Reset-InputCell $cell $prefix $ns $xml
                $tasks+=[pscustomobject]@{Row=$rowIndex;Column=[int]$col;Key=$schema.Columns[$col]+$number}
            }
            [void]$table.InsertBefore($newRow,$anchor)
        }
        $table.SetAttribute('rowCnt',[string]($rows.Count+$added))
        $size=$table.SelectSingleNode('hp:sz',$ns)
        $size.SetAttribute('height',[string]([int]$size.height+$added*$templateHeight))
        }
        $parent=$table.ParentNode.ParentNode
        foreach($cache in @($parent.SelectNodes('hp:linesegarray',$ns))){[void]$parent.RemoveChild($cache)}
        $entryName=$m.Entry.FullName;$m.Entry.Delete()
        $writer=[IO.StreamWriter]::new($archive.CreateEntry($entryName).Open(),$utf8)
        try { $xml.Save($writer) } finally { $writer.Dispose() }
    } finally { $archive.Dispose() }

    # Use the existing validated cell-field implementation for every new input cell.
    foreach ($task in $tasks) {
        & $cellScript -DocumentPath $stage -MappingPath $stageMap -TableId $TableId -Row $task.Row -Column $task.Column -Key $task.Key -MapValue '' | Out-Null
    }
    $archive=[IO.Compression.ZipFile]::OpenRead($stage)
    try {
        $allKeys=@();$table=$null
        foreach ($entry in @($archive.Entries | Where-Object FullName -match '^Contents/section\d+\.xml$')) {
            $xml=Read-Xml $entry;$ns=Get-Ns $xml
            $allKeys+=@($xml.SelectNodes('//hp:fieldBegin[@type="CLICK_HERE"]',$ns)|ForEach-Object name)
            $found=$xml.SelectSingleNode('//hp:tbl[@id="'+$TableId+'"]',$ns)
            if ($found) { $table=$found;$tn=$ns }
        }
        $newKeys=@($tasks|ForEach-Object Key)
        $expectedKeys=@($oldKeys|Where-Object {$_ -notin $removedKeys})+$newKeys
        if (!$table -or ($allKeys|Group-Object|Where-Object Count -gt 1) -or (Compare-Object $expectedKeys $allKeys)) { throw '행 변경 후 키 검증 오류.' }
        foreach ($task in $tasks) {
            $cell=Find-Cell $table $task.Row $task.Column $tn
            $f=$cell.SelectSingleNode('.//hp:fieldBegin[@type="CLICK_HERE"]',$tn)
            if (!$f -or $f.name -ne $task.Key -or $f.dirty -ne '0') { throw "새 입력 셀 검증 오류: $($task.Key)" }
        }
        if ([int]$table.rowCnt -ne $schema.Start+$newCount+$schema.Footer) { throw '추가 후 표 행 수 오류.' }
        if ($schema.Footer) {
            $last=@($table.SelectNodes('hp:tr',$tn))[-1]
            if (!$last.SelectSingleNode('.//hp:fieldBegin[@name="'+$schema.Total+'"]',$tn)) { throw '합계 행 위치 확인 오류.' }
        }
        $mapKeys=@(Get-Content -LiteralPath $stageMap -Encoding UTF8 | Where-Object {$_ -match ':'} | ForEach-Object {($_ -split ':',2)[0]})
        if (($mapKeys|Group-Object|Where-Object Count -gt 1) -or (Compare-Object $allKeys $mapKeys)) { throw 'Markdown과 누름틀 키 불일치.' }
    } finally { $archive.Dispose() }
    $docHash=(Get-FileHash -LiteralPath $stage).Hash;$mapHash=(Get-FileHash -LiteralPath $stageMap).Hash
    try { Copy-Item -LiteralPath $stage -Destination $doc -Force; Copy-Item -LiteralPath $stageMap -Destination $mapping -Force }
    catch {
        if ((Get-FileHash -LiteralPath $doc).Hash -ne $docHash -or (Get-FileHash -LiteralPath $mapping).Hash -ne $mapHash) {
            Copy-Item -LiteralPath $backup -Destination $doc -Force
            Copy-Item -LiteralPath $backupMap -Destination $mapping -Force
            throw
        }
    }
    if ((Get-FileHash -LiteralPath $doc).Hash -ne $docHash -or (Get-FileHash -LiteralPath $mapping).Hash -ne $mapHash) { throw '최종 저장 검증 실패.' }
    [pscustomobject]@{Table=$TableName;PreviousRows=$oldCount;Rows=$newCount;Added=$added;Removed=$removed;NewKeys=$newKeys;RemovedKeys=$removedKeys;Total=$totalValue}
} finally {
    foreach ($path in @($stage,$stageMap,$backup,$backupMap)) { if(Test-Path -LiteralPath $path){Remove-Item -LiteralPath $path} }
    Remove-Item -LiteralPath $folder
}
