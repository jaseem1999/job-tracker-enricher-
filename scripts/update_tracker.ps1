param(
    [Parameter(Mandatory = $true)][string]$ExcelPath,
    [Parameter(Mandatory = $true)][string]$UpdatesJsonPath,
    [Parameter(Mandatory = $true)][string]$OutPath
)

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

Copy-Item $ExcelPath $OutPath -Force
$payload = Get-Content $UpdatesJsonPath -Raw -Encoding UTF8 | ConvertFrom-Json

$nsMain = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
$nsRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
$nsPkgRel = "http://schemas.openxmlformats.org/package/2006/relationships"

$zip = [System.IO.Compression.ZipFile]::Open($OutPath, [System.IO.Compression.ZipArchiveMode]::Update)

function Read-EntryXml($path) {
    $e = $zip.GetEntry($path)
    $sr = New-Object System.IO.StreamReader($e.Open(), [System.Text.Encoding]::UTF8)
    $txt = $sr.ReadToEnd()
    $sr.Close()
    return [xml]$txt
}

function Write-EntryXml($path, [xml]$xmlDoc) {
    $old = $zip.GetEntry($path)
    if ($old) { $old.Delete() }
    $ne = $zip.CreateEntry($path)
    $sw = New-Object System.IO.StreamWriter($ne.Open(), (New-Object System.Text.UTF8Encoding($false)))
    $xmlDoc.Save($sw)
    $sw.Close()
}

function Set-InlineCell([xml]$doc, $rowEl, [string]$col, [string]$rowNum, [string]$style, [string]$value) {
    $ref = "$col$rowNum"
    $cell = $rowEl.c | Where-Object { $_.r -eq $ref }
    if (-not $cell) {
        $cell = $doc.CreateElement("c", $nsMain)
        $cell.SetAttribute("r", $ref)
        $rowEl.AppendChild($cell) | Out-Null
    } else {
        $cell.RemoveAll()
        $cell.SetAttribute("r", $ref)
    }
    $cell.SetAttribute("s", $style)
    $cell.SetAttribute("t", "inlineStr")
    $isEl = $doc.CreateElement("is", $nsMain)
    $tEl = $doc.CreateElement("t", $nsMain)
    $tEl.InnerText = $value
    $isEl.AppendChild($tEl) | Out-Null
    $cell.AppendChild($isEl) | Out-Null
}

function Set-Hyperlink([xml]$wsDoc, [xml]$relsDoc, [string]$cellRef, [string]$url) {
    $hlRoot = $wsDoc.worksheet.hyperlinks
    $existingHl = $hlRoot.hyperlink | Where-Object { $_.ref -eq $cellRef }
    if ($existingHl) {
        $rid = $existingHl.GetAttribute("id", $nsRel)
        $rel = $relsDoc.Relationships.Relationship | Where-Object { $_.Id -eq $rid }
        if ($rel) { $rel.SetAttribute("Target", $url); return }
    }
    $maxNum = 0
    foreach ($r in $relsDoc.Relationships.Relationship) {
        if ($r.Id -match '^rId(\d+)$') {
            $n = [int]$matches[1]
            if ($n -gt $maxNum) { $maxNum = $n }
        }
    }
    $newRid = "rId$($maxNum + 1)"
    $relEl = $relsDoc.CreateElement("Relationship", $nsPkgRel)
    $relEl.SetAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink")
    $relEl.SetAttribute("Target", $url)
    $relEl.SetAttribute("TargetMode", "External")
    $relEl.SetAttribute("Id", $newRid)
    $relsDoc.Relationships.AppendChild($relEl) | Out-Null

    $hl = $wsDoc.CreateElement("hyperlink", $nsMain)
    $hl.SetAttribute("ref", $cellRef)
    $attr = $wsDoc.CreateAttribute("r", "id", $nsRel)
    $attr.Value = $newRid
    $hl.Attributes.Append($attr) | Out-Null
    $hlRoot.AppendChild($hl) | Out-Null
}

# 1. Ensure red fill (#FFC7CE) and styles exist in styles.xml
$styles = Read-EntryXml "xl/styles.xml"
$fills = $styles.styleSheet.fills
$redFillId = $null
for ($i = 0; $i -lt $fills.fill.Count; $i++) {
    if ($fills.fill[$i].patternFill.fgColor.rgb -eq "00FFC7CE") {
        $redFillId = [string]$i; break
    }
}
if (-not $redFillId) {
    $newFill = $styles.CreateElement("fill", $nsMain)
    $pf = $styles.CreateElement("patternFill", $nsMain)
    $pf.SetAttribute("patternType", "solid")
    $fg = $styles.CreateElement("fgColor", $nsMain)
    $fg.SetAttribute("rgb", "00FFC7CE")
    $pf.AppendChild($fg) | Out-Null
    $newFill.AppendChild($pf) | Out-Null
    $fills.AppendChild($newFill) | Out-Null
    $fills.SetAttribute("count", [string]$fills.fill.Count)
    $redFillId = [string]($fills.fill.Count - 1)
}

$cellXfs = $styles.styleSheet.cellXfs
$baseToRed = @{}
foreach ($baseId in @("4", "5", "6", "7", "8")) {
    $origXf = $cellXfs.xf[[int]$baseId]
    $found = $null
    for ($j = 0; $j -lt $cellXfs.xf.Count; $j++) {
        $xf = $cellXfs.xf[$j]
        if ($xf.fillId -eq $redFillId -and $xf.fontId -eq $origXf.fontId -and $xf.numFmtId -eq $origXf.numFmtId -and $xf.borderId -eq $origXf.borderId -and $xf.alignment.OuterXml -eq $origXf.alignment.OuterXml) {
            $found = [string]$j; break
        }
    }
    if (-not $found) {
        $clone = $origXf.CloneNode($true)
        $clone.SetAttribute("fillId", $redFillId)
        $clone.SetAttribute("applyFill", "1")
        $cellXfs.AppendChild($clone) | Out-Null
        $found = [string]($cellXfs.xf.Count - 1)
    }
    $baseToRed[$baseId] = $found
}
$cellXfs.SetAttribute("count", [string]$cellXfs.xf.Count)

$dxfs = $styles.styleSheet.dxfs
$redDxfId = $null
for ($k = 0; $k -lt $dxfs.dxf.Count; $k++) {
    if ($dxfs.dxf[$k].fill.patternFill.bgColor.rgb -eq "00FFC7CE") {
        $redDxfId = [string]$k; break
    }
}
if (-not $redDxfId) {
    $newDxf = $styles.CreateElement("dxf", $nsMain)
    $dxfFill = $styles.CreateElement("fill", $nsMain)
    $dxfPf = $styles.CreateElement("patternFill", $nsMain)
    $dxfPf.SetAttribute("patternType", "solid")
    $dxfBg = $styles.CreateElement("bgColor", $nsMain)
    $dxfBg.SetAttribute("rgb", "00FFC7CE")
    $dxfPf.AppendChild($dxfBg) | Out-Null
    $dxfFill.AppendChild($dxfPf) | Out-Null
    $newDxf.AppendChild($dxfFill) | Out-Null
    $dxfs.AppendChild($newDxf) | Out-Null
    $dxfs.SetAttribute("count", [string]$dxfs.dxf.Count)
    $redDxfId = [string]($dxfs.dxf.Count - 1)
}
Write-EntryXml "xl/styles.xml" $styles

# 2. Update Job Tracker (sheet2.xml)
$ws2 = Read-EntryXml "xl/worksheets/sheet2.xml"
$rels2 = Read-EntryXml "xl/worksheets/_rels/sheet2.xml.rels"

$dateTag = if ($payload.dateTag) { $payload.dateTag } else { (Get-Date).ToString("dd-MMM-yyyy") }
$headerRow = $ws2.worksheet.sheetData.row[0]
$u1Val = ($headerRow.c | Where-Object { $_.r -eq "U1" }).is.t
$r1Val = ($headerRow.c | Where-Object { $_.r -eq "R1" }).is.t
$is21Col = ($u1Val -eq "Notes") -or ($r1Val -eq "Applied? (Status)")

if ($is21Col) {
    $statusCol = "R"; $posCol = "V"; $lastCol = "Z"
    $emptyColsOnAppend = @("S", "T", "U")
    $enrichCols = @("V","W","X","Y","Z")
    $headers = @{
        "V" = "Position Status ($dateTag)"
        "W" = "Company Reviews (Glassdoor / Google / AmbitionBox)"
        "X" = "Average Salary Range (Role / Market)"
        "Y" = "Employee Strength"
        "Z" = "More Company Details (HQ, Founded, Culture)"
    }
    $colWidths = @{ "22" = "36"; "23" = "38"; "24" = "36"; "25" = "28"; "26" = "48" }
    $fieldToCol = @{
        "num" = @{ col = "A"; style = "4" }
        "fit" = @{ col = "B"; style = "5" }
        "company" = @{ col = "C"; style = "6" }
        "website" = @{ col = "D"; style = "7"; link = $true }
        "role" = @{ col = "E"; style = "5" }
        "city" = @{ col = "F"; style = "5" }
        "country" = @{ col = "G"; style = "5" }
        "workMode" = @{ col = "H"; style = "5" }
        "experience" = @{ col = "I"; style = "5" }
        "skills" = @{ col = "J"; style = "5" }
        "listedSalary" = @{ col = "K"; style = "5" }
        "postingDate" = @{ col = "L"; style = "5" }
        "matchReason" = @{ col = "M"; style = "5" }
        "applyLink" = @{ col = "N"; style = "7"; link = $true }
        "applyLinkType" = @{ col = "O"; style = "5" }
        "about" = @{ col = "P"; style = "5" }
        "aim" = @{ col = "Q"; style = "5" }
        "appliedStatus" = @{ col = "R"; style = "5" }
        "dateApplied" = @{ col = "S"; style = "8" }
        "followUpDate" = @{ col = "T"; style = "8" }
        "notes" = @{ col = "U"; style = "5" }
        "posStatus" = @{ col = "V"; style = "5" }
        "reviews" = @{ col = "W"; style = "5" }
        "salary" = @{ col = "X"; style = "5" }
        "strength" = @{ col = "Y"; style = "5" }
        "moreDetails" = @{ col = "Z"; style = "5" }
    }
    $orderedCols = @("A","B","C","D","E","F","G","H","I","J","K","L","M","N","O","P","Q","R","S","T","U","V","W","X","Y","Z")
} else {
    $statusCol = "P"; $posCol = "T"; $lastCol = "X"
    $emptyColsOnAppend = @("Q", "R", "S")
    $enrichCols = @("T","U","V","W","X")
    $headers = @{
        "T" = "Position Status ($dateTag)"
        "U" = "Company Reviews (Glassdoor / Google / AmbitionBox)"
        "V" = "Average Salary Range (Role / Market)"
        "W" = "Employee Strength"
        "X" = "More Company Details (HQ, Founded, Culture)"
    }
    $colWidths = @{ "20" = "30"; "21" = "38"; "22" = "36"; "23" = "28"; "24" = "48" }
    $fieldToCol = @{
        "num" = @{ col = "A"; style = "4" }
        "fit" = @{ col = "B"; style = "5" }
        "company" = @{ col = "C"; style = "6" }
        "website" = @{ col = "D"; style = "7"; link = $true }
        "role" = @{ col = "E"; style = "5" }
        "city" = @{ col = "F"; style = "5" }
        "country" = @{ col = "G"; style = "5" }
        "experience" = @{ col = "H"; style = "5" }
        "skills" = @{ col = "I"; style = "5" }
        "workMode" = @{ col = "J"; style = "5" }
        "matchReason" = @{ col = "K"; style = "5" }
        "applyLink" = @{ col = "L"; style = "7"; link = $true }
        "applyLinkType" = @{ col = "M"; style = "5" }
        "about" = @{ col = "N"; style = "5" }
        "aim" = @{ col = "O"; style = "5" }
        "appliedStatus" = @{ col = "P"; style = "5" }
        "dateApplied" = @{ col = "Q"; style = "8" }
        "followUpDate" = @{ col = "R"; style = "8" }
        "notes" = @{ col = "S"; style = "5" }
        "posStatus" = @{ col = "T"; style = "5" }
        "reviews" = @{ col = "U"; style = "5" }
        "salary" = @{ col = "V"; style = "5" }
        "strength" = @{ col = "W"; style = "5" }
        "moreDetails" = @{ col = "X"; style = "5" }
    }
    $orderedCols = @("A","B","C","D","E","F","G","H","I","J","K","L","M","N","O","P","Q","R","S","T","U","V","W","X")
}

foreach ($col in $enrichCols) {
    $existing = $headerRow.c | Where-Object { $_.r -eq "${col}1" }
    if (-not $existing -or $existing.is.t -like "Position Status*") {
        Set-InlineCell $ws2 $headerRow $col "1" "3" $headers[$col]
    }
}
$sortedHeaders = @()
foreach ($oc in $orderedCols) {
    $match = $headerRow.c | Where-Object { $_.r -eq "${oc}1" }
    if ($match) { $sortedHeaders += $match }
}
foreach ($sh in $sortedHeaders) { $headerRow.AppendChild($sh) | Out-Null }

foreach ($ci in $colWidths.Keys) {
    $hasCol = $ws2.worksheet.cols.col | Where-Object { $_.min -eq $ci }
    if (-not $hasCol) {
        $colEl = $ws2.CreateElement("col", $nsMain)
        $colEl.SetAttribute("min", $ci)
        $colEl.SetAttribute("max", $ci)
        $colEl.SetAttribute("width", $colWidths[$ci])
        $colEl.SetAttribute("customWidth", "1")
        $ws2.worksheet.cols.AppendChild($colEl) | Out-Null
    }
}

function Apply-RowObject($rowEl, [string]$rn, $obj) {
    foreach ($prop in $obj.PSObject.Properties) {
        if ($fieldToCol.ContainsKey($prop.Name) -and $null -ne $prop.Value) {
            $meta = $fieldToCol[$prop.Name]
            $valStr = [string]$prop.Value
            $cellStyle = $meta.style
            if ($meta.link -and ($valStr -notmatch '^https?://[^\s]+$')) { $cellStyle = "5" }
            Set-InlineCell $ws2 $rowEl $meta.col $rn $cellStyle $valStr
            if ($meta.link -and ($valStr -match '^https?://[^\s]+$')) {
                Set-Hyperlink $ws2 $rels2 "$($meta.col)$rn" $valStr
            }
        }
    }
    $statusCell = $rowEl.c | Where-Object { $_.r -eq "$statusCol$rn" }
    $isClosed = ($statusCell -and $statusCell.is.t -eq "Closed / expired") -or ($obj.isClosed -eq $true)
    if ($isClosed) {
        foreach ($c in $rowEl.c) {
            $curS = [string]$c.s
            if ($baseToRed.ContainsKey($curS)) { $c.SetAttribute("s", $baseToRed[$curS]) }
        }
    } elseif ($obj.redStatusOnly -eq $true) {
        $posCell = $rowEl.c | Where-Object { $_.r -eq "$posCol$rn" }
        if ($posCell -and $baseToRed.ContainsKey([string]$posCell.s)) {
            $posCell.SetAttribute("s", $baseToRed[[string]$posCell.s])
        }
    }
    $sorted = @()
    foreach ($oc in $orderedCols) {
        $match = $rowEl.c | Where-Object { $_.r -eq "$oc$rn" }
        if ($match) { $sorted += $match }
    }
    foreach ($sc in $sorted) { $rowEl.AppendChild($sc) | Out-Null }
}

if ($payload.rows) {
    foreach ($rObj in $payload.rows) {
        $rn = [string]$rObj.row
        $rowEl = $ws2.worksheet.sheetData.row | Where-Object { $_.r -eq $rn }
        if ($rowEl) { Apply-RowObject $rowEl $rn $rObj }
    }
}

$lastRowNum = ($ws2.worksheet.sheetData.row | ForEach-Object { [int]$_.r } | Measure-Object -Maximum).Maximum
if ($payload.append) {
    foreach ($aObj in $payload.append) {
        $lastRowNum++
        $rn = [string]$lastRowNum
        $newRow = $ws2.CreateElement("row", $nsMain)
        $newRow.SetAttribute("r", $rn)
        $ws2.worksheet.sheetData.AppendChild($newRow) | Out-Null
        if (-not $aObj.num) { $aObj | Add-Member -NotePropertyName "num" -NotePropertyValue ([string]($lastRowNum - 1)) -Force }
        if (-not $aObj.appliedStatus) { $aObj | Add-Member -NotePropertyName "appliedStatus" -NotePropertyValue "Not applied" -Force }
        foreach ($emptyCol in $emptyColsOnAppend) {
            Set-InlineCell $ws2 $newRow $emptyCol $rn $fieldToCol.Values.Where({ $_.col -eq $emptyCol })[0].style ""
        }
        Apply-RowObject $newRow $rn $aObj
    }
}

$ws2.worksheet.dimension.SetAttribute("ref", "A1:$lastCol$lastRowNum")
$ws2.worksheet.autoFilter.SetAttribute("ref", "A1:$lastCol$lastRowNum")
foreach ($dv in $ws2.worksheet.dataValidations.dataValidation) {
    if ($dv.sqref -match '^([A-Z])2:([A-Z])\d+$') {
        $dv.SetAttribute("sqref", "$($matches[1])2:$($matches[2])$lastRowNum")
    }
}

$closedCf = $ws2.worksheet.conditionalFormatting | Where-Object { $_.sqref -match "^A2:$lastCol" }
if ($closedCf) {
    $closedCf.SetAttribute("sqref", "A2:$lastCol$lastRowNum")
} else {
    foreach ($cf in $ws2.worksheet.conditionalFormatting) {
        if ($cf.sqref -match '^B2:B') { $cf.SetAttribute("sqref", "B2:B$lastRowNum") }
        foreach ($rule in $cf.cfRule) { $rule.SetAttribute("priority", [string]([int]$rule.priority + 1)) }
    }
    $newCf = $ws2.CreateElement("conditionalFormatting", $nsMain)
    $newCf.SetAttribute("sqref", "A2:$lastCol$lastRowNum")
    $cfRule = $ws2.CreateElement("cfRule", $nsMain)
    $cfRule.SetAttribute("type", "expression")
    $cfRule.SetAttribute("priority", "1")
    $cfRule.SetAttribute("stopIfTrue", "1")
    $cfRule.SetAttribute("dxfId", $redDxfId)
    $formula = $ws2.CreateElement("formula", $nsMain)
    $formula.InnerText = "`$$($statusCol)2=`"Closed / expired`""
    $cfRule.AppendChild($formula) | Out-Null
    $newCf.AppendChild($cfRule) | Out-Null
    $firstCf = $ws2.worksheet.conditionalFormatting | Select-Object -First 1
    if ($firstCf) { $ws2.worksheet.InsertBefore($newCf, $firstCf) | Out-Null }
    else { $ws2.worksheet.AppendChild($newCf) | Out-Null }
}

Write-EntryXml "xl/worksheets/sheet2.xml" $ws2
Write-EntryXml "xl/worksheets/_rels/sheet2.xml.rels" $rels2

# 3. Sync Summary (sheet3.xml) ranges & cached counts
$ws3 = Read-EntryXml "xl/worksheets/sheet3.xml"
$countryCounts = @{}; $fitCounts = @{}; $statusCounts = @{}; $cityColVals = @()
$totalRows = 0
foreach ($rowEl in $ws2.worksheet.sheetData.row) {
    if ([int]$rowEl.r -ge 2) {
        $totalRows++
        $rn = [string]$rowEl.r
        $g = ($rowEl.c | Where-Object { $_.r -eq "G$rn" }).is.t
        $f = ($rowEl.c | Where-Object { $_.r -eq "F$rn" }).is.t
        $b = ($rowEl.c | Where-Object { $_.r -eq "B$rn" }).is.t
        $stVal = ($rowEl.c | Where-Object { $_.r -eq "$statusCol$rn" }).is.t
        if ($g) { $countryCounts[$g] = ($countryCounts[$g] + 1) }
        if ($f) { $cityColVals += $f }
        if ($b) { $fitCounts[$b] = ($fitCounts[$b] + 1) }
        if ($stVal) { $statusCounts[$stVal] = ($statusCounts[$stVal] + 1) }
    }
}
$section = ""
foreach ($r in $ws3.worksheet.sheetData.row) {
    $rn3 = [string]$r.r
    foreach ($c in $r.c) {
        $fEl = $c["f"]
        if ($fEl -and $fEl.InnerText -match 'Job Tracker|Java Developer Jobs') {
            $fEl.InnerText = [regex]::Replace($fEl.InnerText, '\$2:\$([A-Z])\$\d+', { param($m) "`$2:`$$($m.Groups[1].Value)`$$lastRowNum" })
        }
    }
    $aLabel = ($r.c | Where-Object { $_.r -eq "A$rn3" }).is.t
    $bCell = $r.c | Where-Object { $_.r -eq "B$rn3" }
    if ($aLabel -in @("Country", "Fit for Adil", "Application status")) {
        $section = $aLabel
    } elseif ($bCell -and $aLabel) {
        if ($aLabel -eq "Total") { $bCell.v = [string]$totalRows }
        elseif ($section -eq "Country") { $bCell.v = [string](0 + $countryCounts[$aLabel]) }
        elseif ($section -eq "Fit for Adil") { $bCell.v = [string](0 + $fitCounts[$aLabel]) }
        elseif ($section -eq "Application status") { $bCell.v = [string](0 + $statusCounts[$aLabel]) }
    }
    $dLabel = ($r.c | Where-Object { $_.r -eq "D$rn3" }).is.t
    $eCell = $r.c | Where-Object { $_.r -eq "E$rn3" }
    if ($eCell -and $dLabel -and $rn3 -in @("4","5","6","7")) {
        $eCell.v = [string](($cityColVals | Where-Object { $_ -like "*$dLabel*" }).Count)
    }
}
Write-EntryXml "xl/worksheets/sheet3.xml" $ws3

$zip.Dispose()
Write-Output "Updated workbook saved to $OutPath (lastRow=$lastRowNum)"
