param(
    [Parameter(Mandatory = $true)]
    [string]$ExcelPath
)

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.IO.Compression.FileSystem
$zip = [System.IO.Compression.ZipFile]::OpenRead($ExcelPath)

function Read-XmlEntry($path) {
    $entry = $zip.GetEntry($path)
    if (-not $entry) { return $null }
    $sr = New-Object System.IO.StreamReader($entry.Open(), [System.Text.Encoding]::UTF8)
    $txt = $sr.ReadToEnd()
    $sr.Close()
    return [xml]$txt
}

$wb = Read-XmlEntry "xl/workbook.xml"
$rels = Read-XmlEntry "xl/_rels/workbook.xml.rels"

Write-Output "=== SHEETS ==="
foreach ($s in $wb.workbook.sheets.sheet) {
    $rid = $s.id
    $rel = $rels.Relationships.Relationship | Where-Object { $_.Id -eq $rid }
    Write-Output "$($s.sheetId) | $($s.name) | $($rel.Target)"
}

foreach ($s in $wb.workbook.sheets.sheet) {
    $rid = $s.id
    $rel = $rels.Relationships.Relationship | Where-Object { $_.Id -eq $rid }
    $target = $rel.Target -replace '^/', ''
    if (-not $target.StartsWith("xl/")) { $target = "xl/$target" }
    Write-Output ""
    Write-Output "=== SHEET: $($s.name) ($target) ==="
    $ws = Read-XmlEntry $target
    foreach ($row in $ws.worksheet.sheetData.row) {
        $vals = @()
        foreach ($c in $row.c) {
            $v = ""
            if ($c.t -eq "inlineStr") {
                $v = $c.is.t
                if ($v -is [System.Xml.XmlElement]) { $v = $v.InnerText }
            } elseif ($c.v -ne $null) {
                $v = $c.v
            }
            $vals += "$($c.r)=$v"
        }
        if ($vals.Count -gt 0) {
            Write-Output "Row $($row.r): $($vals -join ' | ')"
        }
    }
    $relPath = ($target -replace 'xl/worksheets/', 'xl/worksheets/_rels/') + ".rels"
    $wsRels = Read-XmlEntry $relPath
    if ($wsRels) {
        Write-Output "--- Hyperlinks/Rels for $($s.name) ---"
        foreach ($r in $wsRels.Relationships.Relationship) {
            Write-Output "$($r.Id) | $($r.Target)"
        }
    }
}

$zip.Dispose()
