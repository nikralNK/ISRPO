$ErrorActionPreference = 'Stop'

$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$csvPath = Join-Path $root 'tracker_tasks.csv'
$xlsxPath = Join-Path $root 'tracker_tasks.xlsx'
$tempPath = Join-Path $root 'xlsx_temp'

if (Test-Path -LiteralPath $tempPath) {
    Remove-Item -LiteralPath $tempPath -Recurse -Force
}

New-Item -ItemType Directory -Force -Path $tempPath | Out-Null
New-Item -ItemType Directory -Force -Path (Join-Path $tempPath '_rels') | Out-Null
New-Item -ItemType Directory -Force -Path (Join-Path $tempPath 'docProps') | Out-Null
New-Item -ItemType Directory -Force -Path (Join-Path $tempPath 'xl') | Out-Null
New-Item -ItemType Directory -Force -Path (Join-Path $tempPath 'xl\_rels') | Out-Null
New-Item -ItemType Directory -Force -Path (Join-Path $tempPath 'xl\worksheets') | Out-Null

$rows = @(Import-Csv -LiteralPath $csvPath -Encoding UTF8)
if ($rows.Count -eq 0) {
    throw 'CSV has no rows.'
}

$headers = @($rows[0].PSObject.Properties | ForEach-Object { $_.Name })

function ConvertTo-ExcelColumnName {
    param([int]$Number)
    $name = ''
    while ($Number -gt 0) {
        $mod = ($Number - 1) % 26
        $name = [char](65 + $mod) + $name
        $Number = [math]::Floor(($Number - $mod) / 26)
    }
    return $name
}

function Escape-XmlText {
    param([string]$Value)
    return [System.Security.SecurityElement]::Escape($Value)
}

$sheetRows = New-Object System.Text.StringBuilder

$headerCells = New-Object System.Text.StringBuilder
for ($i = 0; $i -lt $headers.Count; $i++) {
    $cellRef = "$(ConvertTo-ExcelColumnName ($i + 1))1"
    [void]$headerCells.Append("<c r=`"$cellRef`" t=`"inlineStr`" s=`"1`"><is><t>$(Escape-XmlText $headers[$i])</t></is></c>")
}
[void]$sheetRows.Append("<row r=`"1`">$headerCells</row>")

$rowIndex = 2
foreach ($row in $rows) {
    $cells = New-Object System.Text.StringBuilder
    for ($i = 0; $i -lt $headers.Count; $i++) {
        $header = $headers[$i]
        $cellRef = "$(ConvertTo-ExcelColumnName ($i + 1))$rowIndex"
        $value = [string]$row.$header
        [void]$cells.Append("<c r=`"$cellRef`" t=`"inlineStr`"><is><t>$(Escape-XmlText $value)</t></is></c>")
    }
    [void]$sheetRows.Append("<row r=`"$rowIndex`">$cells</row>")
    $rowIndex++
}

$contentTypes = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>
'@

$rootRels = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>
'@

$workbook = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Tasks" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>
'@

$workbookRels = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>
'@

$styles = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="2">
    <font><sz val="11"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><name val="Calibri"/></font>
  </fonts>
  <fills count="2">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
  </fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="2">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0"/>
  </cellXfs>
</styleSheet>
'@

$app = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
  <Application>Codex</Application>
</Properties>
'@

$core = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:title>Tracker tasks</dc:title>
  <dc:creator>Codex</dc:creator>
  <cp:lastModifiedBy>Codex</cp:lastModifiedBy>
  <dcterms:created xsi:type="dcterms:W3CDTF">$(Get-Date -Format s)Z</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">$(Get-Date -Format s)Z</dcterms:modified>
</cp:coreProperties>
"@

$sheet = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <cols>
    <col min="1" max="1" width="42" customWidth="1"/>
    <col min="2" max="4" width="18" customWidth="1"/>
    <col min="5" max="5" width="16" customWidth="1"/>
    <col min="6" max="6" width="76" customWidth="1"/>
    <col min="7" max="7" width="18" customWidth="1"/>
  </cols>
  <sheetData>$sheetRows</sheetData>
</worksheet>
"@

[IO.File]::WriteAllText((Join-Path $tempPath '[Content_Types].xml'), $contentTypes, [Text.Encoding]::UTF8)
[IO.File]::WriteAllText((Join-Path $tempPath '_rels\.rels'), $rootRels, [Text.Encoding]::UTF8)
[IO.File]::WriteAllText((Join-Path $tempPath 'xl\workbook.xml'), $workbook, [Text.Encoding]::UTF8)
[IO.File]::WriteAllText((Join-Path $tempPath 'xl\_rels\workbook.xml.rels'), $workbookRels, [Text.Encoding]::UTF8)
[IO.File]::WriteAllText((Join-Path $tempPath 'xl\styles.xml'), $styles, [Text.Encoding]::UTF8)
[IO.File]::WriteAllText((Join-Path $tempPath 'xl\worksheets\sheet1.xml'), $sheet, [Text.Encoding]::UTF8)
[IO.File]::WriteAllText((Join-Path $tempPath 'docProps\app.xml'), $app, [Text.Encoding]::UTF8)
[IO.File]::WriteAllText((Join-Path $tempPath 'docProps\core.xml'), $core, [Text.Encoding]::UTF8)

if (Test-Path -LiteralPath $xlsxPath) {
    Remove-Item -LiteralPath $xlsxPath -Force
}

Add-Type -AssemblyName System.IO.Compression.FileSystem
[IO.Compression.ZipFile]::CreateFromDirectory($tempPath, $xlsxPath)
Remove-Item -LiteralPath $tempPath -Recurse -Force

Write-Host $xlsxPath
