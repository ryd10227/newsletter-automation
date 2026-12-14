# Run with Windows PowerShell 5.1 or pwsh; no Excel, Python, or Pester required.
# powershell.exe -NoProfile -ExecutionPolicy Bypass -File tests\test_export.ps1
[CmdletBinding()]
param([string]$ExportScript = (Join-Path $PSScriptRoot "../1_excel_to_csv/export.ps1"))

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$PowerShell = (Get-Process -Id $PID).Path
$TempDir = Join-Path ([IO.Path]::GetTempPath()) ("newsletter-export-검증 " + [Guid]::NewGuid().ToString("N"))
$PngBase64 = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+a5XcAAAAASUVORK5CYII="

function Assert-Equal {
  param($Actual, $Expected, [string]$Label)
  if ($Actual -cne $Expected) { throw "$Label expected <$Expected>, got <$Actual>." }
}

function New-TestWorkbook {
  param([string]$Path, [bool]$Legacy, [bool]$WithImage)
  $SheetName = if ($Legacy) { "최종 업로드" } else { "최종" }
  $BusinessHeader = if ($Legacy) { "시작일" } else { "사업기간" }
  $BusinessUrlColumn = if ($Legacy) { "F" } else { "E" }
  $BusinessDates = if ($Legacy) {
    $Start = ([DateTime]::new(2026, 11, 24)).ToOADate()
    $End = ([DateTime]::new(2027, 1, 2)).ToOADate()
    $Deadline = ([DateTime]::new(2026, 11, 27)).ToOADate()
    "<c r='C4'><v>$Start</v></c><c r='D4'><v>$End</v></c><c r='E4'><v>$Deadline</v></c>"
  } else {
    "<c r='C4' t='inlineStr'><is><t>11.24.(화) - 27.1.2.(토)</t></is></c><c r='D4' t='inlineStr'><is><t>11.27.(금)</t></is></c>"
  }
  $AcademyDisplay = if ($Legacy) {
    "<c r='F10' t='inlineStr'><is><t>12.1.(화)</t></is></c><c r='G10' t='inlineStr'><is><t>11.30.(월)</t></is></c>"
  } else { "" }
  $Entries = @{
    "[Content_Types].xml" = @"
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>
"@
    "_rels/.rels" = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'
    "xl/workbook.xml" = "<workbook xmlns='http://schemas.openxmlformats.org/spreadsheetml/2006/main' xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships'><sheets><sheet name='$SheetName' sheetId='1' r:id='rId1'/></sheets></workbook>"
    "xl/_rels/workbook.xml.rels" = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>'
    "xl/worksheets/sheet1.xml" = @"
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>
  <row r="1"><c r="A1" t="inlineStr"><is><t>사업안내형</t></is></c></row>
  <row r="3">
    <c r="A3" t="inlineStr"><is><t>연번</t></is></c>
    <c r="C3" t="inlineStr"><is><t>$BusinessHeader</t></is></c>
    <c r="D3" t="inlineStr"><is><t>신청마감</t></is></c>
    <c r="E3" t="inlineStr"><is><t>URL</t></is></c>
  </row>
  <row r="4">
    <c r="A4"><v>1</v></c><c r="B4" t="inlineStr"><is><t>사업, "안내"</t></is></c>
    $BusinessDates
    <c r="${BusinessUrlColumn}4" t="inlineStr"><is><t>https://kotra.or.kr/business?a=1&amp;b=2</t></is></c>
  </row>
  <row r="5"><c r="A5" t="inlineStr"><is><t>배너형</t></is></c></row>
  <row r="6"><c r="A6" t="inlineStr"><is><t>연번</t></is></c></row>
  <row r="7">
    <c r="A7"><v>3</v></c><c r="B7" t="inlineStr"><is><t>배너</t></is></c>
    <c r="D7" t="inlineStr"><is><t>https://example.com/banner</t></is></c>
  </row>
  <row r="8"><c r="A8" t="inlineStr"><is><t>아카데미</t></is></c></row>
  <row r="9">
    <c r="A9" t="inlineStr"><is><t>연번</t></is></c>
    <c r="C9" t="inlineStr"><is><t>교육기간</t></is></c>
    <c r="D9" t="inlineStr"><is><t>접수마감일</t></is></c>
    <c r="E9" t="inlineStr"><is><t>URL</t></is></c>
    <c r="F9" t="inlineStr"><is><t>$(if ($Legacy) { '표시기간' })</t></is></c>
  </row>
  <row r="10">
    <c r="A10"><v>4</v></c><c r="B10" t="inlineStr"><is><t>마지막 교육</t></is></c>
    <c r="C10" t="inlineStr"><is><t>$(if ($Legacy) { '원본기간' } else { '12.1.(화)' })</t></is></c>
    <c r="D10" t="inlineStr"><is><t>$(if ($Legacy) { '원본마감' } else { '11.30.(월)' })</t></is></c>
    <c r="E10" t="inlineStr"><is><t>https://example.com/academy</t></is></c>
    $AcademyDisplay
  </row>
</sheetData></worksheet>
"@
  }
  if ($WithImage) {
    $Entries["xl/worksheets/_rels/sheet1.xml.rels"] = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>'
    $Entries["xl/drawings/drawing1.xml"] = '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><xdr:oneCellAnchor><xdr:from><xdr:col>5</xdr:col><xdr:row>6</xdr:row></xdr:from><xdr:pic><xdr:blipFill><a:blip r:embed="rId1"/></xdr:blipFill></xdr:pic></xdr:oneCellAnchor></xdr:wsDr>'
    $Entries["xl/drawings/_rels/drawing1.xml.rels"] = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/></Relationships>'
  }
  $Package = [IO.Compression.ZipFile]::Open($Path, [IO.Compression.ZipArchiveMode]::Create)
  try {
    foreach ($Name in $Entries.Keys) {
      $Writer = New-Object IO.StreamWriter($Package.CreateEntry($Name).Open())
      try { $Writer.Write($Entries[$Name]) } finally { $Writer.Dispose() }
    }
    if ($WithImage) {
      $Stream = $Package.CreateEntry("xl/media/image1.png").Open()
      $Bytes = [Convert]::FromBase64String($PngBase64)
      try { $Stream.Write($Bytes, 0, $Bytes.Length) } finally { $Stream.Dispose() }
    }
  } finally { $Package.Dispose() }
}

try {
  foreach ($Case in @("compact", "legacy", "missing-image")) {
    $CaseDir = Join-Path $TempDir $Case
    [IO.Directory]::CreateDirectory($CaseDir) | Out-Null
    $Extension = if ($Case -eq "legacy") { "xlsm" } else { "xlsx" }
    $Xlsx = Join-Path $CaseDir "newsletter_DB_20261124.$Extension"
    $OutputDir = Join-Path $CaseDir "output"
    $WithImage = $Case -ne "missing-image"
    New-TestWorkbook $Xlsx ($Case -eq "legacy") $WithImage
    $Log = & $PowerShell -NoLogo -NoProfile -NonInteractive -ExecutionPolicy Bypass -File $ExportScript `
      -Xlsx $Xlsx -OutputDir $OutputDir -AssetsDir (Join-Path $OutputDir "images") -BestEffort | Out-String
    $ExpectedExit = if ($WithImage) { 0 } else { 2 }
    Assert-Equal $LASTEXITCODE $ExpectedExit "$Case exit code ($Log)"

    $Csv = Join-Path $OutputDir "newsletter.csv"
    $Rows = @(Import-Csv -LiteralPath $Csv -Encoding UTF8)
    Assert-Equal $Rows.Count 3 "$Case record count"
    Assert-Equal ($Rows.section -join ",") "business,academy,banner" "$Case sections"
    Assert-Equal ($Rows.slot -join ",") "1,4,3" "$Case slots"
    Assert-Equal $Rows[0].title '사업, "안내"' "$Case CSV escaping"
    $Period = if ($Case -eq "legacy") { "11.24.(화)  -  27.1.2.(토)" } else { "11.24.(화) - 27.1.2.(토)" }
    Assert-Equal $Rows[0].period $Period "$Case business period"
    Assert-Equal $Rows[0].deadline "11.27.(금)" "$Case business deadline"
    Assert-Equal $Rows[0].url "https://www.kotra.or.kr/business?a=1&b=2" "$Case business URL"
    Assert-Equal $Rows[1].title "마지막 교육" "$Case last section row"
    Assert-Equal $Rows[1].period "12.1.(화)" "$Case academy period"
    Assert-Equal $Rows[1].deadline "11.30.(월)" "$Case academy deadline"
    Assert-Equal ($Rows.newsletter_date -join ",") "2026-11-24,," "$Case issue date"
    $CsvBytes = [IO.File]::ReadAllBytes($Csv)
    Assert-Equal ([BitConverter]::ToString($CsvBytes, 0, 3)) "EF-BB-BF" "$Case UTF-8 BOM"
    if ($WithImage) {
      Assert-Equal $Rows[2].image_path "images/banner_03.png" "$Case image path"
      $Image = [IO.File]::ReadAllBytes((Join-Path $OutputDir $Rows[2].image_path))
      Assert-Equal ([Convert]::ToBase64String($Image)) $PngBase64 "$Case PNG bytes"
    } else {
      Assert-Equal $Rows[2].image_path "" "$Case missing image path"
      Assert-Equal ($Log -match "fewer embedded images") $true "$Case warning"
    }
    Write-Host "PASS: $Case"
  }
} finally {
  if (Test-Path -LiteralPath $TempDir) { Remove-Item -LiteralPath $TempDir -Recurse -Force }
}
