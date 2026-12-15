# Run with Windows PowerShell 5.1 or pwsh; no Photoshop, Python, or Pester needed.
# powershell.exe -NoProfile -ExecutionPolicy Bypass -File tests\test_html_pipeline.ps1
[CmdletBinding()]
param([string]$Root = (Split-Path (Split-Path $PSScriptRoot -Parent) -Parent))

$ErrorActionPreference = "Stop"
$PowerShell = (Get-Process -Id $PID).Path
$TempDir = Join-Path ([IO.Path]::GetTempPath()) ("newsletter-html-검증 " + [Guid]::NewGuid().ToString("N"))
$Utf8 = New-Object Text.UTF8Encoding($true)
Add-Type -AssemblyName System.IO.Compression.FileSystem

function Assert-Equal {
  param($Actual, $Expected, [string]$Label)
  if ($Actual -cne $Expected) { throw "$Label expected <$Expected>, got <$Actual>." }
}

function Invoke-Step {
  param([string]$Script, [string[]]$Arguments, [int]$ExpectedExit = 0)
  $Log = & $PowerShell -NoLogo -NoProfile -NonInteractive -ExecutionPolicy Bypass `
    -File (Join-Path $Root $Script) @Arguments | Out-String
  Assert-Equal $LASTEXITCODE $ExpectedExit "$Script exit code ($Log)"
  if ($Log -match "op_Addition|op_BitwiseOr") { throw "PowerShell expression error: $Log" }
}

function Write-U16 {
  param([IO.BinaryWriter]$Writer, [uint16]$Value)
  $Bytes = [BitConverter]::GetBytes($Value)
  [Array]::Reverse($Bytes)
  $Writer.Write($Bytes)
}

function Write-U32 {
  param([IO.BinaryWriter]$Writer, [uint32]$Value)
  $Bytes = [BitConverter]::GetBytes($Value)
  [Array]::Reverse($Bytes)
  $Writer.Write($Bytes)
}

function New-PsdFixture {
  param([string]$Path, [bool]$Partial)
  # Minimal PSD layer records for our readers, not a Photoshop rendering fixture.
  $Layers = @(
    @{ Name = "KOTRA 해외시장뉴스"; Top = 100; Left = 60 },
    @{ Name = "새 헤드라인 & 소식"; Top = 150; Left = 60 },
    @{ Name = "KOTRA 사업안내"; Top = 600; Left = 60 },
    @{ Name = "경제외교 소식"; Top = 700; Left = 60 },
    @{ Name = "합의내용|새 경제 기사 1"; Top = 740; Left = 60 },
    @{ Name = "국별정보|새 경제 기사 2"; Top = 780; Left = 60 },
    @{ Name = "새 Help Desk"; Top = 740; Left = 570 },
    @{ Name = "2026년 11월 27일"; Top = 30; Left = 200 }
  )
  for ($Index = 0; $Index -lt 6; $Index++) {
    $Top = 200 + [Math]::Floor($Index / 2) * 100
    $Left = if ($Index % 2 -eq 0) { 70 } else { 410 }
    if (-not ($Partial -and $Index -eq 0)) {
      $Layers += @{ Name = "국가$Index|도시${Index}무역관"; Top = $Top; Left = $Left }
    }
    $Layers += @{ Name = "새 시장 기사 $Index"; Top = $Top + 25; Left = $Left }
  }
  $Records = New-Object IO.MemoryStream
  $Writer = New-Object IO.BinaryWriter($Records)
  try {
    Write-U16 $Writer $Layers.Count
    foreach ($Layer in $Layers) {
      Write-U32 $Writer $Layer.Top
      Write-U32 $Writer $Layer.Left
      Write-U32 $Writer ($Layer.Top + 20)
      Write-U32 $Writer ($Layer.Left + 250)
      Write-U16 $Writer 0
      $Writer.Write([Text.Encoding]::ASCII.GetBytes("8BIMnorm"))
      $Writer.Write([byte[]]@(255, 0, 0, 0))
      $Name = [Text.Encoding]::BigEndianUnicode.GetBytes($Layer.Name)
      Write-U32 $Writer (40 + $Name.Length)
      $Writer.Write((New-Object byte[] 12)) # empty mask, blending ranges, Pascal name
      $Writer.Write([Text.Encoding]::ASCII.GetBytes("8BIMluni"))
      Write-U32 $Writer (4 + $Name.Length)
      Write-U32 $Writer $Layer.Name.Length
      $Writer.Write($Name)
      $Writer.Write([Text.Encoding]::ASCII.GetBytes("8BIMTySh"))
      Write-U32 $Writer 0
    }
    $Data = $Records.ToArray()
  } finally { $Writer.Dispose(); $Records.Dispose() }

  $Stream = [IO.File]::Create($Path)
  $Writer = New-Object IO.BinaryWriter($Stream)
  try {
    $Writer.Write([Text.Encoding]::ASCII.GetBytes("8BPS"))
    Write-U16 $Writer 1
    $Writer.Write((New-Object byte[] 6))
    Write-U16 $Writer 3
    Write-U32 $Writer 1755
    Write-U32 $Writer 780
    Write-U16 $Writer 8
    Write-U16 $Writer 3
    Write-U32 $Writer 0
    Write-U32 $Writer 0
    Write-U32 $Writer ($Data.Length + 8)
    Write-U32 $Writer $Data.Length
    $Writer.Write($Data)
    Write-U32 $Writer 0
  } finally { $Writer.Dispose(); $Stream.Dispose() }
}

try {
  foreach ($Case in @("market-first", "business-first", "partial")) {
    $Work = Join-Path (Join-Path $TempDir $Case) "20261127"
    $Output = Join-Path $Work "output"
    $Images = Join-Path $Output "images"
    [IO.Directory]::CreateDirectory($Images) | Out-Null
    $Csv = Join-Path $Output "newsletter.csv"
    [IO.File]::WriteAllText($Csv, @'
section,slot,title,period,deadline,url,image_path,newsletter_date
business,1,"새 사업, 안내",11월,금요일,https://example.com/business?a=1&b=2,,2026-11-27
academy,4,새 교육,12월,월요일,https://example.com/academy,,
banner,1,새 배너 1,,,https://example.com/banner1,,
banner,3,새 배너 3,,,https://example.com/banner3,,
'@, $Utf8)
    $Html = Join-Path $Work "newsletter_20261127.html"
    $BusinessTop = if ($Case -eq "business-first") { 50 } else { 600 }
    $Map = @(
      '<IMG SRC="old.png" USEMAP="#Map">',
      '<map name="Map">',
      '<area alt="헤드라인" coords="0,100,100,150" href="https://example.com/headline">',
      "<area alt=`"사업안내1`" coords=`"0,$BusinessTop,100,650`"`n href=`"https://example.com/old-business`">",
      '<area alt="아카데미4" href="https://example.com/old-academy">',
      '<area alt="홍보배너1" href="https://example.com/old-banner1">',
      '<area alt="홍보배너2" href="https://example.com/fixed-banner2">',
      '<area alt="홍보배너3" href="https://example.com/old-banner3">',
      '<area alt="경제외교1" href="https://example.com/economy1">',
      '<area alt="경제외교2" href="https://example.com/economy2">',
      '<area alt="경제외교 우측배너" href="https://example.com/economy-banner">',
      '<area alt="수신거부" href="https://example.com/old-unsubscribe">',
      '<area alt="로고" href="https://example.com/protected?a=1&amp;b=2">'
    )
    foreach ($Slot in 1..6) { $Map += "<area alt=`"리스트$Slot`" href=`"https://example.com/market$Slot`">" }
    [IO.File]::WriteAllText($Html, (($Map + "</map>") -join "`n"), $Utf8)
    $Psd = Join-Path $Work "newsletter_20261127.psd"
    New-PsdFixture $Psd ($Case -eq "partial")
    $Vdi = Join-Path $Output "vdi_20261127.html"
    $Mutu = Join-Path $Output "mutu24_20261127.html"

    Invoke-Step "_internal/3_html/vdi.ps1" @("-Csv", $Csv, "-Html", $Html, "-Output", $Vdi, "-BestEffort")
    $VdiText = [IO.File]::ReadAllText($Vdi)
    foreach ($Expected in @('src="images/newsletter_20261127.png"', 'href="https://example.com/business?a=1&amp;b=2"',
      'href="https://example.com/academy"', 'href="https://example.com/fixed-banner2"',
      'href="https://example.com/protected?a=1&amp;b=2"', 'mberEmailRecive.api?type=')) {
      Assert-Equal $VdiText.Contains($Expected) $true "$Case VDI $Expected"
    }
    $ExpectedExit = if ($Case -eq "partial") { 2 } else { 0 }
    Invoke-Step "_internal/3_html/mutu24.ps1" @("-Template", (Join-Path $Root "_internal/3_html/mutu24_template.txt"),
      "-Csv", $Csv, "-Psd", $Psd, "-MapHtml", $Vdi, "-Output", $Mutu, "-IssueDate", "2026-11-27", "-BestEffort") $ExpectedExit
    $MutuText = [IO.File]::ReadAllText($Mutu)
    foreach ($Expected in @("2026년 11월 27일", "새 사업, 안내", "새 교육", "새 배너 1", "새 배너 3",
      "새 헤드라인 &amp; 소식", "새 경제 기사 1", "새 경제 기사 2", "새 Help Desk",
      'href="https://example.com/business?a=1&amp;b=2"', 'href="https://example.com/fixed-banner2"')) {
      Assert-Equal $MutuText.Contains($Expected) $true "$Case Mutu24 $Expected"
    }
    $MarketCount = if ($Case -eq "partial") { 5 } else { 6 }
    Assert-Equal ([regex]::Matches($MutuText, "새 시장 기사 \d").Count) $MarketCount "$Case market articles"
    Assert-Equal ($MutuText.IndexOf("<h2>KOTRA 사업안내</h2>") -lt $MutuText.IndexOf("<h2>KOTRA 해외시장뉴스</h2>")) ($Case -eq "business-first") "$Case section order"

    # Tiny placeholder images test ZIP packaging only, not Photoshop rendering.
    $Png = [Convert]::FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+a5XcAAAAASUVORK5CYII=")
    foreach ($Name in @("bg.png", "banner_01.png", "banner_02.png", "banner_03.png", "우측배너.png", "newsletter_20261127.png")) {
      [IO.File]::WriteAllBytes((Join-Path $Images $Name), $Png)
    }
    Invoke-Step "_internal/4_create_zip/create.ps1" @("-OutputDir", $Output)
    $Zip = [IO.Compression.ZipFile]::OpenRead((Join-Path $Output "20261127_반출.zip"))
    try {
      Assert-Equal $Zip.Entries.Count 8 "$Case ZIP entries"
      foreach ($Name in @("vdi_20261127.html", "mutu24_20261127.html", "images/우측배너.png")) {
        Assert-Equal ($null -ne $Zip.GetEntry($Name)) $true "$Case ZIP $Name"
      }
      $Reader = New-Object IO.StreamReader($Zip.GetEntry("mutu24_20261127.html").Open())
      try { Assert-Equal $Reader.ReadToEnd() $MutuText "$Case ZIP HTML contents" } finally { $Reader.Dispose() }
    } finally { $Zip.Dispose() }
    Write-Host "PASS: $Case VDI -> Mutu24 -> ZIP"
  }
} finally {
  if (Test-Path -LiteralPath $TempDir) { Remove-Item -LiteralPath $TempDir -Recurse -Force }
}
