# Run with Windows PowerShell 5.1: powershell -STA -File tests\test_newsletter_excel.ps1
# Uses a temporary copy and a separate Excel process. No VBProject trust required.
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$work = Join-Path ([IO.Path]::GetTempPath()) ('newsletter-test-' + [Guid]::NewGuid().ToString('N'))
[void](New-Item -ItemType Directory $work)
$file = Join-Path $work 'newsletter-test.xlsm'
Copy-Item (Join-Path $root '..\assets\newsletterDB.xlsm') $file
$excel = $null
$book = $null
$sheet = $null
function Assert-Equal($actual, $expected, [string]$label) {
    if ([string]$actual -cne [string]$expected) { throw "$label : expected [$expected], actual [$actual]" }
}
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 1
    $book = $excel.Workbooks.Open($file)
    $sheet = $book.Worksheets.Item(1)
    $macro = "'$($book.Name)'!NewsletterParser."
    Assert-Equal $sheet.Range('B1').MergeCells $false 'B1 is unmerged'
    Assert-Equal $sheet.Range('B6').MergeCells $false 'First business slot is unmerged'
    $excel.EnableEvents = $false
    $sheet.Range('B6:E13').ClearContents()
    $sheet.Range('B8').Value2 = 'Preserve existing row'
    $year = (Get-Date).Year
    $raw = "사업명: Paste test`n사업기간: $year.12.20~$year.12.21`n사업 신청기간: $year.12.1~$year.12.19`n희망 게재기간: $year.12.1~$year.12.18`n연결 링크: https://example.com/event?id=1&lang=ko"
    $excel.Run($macro + 'RegisterRawTextAtRow', $sheet, $raw, 1)
    Assert-Equal $sheet.Range('B6').Value2 'Paste test' 'B1 routes to first business slot'
    Assert-Equal $sheet.Range('B8').Value2 'Preserve existing row' 'Existing data survives'
    Assert-Equal $sheet.Range('E6').Value2 'https://example.com/event?id=1&lang=ko' 'URL is preserved'
    if ([string]$sheet.Range('C6').Value2 -notmatch '^12\.20\.\(') { throw 'Current year must have no prefix' }
    $sheet.Range('B6:E6').ClearContents()
    $futureYear = 2051
    $rawFuture = "사업명: Future test`n사업기간: $futureYear.1.15`n사업 신청기간: $futureYear.1.1~$futureYear.1.14`n희망 게재기간: $futureYear.1.1~$futureYear.1.14`n연결 링크: https://example.com/future"
    $excel.Run($macro + 'RegisterRawTextAtRow', $sheet, $rawFuture, 6)
    $prefix = if ([Math]::Truncate($futureYear / 100) -eq [Math]::Truncate($year / 100)) { '51.' } else { '2051.' }
    if ([string]$sheet.Range('C6').Value2 -notlike "$prefix*") { throw 'Noncurrent year must carry the year prefix' }
    $sheet.Range('B6:E6').ClearContents()
    $sheet.Activate()
    $sheet.Range('B1').Select()
    Add-Type -AssemblyName System.Windows.Forms
    $previousClipboard = [Windows.Forms.Clipboard]::GetDataObject()
    try {
        [Windows.Forms.Clipboard]::SetText($raw)
        $excel.EnableEvents = $true
        $excel.Run($macro + 'PasteRawTextAtSelection')
        Assert-Equal $sheet.Range('B6').Value2 'Paste test' 'Windows Unicode clipboard registration'
        Assert-Equal $excel.EnableEvents $true 'Events restored'
        Assert-Equal $sheet.Range('B8').Value2 'Preserve existing row' 'Clipboard paste preserves data'
    } finally {
        if ($null -ne $previousClipboard) { [Windows.Forms.Clipboard]::SetDataObject($previousClipboard, $true) }
    }
    Write-Host 'PASS: Windows Excel compilation, B1 routing, clipboard, dates and existing data.'
    $fixtures = Get-Content -LiteralPath (Join-Path $PSScriptRoot 'fixtures\newsletter_urls.json') -Raw -Encoding UTF8 | ConvertFrom-Json
    foreach ($case in $fixtures) {
        $failed = $false
        try { $actual = $excel.Run($macro + 'ExtractRequestURL', [string]$case.input) }
        catch { $failed = $true; if (-not $case.error) { throw } }
        if ($case.error) { Assert-Equal $failed $true $case.name }
        else { Assert-Equal $actual $case.expected $case.name }
    }
    Write-Host "PASS: $($fixtures.Count) URL cases, including all five supplied examples."
} finally {
    if ($null -ne $book) { $book.Close($false) }
    if ($null -ne $excel) { $excel.Quit() }
    foreach ($object in @($sheet, $book, $excel)) {
        if ($null -ne $object) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($object) }
    }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    Remove-Item -LiteralPath $work -Recurse -Force
}
