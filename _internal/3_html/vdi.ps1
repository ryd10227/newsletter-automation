[CmdletBinding()]
param(
  [Parameter(Mandatory = $true)][string]$Csv,
  [Parameter(Mandatory = $true)][string]$Html,
  [Parameter(Mandatory = $true)][string]$Output,
  [switch]$BestEffort
)

$ErrorActionPreference = "Stop"
$UnsubscribeUrl = "https://www.kotra.or.kr/membership/mberEmailRecive.api?type="
$MainImageUrl = "https://www.kotra.or.kr/module/upload/image/selectImageDetail.do?usrimgId="
$MainImageComment = "<!-- 외부망에서 관리자 사이트에 이미지를 업로드 한 뒤, 이미지 링크의 맨 뒤 숫자 6자리를 입력하세요. -->"
$Prefixes = @{ business = "사업안내"; academy = "아카데미"; banner = "홍보배너" }
$Capacities = @{ business = 8; academy = 4; banner = 3 }
$Warnings = New-Object System.Collections.Generic.List[string]

function Get-AttrValue {
  param([string]$Tag, [string]$Name)
  $Match = [regex]::Match($Tag, "\b$([regex]::Escape($Name))\s*=\s*([`"'])(.*?)\1", "IgnoreCase,Singleline")
  if (-not $Match.Success) { return "" }
  return [Net.WebUtility]::HtmlDecode($Match.Groups[2].Value).Trim()
}

function Get-ManagedKey {
  param([string]$Alt)
  foreach ($Section in @("business", "academy", "banner")) {
    $Match = [regex]::Match($Alt, "^$([regex]::Escape($Prefixes[$Section]))(\d+)$")
    if ($Match.Success) {
      $Slot = [int]$Match.Groups[1].Value
      if ($Slot -ge 1 -and $Slot -le $Capacities[$Section]) {
        return "$Section|$Slot"
      }
    }
  }
  return $null
}

function Set-Href {
  param([string]$Tag, [string]$Url)
  $Pattern = "\s+href\s*=\s*([`"']).*?\1"
  $Regex = New-Object Text.RegularExpressions.Regex($Pattern, ([Text.RegularExpressions.RegexOptions]::IgnoreCase -bor [Text.RegularExpressions.RegexOptions]::Singleline))
  if ($Url) {
    $Escaped = [Net.WebUtility]::HtmlEncode($Url)
    $Attribute = ' href="' + $Escaped + '"'
    if ($Regex.IsMatch($Tag)) {
      return $Regex.Replace($Tag, [Text.RegularExpressions.MatchEvaluator]{ param($m) $Attribute }, 1)
    }
    return $Tag.Substring(0, $Tag.Length - 1) + $Attribute + ">"
  }
  return $Regex.Replace($Tag, "", 1)
}

function Read-CsvLinks {
  param([string]$Path)
  $Links = @{}
  $Rows = @(Import-Csv -LiteralPath $Path -Encoding UTF8)
  if ($Rows.Count -eq 0) { throw "CSV에 데이터 행이 없습니다." }
  $Names = @($Rows[0].PSObject.Properties.Name)
  foreach ($Required in @("section", "slot", "url")) {
    if ($Names -notcontains $Required) { throw "CSV에 section, slot, url 열이 필요합니다." }
  }
  $LineNo = 1
  foreach ($Row in $Rows) {
    $LineNo++
    $Section = ([string]$Row.section).Trim().ToLowerInvariant()
    if (-not $Prefixes.ContainsKey($Section)) { continue }
    [int]$Slot = 0
    if (-not [int]::TryParse(([string]$Row.slot).Trim(), [ref]$Slot)) {
      $Message = "CSV 행 $LineNo 의 연번이 숫자가 아니어서 건너뛰었습니다."
      if ($BestEffort) { $Warnings.Add($Message); continue } else { throw $Message }
    }
    if ($Slot -lt 1 -or $Slot -gt $Capacities[$Section]) {
      $Message = "CSV 행 $LineNo 의 항목이 $Section HTML 정원을 초과했습니다."
      if ($BestEffort) { $Warnings.Add($Message); continue } else { throw $Message }
    }
    $Url = (([string]$Row.url) -split "`r?`n", 2)[0].Trim()
    if ($Url -notmatch '^https?://') {
      $Message = "CSV 행 $LineNo 에 잘못된 URL이 있어 건너뛰었습니다: $Url"
      if ($BestEffort) { $Warnings.Add($Message); continue } else { throw $Message }
    }
    $Key = "$Section|$Slot"
    if ($Links.ContainsKey($Key)) {
      $Message = "CSV에 $Section 구역의 $Slot번 자료가 중복되어 뒤의 행을 건너뛰었습니다."
      if ($BestEffort) { $Warnings.Add($Message); continue } else { throw $Message }
    }
    $Links[$Key] = $Url
  }
  return $Links
}

function Get-ProtectedHrefs {
  param([string]$Source)
  $Result = @{}
  $Index = 0
  foreach ($Match in [regex]::Matches($Source, "<area\b[^>]*>", "IgnoreCase,Singleline")) {
    $Index++
    $Tag = $Match.Value
    $Alt = Get-AttrValue $Tag "alt"
    if ((Get-ManagedKey $Alt) -or $Alt -eq "수신거부") { continue }
    $HrefMatch = [regex]::Match($Tag, "\s+href\s*=\s*([`"']).*?\1", "IgnoreCase,Singleline")
    $Result["$Index`:$Alt"] = if ($HrefMatch.Success) { $HrefMatch.Value } else { "" }
  }
  return $Result
}

function Test-HashtableEqual {
  param([hashtable]$Left, [hashtable]$Right)
  if ($Left.Count -ne $Right.Count) { return $false }
  foreach ($Key in $Left.Keys) {
    if (-not $Right.ContainsKey($Key) -or $Right[$Key] -ne $Left[$Key]) { return $false }
  }
  return $true
}

try {
  $Source = [IO.File]::ReadAllText((Resolve-Path -LiteralPath $Html).Path, [Text.Encoding]::UTF8)
  $ProtectedBefore = Get-ProtectedHrefs $Source
  try { $Links = Read-CsvLinks (Resolve-Path -LiteralPath $Csv).Path } catch {
    if (-not $BestEffort) { throw }
    $Links = @{}
    $Warnings.Add("CSV를 읽지 못해 기존 링크를 유지했습니다: $($_.Exception.Message)")
  }

  $Counts = @{ business = 0; academy = 0; banner = 0; preserved = 0; removed = 0; unsubscribe = 0 }
  $AreaEvaluator = [Text.RegularExpressions.MatchEvaluator]{
    param($Match)
    $LeadingWs = $Match.Groups[1].Value
    $Tag = $Match.Groups[2].Value
    $Alt = Get-AttrValue $Tag "alt"
    if ($Alt -eq "수신거부") {
      $Counts.unsubscribe++
      return $LeadingWs + (Set-Href $Tag $UnsubscribeUrl)
    }
    $Key = Get-ManagedKey $Alt
    if (-not $Key) { return $Match.Value }
    if ($Key -eq "banner|2") { $Counts.preserved++; return $Match.Value }
    if ($Links.ContainsKey($Key)) {
      $Section = $Key.Split("|")[0]
      $Counts[$Section]++
      return $LeadingWs + (Set-Href $Tag $Links[$Key])
    }
    # 사업안내(business) 슬롯이 CSV에 없는 경우 해당 <area> 태그 줄 자체를 삭제
    if ($Key.StartsWith("business|")) {
      $Counts.removed++
      return ""
    }
    $Counts.preserved++
    return $Match.Value
  }
  # 태그 앞의 들여쓰기 공백까지 함께 매칭하여 삭제 시 빈 줄이 남지 않도록 처리
  $AreaRegex = New-Object Text.RegularExpressions.Regex("([ \t\r\n]*)(<area\b[^>]*>)", ([Text.RegularExpressions.RegexOptions]::IgnoreCase -bor [Text.RegularExpressions.RegexOptions]::Singleline))
  $Result = $AreaRegex.Replace($Source, $AreaEvaluator)
  if (-not $BestEffort -and $Counts.unsubscribe -ne 1) { throw 'alt= 속성을 가진 영역이 정확히 하나여야 합니다:"수신거부".' }
  if ($BestEffort -and $Counts.unsubscribe -ne 1) { $Warnings.Add('alt= 속성을 가진 영역 하나를 찾지 못했습니다:"수신거부".') }

  $HtmlName = [IO.Path]::GetFileName($Html)
  $NameMatch = [regex]::Match($HtmlName, "^newsletter_(20\d{6})\.html$", "IgnoreCase")
  if (-not $NameMatch.Success) { throw "HTML 파일 이름은 newsletter_YYYYMMDD.html이어야 합니다: $HtmlName" }

  $ImageState = @{ Count = 0 }
  $ImageEvaluator = [Text.RegularExpressions.MatchEvaluator]{
    param($Match)
    $ImageState.Count++
    $Indent = $Match.Groups[1].Value
    $Tag = $Match.Groups[2].Value
    $SrcPattern = "\bsrc\s*=\s*([`"']).*?\1"
    $Attr = 'src="' + $MainImageUrl + '"'
    $SrcRegex = New-Object Text.RegularExpressions.Regex($SrcPattern, ([Text.RegularExpressions.RegexOptions]::IgnoreCase -bor [Text.RegularExpressions.RegexOptions]::Singleline))
    $UpdatedTag = if ($SrcRegex.IsMatch($Tag)) {
      $SrcRegex.Replace($Tag, [Text.RegularExpressions.MatchEvaluator]{ param($m) $Attr }, 1)
    } else {
      $Tag.Substring(0, $Tag.Length - 1) + " $Attr>"
    }
    return "$Indent$MainImageComment`r`n$Indent$UpdatedTag"
  }
  $MainImagePattern = "(?m)^([ \t]*)(<img\b(?=[^>]*\busemap\s*=\s*([`"'])#Map\3)[^>]*>)"
  $MainImageRegex = New-Object Text.RegularExpressions.Regex($MainImagePattern, ([Text.RegularExpressions.RegexOptions]::IgnoreCase -bor [Text.RegularExpressions.RegexOptions]::Singleline))
  $Result = $MainImageRegex.Replace($Result, $ImageEvaluator)
  if ($ImageState.Count -ne 1) {
    $Message = 'Expected exactly one main image using usemap="#Map".'
    if ($BestEffort) { $Warnings.Add($Message) } else { throw $Message }
  }
  if (-not (Test-HashtableEqual $ProtectedBefore (Get-ProtectedHrefs $Result))) {
    $Message = "관리 대상 구역 밖의 링크가 변경되었습니다."
    if ($BestEffort) { $Warnings.Add($Message) } else { throw $Message }
  }

  $Parent = Split-Path -Parent $Output
  if ($Parent) { [IO.Directory]::CreateDirectory($Parent) | Out-Null }
  [IO.File]::WriteAllText($Output, $Result, (New-Object Text.UTF8Encoding($true)))
  Write-Host "VDI HTML: $Output"
  Write-Host ("링크: 사업안내 {0}, 아카데미 {1}, 배너 {2}; 유지 {3}; 제거 {4}; 수신거부 {5}" -f $Counts.business, $Counts.academy, $Counts.banner, $Counts.preserved, $Counts.removed, $Counts.unsubscribe)
  foreach ($Warning in $Warnings) { Write-Warning $Warning }
  if ($Warnings.Count -gt 0) { exit 2 }
  exit 0
} catch {
  Write-Error $_.Exception.Message
  exit 1
}
