[CmdletBinding()]
param(
  [Parameter(Mandatory = $true)][string]$OutputDir,
  [string]$SearchRoot = $env:USERPROFILE
)

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

# ---------------------------------------------------------
# Helper Functions
# ---------------------------------------------------------
function Assert-FilesExist {
  param(
    [string]$BaseDir,
    [string[]]$FileNames,
    [string]$LocationLabel
  )
  $missing = @($FileNames | Where-Object {
    -not (Test-Path -LiteralPath (Join-Path $BaseDir $_) -PathType Leaf)
  })
  if ($missing.Count -gt 0) {
    throw "$LocationLabel 에 다음 필수 파일이 없습니다: $($missing -join ', ')`n확인 경로: $BaseDir"
  }
}

function Copy-ThumbnailFromPc {
  param(
    [string]$SearchRoot,
    [string]$Issue8,
    [string]$DestinationPath
  )
  if (Test-Path -LiteralPath $DestinationPath -PathType Leaf) { return }

  $found = Get-ChildItem -LiteralPath $SearchRoot -File -Recurse -ErrorAction SilentlyContinue |
    Where-Object { $_.Name -match "^${Issue8}\s*카톡소식썸네일\.png$" } |
    Select-Object -First 1

  if (-not $found) {
    $expectedName = Split-Path $DestinationPath -Leaf
    throw "PC 전체에서 '$expectedName' (또는 공백 포함 파일)을 찾지 못했습니다. 파일 이름에 날짜($Issue8)가 정확히 들어있는지 확인해 주세요."
  }

  Copy-Item -LiteralPath $found.FullName -Destination $DestinationPath -Force
  Write-Host "[완료] 카톡 소식 썸네일을 찾아 복사했습니다: $($found.FullName)" -ForegroundColor Green
}

function New-TransferZip {
  param(
    [string]$ZipPath,
    [hashtable[]]$Entries # @{ Source = "..."; EntryName = "..." }
  )
  if (Test-Path -LiteralPath $ZipPath -PathType Leaf) {
    Remove-Item -LiteralPath $ZipPath -Force
  }

  $archive = [IO.Compression.ZipFile]::Open($ZipPath, [IO.Compression.ZipArchiveMode]::Create)
  try {
    foreach ($entry in $Entries) {
      [IO.Compression.ZipFileExtensions]::CreateEntryFromFile(
        $archive,
        $entry.Source,
        $entry.EntryName,
        [IO.Compression.CompressionLevel]::Optimal
      ) | Out-Null
    }
  } finally {
    $archive.Dispose()
  }
}

# ---------------------------------------------------------
# Main Execution
# ---------------------------------------------------------
try {
  if (-not (Test-Path -LiteralPath $OutputDir -PathType Container)) {
    throw "출력(output) 폴더를 찾을 수 없습니다: $OutputDir"
  }
  $resolvedOutput = (Resolve-Path -LiteralPath $OutputDir).Path
  $issue8Dir      = Split-Path $resolvedOutput -Parent
  $issue8         = Split-Path $issue8Dir -Leaf

  if ($issue8 -notmatch '^20\d{6}$') {
    throw "상위 폴더 이름이 날짜 형식(YYYYMMDD)이어야 합니다. 현재 폴더명: $issue8"
  }
  $null = [DateTime]::ParseExact($issue8, "yyyyMMdd", [Globalization.CultureInfo]::InvariantCulture)

  # 로컬 경로 및 원본 파일명 정의
  $imagesDir         = Join-Path $resolvedOutput "images"
  $inputDir          = Join-Path $issue8Dir "input"
  $thumbFileName     = "${issue8}카톡소식썸네일.png"
  $destThumbPath     = Join-Path $resolvedOutput $thumbFileName
  $kakaoTemplateName = "★카카오톡 뉴스레터 메인 이미지 템플릿.png"

  # ZIP 내부에서 사용될 폴더/파일명 정의
  $zipImagesFolder       = "관리자페이지에 업로드할 이미지"
  $zipThumbEntryName     = "카카오톡 소식 썸네일.png"
  $zipTemplateEntryName  = "카카오톡 와이드 리스트형 메시지의 메인 이미지.png"

  $imageFiles = @(
    "bg.png", "banner_01.png", "banner_02.png", "banner_03.png",
    "우측배너.png", "newsletter_${issue8}.png"
  )
  $htmlFiles = @("vdi_${issue8}.html", "mutu24_${issue8}.html")

  # 1. 썸네일 검색 및 복사 (PC에서는 '${Issue8}카톡소식썸네일.png' 형태로 검색)
  Copy-ThumbnailFromPc -SearchRoot $SearchRoot -Issue8 $issue8 -DestinationPath $destThumbPath

  # 2. 폴더별 필수 파일 일괄 검증
  Assert-FilesExist -BaseDir $inputDir       -FileNames @($kakaoTemplateName) -LocationLabel "input 폴더"
  Assert-FilesExist -BaseDir $imagesDir      -FileNames $imageFiles           -LocationLabel "output\images 폴더"
  Assert-FilesExist -BaseDir $resolvedOutput -FileNames $htmlFiles            -LocationLabel "output 폴더"

  # 3. ZIP 압축 엔트리 매핑 (Source 실제 경로 -> EntryName ZIP 내부 경로 및 이름)
  $zipEntries = @(
    foreach ($img in $imageFiles) {
      @{ Source = (Join-Path $imagesDir $img); EntryName = "$zipImagesFolder/$img" }
    }
    foreach ($html in $htmlFiles) {
      @{ Source = (Join-Path $resolvedOutput $html); EntryName = $html }
    }
    @{ Source = $destThumbPath;                           EntryName = $zipThumbEntryName }
    @{ Source = (Join-Path $inputDir $kakaoTemplateName); EntryName = $zipTemplateEntryName }
  )

  # 4. ZIP 생성
  $zipPath = Join-Path $resolvedOutput "${issue8}_반출.zip"
  New-TransferZip -ZipPath $zipPath -Entries $zipEntries

  Write-Host "[성공] 반출용 ZIP 파일이 생성되었습니다: $zipPath" -ForegroundColor Cyan
  exit 0
} catch {
  Write-Host "`n[오류 발생] $($_.Exception.Message)`n" -ForegroundColor Red
  exit 1
}
