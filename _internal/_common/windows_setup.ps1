$WorkDir = (Get-Location).Path
$Root = (Resolve-Path (Join-Path $PSScriptRoot "..\..")).Path
$SourceRoot = Join-Path $Root "_internal"
$Issue8 = Split-Path $WorkDir -Leaf

if ($Issue8 -notmatch '^20\d{6}$') {
  throw "newsletter_works\YYYYMMDD 폴더 안에서 실행하세요. 현재 폴더: $Issue8"
}

try {
  $IssueDate = [DateTime]::ParseExact(
    $Issue8,
    "yyyyMMdd",
    [Globalization.CultureInfo]::InvariantCulture
  ).ToString("yyyy-MM-dd")
} catch {
  throw "작업 폴더의 날짜가 올바르지 않습니다: $Issue8"
}

$ExpectedWorkRoot = (Resolve-Path (Join-Path $Root "newsletter_works")).Path
if ((Split-Path $WorkDir -Parent) -ne $ExpectedWorkRoot) {
  throw "발행일 폴더는 newsletter_works 바로 아래에 있어야 합니다."
}

$InputDir = Join-Path $WorkDir "input"
$OutputDir = Join-Path $WorkDir "output"
$ImagesDir = Join-Path $OutputDir "images"

if (-not (Test-Path -LiteralPath $InputDir -PathType Container)) {
  throw "입력 폴더가 없습니다: $InputDir"
}

$ExcelFiles = @(
  Get-ChildItem -LiteralPath $InputDir -File |
    Where-Object { $_.Extension -ieq ".xlsm" -or $_.Extension -ieq ".xlsx" }
)
$ExpectedExcelPattern = "^newsletter_DB_${Issue8}\.(xlsm|xlsx)$"
if ($ExcelFiles.Count -ne 1 -or $ExcelFiles[0].Name -notmatch $ExpectedExcelPattern) {
  throw "input에 다음 이름의 엑셀 파일을 하나만 두세요: newsletter_DB_${Issue8}.xlsm 또는 .xlsx"
}
$ExcelFile = $ExcelFiles[0]

$NewsletterDirs = @(
  Get-ChildItem -LiteralPath $InputDir -Directory |
    Where-Object { $_.Name -match '^20\d{6}_letter$' }
)
$ExpectedNewsletterName = "${Issue8}_letter"
if ($NewsletterDirs.Count -ne 1 -or $NewsletterDirs[0].Name -ne $ExpectedNewsletterName) {
  throw "input에 다음 이름의 원본 폴더를 하나만 두세요: $ExpectedNewsletterName "
}
$NewsletterDir = $NewsletterDirs[0].FullName

$Psd = Join-Path $NewsletterDir "newsletter_${Issue8}.psd"
$SourceHtml = Join-Path $NewsletterDir "newsletter_${Issue8}.html"
foreach ($RequiredFile in @($Psd, $SourceHtml)) {
  if (-not (Test-Path -LiteralPath $RequiredFile -PathType Leaf)) {
    throw "필수 파일이 없습니다: $RequiredFile"
  }
}

$OtherCoreFiles = @(
  Get-ChildItem -LiteralPath $NewsletterDir -File |
    Where-Object {
      ($_.Extension -ieq ".psd" -or $_.Extension -ieq ".html") -and
      $_.FullName -ne $Psd -and $_.FullName -ne $SourceHtml
    }
)
if ($OtherCoreFiles.Count -gt 0) {
  throw "원본 폴더에 불필요한 PSD 또는 HTML 파일이 더 있습니다."
}

New-Item -ItemType Directory -Force -Path $OutputDir | Out-Null
New-Item -ItemType Directory -Force -Path $ImagesDir | Out-Null

$Excel = $ExcelFile.FullName
$Csv = Join-Path $OutputDir "newsletter.csv"
$ResultPsd = Join-Path $OutputDir "newsletter_${Issue8}.psd"
$VdiOutput = Join-Path $OutputDir "vdi_${Issue8}.html"
$MutuOutput = Join-Path $OutputDir "mutu24_${Issue8}.html"
$MutuTemplate = Join-Path $SourceRoot "3_html\mutu24_template.txt"
$PhotoshopScript = Join-Path $SourceRoot "2_photoshop\fill.jsx"
$PhotoshopRunner = Join-Path $OutputDir "_run_photoshop_newsletter.jsx"
$PhotoshopLog = Join-Path $OutputDir "photoshop_automation_error.log"
$WebPng = Join-Path $ImagesDir "newsletter_${Issue8}.png"
$BgPng = Join-Path $ImagesDir "bg.png"

function ConvertTo-JsPath {
  param([string]$Value)
  return $Value.Replace('\', '/').Replace('"', '\"')
}

function Open-ReviewFile {
  param([string]$Path)

  if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) {
    Write-Host "검수 파일이 없습니다: $Path" -ForegroundColor Yellow
    return
  }

  try {
    Start-Process -FilePath $Path
  } catch {
    Write-Host "검수 파일을 자동으로 열지 못했습니다: $Path" -ForegroundColor Yellow
  }
}

function Invoke-PhotoshopAutomation {
  if (-not (Test-Path -LiteralPath $Csv -PathType Leaf)) {
    Write-Host "CSV가 없습니다. 먼저 1단계를 실행하세요." -ForegroundColor Yellow
    return
  }

  if (-not (Test-Path -LiteralPath $PhotoshopScript -PathType Leaf)) {
    Write-Host "포토샵 스크립트가 없습니다: $PhotoshopScript" -ForegroundColor Yellow
    return
  }

  $RunnerLines = @(
    "#target photoshop",
    ('var NEWSLETTER_TEMPLATE_PATH = "{0}";' -f (ConvertTo-JsPath $Psd)),
    ('$' + '.evalFile(new File("{0}"));' -f (ConvertTo-JsPath $PhotoshopScript))
  )

  Remove-Item -LiteralPath $PhotoshopLog -Force -ErrorAction SilentlyContinue
  Set-Content -LiteralPath $PhotoshopRunner -Value $RunnerLines -Encoding Default

  try {
    Write-Host "포토샵 자동화를 실행 중입니다. 잠시 기다려 주세요..."
    $PhotoshopApplication = New-Object -ComObject "Photoshop.Application"
    $PhotoshopApplication.Visible = $true
    $null = $PhotoshopApplication.DoJavaScriptFile($PhotoshopRunner)

    if (Test-Path -LiteralPath $PhotoshopLog -PathType Leaf) {
      $PhotoshopStatus = Get-Content -LiteralPath $PhotoshopLog -TotalCount 1
      if ($PhotoshopStatus -eq "SUCCESS") {
        Remove-Item -LiteralPath $PhotoshopLog -Force -ErrorAction SilentlyContinue
        Write-Host "생성됨: $ResultPsd" -ForegroundColor Green
        Write-Host "생성됨: $WebPng" -ForegroundColor Green
      } else {
        Write-Host "포토샵 작업에 경고 또는 오류가 있습니다: $PhotoshopLog" -ForegroundColor Yellow
      }
    } else {
      Write-Host "포토샵 작업이 종료됐지만 상태 기록이 없습니다. output 폴더를 확인하세요." -ForegroundColor Yellow
    }
  } catch {
    $PhotoshopError = "FAILED`r`n" + $_.Exception.Message
    if (Test-Path -LiteralPath $PhotoshopLog -PathType Leaf) {
      Add-Content -LiteralPath $PhotoshopLog -Value ("`r`n실행 오류:`r`n" + $_.Exception.Message) -Encoding UTF8
    } else {
      Set-Content -LiteralPath $PhotoshopLog -Value $PhotoshopError -Encoding UTF8
    }
    Write-Host "포토샵 자동화 실패: $PhotoshopLog" -ForegroundColor Yellow

    $PhotoshopExecutable = Find-PhotoshopExecutable
    if ($PhotoshopExecutable) {
      Start-Process -FilePath $PhotoshopExecutable -ArgumentList ('"{0}"' -f $Psd)
      Write-Host "수동 복구를 위해 원본 PSD를 열었습니다." -ForegroundColor Yellow
    }
  } finally {
    Remove-Item -LiteralPath $PhotoshopRunner -Force -ErrorAction SilentlyContinue
  }
}

function Find-PhotoshopExecutable {
  $RegistryPaths = @(
    "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\Photoshop.exe",
    "HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\Photoshop.exe",
    "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\Photoshop.exe"
  )

  foreach ($RegistryPath in $RegistryPaths) {
    $RegistryEntry = Get-ItemProperty -LiteralPath $RegistryPath -ErrorAction SilentlyContinue
    if ($null -ne $RegistryEntry) {
      $RegistryExecutable = $RegistryEntry.'(default)'
      if ($RegistryExecutable -and (Test-Path -LiteralPath $RegistryExecutable -PathType Leaf)) {
        return $RegistryExecutable
      }
    }
  }

  $PhotoshopCommand = Get-Command "Photoshop.exe" -ErrorAction SilentlyContinue
  if ($null -ne $PhotoshopCommand -and $PhotoshopCommand.Source) {
    return $PhotoshopCommand.Source
  }

  $AdobeRoot = Join-Path $env:ProgramFiles "Adobe"
  if (Test-Path -LiteralPath $AdobeRoot -PathType Container) {
    $PhotoshopFolders = @(
      Get-ChildItem -LiteralPath $AdobeRoot -Directory -ErrorAction SilentlyContinue |
        Where-Object { $_.Name -like "Adobe Photoshop*" } |
        Sort-Object Name -Descending
    )
    foreach ($PhotoshopFolder in $PhotoshopFolders) {
      $PhotoshopExecutable = Join-Path $PhotoshopFolder.FullName "Photoshop.exe"
      if (Test-Path -LiteralPath $PhotoshopExecutable -PathType Leaf) {
        return $PhotoshopExecutable
      }
    }
  }

  return $null
}

Write-Host "발행일: $Issue8"
Write-Host "입력:  $InputDir"
Write-Host "출력: $OutputDir"

function Show-NewsletterMenu {
  Write-Host ""
  Write-Host "========================================"
  Write-Host "  뉴스레터 제작 자동화: $Issue8"
  Write-Host "========================================"
  Write-Host "  1  엑셀 → CSV"
  Write-Host "  2  포토샵 자동화 실행"
  Write-Host "  3  VDI HTML 생성"
  Write-Host "  4  무투24 HTML 생성"
  Write-Host "  5  반출용 ZIP 생성"
  Write-Host "  0  종료"
  Write-Host "========================================"
}

while ($true) {
  Show-NewsletterMenu
  $Choice = Read-Host "번호를 입력하세요"

  switch ($Choice.Trim()) {
    "1" {
      & powershell.exe -NoLogo -NoProfile -ExecutionPolicy Bypass `
        -File "$SourceRoot\1_excel_to_csv\export.ps1" `
        -Xlsx "$Excel" `
        -OutputDir "$OutputDir" `
        -AssetsDir "$ImagesDir" `
        -BestEffort

      $Step1종료Code = $LASTEXITCODE
      if ($Step1종료Code -eq 0) {
        Write-Host "생성됨: $Csv" -ForegroundColor Green
      } elseif ($Step1종료Code -eq 2) {
        Write-Host "경고가 있지만 생성됨: $Csv" -ForegroundColor Yellow
      } else {
        Write-Host "1단계 오류가 발생했습니다. 위 메시지를 확인하세요." -ForegroundColor Yellow
      }
    }

    "2" {
      Write-Host ""
      Invoke-PhotoshopAutomation
      if ((Test-Path -LiteralPath $ResultPsd -PathType Leaf) -and (Test-Path -LiteralPath $WebPng -PathType Leaf)) {
        Write-Host "============================================================" -ForegroundColor Cyan
        Write-Host "[검수 필수] 2단계 Photoshop 결과" -ForegroundColor Cyan
        Write-Host "============================================================" -ForegroundColor Cyan
        Write-Host "[ ] output\images\newsletter_${Issue8}.png의 배너 1·3의 모서리가 둥근지 확인하세요."
        Write-Host "[ ] output\images\bg.png가 newsletter_${Issue8}.psd의 해외시장뉴스 영역의 배너와 일치하는지 확인하세요. 컬러배경·오브제·텍스트가 모두 포함된 이미지여야 합니다."
        Open-ReviewFile -Path $WebPng
        Open-ReviewFile -Path $BgPng
      }
    }

    "3" {
      & powershell.exe -NoLogo -NoProfile -ExecutionPolicy Bypass `
        -File "$SourceRoot\3_html\vdi.ps1" `
        -Csv "$Csv" `
        -Html "$SourceHtml" `
        -Output "$VdiOutput" `
        -BestEffort
      $Step3종료Code = $LASTEXITCODE
      if ($Step3종료Code -eq 0 -or $Step3종료Code -eq 2) {
        if ($Step3종료Code -eq 0) {
          Write-Host "생성됨: $VdiOutput" -ForegroundColor Green
        } else {
          Write-Host "경고가 있지만 생성됨: $VdiOutput" -ForegroundColor Yellow
        }
        Write-Host "============================================================" -ForegroundColor Cyan
        Write-Host "[검수 필수] 3단계 VDI HTML 결과" -ForegroundColor Cyan
        Write-Host "============================================================" -ForegroundColor Cyan
        Write-Host "[ ] output\vdi_${Issue8}.html을 열어 모든 요소가 올바른 URL로 연결되는지 확인하세요."
        Write-Host "[ ] 모든 URL을 직접 열고, 열린 페이지 안에 네이버폼·구글폼·모아폼 유도 링크나 QR코드가 없는지 확인하세요. 만약 있다면, 해당 글을 이번 뉴스레터에서 제거해야 합니다."
        Open-ReviewFile -Path $VdiOutput
      } else {
        Write-Host "3단계 오류가 발생했습니다. 위 메시지를 확인하세요." -ForegroundColor Yellow
      }
    }

    "4" {
      if (-not (Test-Path -LiteralPath $Csv -PathType Leaf)) {
        Write-Host "CSV가 없습니다. 먼저 1단계를 실행하세요." -ForegroundColor Yellow
        continue
      }
      if (-not (Test-Path -LiteralPath $ResultPsd -PathType Leaf)) {
        Write-Host "포토샵 결과 PSD가 없습니다. 먼저 2단계를 실행하세요." -ForegroundColor Yellow
        continue
      }
      if (-not (Test-Path -LiteralPath $VdiOutput -PathType Leaf)) {
        Write-Host "VDI HTML이 없습니다. 먼저 3단계를 실행하세요." -ForegroundColor Yellow
        continue
      }

      & powershell.exe -NoLogo -NoProfile -ExecutionPolicy Bypass `
        -File "$SourceRoot\3_html\mutu24.ps1" `
        -Template "$MutuTemplate" `
        -Csv "$Csv" `
        -Psd "$ResultPsd" `
        -MapHtml "$VdiOutput" `
        -Output "$MutuOutput" `
        -IssueDate "$IssueDate" `
        -BestEffort

      $Step4종료Code = $LASTEXITCODE
      if ($Step4종료Code -eq 0 -or $Step4종료Code -eq 2) {
        if ($Step4종료Code -eq 0) {
          Write-Host "생성됨: $MutuOutput" -ForegroundColor Green
        } else {
          Write-Host "경고가 있지만 생성됨: $MutuOutput" -ForegroundColor Yellow
        }
        Write-Host "============================================================" -ForegroundColor Cyan
        Write-Host "[검수 필수] 4단계 무투24 HTML 결과" -ForegroundColor Cyan
        Write-Host "============================================================" -ForegroundColor Cyan
        Write-Host "[ ] output\mutu24_${Issue8}.html을 열어 모든 요소가 올바른 URL로 연결되는지 확인하세요."
        Write-Host "[ ] 모든 URL을 직접 열고, 열린 페이지 안에 네이버폼·구글폼·모아폼 유도 링크나 QR코드가 없는지 확인하세요. 만약 있다면, 해당 글을 이번 뉴스레터에서 제거해야 합니다."
        Open-ReviewFile -Path $MutuOutput
      } else {
        Write-Host "4단계 오류가 발생했습니다. 위 메시지를 확인하세요." -ForegroundColor Yellow
      }
    }

    "5" {
      & powershell.exe -NoLogo -NoProfile -ExecutionPolicy Bypass `
        -File "$SourceRoot\4_create_zip\create.ps1" `
        -OutputDir "$OutputDir"

      if ($LASTEXITCODE -ne 0) {
        Write-Host "5단계 오류가 발생했습니다. 위 메시지를 확인하세요." -ForegroundColor Yellow
      }
    }

    "0" {
      Write-Host "작업을 종료합니다."
      return
    }

    default {
      Write-Host "1, 2, 3, 4, 5 또는 0을 입력하세요." -ForegroundColor Yellow
    }
  }
}
