# 뉴스레터 자동화 사용방법

Last Update 2026.11.12.
by 윤서연

## 실행 환경

- Windows 10/11
- Windows PowerShell 5.1 이상(Windows 기본 포함)
- Adobe Photoshop(2단계에서 사용)
- Python 및 인터넷 연결 불필요

1·3·4·5단계는 Windows PowerShell과 .NET 기본 기능만 사용하므로 폐쇄망에서 별도 패키지를 설치하지 않습니다.

문서의 `[발행일8자리]`는 실제 발행일 8자리를 뜻합니다.  
예: 2026년 11월 3일 → `20261103`

## 1. 입력 파일 준비

Excel 원문 등록은 [`0_excel_macro/newsletterDB.xlsm`](0_excel_macro/newsletterDB.xlsm)을 사용합니다. 붙여넣기와 매크로 사용법은 [`0_excel_macro/README.md`](0_excel_macro/README.md)에 있습니다.

```text
newsletter-automation\
├─ run.cmd
└─ work_history\
   └─ [발행일8자리]\
      └─ input\
         ├─ newsletter_DB_[발행일8자리].xlsm 또는 .xlsx
         └─ [발행일8자리]_letter\
            ├─ newsletter_[발행일8자리].psd
            └─ newsletter_[발행일8자리].html
```

발행일이 2026년 11월 3일이면 모든 날짜를 `20261103`으로 맞춥니다.  
Excel 파일은 `.xlsm` 또는 `.xlsx` 중 하나만 넣습니다.

## 2. 실행 순서 요약

```text
입력 파일 준비
→ run.cmd 더블클릭
→ 발행일 8자리 입력
→ 1 입력
→ 2 입력
→ 3 입력
→ 4 입력
→ 5 입력
→ 0 입력하여 종료
→ 생성된 output\[발행일8자리]_반출.zip 파일 반출
```

## 3. 실행

`run.cmd`를 더블클릭하고 발행일 8자리를 입력합니다.

```text
20261103
```

## 4. 번호별 진행

---

### 1단계: `1` 입력 — Excel → CSV

**사용자 작업**

PowerShell 창에 `1`을 입력하고 Enter를 누릅니다.

**자동 처리**

Excel 파일의 내부 데이터를 직접 읽어 CSV와 배너 이미지를 추출합니다. Excel 프로그램이나 Python은 필요하지 않습니다.

**생성 파일**

```text
output\
├─ newsletter.csv
└─ images\
   ├─ banner_01.png
   └─ banner_03.png
```

---

### 2단계: `2` 입력 — Photoshop 전체 자동화

**사용자 작업**

PowerShell 창에 `2`를 입력하고 작업이 끝날 때까지 기다립니다.

**자동 처리**

- Photoshop 실행
- 원본 PSD 열기 또는 기존 문서 재사용
- PSD 위치에서 `newsletter.csv` 자동 탐색
- `fill.jsx` 실행
- 텍스트와 배너 입력
- 결과 PSD 및 PNG 저장

**생성 파일**

```text
output\
├─ newsletter_[발행일8자리].psd
└─ images\
   ├─ bg.png
   ├─ banner_02.png
   ├─ 우측배너.png
   └─ newsletter_[발행일8자리].png
```

**참고**

배너를 처리하기 전에 텍스트와 발행일을 반영한 전체 뉴스레터 PSD를 중간 저장합니다. 배너 입력이 실패하면 해당 배너를 원래 상태로 되돌리고 나머지 작업을 계속합니다. 예외로 중단되어도 그때까지 수정한 전체 PSD의 저장을 시도하며, 부분 결과는 로그에 `PARTIAL`로 표시합니다. 저장된 PSD는 레이어를 유지하므로 검수·수정 후 4단계에서 사용할 수 있습니다.

저장용 미리보기와 PSD 호환성 합성 이미지 생성을 생략하고, PNG는 웹용 미리보기 없이 직접 저장합니다. Photoshop 환경설정은 작업 종료 시 복원됩니다. 디스크 부족 등으로 PSD 저장 자체가 실패하면 이전에 저장된 결과를 보존하고 작업 문서를 열어 둡니다. 이 경우 공간을 확보한 뒤 `output`의 결과 PSD에 수동 저장하세요.

오류나 경고가 있을 때만 다음 파일이 생성됩니다.

```text
output\photoshop_automation_error.log
```

---

### 3단계: `3` 입력 — VDI HTML 생성

**사용자 작업**

PowerShell 창에 `3`을 입력하고 Enter를 누릅니다.

**자동 처리**

VDI HTML을 생성합니다.

**생성 파일**

```text
output\
└─ vdi_[발행일8자리].html
```

---

### 4단계: `4` 입력 — 무투24 HTML 생성

**사용자 작업**

PowerShell 창에 `4`를 입력하고 Enter를 누릅니다.

**자동 처리**

VDI HTML의 링크와 Photoshop 결과 PSD의 텍스트를 이용해 무투24 HTML을 생성합니다.

**생성 파일**

```text
output\mutu24_[발행일8자리].html
```

---

### 5단계: `5` 입력 — 반출 ZIP 생성

**사용자 작업**

PowerShell 창에 `5`를 입력하고 Enter를 누릅니다.

**자동 처리**

관리자페이지 업로드 이미지와 HTML 2개를 반출용 ZIP으로 묶습니다.

**생성 파일**

```text
output\[발행일8자리]_반출.zip
```

## 5. 종료

작업이 끝나면 `0`을 입력해 창을 종료합니다.  
생성된 `output\[발행일8자리]_반출.zip` 파일을 외부메일로 반출하여 사무실에서 작업을 이어갑니다.
