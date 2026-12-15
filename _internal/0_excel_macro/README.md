# 뉴스레터 Excel

`../../assets/newsletterDB.xlsm`을 Windows Excel에서 열고 매크로를 사용합니다. 별도 Python 설치나 VBA 코드 가져오기는 필요하지 않습니다. 첨부받은 단일 `최종 업로드` 시트를 기준으로 두 매크로 폴더를 이곳에 통합했습니다.

## 원문 붙여넣기

- `B1`을 한 번 클릭하고 `Ctrl+V`를 누릅니다. 사업안내형·아카데미·배너형을 구분해 해당 구역에 등록합니다.
- 사업안내형과 배너형은 첫 빈 행을 사용합니다. 배너 2의 해외정보팀 영역은 건너뜁니다.
- 아카데미에 기존 자료가 있으면 B1에서는 덮어쓰지 않습니다. 교체하려면 기존처럼 아카데미 구역 B열에 붙여넣습니다.
- 기존의 사업안내형 `B6:B13`, 아카데미 `B18:B21`, 배너형 `B26:B28` 입력도 사용할 수 있습니다.
- 모든 병합을 해제해 여러 줄·탭이 포함된 일반 붙여넣기에서도 병합 경고가 나지 않게 했습니다. 원문으로 인식되면 펼쳐진 입력을 되돌린 뒤 등록하므로 기존 표와 데이터가 보존됩니다.
- Windows 32/64비트의 유니코드 클립보드를 사용하며 Microsoft Forms 참조 설정이 필요하지 않습니다.

사업안내 8건, 아카데미 4건, 배너 3칸과 CSV 추출용 표 위치는 유지합니다. 초기화 매크로도 안내 행을 다시 병합하지 않습니다.

## URL 입력

`연결 링크`, `연결 링크 (url)`, `URL`, `링크` 등은 대소문자·공백·괄호·굵게 표시·전각 콜론과 무관하게 인식합니다. 주소가 다음 줄이나 빈 줄 뒤에 있어도 읽습니다. 링크 라벨이 전혀 없으면 본문에 있는 유일한 주소를 사용합니다. 빈 링크 항목 다음의 다른 필드에서 주소를 가져오지는 않습니다.

쿼리 문자열과 `&`, `%` 인코딩, `#` 위치, 주소 내부의 괄호를 보존합니다. Markdown·따옴표로 감싼 주소도 처리하며 `www.`로 시작하면 `https://`를 붙입니다. 기존처럼 `kotra.or.kr`만 `www.kotra.or.kr`로 보정합니다. 선택할 주소가 여러 개면 임의로 하나를 넣지 않고 입력 수정을 요청합니다.

## 날짜 표기

원문 등록 이벤트가 실행될 때마다 Windows PC의 현재 연도를 읽습니다. 올해 날짜는 `월.일.(요일)`, 다른 연도는 `27.월.일.(요일)`처럼 표시합니다. 세기가 다른 연도는 혼동을 피하려고 `2100.월.일.(요일)`처럼 네 자리로 표시합니다. 연도가 없는 원문 날짜는 작업 시점의 연도로 해석합니다.

## 개발과 검증

`src`는 UTF-8 소스입니다. 배포 XLSM 내부에는 CP949와 CRLF로 저장합니다. 원본 Excel의 프로젝트 참조와 시트 코드 이름을 보존하며, 오래된 컴파일 캐시는 제거합니다.

개발용 Python 환경에 `oletools==0.60.2`를 설치한 뒤 저장소 루트에서 실행합니다. 사용자 PC에서는 필요하지 않습니다.

```text
python _internal/tools/build_newsletter_workbook.py assets/newsletterDB.xlsm assets/newsletterDB.xlsm
python -m unittest discover -s _internal/tests -p test_newsletter_workbook.py
powershell -STA -File _internal\tests\test_newsletter_excel.ps1
```

Mac에서는 ZIP/XML, VBA 소스 일치, 한글 인코딩, 컴파일 캐시 제거와 표 보존을 검사합니다. Windows Excel의 실제 컴파일·클립보드·이벤트 실행 검증은 별도로 필요합니다.

선택적으로 Python 3.9~3.11과 `vb2py==0.4.1`에서 `python -m unittest discover -s _internal/tests -p test_newsletter_parser.py`를 실행하면 실제 VBA 함수의 분기를 변환 실행해 URL 회귀 사례를 검사합니다. 이 보조 검사는 Windows Excel 실행을 대체하지 않습니다.
