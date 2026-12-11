# naver_news_crawl
This is for daily monitoring every morning!
# 네이버 뉴스 검색 크롤러 사용법

네이버 뉴스 검색 결과를 키워드와 날짜 기준으로 수집하여 Excel 파일로 저장하는 프로그램입니다.

수집 결과는 `.xlsx` 파일로 저장되며, 기사 목록, 날짜별 요약, 언론사별 요약, 키워드별 요약, 제외어로 제외된 기사 목록을 확인할 수 있습니다.

---

## 1. 주요 기능

- 여러 키워드 동시 검색
- 최근 1일 또는 특정 날짜 범위 검색
- 관련도순 / 최신순 / 오래된순 정렬 선택
- 기사 제목 제외어 설정
- URL 기준 중복 기사 제거
- 기사 제목에 실제 URL 하이퍼링크 적용
- 지면 정보 수집
- Excel 파일 자동 저장
- 제외어로 제외된 기사 별도 시트 저장

---

## 2. 수집 항목

기본적으로 아래 항목을 수집합니다.

| 컬럼 | 설명 |
|---|---|
| keyword | 검색 키워드 |
| published_date / 날짜 | 기사 날짜 |
| press | 언론사명 |
| media | Online 또는 Online/Printed |
| article_hyperlink | 클릭 가능한 기사 제목 |
| title | 기사 제목 |
| published_text | 네이버 화면에 표시된 날짜 텍스트 |
| paper_info | 지면 정보. 예: A5면 1단 |
| url | 원문 기사 URL |
| naver_news_url | 네이버뉴스 URL |
| press_url | 언론사 프로필 URL |
| summary | 기사 요약문 |
| search_mode | 검색 모드 |
| period_start | 검색 시작일 |
| period_end | 검색 종료일 |
| page_start | 검색 페이지 시작 번호 |
| search_page_url | 검색 결과 페이지 URL |
| collected_at | 수집 시각 |
| published_date_source | 날짜 산정 기준 |

---

## 3. 실행 방법

### 3.1 exe 파일로 실행하는 경우

`dist` 폴더 안의 실행 파일을 더블클릭하거나 PowerShell에서 실행합니다.

```powershell
.\naver_news_crawler.exe
```
### 3.2 Python으로 실행하는 경우

필요 패키지를 먼저 설치합니다.
```powershell
py -3.9 -m pip install pandas openpyxl requests beautifulsoup4
```
그다음 app_cli.py를 실행합니다.
```powershell
py -3.9 app_cli.py
```
## 4. 입력값 설명

프로그램을 실행하면 아래 순서대로 입력합니다.

### 4.1 키워드 입력

검색할 키워드를 입력합니다.

키워드가 하나일 경우:

ASML

여러 개일 경우 쉼표로 구분합니다.

ASML, 삼성전자, SK하이닉스

각 키워드는 순서대로 수집되며, 결과 파일에서는 keyword 컬럼으로 구분됩니다.

### 4.2 날짜 입력

날짜 입력 방식은 세 가지입니다.

최근 1일 검색

아무것도 입력하지 않고 Enter를 누릅니다.

하루만 검색
2026-05-22

아래 형식도 사용할 수 있습니다.

2026.05.22
20260522
2026/05/22
날짜 범위 검색
2026-05-22~2026-06-11

범위 검색을 하면 프로그램이 하루 단위로 나누어 수집합니다.

### 4.3 정렬 방식 선택

아래 중 하나를 입력합니다.

입력값	의미
0	관련도순
1	최신순
2	오래된순

아무것도 입력하지 않고 Enter를 누르면 기본값은 오래된순입니다.

정렬 선택 [2]:
### 4.4 기사 제목 제외어 입력

기사 제목에 특정 단어가 포함된 기사를 제외할 수 있습니다.

예:

주가, 부동산, ETF, IPO

위처럼 입력하면 기사 제목에 주가, 부동산, ETF, IPO가 포함된 기사는 최종 articles 시트에서 제외됩니다.

제외어가 없으면 그냥 Enter를 누릅니다.

제외어 비교는 대소문자와 공백을 무시합니다.

예를 들어 제외어를 아래처럼 입력하면:

스페이스X

아래 제목도 제외됩니다.

스페이스 X 관련주 급등
### 4.5 날짜별 최대 페이지 수 입력

각 날짜마다 최대 몇 페이지까지 검색할지 입력합니다.

기본값은 200입니다.

날짜별 최대 페이지 수를 입력하세요. 보통 200이면 충분합니다 [200]:

보통은 그냥 Enter를 눌러 기본값을 사용하면 됩니다.

네이버 뉴스 검색은 한 페이지당 약 10건이므로, 200페이지는 날짜당 최대 약 2,000건까지 시도하는 설정입니다.

### 4.6 저장 경로 입력

저장할 Excel 파일명을 입력합니다.

아무것도 입력하지 않고 Enter를 누르면 자동 파일명으로 저장됩니다.

자동 파일명 예시:

output\naver_news_ASML_2026-05-22_to_2026-06-11_오래된순_20260709_153000.xlsx

직접 저장 경로를 입력할 수도 있습니다.

C:\Users\USER\Desktop\Jupyter\result.xlsx

확장자를 입력하지 않으면 자동으로 .xlsx가 붙습니다.

## 5. 결과 파일 구조

수집이 완료되면 Excel 파일이 생성됩니다.

기본 저장 위치는 output 폴더입니다.

결과 파일에는 보통 아래 시트가 포함됩니다.

### 5.1 articles

최종 기사 목록입니다.

제목 제외어가 적용된 후 남은 기사만 저장됩니다.

article_hyperlink 컬럼은 클릭 가능한 기사 제목입니다.

### 5.2 daily_summary

날짜별 기사 수 요약입니다.

날짜	article_count
2026/05/22	20
2026/05/23	15
### 5.3 press_summary

언론사별 기사 수 요약입니다.

press	article_count
연합뉴스	10
매일경제	8
### 5.4 keyword_summary

키워드별 기사 수 요약입니다.

keyword	article_count
ASML	100
삼성전자	80
### 5.5 excluded_by_title

제목 제외어 때문에 제외된 기사 목록입니다.

제외된 기사를 검토할 때 사용합니다.

주요 컬럼:

컬럼	설명
matched_exclude_word	어떤 제외어에 걸렸는지
excluded_reason	제외 사유
title	기사 제목
press	언론사
url	기사 URL
5.6 exclude_summary

제외어 적용 요약입니다.

항목	값
입력 제외어	주가, 부동산, ETF
제외 적용 전 기사 수	500
제외된 기사 수	30
최종 articles 저장 기사 수	470
### 5.7 exclude_word_summary

제외어별 제외 기사 수입니다.

matched_exclude_word	excluded_article_count
주가	15
부동산	10
ETF	5
## 6. 사용 예시
예시 1. ASML 최근 1일 뉴스 수집
키워드: ASML
날짜: Enter
정렬: 2
제목 제외어: Enter
날짜별 최대 페이지 수: Enter
저장 경로: Enter

결과:

output\naver_news_ASML_최근_1일_오래된순_YYYYMMDD_HHMMSS.xlsx
예시 2. 여러 키워드를 날짜 범위로 수집
키워드: ASML, 삼성전자, SK하이닉스
날짜: 2026-05-22~2026-06-11
정렬: 2
제목 제외어: 주가, 부동산, ETF
날짜별 최대 페이지 수: 200
저장 경로: Enter

결과:

세 키워드를 각각 수집
URL 기준으로 중복 제거
제목에 제외어가 포함된 기사는 excluded_by_title 시트로 이동
최종 기사만 articles 시트에 저장
## 7. exe 다시 만들기

app_cli.py 또는 naver_news_crawler.py를 수정했다면 exe 파일을 다시 만들어야 합니다.

PowerShell에서 아래 명령어를 실행합니다.
```powershell
cd C:\Users\USER\Desktop\Jupyter
py -3.9 -m PyInstaller --onefile --name naver_news_crawler app_cli.py
```
빌드가 꼬였거나 예전 코드가 계속 실행되는 것 같으면 기존 빌드 파일을 삭제한 뒤 다시 만듭니다.
```powershell
Remove-Item -Recurse -Force build, dist
Remove-Item -Force naver_news_crawler.spec
py -3.9 -m PyInstaller --onefile --name naver_news_crawler app_cli.py
```
완료 후 실행 파일은 아래 경로에 생성됩니다.

dist\naver_news_crawler.exe
## 8. 주의사항
### 8.1 네이버 요청 차단

짧은 시간에 너무 많은 요청을 보내면 네이버에서 일시적으로 요청을 차단할 수 있습니다.

이 경우 아래와 같은 오류가 발생할 수 있습니다.

403 Client Error: Forbidden

해결 방법:

잠시 기다린 뒤 다시 실행
날짜 범위를 줄여서 실행
날짜별 최대 페이지 수를 줄이기
요청 간 대기시간을 늘리기

또는 네이버 더보기API의 형식이 자기들 맘대로 변경될 때가 있습니다.
물론 변경된 것이 아니라 일시적인 서버 오류일 수는 있지만, 네이버 같은 대기업은 그런 오류는 없을 것입니다.
504 Server Error:

해결 방법:
네이버 -> 원하는 키워드 검색 -> 뉴스 탭 -> F12 -> Network -> 아래로 스크롤 드래그 후 뜨는 URL 확인 -> 이전과 대조
일례로, 본 프로그램을 만든 제가 사용할 때 s.search.naver.com/p/newssearch/3/api/tab/이 s.search.naver.com/p/newssearch/4/api/tab/로 변경된 적이 있습니다.

### 8.2 수집 결과가 예상보다 적을 때

다음 경우 수집 결과가 적을 수 있습니다.

해당 날짜에 실제 뉴스가 적음
네이버 검색 결과가 10건 미만임
more API 응답 구조가 변경됨
네이버에서 일부 요청을 차단함
제목 제외어가 너무 넓게 설정됨

예를 들어 제외어를 AI처럼 짧게 입력하면 많은 기사가 제외될 수 있습니다.

### 8.3 제목에 새 창 열림이 붙는 경우

네이버 HTML에는 접근성 안내용 숨김 텍스트가 들어갈 수 있습니다.

예:

새 창 열림

현재 크롤러는 이런 숨김 문구를 제거하도록 처리되어 있습니다.

그래도 결과에 해당 문구가 남는다면 naver_news_crawler.py의 clean_text()와 get_text() 함수를 확인해야 합니다.

### 8.4 지면 정보와 media

paper_info 컬럼에 값이 있으면 지면 기사로 판단합니다.

paper_info	media
빈칸	Online
A5면 1단	Online/Printed

단, 네이버 검색 결과에 지면 정보가 표시되지 않는 기사도 많습니다.

## 9. 파일 구성
파일	설명
app_cli.py	사용자 입력을 받는 실행용 CLI
naver_news_crawler.py	네이버 뉴스 크롤링 및 Excel 저장 로직
output/	결과 Excel 파일 저장 폴더
dist/	PyInstaller로 만든 exe 파일 위치
## 10. 기본 작업 흐름
1. 프로그램 실행
2. 키워드 입력
3. 날짜 입력
4. 정렬 방식 선택
5. 제목 제외어 입력
6. 날짜별 최대 페이지 수 입력
7. 저장 경로 입력
8. 크롤링 진행
9. Excel 파일 확인
## 11. 권장 설정

일반적인 과거 기사 수집은 아래 설정을 권장합니다.

날짜 입력: 2026-05-22~2026-06-11
정렬: 오래된순
날짜별 최대 페이지 수: 200
제목 제외어: 필요한 경우에만 입력

네이버 차단이 자주 발생하면 날짜 범위를 줄이거나, 크롤러 코드의 요청 대기시간을 늘리는 것이 좋습니다.
