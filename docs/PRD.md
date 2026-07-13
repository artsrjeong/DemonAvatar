# Grid 매매법을 이용한 자동 주문 시스템

## 1. 프로젝트 개요

### 1.1 프로젝트명
자동 GRID 매매시스템

## 2. 함수 리스트

### 2.1 LogToGoogleSpreadSheet
**설명**  
구글 스프레드시트 마지막 행에 로그를 추가한다.

**인자**
- `sheetName (string)` : Sheet 이름
- `sheetTab (string)` : Sheet 내의 Tab 이름
- `logData (string)` : 기록할 로그 데이터

**동작 흐름**
1. 스프레드시트 API 호출
2. 마지막 행 탐색
3. 데이터 추가

### 2.2 GetBuyPosition
**설명**  
구글 스프레드시트에서 특정 열의 2행부터 1행씩 증가시키면서 Cell의 바탕색이 1행의 바탕색과 다른 행의 값을 리턴한다.

**인자**
- `sheetName (string)` : Sheet 이름
- `sheetTab (string)` : Sheet 내의 Tab 이름
- `col (string)` : 검색할 열

**리턴값**
- `ret (int)` : 바탕색이 다른 행

**동작 흐름**
1. 스프레드시트 API 호출
2. 지정된 컬럼의 1행의 바탕색을 찾는다
3. 2행부터 1행씩 증가시키면서 1행의 바탕색과 다른 행의 숫자를 리턴한다.