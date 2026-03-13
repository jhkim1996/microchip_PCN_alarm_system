# Microchip PCN 자동 알림 시스템

Microchip 공식 PCN 페이지에서 최근 PCN을 수집하고,
고객사 파트번호 목록과 매칭하여 담당자에게 안내 메일을 발송하는 시스템입니다.

이번 버전은 기능을 두 갈래로 나눴습니다.

- **최근 N일 PCN 조회 + 업체 매칭**
- **파트 검색 → 관련 PCN 확인 → 업체 매칭**

---

## 핵심 변경 사항

- GUI를 다시 **최근 N일 조회 방식**으로 복구
- 별도 **파트 검색 탭** 추가
- 파트 검색 시 검색 결과 행뿐 아니라 가능하면 **Affected CPN CSV**도 확인
- 파트 검색 결과를 기준으로 **업체 매칭**까지 바로 확인 가능
- HTML 테이블 파싱에서 `beautifulsoup4` 의존 제거

---

## 파일 구조

```text
pcn_workflow/
├── README.md
├── pcn_checker.py             ← PCN 검색 및 고객 매칭
├── pcn_gui.py                 ← Streamlit GUI
├── email_sender.py            ← Outlook/Gmail 발송 모듈
├── run_weekly.py              ← 최근 N일 기준 통합 실행
└── data/
    └── Report_260220_EndCustomer_PartNumber_with_Emails.xlsx
```

---

## 사전 준비

### 1. 패키지 설치
```bash
pip install openpyxl selenium webdriver-manager streamlit pandas
```

### 2. Chrome 설치
- Chrome 브라우저가 설치되어 있어야 합니다.
- `webdriver-manager`가 ChromeDriver를 자동으로 내려받아 사용합니다.

### 3. 메일 발송 로그인 상태
- 사용하는 메일 계정이 브라우저에 로그인되어 있어야 합니다.
- 처음 테스트는 `브라우저 숨김 실행`을 끄고 확인하는 것을 권장합니다.

---

## 실행 방법

### GUI 실행
```bash
streamlit run pcn_gui.py
```

### 통합 실행
```bash
python run_weekly.py
```

### 최근 14일 조회
```bash
python run_weekly.py --days 14
```

---

## GUI 사용 흐름

### 1) 최근 N일 조회
- 최근 며칠 PCN을 볼지 입력
- PCN 조회 후 고객 엑셀과 자동 매칭
- 선택한 업체를 메일 탭으로 넘겨 발송

### 2) 파트 검색
- 파트 번호 입력
- 관련 PCN 목록 조회
- 검색한 파트를 가진 업체 목록 확인
- 검색 결과 기반 업체 매칭 후 메일 탭으로 넘겨 발송

---

## 동작 방식

```text
[최근 N일 조회]
Microchip PCN 페이지 접속
  → 최근 목록 수집
  → 고객 파트와 매칭
  → 선택 업체 메일 발송

[파트 검색]
Microchip PCN 페이지 접속
  → 검색창에 파트 입력
  → 결과 테이블 수집
  → 가능하면 Affected CPN CSV까지 확인
  → 고객 파트와 매칭
  → 선택 업체 메일 발송
```

---

## 참고

- Microchip PCN 페이지는 JavaScript 기반 UI라서 단순 HTML 요청만으로는 목록이 비어 보일 수 있습니다.
- 그래서 이 프로젝트는 Selenium 기반 수집을 사용합니다.
- 파트 검색은 사이트 검색 결과와 문서 링크를 함께 활용하므로, 네트워크 상태에 따라 속도가 조금 느릴 수 있습니다.


## 변경 사항
- 파트 검색은 최근 N일과 무관하게 검색 결과 페이지를 끝까지 순회합니다.
- `파트 검색 최대 페이지` 제한을 제거했습니다.
- Streamlit 경고를 줄이기 위해 일부 테이블 표시 옵션을 최신 형식으로 정리했습니다.
