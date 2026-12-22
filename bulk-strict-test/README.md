# 중개톡 · 전용 양식 대량등록 테스트 링크 (`bulk-strict-test/`)

2026-12-22 대표님 지시 **"양식 만들어서 보내 봐"** 로 만든 PC 테스트 링크입니다.
고객·물건 대량등록이 **중개톡 전용 양식(.xlsx)으로만** 등록되는지 브라우저에서 직접 눌러 보는 정적 페이지입니다.

- 주소: https://puppy2848-ctrl.github.io/joonggaetalk-letter-ad-test/bulk-strict-test/
- **실제 회원·고객·매물 개인정보는 전혀 없습니다.** 화면의 이름·번호·주소는 모두 가상 샘플입니다.
- 서버·DB가 없어 **실제 등록은 되지 않습니다.** 엑셀 파일은 SheetJS 로 브라우저 안에서만 읽습니다(서버로 보내지 않음).

## 화면

- 상단 전환 바: **고객 대량등록** / **물건 대량등록**
- 체험 버튼 3개(현재 화면에 맞춰 동작):
  - `전용 양식 샘플 올리기` — 전용 양식으로 만든 가상 샘플 파일을 올려 미리보기까지
  - `임의 양식 올려보기 (차단 체험)` — 임의 엑셀을 올렸을 때의 차단 안내
  - `내 .xlsx 파일 올려보기` — 내 PC의 .xlsx 를 브라우저에서만 읽기

### 고객 대량등록
- `[엑셀 대량등록]` → (파일 창이 아니라) 안내 창 **"중개톡 전용 고객 대량등록 양식을 다운로드하여 작성해 주세요."** + `[전용 양식 다운로드]` · `[작성한 파일 올리기]`
- `[전용 양식 다운로드]` → `중개톡_고객_대량등록_전용양식.xlsx` (5열 + 통신사·고객 유형 드롭다운 + 입력 안내 탭)
- 전용 양식이 아니면 **안내 창**에 같은 문구로 차단, 전용 양식이면 5열 미리보기(정상·자동보정·오류·이미 등록된 번호·파일 안 중복)

### 물건 대량등록
- `[물건 대량등록]` → 안내 창 **"중개톡 전용 물건 대량등록 양식을 다운로드하여 작성해 주세요."** + `[전용 양식 다운로드]` · `[작성한 파일 올리기]`
- `[전용 양식 다운로드]` → `중개톡_물건_대량등록_전용양식.xlsx` (19열 + 유형·거래유형·상태·의뢰인유형 드롭다운 + 입력 안내 탭)
- 전용 양식이 아니면 안내 창 안 빨간 상자에 같은 문구로 차단, 전용 양식이면 19열 미리보기(유형별 필수값·거래금액·중복·`[🔎 단지 검색]` 포함)

## 파일

- `index.html` — 화면 (실제 customers.html · properties.html 의 안내 창·미리보기 모달 마크업 그대로)
- `assets/app.css` — 중개톡 실제 화면 CSS (excel-preview-test 와 같은 파일)
- `assets/test.css` — 이 테스트 페이지만의 상단 바·가상 목록 화면·모달 위치/제목 색
- `assets/test.js` — 전용 양식 검사·값 검증 (서버 `customer_excel_strict.py` · `property_bulk_strict.py` 규칙을 브라우저용으로 옮김)
- `assets/xlsx.full.min.js` — SheetJS 0.18.5 (CDN 이 안 되면 쓰는 예비 복사본)
- `assets/fonts/` — Pretendard (SIL Open Font License)
- `assets/templates/customer_template.xlsx` · `property_template.xlsx` — 실제 양식 생성 함수(`customer_bulk_template()` · `_property_bulk_template_strict()`)로 만든 전용 양식
- `assets/templates/customer_sample.xlsx` · `property_sample.xlsx` — 가상 샘플 (검증용)

## 주의

- `assets/templates/*_template.xlsx` 는 **중개톡 본 서버가 내려주는 양식 생성 함수를 그대로 호출해 만든 결과**입니다.
  본 서버의 양식이 바뀌면 이 파일도 다시 만들어 주세요.
- 루트 레터(`index.html`, `cheongyak.html`) · `excel-preview-test/` · `schedules-ui-test/` 는 이 작업에서 건드리지 않았습니다.
