# joonggaetalk-excel-preview-test — 고객 엑셀 대량등록 항목 연결 시안 (테스트)

중개톡 고객관리 화면의 **엑셀 대량등록 항목 연결 미리보기**(2026-12-22 UI 시안)를 PC 브라우저에서
직접 눌러 보기 위한 정적 테스트 페이지입니다.

- 주소: https://puppy2848-ctrl.github.io/joonggaetalk-letter-ad-test/excel-preview-test/
  (연결된 GitHub 권한으로는 새 저장소를 만들 수 없어(403), 기존 공개 테스트 저장소 `joonggaetalk-letter-ad-test` 안 `excel-preview-test/` 폴더로 배포했습니다.)
- **실제 회원·고객 개인정보는 전혀 없습니다.** 화면의 이름·번호는 모두 가상 샘플입니다
  (김미리, 이복수, 박잠재, 최혼용, 한슬래, 기존고객 / 010-1234-5678 등).
- 서버·DB가 없는 정적 페이지라 **실제 등록은 되지 않습니다.** 미리보기 계산은 브라우저 안에서만
  이뤄지며, 「내 엑셀(.xlsx) 올려보기」로 고른 파일도 서버로 보내지 않고 브라우저에서만 읽습니다.
- 샘플 전환 버튼 2개(머리글 있는 임의 엑셀 / 제목줄 없는 엑셀), 열별 `중개톡 저장 항목` 드롭다운 변경,
  `자동으로 다시 맞추기` 가 실제 중개톡 화면과 같은 규칙으로 동작합니다.

## 파일

- `index.html` — 화면 (중개톡 customers.html 의 미리보기 모달 마크업 그대로)
- `assets/app.css` — 중개톡 화면 CSS (style · sidebar · typography-clean · table-header-polish · jgt-tones · jgt-table-ui · jgt-buttons + customers.html 스타일)
- `assets/demo.css` — 이 테스트 페이지의 상단 전환 바·모달 위치만 다룸
- `assets/data.js` — 가상 샘플 엑셀 2종 + 열 별칭 사전
- `assets/engine.js` — 서버 `app/customer_excel_smart.py` 의 analyze / mapping_report / build_preview 를 브라우저용으로 옮긴 계산기
- `assets/app.js` — csx 패널 렌더링·드롭다운·재매칭·파일 읽기(SheetJS, 필요할 때만 불러옴)
- `assets/fonts/` — Pretendard (SIL Open Font License)
