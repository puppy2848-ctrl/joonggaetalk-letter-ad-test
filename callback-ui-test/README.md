# 회원용 「콜백 관리」 화면 + 좌측 사이드바 통합 — 테스트 링크 (2026-12-22)

중개톡 회원이 **모바일·PC**에서 쓰는 **콜백 관리**(`/callback-page`) 화면 시안과
개편된 좌측 딥네이비 사이드바를 함께 보여 주는 정적 테스트 페이지입니다.
본 서버 코드·패치 ZIP이 아니며, 실제 서버·DB와 무관합니다. **가상 데이터만** 사용합니다.

- 주소: https://puppy2848-ctrl.github.io/joonggaetalk-letter-ad-test/callback-ui-test/

## 화면

- **왼쪽 딥네이비 사이드바** — 본 서버 사이드바 스타일 그대로.
  - **부동산 업무지원** 맨 위(`등기부 감시` 위)에 **콜백 관리** (`/callback-page`) — 지금 화면이라 파란 알약으로 켜져 있음.
  - **고객관리 자동화** 안의 `발송 일정` → **발송 스케줄**.
  - 하단 설치 버튼: PC(>1024px) **🖥️ PC 바탕화면에 설치** / 모바일(≤1024px) **📱 휴대폰 홈화면에 설치** 로 자동 분기.
  - PC(1,081px 이상): **[‹ 메뉴 접기] / [☰ 메뉴]** 로 접었다 펼침. 모바일(1,080px 이하): 상단 막대 ☰ 로 서랍 열고 닫음.
- **콜백 관리 본문** — 초심플 · 고대비 (딥네이비 `#112240` · 순백 카드 `#ffffff` · 파랑 `#2563EB`)
  1. **콜백 사용 설정** — 큰 ON/OFF 토글 · 오늘 발송 건수 / 제외 번호 수 요약 · 발송 조건(부재중 / 수신·발신 / 24시간 1회 / 야간 대기 / 제외 번호) · **발송 알림톡 템플릿 선택**
     - `31번 · 카톡 채널 톡방 개설 안내` (현재 선택됨) / `8020번 · 상담 확인 알리미 (기본)`
     - "추후 승인 템플릿으로 변경 가능합니다." 안내 1줄
  2. **발송 제외 전화번호** — 전화번호·이름 검색창 + `[+ 제외 추가]` · 등록된 제외 번호마다 `[제외 해제]`
  3. **최근 콜백 발송 내역** — 시간 · 전화번호(tel: 링크) · 이름/메모 · 상태(`발송 완료` / `제외 번호` / `야간 대기`) · 행마다 `[이 번호 제외하기]` (제외된 번호는 `[제외 해제]`)

## 나중에 본 서버에 붙일 때의 짝 (지금은 화면만)

| 화면 동작 | 본 서버 API |
|---|---|
| 콜백 사용 ON/OFF · 템플릿 선택 | `POST /api/callback/settings` — 지금은 `{ auto_send }`, 나중에 `{ auto_send, template_seq }` 로 확장 (`template_seq`: `31` / `8020` …) |
| 오늘 발송 · 제외 번호 수 · 발송 시간 | `GET /api/callback/status` (`today.sent_count`, `excluded_count`, `send_window`, `auto_send`) |
| 제외 번호 목록 | `GET /api/callback/excluded` |
| 제외 번호 추가 / 빼기 | `POST /api/callback/excluded { phone }` · `DELETE /api/callback/excluded/{phone}` |
| 최근 발송 내역 | `GET /api/callback/recent` |

## 파일

- `index.html` — 화면 + 동작 스크립트 한 파일 (가상 데이터만)
- `assets/sidebar.css` · `assets/fonts/` · `assets/images/sidebar-logo-mark-bluecheck.png` — `sidebar-ui-test/` 와 같은 사이드바 자원
