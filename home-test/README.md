# 중개톡 홈페이지 로그인·설치 버튼 시안 — 테스트 링크 (2026-12-23)

운영 홈페이지 `https://joonggaetalk.com/`(저장소 `puppy2848-ctrl/joonggaetalk-home`의 `gh-pages` 브랜치 `index.html`)을 그대로 복사해, 아래 두 가지만 바꾼 정적 시안입니다.
운영 서버·운영 홈페이지와는 무관한 테스트 사본이며, 검색 노출을 막기 위해 `noindex`를 넣었습니다.

- 주소: https://puppy2848-ctrl.github.io/joonggaetalk-letter-ad-test/home-test/

## 바뀐 것

1. **상단 헤더 오른쪽은 `로그인` 버튼 하나만** (2026-12-23 수정)
   - 이전의 `무료로 시작하기` 버튼은 헤더에서 제거하고, `로그인`(파랑 알약 버튼)만 단독으로 둡니다.
   - 데스크톱·태블릿: 로고·메뉴 오른쪽 끝에 `로그인` 버튼 1개.
   - 휴대폰(≤860px): 로고(영문 `JOONGGAETALK` 표기 포함)·`로그인` 버튼이 한 줄에 들어가도록 조정(390·360·320px 모두 확인).
   - `로그인` → `https://app.joonggaetalk.com/login` (새 탭)
2. **히어로 영역에 세 가지 버튼** — `무료로 시작하기` / `사용 화면 먼저 보기` / 기기별 설치 버튼(기존 그대로)
   - PC: `PC 바탕화면에 설치` / 휴대폰: `중개톡 앱 설치하기` (기기 확인은 브라우저 UA·화면으로 자동 분기)
   - 누르면 `https://app.joonggaetalk.com/login?install=1` (PWA는 `app.joonggaetalk.com` 도메인에 설치)
   - 카카오톡·네이버 등 안드로이드 인앱 브라우저에서는 크롬으로 바로 열리도록 `intent://app.joonggaetalk.com/login?install=1#Intent;scheme=https;package=com.android.chrome;end`로 연결
