# 중개톡 홈페이지 로그인·설치 버튼 시안 — 테스트 링크 (2026-12-23)

운영 홈페이지 `https://joonggaetalk.com/`(저장소 `puppy2848-ctrl/joonggaetalk-home`의 `gh-pages` 브랜치 `index.html`)을 그대로 복사해, 아래 두 가지만 바꾼 정적 시안입니다.
운영 서버·운영 홈페이지와는 무관한 테스트 사본이며, 검색 노출을 막기 위해 `noindex`를 넣었습니다.

- 주소: https://puppy2848-ctrl.github.io/joonggaetalk-letter-ad-test/home-test/

## 바뀐 것

1. **상단 헤더 `로그인` 버튼 추가**
   - 데스크톱: 로고·메뉴 오른쪽에 `로그인`(흰 바탕 테두리 버튼) · `무료로 시작하기`(파랑) 나란히.
   - 휴대폰(≤860px): 로고 · `로그인` · `무료로 시작하기`가 한 줄에 들어가도록 조정(로고 아래 작은 영문 표기는 휴대폰에서 숨김).
   - `로그인` → `https://app.joonggaetalk.com/login`
2. **히어로 영역에 기기별 설치 버튼 추가** (기존 `무료로 시작하기` / `사용 화면 먼저 보기` 바로 아래)
   - PC: `PC 바탕화면에 설치` / 휴대폰: `중개톡 앱 설치하기` (기기 확인은 브라우저 UA·화면으로 자동 분기)
   - 누르면 `https://app.joonggaetalk.com/login?install=1` (PWA는 `app.joonggaetalk.com` 도메인에 설치)
   - 카카오톡·네이버 등 안드로이드 인앱 브라우저에서는 크롬으로 바로 열리도록 `intent://app.joonggaetalk.com/login?install=1#Intent;scheme=https;package=com.android.chrome;end`로 연결
