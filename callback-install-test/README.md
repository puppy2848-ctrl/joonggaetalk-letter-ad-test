# 카톡→크롬 자동 전환 · 콜백 앱 설치 안내 — 테스트 링크 (2026-12-23)

카톡(인앱 브라우저)에서 링크를 누르면 **크롬 앱으로 자동 전환**해 중개톡 콜백 앱(APK)을
바로 내려받게 하는 **전용 콜백 앱 설치 안내 페이지**의 정적 테스트 링크입니다.
본 서버 코드·패치 ZIP이 아니며, 실제 서버·DB와 무관합니다.

- 주소: https://puppy2848-ctrl.github.io/joonggaetalk-letter-ad-test/callback-install-test/
- 다운로드 연결: `https://app.joonggaetalk.com/callback-apk` (본 서버 직접 다운로드, 로그인 없이)

## 동작

1. **카톡·네이버·인스타·FB·WebView 등 인앱 브라우저(안드로이드)**
   - 접속하자마자 현재 주소(+`open=chrome`)를
     `intent://{host+path}?open=chrome#Intent;scheme=https;package=com.android.chrome;end`
     로 열어 **크롬 앱으로 자동 전환**을 시도합니다.
   - 자동 전환이 막힌 단말을 위해 화면에 큰 **[크롬으로 열기]** 버튼과
     "자동으로 안 열리면 오른쪽 아래 ⋮ → 다른 브라우저로 열기를 눌러 주세요" 안내를 보여 줍니다.
2. **크롬 · 일반 브라우저 · PC**
   - 큰 **[📲 중개톡 콜백 앱 내려받기]** 버튼 → `/callback-apk` 직접 다운로드
   - 설치 순서 3단계(받기 → 화면 아래 `열기` → `설정 → 이 출처 허용`) + 회원 번호 로그인 안내 1줄
3. **아이폰(iOS)**: "안드로이드 폰 전용입니다" 안내

## 화면 미리보기용 쿼리 (`?ua=`)

| 주소 | 보이는 화면 |
|---|---|
| `?ua=kakao` (`naver`·`instagram`·`fb`·`wv` 도 같음) | 카톡 인앱 브라우저 상태 화면 (실제 전환은 하지 않고 버튼·안내만 표시) |
| `?ua=ios` | 아이폰 안내 화면 |
| `?ua=android` / `?ua=pc` / 쿼리 없음 | 크롬·일반 브라우저 설치 안내 화면 |

`?ua=` 미리보기에서는 실제 리다이렉트를 하지 않습니다. 계산된 intent 주소는
`window.__JGT_CB_INSTALL.intentUrl`, [크롬으로 열기] 버튼의 `href`에서 확인할 수 있습니다.
