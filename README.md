# changshin-xmas-vote

2026 창신교회 복면성탄가왕 관객 투표 페이지 (모바일)

- 투표 화면만 이 저장소(GitHub Pages)에서 제공하고, 투표번호 인증·집계는 Google Apps Script 서버가 처리합니다.
- Google 로그인 상태와 관계없이 열리도록 서버 호출 시 쿠키를 보내지 않습니다.
- 관리 키·투표 데이터는 이 저장소에 없습니다.

## 페이지
- `index.html` — 관객 모바일 투표 (`?code=투표번호` 로 자동 입력)
- `console.html?key=…` — 무대 메인 콘솔
- `admin.html?key=…` — 관리자
- `cards.html?key=…` — 투표번호 카드 인쇄

관리 키는 서버에서 검사하며 이 저장소에는 포함되지 않습니다.
