# 시험범위 정복하기 — 개구리 배경 제거 버전

기존 GitHub Pages용 홈페이지의 기능과 레이아웃은 유지하고 개구리 이미지 뒤에 보이던 네모난 배경을 제거했습니다.

## 수정한 내용
- `images/neutral-user.png`: 기본 개구리 누끼 / 투명 PNG (배너에 사용)
- `images/hover-surprised.png`: 마우스를 올렸을 때 놀란 개구리 누끼 / 투명 PNG
- `images/crying.png`: 약점 도감에 쓰이는 개구리의 흰색 배경 제거
- 이미지 배경이 투명하게 보이도록 CSS 조정
- 타이머 속 개구리: 마우스를 올려도 표정 변화 없음, 클릭하면 회전
- 그 외 개구리: 마우스 오버 표정 변경과 클릭 회전 유지
- 학습 상태 변경, 공부 체크, D-DAY, 타이머 및 브라우저 자동 저장 기능 유지

## GitHub에 적용하는 방법
1. ZIP을 풀어 `index.html`과 `images` 폴더를 확인합니다.
2. GitHub 저장소 루트에 `index.html`과 `images` 폴더를 함께 올립니다.
3. 이미 같은 파일 이름이 있다면 교체한 뒤 `Commit changes`를 클릭합니다.
4. GitHub Pages 사이트에서 Ctrl + F5로 새로고침합니다.

`index.html` 내부에서 `images/파일이름.png`로 접근하므로 **폴더 구조는 그대로** 유지해야 합니다.
