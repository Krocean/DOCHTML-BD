# 변경 이력

## 0.1.0 — 2026-12-12

첫 판.

### 들어 있는 것

- **빌더 `scripts/html2word.py`** (Python 3.9+, 표준 라이브러리만, Word 불필요): HTML 페이지를 `.docx` / `.docm` 의 본문에 넣어 `.docm` 을 만든다. 자리(`--at end|start|after:|before:|replace:|bookmark:`), 크기(`--size`, `--width`), 글처럼 흐르는 페이지(`--fluid`), Word 캡션(`--caption`), 블록 바꿔 끼우기(`--replace`), 목록(`--list`). Chrome / Edge 가 있으면 정지 그림을 실제 페이지로 찍는다. 같은 PC 에서 같은 입력은 바이트까지 같은 파일이 된다.
- **Windows 의 Word**: 페이지가 본문 속 그림 자리에서 Edge WebView2 로 돈다. 스크롤·확대·편집·창 나누기를 따라가고, 인쇄 모양과 웹 모양 보기에서 움직인다. 저장·인쇄할 때 정지 그림을 그 순간의 화면으로 바꾼다.
- **Mac 의 Word**: 그림을 두 번 누르면(또는 `DocHtml_Open`) 페이지가 브라우저로 열리고, 문서가 가진 값을 읽는다.
- 리본의 **HTML** 탭: 브라우저로 열기 · 멈춤 / 다시 · 점검. `--no-ribbon` 으로 뺀다. 자기 리본을 가진 문서에는 더하지 않는다.
- **`window.word`**: 값(`get` · `set` · `watch` — 콘텐츠 컨트롤, 책갈피, 문서 변수, 문서 속성), 표(`table` · `watchTable` · `setCell` · `appendRow`), 구조(`headings` · `stats` · `selection` · `goto`), 본문에 쓰기(`insert` — 글, 표, 걸러 낸 HTML), 자리의 높이(`resize` · `fit` · `autoFit`), 문서의 글꼴·테마 색(CSS 변수), 페이지의 상태(`saveState` · `loadState`). 마크업만으로도 이어진다(`data-word`, `data-word-table`, `data-word-headings`, `data-word-stat`, `data-word-selection`, `data-word-fit`).
- 문제 해결용 매크로 `DocHtml_Check`.
- 예제 `examples/quarterly-report.docm`: 표를 읽는 차트(canvas)와 문서 개요(fluid).

### 성능 (실제 Word 에서 잰 값, `tests\measure.ps1`)

Windows 11, Word 16.0.20625 64비트, WebView2 158.

| | 처음 만든 것 | 0.1.0 |
| --- | --- | --- |
| 빌드(페이지 하나) | 13.6 s | 2.3~7 s, `--no-browser` 0.4 s |
| 쉬는 동안 매크로가 쓰는 시간 | — | 전체의 0.7~1.4 % |
| 1,500문단 · 그림 150개 문서에서 자리 확인 한 번 | 평균 14.3 ms, 최대 51.7 ms | 평균 2.2~2.9 ms |
| 같은 문서에서 글자 수 세기 | 291 ms 씩 되풀이 | 글이 바뀐 뒤 손이 멈추면 한 번 |
| 스크롤 뒤 페이지가 그림 위에 다시 놓이기까지 | 14.3 ms | 13.3~15.7 ms |
| 페이지 → 문서 → 페이지 | 47 ms | 43~47 ms |

한 일: 브라우저를 한 번만 띄워 그림·높이·읽는 값을 함께 얻기 / 박자를 쓰는 만큼만(50 ms · 10 ms · 200 ms) / 빠른 확인과 온전한 확인을 나누기 / 창이 보여 주는 글자 범위를 먼저 알아내 먼 그림은 Word 에 묻지 않기 / 화면 밖 페이지는 쉬게 하기 / 오래 걸리는 것(글자 수, 제목 목록)은 치는 손이 멈춘 뒤에 / 같은 것을 지켜보는 여러 곳을 하나로.

### 확인한 것

- Windows 11, Word 16.0.20625 64비트: 실제 Word 로 64가지 자동 시험(`tests\run-tests.ps1`). 리본의 단추도 실제로 눌러 본다.
- 빌더: Windows · macOS · Linux 의 최신 Python, Windows 의 Python 3.9 (GitHub Actions).
- <!-- mac-status -->Mac 의 Word: GitHub Actions 의 실제 Mac(macOS 26.7.3 arm64, Word for Mac 16.115.3, 라이선스가 없어 문서를 고칠 수 없는 상태)에서 — 매크로가 컴파일되고 도는 것, 그림 두 번 누르기와 `DocHtml_Open` 으로 Safari 에 문서의 값이 든 페이지가 열리는 것, Windows 에서 만든 문서와 Mac 에서 만든 문서 둘 다.

### 확인하지 못한 것

- Mac: Word 에서 고친 값이 브라우저의 페이지로 따라오는 것(실험한 Word 로는 문서를 고칠 수 없었다). 리본 HTML 탭의 단추(탭은 보이지만 그 Word 에서는 눌러도 매크로가 돌지 않았다). 라이선스가 있는 Word 전반.
- Mac: Word 가 꺼져 있다가 그 문서로 켜지면 문서의 코드가 스스로 시작하지 않았다(켜져 있는 Word 에서 열면 시작한다). 그때는 `DocHtml_Open` 을 한 번 실행해야 두 번 누르기가 된다.
- 32비트 Word, Word 2016 / 2019 영구 라이선스 판, ARM 용 Windows.
- 웹용 Word 와 휴대폰 앱에서 문서를 직접 열어 보기(정지 그림이 문서에 들어 있는 것만 확인).
- 공동 작성 중인 문서.
