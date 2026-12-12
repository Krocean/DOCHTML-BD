# DOCHTML-BD

**한국어** · [English](README-EN.md)

<h2>워드 문서 본문 안에서 움직이는 HTML.<br>문서를 고치면 페이지가, 페이지를 만지면 문서가 바뀝니다.</h2>

[![checks](https://github.com/Krocean/DOCHTML-BD/actions/workflows/checks.yml/badge.svg)](https://github.com/Krocean/DOCHTML-BD/actions/workflows/checks.yml)
[![license: MIT](https://img.shields.io/badge/license-MIT-blue)](LICENSE)
[![Claude Code plugin](https://img.shields.io/badge/Claude_Code-plugin-D97757)](#방법-3-claude-code-플러그인)

![보고서의 표를 읽어 그린 분기별 매출 막대 차트. 오른쪽에 매출 합계, 가장 좋은 분기, 판매 수량이 적혀 있다](assets/chart-still.png)

<sub>예제 `examples\quarterly-report.docm` 의 차트 블록이 문서에 남기는 정지 그림입니다(매크로 없는 Word, 인쇄, PDF 가 보여 주는 것). Windows 의 Word 에서는 이 자리에서 페이지가 움직입니다. 숫자는 지어낸 예시입니다.</sub>

HTML 페이지를 Word 문서(`.docm`) 안에 넣습니다. 뷰어를 따로 띄우는 것이 아니라 **본문 속 그 자리에서**, 글과 함께 흐르며 페이지가 돌아가고, 문서와 양방향으로 이어집니다.
AI(Claude Code · Codex · Gemini CLI)에게 "이 보고서의 표로 움직이는 차트를 문서 안에 넣어 줘"라고 말하면 `.docm` 이 나옵니다. AI 없이 HTML 을 `html2word.cmd` 에 끌어다 놓아도 됩니다.

- 📄 **본문 속 그 자리**: 페이지가 글 사이의 그림 자리에서 돕니다. 스크롤·확대·편집으로 글이 움직이면 같이 움직입니다.
- 🔁 **문서 → 페이지**: 콘텐츠 컨트롤·책갈피·표·문서 속성을 고치면 페이지가 따라 바뀝니다.
- ✍️ **페이지 → 문서**: 페이지의 입력란·체크박스·단추가 문서의 값과 표 칸을 고치고, 표에 행을 더하고, 본문에 글과 표를 씁니다. Ctrl+Z 한 번으로 돌아갑니다.
- 🧭 **문서의 구조를 압니다**: 제목 목록(누르면 그 제목으로), 단어·쪽 수·읽는 시간, 지금 선택한 글이 페이지에 옵니다.
- 🎨 **문서와 한 벌**: 문서의 글꼴과 테마 색이 CSS 변수로 들어옵니다.
- 📏 **글처럼 흐르는 페이지**: `--fluid` 로 넣으면 본문 폭에 맞춰 흐르고, 내용이 늘면 자리의 높이가 따라 늘어 아래 글을 밀어냅니다.
- 🖨️ **종이와 PDF 에는 그 순간의 화면**: 저장·인쇄할 때 정지 그림이 지금 화면으로 바뀝니다. 매크로를 못 쓰는 곳에서도 문서가 비지 않습니다.
- 📦 **파일 하나**: 서버·애드인 없이 `.docm` 하나. 받는 사람은 아무것도 설치하지 않습니다.
- 🛠️ **만들기는 어디서나**: 빌더는 Python 만 씁니다. Word 없이, Windows · macOS · Linux 에서 만듭니다.

[English](README-EN.md) · [설치](#설치) · [직접 만들기](#직접-만들기) · [문서와 연결하기](#문서와-연결하기) · [예제](#예제) · [되는 곳](#되는-곳) · [동작 원리](references/how-it-works.md) · [변경 이력](CHANGELOG.md)

> **자매 프로젝트**: [PPHTML-BD](https://github.com/Krocean/PPHTML-BD)(PowerPoint 슬라이드 쇼 안의 웹 페이지) · [XLHTML-BD](https://github.com/Krocean/XLHTML-BD)(엑셀 시트 위의 웹 페이지). DOCHTML-BD 는 그 WebView2 실행부를 Word 의 본문에 맞게 다시 짠 것입니다.

## 설치

**Python 3.9 이상**이 필요합니다. Word 는 만들 때는 필요 없고, 볼 때 필요합니다. 아래 방법 중 하나만 하면 됩니다.

### 방법 1. AI 에게 맡기기 (가장 쉬움)

쓰는 AI(Claude Code, Codex, Gemini CLI)를 열고 이렇게 말합니다.

```text
https://github.com/Krocean/DOCHTML-BD 이 스킬 설치해 줘
```

### 방법 2. 명령 한 줄

쓰는 AI 에 맞는 줄을 PowerShell 에 붙여 넣습니다(git 이 있어야 합니다).

Claude Code:

```powershell
git clone https://github.com/Krocean/DOCHTML-BD.git "$env:USERPROFILE\.claude\skills\doc-html"
```

Codex(GPT) · Gemini CLI (둘 다 이 폴더를 읽습니다):

```powershell
git clone https://github.com/Krocean/DOCHTML-BD.git "$env:USERPROFILE\.agents\skills\doc-html"
```

macOS · Linux 에서는 `~/.claude/skills/doc-html` 또는 `~/.agents/skills/doc-html` 에 받습니다.

### 방법 3. Claude Code 플러그인

Claude Code 에 두 줄을 차례로 입력합니다.

```text
/plugin marketplace add Krocean/DOCHTML-BD
/plugin install doc-html@doc-html
```

### AI 없이 쓰기

이 저장소를 받아(초록색 **Code** → **Download ZIP**, 또는 `git clone`) 아무 폴더에나 풉니다. 설치할 것은 없습니다.

### 써 보기

AI 에게 이렇게 말합니다.

- "이 보고서(report.docx)의 매출 표로, 문서 안에서 움직이는 차트를 표 아래에 넣어 줘"
- "견적서에 수량을 바꾸면 합계가 다시 계산되는 계산기를 넣어 줘. 결과는 문서의 합계 칸에 써 줘"
- "문서 맨 앞에 제목 목록과 읽는 시간을 보여 주는 패널을 넣어 줘"
- "이 HTML 을 워드 문서 안에 넣어 줘"

사용법 전체는 [SKILL.md](SKILL.md) 에 있습니다.

## 직접 만들기

**가장 쉬운 방법 (Windows)**: HTML 파일(또는 폴더)을 `html2word.cmd` 위에 끌어다 놓습니다. 이미 있는 Word 문서에 넣으려면 HTML 과 문서를 함께 끌어다 놓습니다. 끝나면 결과가 Word 로 열립니다.

명령으로 (Windows · macOS · Linux 같음):

```powershell
python scripts\html2word.py chart --doc report.docx --at "replace:{{chart}}" --caption "분기별 매출"
```

- `chart` — `index.html` 이 든 폴더(또는 `.html` 파일, 웹 주소)
- `--doc report.docx` — 넣을 문서. 원본은 그대로 두고 옆에 `report.docm` 을 만듭니다. 없으면 새 문서
- `--at` — 자리: `end`(기본) · `start` · `after:글` · `before:글` · `replace:글` · `bookmark:이름`
- `--fluid` — 글처럼 본문 폭에 맞춰 흐르게(기본은 `--size 960x540` 의 화면을 자리에 맞춰 확대·축소)
- `--caption` — Word 캡션(번호가 붙고 그림 목차에 잡힙니다)

옵션 전체는 `python scripts\html2word.py --help` 또는 [SKILL.md](SKILL.md#옵션).

만든 문서를 열면 Word 가 매크로를 물어봅니다. **콘텐츠 사용**을 누르면 페이지가 움직입니다.

문서는 리본에 **HTML** 탭을 하나 더합니다: **브라우저로 열기** · **멈춤 / 다시** · **점검**. (빌드할 때 `--no-ribbon` 으로 뺄 수 있습니다.)

| 하고 싶은 일 | 방법 |
| --- | --- |
| 페이지의 자리를 옮기거나 크기 바꾸기 | HTML 탭의 **멈춤 / 다시**(또는 **Ctrl+Shift+H**)로 페이지를 잠깐 멈추면 그림이 나옵니다. 그림을 옮기고 다른 곳을 누르면 다시 돕니다 |
| 페이지를 브라우저로 보기 | 그림을 고르고 HTML 탭의 **브라우저로 열기** |
| 페이지에서 본문으로 키보드 돌리기 | **Esc** |
| 페이지 바꿔 끼우기 | `html2word.py 새페이지 --doc report.docm -o report.docm --replace 1` |
| 문서에 든 블록 보기 | `html2word.py --doc report.docm --list` |
| 잘 안 될 때 | HTML 탭의 **점검**(또는 Alt+F8 → `DocHtml_Check`). 결과 창의 글을 그대로 알려 주세요 |

## 문서와 연결하기

페이지는 이름으로 문서를 가리킵니다. 문서에서 이름을 붙이는 곳은 Word 가 원래 가진 것들입니다.

| 문서의 무엇 | 이름 붙이는 곳 |
| --- | --- |
| 콘텐츠 컨트롤 (글, 날짜, 드롭다운, 체크박스) | 개발 도구 > 속성 > 제목 또는 태그 |
| 책갈피 | 삽입 > 책갈피 |
| 표 | 표 속성 > 대체 텍스트 > 제목 |

스크립트 없이 속성만으로:

```html
<p>고객: <b data-word="customer"></b></p>
<label><input type="checkbox" data-word="approved"> 승인</label>
<table data-word-table="sales"></table>
<ol data-word-headings data-max-level="3"></ol>
<p>단어 <b data-word-stat="words"></b> · 쪽 <b data-word-stat="pages"></b></p>
```

스크립트로:

```js
word.watchTable('sales', (rows) => drawChart(rows));          // 표가 바뀔 때마다
await word.set('customer', 'Contoso');                         // 문서의 값을 고칩니다
await word.appendRow('sales', ['Q4', '130', '1300']);          // 표에 행을 더합니다
await word.insert({ table: summary, id: 'summary' });          // 페이지 아래 본문에 표를 씁니다(다시 부르면 그 자리를 바꿉니다)
word.goto({ heading: 3 });                                     // 문서를 세 번째 제목으로
```

문서의 글꼴과 색은 CSS 변수로: `var(--word-font)`, `var(--word-accent-1)` …
전체는 [references/word-api.md](references/word-api.md).

## 예제

[examples/quarterly-report.docm](examples/quarterly-report.docm) — 짧은 보고서에 페이지 두 개.

- **문서 개요**(fluid): 맨 위의 제목 목록과 단어·쪽 수. 제목을 누르면 그곳으로 갑니다. 제목을 더하면 목록과 자리의 높이가 따라 늘어납니다.
- **분기별 매출**(canvas): 문서의 표 `sales` 를 읽어 그린 차트. 표의 숫자를 고치면 막대가 바뀝니다. 단추로 표에 다음 분기 행을 더하고, 차트 아래 본문에 요약 표를 씁니다. 고객 이름·승인 체크박스는 본문의 콘텐츠 컨트롤과 이어져 있습니다.

페이지의 소스는 [examples/quarterly-report](examples/quarterly-report), 다시 만들기는 `python examples/build_examples.py`.

## 되는 곳

| 어디서 여나 | 무엇이 보이나 | 확인 |
| --- | --- | --- |
| **Windows 의 Word** (데스크톱, 매크로 허용) | 본문 그 자리에서 움직이고 문서와 양방향 | Windows 11, Word 16.0.20625 64비트, WebView2 158 에서 64가지 자동 시험 |
| **Mac 의 Word** (매크로 허용) | 정지 그림. 두 번 누르면 브라우저로 열려 문서의 값을 보여 줌(읽기) | <!-- mac-status -->실제 Mac(macOS 26.7, Word for Mac 16.115)에서 확인. 확인한 것과 못한 것은 [아래](#mac-에서-확인한-것) |
| 매크로를 허용하지 않은 Word, 웹용 Word, 휴대폰, 인쇄, PDF | 정지 그림 | 정지 그림이 문서에 들어 있는 것은 빌더 시험으로 확인. 웹용 Word 와 휴대폰 앱에서 직접 열어 보지는 못함 |

**만드는 곳**: Windows · macOS · Linux (GitHub Actions 에서 올릴 때마다 시험: 세 곳의 최신 Python, Windows 의 Python 3.9).

### Mac 에서 확인한 것

GitHub Actions 의 실제 Mac(macOS 26.7.3, Apple 실리콘)에 Word for Mac 16.115.3 을 깔고, 사람이 하듯 화면을 눌러 본 결과입니다. 그 Word 는 라이선스가 없어 문서를 고칠 수 없는 상태였습니다.

| 무엇 | 결과 |
| --- | --- |
| 매크로가 Mac 의 Word 에서 컴파일되고 돈다(`DocHtml_Check` 의 자체 시험) | 확인 |
| 그림을 두 번 누르면 페이지가 Safari 로 열리고 문서의 값(콘텐츠 컨트롤 · 책갈피 · 표)을 보여 준다 | 확인 |
| 매크로 `DocHtml_Open` 으로 연다(도구 > 매크로 > 매크로) | 확인 |
| Windows 에서 만든 문서와 Mac 에서 만든 문서 | 둘 다 확인 |
| Word 에서 값을 고치면 브라우저의 페이지가 따라온다 | **확인 못함** (그 Word 로는 문서를 고칠 수 없음) |
| 리본 HTML 탭의 단추 | 탭과 단추는 보임. 그 Word 에서는 눌러도 매크로가 돌지 않았고, 라이선스가 있는 Word 에서는 **확인 못함** |

알아 둘 것 하나: Word 가 꺼져 있다가 **그 문서로 켜지면** 문서의 코드가 스스로 시작하지 않았습니다(이미 켜져 있는 Word 에서 열면 시작합니다). 그때는 그림을 두 번 눌러도 열리지 않으니, **도구 > 매크로 > 매크로**에서 `DocHtml_Open` 을 한 번 실행하세요. 페이지가 열리고, 그 뒤로는 두 번 누르기도 됩니다.

## 성능

실제 Word 에서 `tests\measure.ps1` 로 잰 값입니다(Windows 11, Word 16.0.20625 64비트). PC 가 다른 일을 하면 흔들립니다.

| | |
| --- | --- |
| 빌드 (페이지 하나) | 2.3~7 s — 대부분 정지 그림을 찍는 브라우저가 뜨는 시간(처음 만든 것은 13.6 s). `--no-browser` 로 0.4 s |
| 문서를 열고 페이지가 보이기까지 | Word 가 문서를 여는 0.7~0.9 s 뒤 0.2~1.4 s (WebView2 가 뜨는 시간. PC 가 바쁘면 길어집니다) |
| 쉬는 동안 | 매크로가 전체 시간의 0.7~1.4 % 를 씁니다 (50 ms 마다 0.3~0.7 ms 의 확인) |
| 스크롤할 때 페이지가 그림을 따라가는 데 | 중앙값 13~16 ms |
| 페이지에서 고친 값이 문서를 거쳐 돌아오기까지 | 중앙값 43~47 ms |
| 1,500문단 · 그림 150개 · 지켜보는 것 63개인 문서 | 확인 한 번 2.2~2.9 ms (처음 만든 것은 평균 14 ms, 최대 52 ms), 매크로가 쓰는 시간 1.3~1.5 %. 커서 자리에서 친 글은 0.1초, 다른 곳을 고친 것은 0.3초 뒤 페이지에 |

어떻게 줄였는지는 [동작 원리](references/how-it-works.md#자리를-따라가는-법--그리고-싸게-하는-법).

## 한계

- 본문 안에서 움직이는 것은 **Windows 데스크톱 Word** 입니다. Mac 은 브라우저에서 읽기만, 나머지는 정지 그림입니다.
- 페이지의 그림은 **글과 함께 흐르는(텍스트 줄 안) 그림**이어야 합니다. 떠 있는 그림으로 바꾸면 정지 그림만 보입니다.
- 인쇄 모양·웹 모양 보기에서 움직입니다. 읽기 모드·개요·초안 보기에서는 정지 그림입니다.
- 머리글·바닥글·텍스트 상자 안에서는 움직이지 않습니다.
- 화면에서 먼 페이지는 쉬고 있습니다. 화면에 들어오면 지금 값으로 맞춰집니다.
- 긴 문서에서 다른 곳을 고친 것은 약 0.3초 뒤에 페이지에 옵니다. 글자·쪽 수와 제목 목록은 치는 손이 멈춘 뒤에 갱신됩니다.
- 결과는 매크로 포함 문서(`.docm`)입니다. 받는 사람이 매크로를 허용해야 움직입니다. 회사 정책으로 매크로가 막힌 곳에서는 정지 그림입니다.
- 여러 사람이 동시에 고치는 공동 작성에서는 확인하지 못했습니다.

## 만든 방법과 시험

- 빌더: [scripts/html2word.py](scripts/html2word.py) — Python 표준 라이브러리만. 문서의 XML 과 VBA 프로젝트 파일을 직접 씁니다.
- 매크로: [scripts/vba](scripts/vba) — 문서에 들어가는 그대로의 소스.
- 페이지 스크립트: [scripts/js/word-bridge.js](scripts/js/word-bridge.js)
- 시험: [tests](tests) — Word 없이 도는 셋(빌더, 페이지 스크립트, 정적 검사)은 GitHub Actions 에서, 실제 Word 로 하는 64가지와 성능 측정은 PC 에서.

기여는 [CONTRIBUTING.md](CONTRIBUTING.md), 보안은 [SECURITY.md](SECURITY.md).

## 라이선스

[MIT](LICENSE). 가져다 쓴 것은 [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md).
Microsoft, Word, Excel, PowerPoint, Edge 는 Microsoft 의 상표입니다. 이 프로젝트는 Microsoft 와 관계가 없습니다.
