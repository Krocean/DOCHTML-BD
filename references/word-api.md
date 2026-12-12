# `window.word` — 페이지가 문서와 만나는 곳

빌더가 페이지마다 `word-bridge.js` 를 넣어 줍니다. 페이지는 아무것도 가져오지 않아도 `window.word` 를 씁니다.
페이지가 **Word(Windows) 본문 안에서** 돌 때는 문서를 읽고 고칩니다(`word.live === true`).
**브라우저에서** 열렸을 때(Mac 의 Word, 페이지 파일을 그냥 연 경우, 빌더가 정지 그림을 찍을 때)는 문서가 그때 가지고 있던 값을 읽기만 합니다(`word.live === false`). 쓰는 함수는 `false` 를 돌려주고 오류를 내지 않으므로, 같은 페이지가 두 곳에서 그대로 돕니다.

## 마크업만으로 잇기

스크립트 없이 속성만 써도 됩니다. 페이지가 열릴 때, 그리고 `word.bind()` 를 부를 때 이어집니다.

| 속성 | 하는 일 |
| --- | --- |
| `data-word="customer"` | 그 값(아래 [키](#키)) 을 글자로 보여 줍니다. 값이 바뀌면 따라 바뀝니다. `input` · `textarea` · `select` 에 쓰면 고친 값이 문서로 갑니다. 체크박스는 `true` / `false`, 라디오는 고른 것의 `value`. |
| `<table data-word-table="sales">` | 문서의 표를 그대로 채웁니다. 첫 행이 머리글(`data-header="none"` 이면 전부 본문). |
| `<ol data-word-headings data-max-level="3">` | 문서의 제목 목록. 항목을 누르면 문서가 그 제목으로 갑니다. 항목의 클래스는 `word-heading word-heading-<수준>`. |
| `data-word-stat="words"` | 문서의 수치: `words` `chars` `charsWithSpaces` `paragraphs` `pages` `minutes`(읽는 시간, 분당 200단어). |
| `data-word-selection` | 지금 문서에서 선택한 글. |
| `<body data-word-fit>` | (`--fluid` 로 넣은 페이지) 문서 안 자리의 높이가 페이지 내용의 높이를 따라갑니다. |

```html
<p>고객: <b data-word="customer"></b></p>
<label><input type="checkbox" data-word="approved"> 승인</label>
<table data-word-table="sales"></table>
```

## 키

`word.get('customer')` 의 `customer` 는 이 순서로 찾습니다.

1. **콘텐츠 컨트롤** — 태그 또는 제목이 `customer` 인 것 (글, 드롭다운, 날짜, 체크박스)
2. **책갈피** — 이름이 `customer` 인 것
3. **문서 변수** — 이름이 `customer` 인 것 (본문에 보이지 않는, 문서에 저장되는 값)

문서에 그런 이름이 하나도 없으면 `get` 은 `null`, `set` 은 오류입니다. 새 문서 변수는 `var:` 를 붙여 만듭니다: `word.set('var:step', '2')`.

앞머리로 못박을 수 있습니다: `cc:customer` · `bm:total` · `var:step` · `prop:Title`(문서 속성, 사용자 지정 속성 포함).

**표**는 표 속성 > 대체 텍스트의 **제목**(`sales`), 표 안의 책갈피 이름, 또는 문서에서 몇 번째 표인지(`#2`) 로 가리킵니다.

## 값

| 함수 | 돌려주는 것 |
| --- | --- |
| `word.get(key)` | `Promise<string \| null>` — 문서에 그런 것이 없으면 `null` |
| `word.set(key, value)` | `Promise<boolean>` — 문서에 썼으면 `true`. 문서가 거부하면(잠긴 컨트롤, 목록에 없는 값, 보호된 구역) 이유가 담긴 오류로 거절됩니다. `true` / `false` 는 체크박스 컨트롤에 그대로 들어가고, 드롭다운은 그 글자나 값의 항목이 골라집니다. 페이지가 한 번 쓴 것은 Word 의 실행 취소(Ctrl+Z) 한 번으로 돌아갑니다 |
| `word.watch(key, fn)` | `fn(value, key)` 를 지금 값으로 한 번, 그 뒤 바뀔 때마다 부릅니다. 돌려준 함수를 부르면 그만둡니다 |

```js
word.watch('total', (v) => { document.querySelector('#total').textContent = v; });
await word.set('customer', 'Contoso');
```

같은 키를 페이지의 여러 곳에서 지켜봐도 Word 는 한 번만 봅니다.

## 표

| 함수 | |
| --- | --- |
| `word.table(key)` | `Promise<string[][] \| null>` — 행의 배열, 행은 칸 글자의 배열 |
| `word.watchTable(key, fn)` | 표가 바뀔 때마다 `fn(rows, key)` |
| `word.setCell(key, row, col, value)` | 칸 하나를 고칩니다(행·열은 1부터) |
| `word.appendRow(key, cells)` | 표 끝에 행을 더합니다(마지막 행의 서식을 이어받습니다) |

## 문서 구조

| 함수 | |
| --- | --- |
| `word.headings()` · `word.watchHeadings(fn)` | `[{ index, level, text }]` — 제목 스타일(수준 1~9)이 붙은 문단 |
| `word.stats()` · `word.watchStats(fn)` | `{ words, chars, charsWithSpaces, paragraphs, pages }` |
| `word.selection()` · `word.onSelect(fn)` | `{ start, end, text }` — 문서 본문에서 선택한 곳 (글은 처음 20,000자까지). 본문이 아닌 곳(머리글, 다른 문서)을 선택하면 `null` |
| `word.goto(target)` | 문서를 그곳으로 옮깁니다: `'total'`(키) · `{ heading: 3 }` · `{ page: 2 }` · `{ bookmark: 'total' }` · `{ control: 'customer' }` · `{ table: 'sales' }` · `'start'` · `'end'` |

## 본문에 쓰기

```js
word.insert({ text: '요약: 2분기 매출이 가장 높았습니다.', id: 'summary', style: 'Quote' });
word.insert({ table: [['분기', '매출'], ['Q1', '1,200']], id: 'summary-table' });
word.insert({ html: '<p><b>굵게</b> 쓴 문단</p>', at: 'end' });
```

- `at`: `'below'`(기본: 이 페이지 바로 아래) · `'end'`(문서 끝) · `'cursor'`(커서 자리)
- `id`: 이름. 같은 이름으로 전에 쓴 것이 있으면 **그것을 바꿉니다** — 단추를 여러 번 눌러도 문서가 길어지지 않습니다.
- `style`: 문서에 있는 스타일 이름.
- `html` 은 걸러서 넣습니다: 스크립트·바깥 파일을 가리키는 것(`src`, `href` 가 아닌 주소 속성, `url()`)·필드·양식·프레임은 빠집니다. 글과 서식(문단, 굵게, 목록, 표, `data:` 그림)만 남습니다.

## 페이지의 자리

| | |
| --- | --- |
| `word.mode` | `'canvas'`(정해진 크기를 자리에 맞춰 확대·축소) 또는 `'fluid'`(자리의 폭 그대로, 1 CSS px = 0.75 pt) |
| `word.resize(h)` | 문서 안 자리의 높이를 CSS px 로 정합니다. 아래 글이 밀려납니다 (`fluid` 에서) |
| `word.fit()` | 지금 내용의 높이로 한 번 맞춥니다 |
| `word.autoFit()` | 내용이 바뀔 때마다 맞춥니다(`<body data-word-fit>` 가 하는 일) |
| `word.visible` · `word.onShow(fn)` · `word.onHide(fn)` | 페이지가 화면 밖으로 나가면 숨겨지고 문서 값도 오지 않습니다. 무거운 애니메이션은 `onHide` 에서 멈추세요 |
| `word.focusDocument()` | 키보드를 문서 본문으로 돌려줍니다(페이지에서 Esc 를 눌러도 됩니다) |

## 문서의 모양

문서의 기본 글꼴과 테마 색이 CSS 변수로 들어옵니다. 페이지가 문서와 한 벌로 보입니다.

```css
body { font: var(--word-font-size) var(--word-font); color: var(--word-color); }
h2   { font-family: var(--word-heading-font); color: var(--word-heading-color); }
.bar { background: var(--word-accent-1); }
a    { color: var(--word-link); }
```

`--word-font` · `--word-font-size` · `--word-color` · `--word-heading-font` · `--word-heading-color` · `--word-accent-1` … `--word-accent-6` · `--word-link` · `--word-dark-2`.
같은 값이 `word.theme` 에도 있습니다. 문서의 테마를 바꾼 뒤에는 `word.refreshTheme()`.

## 페이지의 상태

```js
word.saveState({ tab: 'chart', zoom: 2 });   // 문서 파일에 저장됩니다
const s = word.loadState();                  // 없으면 null
```

문서를 저장하면 함께 저장되고, 문서를 받은 사람의 PC 에서 그대로 돌아옵니다.

## 그 밖에

| | |
| --- | --- |
| `word.ready` | 마크업이 이어진 뒤 풀리는 Promise (`await word.ready`) |
| `word.live` | Word 본문 안에서 돌고 있으면 `true` |
| `word.page` · `word.version` · `word.doc.name` | 몇 번째 블록인지, doc-html 의 판, 문서 파일 이름 |
| `word.bind()` | 나중에 만든 요소의 `data-word…` 속성을 잇습니다 |
| `wordshow` · `wordhide` | `window` 에 오는 이벤트 (`onShow` · `onHide` 와 같음) |

## 얼마나 빠른가

실제 Word(Windows 11, Word 16.0.20625 64비트, WebView2 158)에서 `tests\measure.ps1` 로 잰 값입니다. PC 와 그때 하던 일에 따라 달라집니다.

| | |
| --- | --- |
| 페이지에서 고친 값이 문서를 거쳐 페이지에 다시 오기까지 | 중앙값 43~47 ms |
| 커서가 있는 곳에서 친 글이 페이지에 오기까지 (1,500문단 문서) | 중앙값 106~123 ms |
| 문서의 다른 곳이 바뀐 것이 페이지에 오기까지 (1,500문단, 지켜보는 것 63개) | 중앙값 272~289 ms |
| 지켜보는 값 하나를 Word 가 보는 데 | 0.4~0.7 ms (표 0.3~0.8 ms, 제목 목록 1.2~2 ms) |

지켜보는 것이 많으면 차례로 돌아가며 봅니다(한 박자에 3 ms 까지). 글자 수와 제목 목록처럼 긴 문서에서 오래 걸리는 것은 **치는 동안에는 세지 않고**, 손을 멈추면 셉니다.
