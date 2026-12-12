# DOCHTML-BD

[한국어](README.md) · **English**

<h2>Live HTML inside the text of a Word document.<br>Change the document and the page follows; use the page and the document changes.</h2>

[![checks](https://github.com/Krocean/DOCHTML-BD/actions/workflows/checks.yml/badge.svg)](https://github.com/Krocean/DOCHTML-BD/actions/workflows/checks.yml)
[![license: MIT](https://img.shields.io/badge/license-MIT-blue)](LICENSE)

![A bar chart of revenue by quarter drawn from the table of a report, with the total, the best quarter and the units sold next to it](assets/chart-still.png)

<sub>The still picture the chart block of `examples\quarterly-report.docm` leaves in the document (what a Word without macros, paper and a PDF show). In Word for Windows the page runs in this place. The numbers are made up.</sub>

DOCHTML-BD puts HTML pages into a Word document (`.docm`). No separate viewer: the page runs **in its place in the text**, moves with the text, and is linked with the document both ways.
Tell an AI agent (Claude Code, Codex, Gemini CLI) "put a live chart of this report's table into the document" and you get a `.docm`. Without an AI, drop the HTML onto `html2word.cmd`.

- 📄 **In its place in the text** — the page sits where an in-line picture sits and follows scrolling, zooming and editing.
- 🔁 **Document → page** — change a content control, a bookmark, a table or a document property and the page follows.
- ✍️ **Page → document** — inputs, checkboxes and buttons of the page change values and table cells, add rows, and write text and tables into the document. One Ctrl+Z takes a write back.
- 🧭 **Knows the structure** — the list of headings (click to go there), word and page counts, reading time, the current selection.
- 🎨 **Looks like the document** — the fonts and theme colours of the document arrive as CSS variables.
- 📏 **Pages that flow like text** — with `--fluid` the page is as wide as the text and its place grows with its content, pushing the text below.
- 🖨️ **Paper and PDF show the page as it was** — the still picture is renewed on save and print, so the document is never empty where macros cannot run.
- 📦 **One file** — no server, no add-in. The person who receives the `.docm` installs nothing.
- 🛠️ **Build anywhere** — the builder is plain Python. No Word needed; it runs on Windows, macOS and Linux.

> **Sister projects**: [PPHTML-BD](https://github.com/Krocean/PPHTML-BD) (web pages in PowerPoint slide shows) · [XLHTML-BD](https://github.com/Krocean/XLHTML-BD) (web pages on Excel sheets).

## Install

You need **Python 3.9 or newer**. Word is needed to look at the result, not to build it.

As a skill of your AI agent:

```powershell
git clone https://github.com/Krocean/DOCHTML-BD.git "$env:USERPROFILE\.claude\skills\doc-html"
```

(Codex and Gemini CLI read `.agents\skills\doc-html`; on macOS and Linux use `~/.claude/skills/doc-html`.)

As a Claude Code plugin:

```text
/plugin marketplace add Krocean/DOCHTML-BD
/plugin install doc-html@doc-html
```

Or download the repository and use the builder directly.

## Build

```powershell
python scripts\html2word.py chart --doc report.docx --at "replace:{{chart}}" --caption "Revenue by quarter"
```

- `chart` — a folder with `index.html` (or an `.html` file, or a web address)
- `--doc report.docx` — the document the page goes into; the original stays as it is and `report.docm` is written next to it. Without `--doc` a new document is made
- `--at` — the place: `end` (default), `start`, `after:TEXT`, `before:TEXT`, `replace:TEXT`, `bookmark:NAME`
- `--fluid` — lay the page out as wide as the text (the default is a 960×540 screen scaled to its place)
- `--caption` — a real Word caption

All options: `python scripts\html2word.py --help`, or [SKILL.md](SKILL.md) (Korean).

Open the result and choose **Enable Content** when Word asks about macros.

The document adds a tab **HTML** to the ribbon: **Open in browser**, **Pause / run**, **Check** (leave it out with `--no-ribbon`).

| To do | How |
| --- | --- |
| Move or resize the place of a page | **Pause / run** on the HTML tab (or **Ctrl+Shift+H**) pauses the pages and shows the picture; move it, click elsewhere, the page runs again |
| See a page in the browser | select its picture, then **Open in browser** on the HTML tab |
| Give the keyboard back to the text | **Esc** |
| Swap a page | `html2word.py newpage --doc report.docm -o report.docm --replace 1` |
| List the blocks of a document | `html2word.py --doc report.docm --list` |
| Something is wrong | **Check** on the HTML tab (or Alt+F8 → `DocHtml_Check`); report what the box says |

## Link the page with the document

A page names things of the document. The names are the ones Word already has: the title or tag of a content control, the name of a bookmark, the title of a table (Table properties > Alt text).

```html
<p>Customer: <b data-word="customer"></b></p>
<label><input type="checkbox" data-word="approved"> Approved</label>
<table data-word-table="sales"></table>
<ol data-word-headings data-max-level="3"></ol>
<p><b data-word-stat="words"></b> words · <b data-word-stat="pages"></b> pages</p>
```

```js
word.watchTable('sales', (rows) => drawChart(rows));     // now, and whenever the table changes
await word.set('customer', 'Contoso');                    // write a value
await word.appendRow('sales', ['Q4', '130', '1300']);     // add a row
await word.insert({ table: summary, id: 'summary' });     // write a table below the page (again: replaces it)
word.goto({ heading: 3 });                                // move the document to the third heading
```

The fonts and colours of the document: `var(--word-font)`, `var(--word-accent-1)`, …
The whole interface: [references/word-api.md](references/word-api.md) (Korean; the names are the same).

## Where it works

| Opened in | What you see | Verified |
| --- | --- | --- |
| **Word for Windows** (desktop, macros allowed) | the page runs in the text, linked both ways | 64 automated tests on Windows 11, Word 16.0.20625 64-bit, WebView2 158 |
| **Word for Mac** (macros allowed) | the still picture; a double click opens the page in the browser with the values of the document (read-only) | <!-- mac-status -->verified on a real Mac (macOS 26.7, Word for Mac 16.115); what was and was not seen is [below](#what-was-verified-on-a-mac) |
| Word without macros, Word for the web, phones, paper, PDF | the still picture | that the picture is in the document: builder tests. Not opened by hand in Word for the web or on a phone |

**Building**: Windows, macOS, Linux (tested on every push: the current Python on all three, Python 3.9 on Windows).

### What was verified on a Mac

On a real Mac of GitHub Actions (macOS 26.7.3, Apple silicon) with Word for Mac 16.115.3, driven through the screen the way a person does. That Word had no licence, so it could not change documents.

| What | Result |
| --- | --- |
| The macros compile and run in Word for Mac (the self test of `DocHtml_Check`) | verified |
| A double click on the picture opens the page in Safari with the values of the document (content controls, bookmarks, tables) | verified |
| The macro `DocHtml_Open` opens it (Tools > Macro > Macros) | verified |
| A document built on Windows, and one built on the Mac | both verified |
| The page in the browser follows changes made in Word | **not verified** (that Word cannot change a document) |
| The buttons of the HTML tab | the tab and its buttons show; in that Word a press ran no macro, and a licensed Word was **not verified** |

One thing to know: when Word is **started by opening the document**, the code of the document did not start by itself (it does when the document is opened in a Word that is already running). A double click then opens nothing: run `DocHtml_Open` once from **Tools > Macro > Macros**. The page opens, and from then on the double click works too.

## Performance

Measured in a real Word with `tests\measure.ps1` (Windows 11, Word 16.0.20625 64-bit). The numbers move when the PC is busy.

| | |
| --- | --- |
| Build (one page) | 2.3–7 s, most of it the browser that takes the still picture (the first version: 13.6 s); 0.4 s with `--no-browser` |
| From the open document to the visible page | Word has the document after 0.7–0.9 s, the page shows 0.2–1.4 s later (WebView2 starting; longer on a busy PC) |
| At rest | the macros take 0.7–1.4 % of the time (a 0.3–0.7 ms look every 50 ms) |
| The page follows its picture while scrolling | median 13–16 ms |
| A value from the page to the document and back | median 43–47 ms |
| A document of 1,500 paragraphs, 150 pictures, 63 watched things | one look 2.2–2.9 ms (the first version: 14 ms on average, 52 ms at most); the macros take 1.3–1.5 % of the time. Text typed at the cursor reaches the page after 0.1 s, a change elsewhere after 0.3 s |

How: [references/how-it-works.md](references/how-it-works.md) (Korean).

## Limits

- Pages run in the text only in **Word for Windows (desktop)**. Word for Mac shows them in the browser, read-only; everything else shows the still picture.
- The picture of a page must stay **in line with text**. As a floating picture it only shows the still picture.
- Pages run in Print Layout and Web Layout. Read Mode, Outline and Draft show the still picture.
- Not in headers, footers or text boxes.
- A page far from what the window shows rests; it catches up when it comes into sight.
- In a long document a change elsewhere reaches the page after about 0.3 s; counts and the list of headings are renewed when the typing pauses.
- The result is a macro-enabled document. Where macros are blocked, the still picture is what people see.
- Not verified with co-authoring.

## Licence

[MIT](LICENSE). What was taken from elsewhere: [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md).
Microsoft, Word, Excel, PowerPoint and Edge are trademarks of Microsoft. This project is not affiliated with Microsoft.
