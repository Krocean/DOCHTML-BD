# Third-party notices

Parts of DOCHTML-BD come from other openly licensed projects. Their licences apply to those parts; the MIT licence in `LICENSE` covers the rest of the project.

## PPHTML-BD and XLHTML-BD — MIT License

https://github.com/Krocean/PPHTML-BD · https://github.com/Krocean/XLHTML-BD · Copyright (c) 2026 Krocean and contributors (the same author as this project)

| File | What comes from the sister projects |
|---|---|
| `scripts/vba/modDocWv2.bas` | the WebView2 host (adapted from PowerPoint and Excel to Word) |
| `scripts/html2word.py` | bundling a page with its files, taking the still picture with Chrome or Edge, and writing a VBA project without Word (from `page_prep.py` and `portable_xlsm.py`) |
| `scripts/cs/DeskKit.cs` | the hidden desktop the tests run Word on (same file as in PPHTML-BD) |

The structure of the page script (`window.word`) and of the tests also follows those projects.

## VBA-Web — MIT License

https://github.com/VBA-tools/VBA-Web · Copyright (c) Tim Hall

The way a shell command is run from VBA on a Mac (`popen` in libc), used in `scripts/vba/modDocHtml.bas`.
