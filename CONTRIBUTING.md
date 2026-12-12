# 기여 안내

고맙습니다. 작은 것도 좋습니다: 안 되는 PC 의 `DocHtml_Check` 결과 하나, 오타 하나.

## 무엇이 어디에 있나

| | |
| --- | --- |
| `scripts/html2word.py` | 빌더. Python 표준 라이브러리만 쓴다(패키지를 더하지 않는다). Windows · macOS · Linux 에서 같은 파일을 내야 한다 |
| `scripts/vba/` | 문서에 들어가는 매크로의 소스. 빌더가 이 파일들을 그대로 문서에 넣는다 |
| `scripts/js/word-bridge.js` | 페이지에 들어가는 `window.word` |
| `scripts/lib/`, `scripts/cs/` | 시험이 실제 Word 를 숨겨진 데스크톱에서 돌리는 데 쓰는 도구 |
| `tests/` | 시험 |
| `examples/` | 예제 페이지와 그것으로 만든 문서 |

## 고친 뒤에 돌릴 것

Word 없이 (어디서나):

```powershell
python tests/test_builder.py
```

```powershell
node tests/js/run.js
```

```powershell
python tests/lint_vba.py
```

Windows 에서:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File tests\check-static.ps1
```

`scripts/vba` 나 `scripts/js` 를 고쳤으면 예제도 다시 만든다:

```powershell
python examples/build_examples.py
```

Windows 와 Word 가 있으면(약 5분. 보이지 않는 데스크톱에서 Word 를 따로 켜므로 쓰던 Word 는 그대로다):

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File tests\run-tests.ps1
```

## 지킬 것

- **VBA 는 ASCII 로만**, 한 줄 1,000자 이하. 한글 메시지는 `{BE14}` 같은 코드로 적는다(파일 머리의 `MSG_…` 참고). `tests/lint_vba.py` 가 선언 안 된 이름과 닫히지 않은 블록을 잡는다 — VBA 는 실행하기 전까지 컴파일 오류를 알려 주지 않으므로 꼭 돌린다.
- **Windows 전용 코드는 `#If Mac Then … #Else … #End If` 의 Windows 쪽에만.** Mac 의 Word 는 `Declare … Lib "user32"` 를 만나면 모듈 전체를 컴파일하지 못한다.
- PowerShell · C# · `.cmd` 파일도 ASCII 로(Windows PowerShell 5.1 이 BOM 없는 파일을 옛 코드 페이지로 읽는다).
- 판 번호는 `VERSION`, `scripts/vba/modDocHtml.bas` 의 `DH_VERSION`, `scripts/html2word.py` 의 `VERSION`, `CHANGELOG.md` 의 첫 항목 — 네 곳이 같아야 한다(`check-static.ps1` 이 본다).
- 저장소에 넣는 문서 파일에는 사람 이름과 PC 폴더가 없어야 한다(`--no-author`. `check-static.ps1` 이 본다).
- 문서에 적는 것은 잰 것과 확인한 것만. 확인하지 못한 것은 못 했다고 적는다.

## 시험이 Word 를 다루는 법 (알아 둘 것)

- 시험은 `DocHtmlDesk` 라는 보이지 않는 데스크톱에 Word 를 따로 켠다. 쓰고 있는 Word 창은 건드리지 않는다.
- Word 의 "문서 복구" 목록에 남의 문서가 있으면 시험은 시작하지 않는다(숨은 Word 가 그 사본을 열어 버리지 않도록). 쓰던 Word 에서 복구 목록을 먼저 정리한다.
- 페이지가 도는 동안 Word 의 본문 창에 `PrintWindow` 를 부르면 Word 가 죽는다(Word 16.0.20625 에서 확인). 화면을 찍어야 하면 `DocHtml_Snap` 으로 페이지를 찍는다.
- Word 는 새 창의 확대 비율과 보기를 마지막에 닫은 창에서 이어받는다. 시험은 60 % 로 열고 닫기 전에 100 % 로 돌려놓는다.

## 올리기

- 커밋 메시지는 무엇이 달라지는지를 한 줄로(`fix: …`, `feat: …`, `docs: …`, `test: …`).
- PR 에는 무엇을 어떻게 확인했는지 적는다(돌린 시험, Word 판).
