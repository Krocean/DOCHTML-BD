# 보안 · Security

## 무엇이 들어 있나요 · What ships in a document

이 도구가 만드는 `.docm` 에는 VBA 매크로가 들어 있습니다. 원본은 [scripts/vba](scripts/vba) 에 글자 그대로 있고, 모든 문서에 같은 코드가 들어갑니다. 하는 일은 [references/how-it-works.md](references/how-it-works.md) 에 적혀 있습니다.

Documents built by this tool are `.docm` files that contain a VBA macro. Its source is in [scripts/vba](scripts/vba) as plain text and is identical in every document. What it does is documented in [references/how-it-works.md](references/how-it-works.md) (Korean).

- 받는 사람이 "콘텐츠 사용"을 눌러야 실행됩니다. · It runs only after the person who opens the file clicks "Enable Content".
- 레지스트리·보안 설정·신뢰할 수 있는 위치를 바꾸지 않습니다. · It does not change the registry, security settings or trusted locations.
- 받은 파일의 차단 표식을 대신 풀지 않습니다. · It does not remove the block mark from received files.
- 페이지를 문서 위에 띄우려고 Windows API(WebView2)를 부릅니다. 보안 프로그램이 이것을 막으면 정지 그림만 보입니다. · It calls Windows APIs to host WebView2 over the document. If security software blocks that, only the still picture is shown.
- 문서를 바꾸는 것은 두 경우뿐입니다. 문서에 들어 있는 페이지가 `window.word` 로 요청했을 때, 그리고 저장·인쇄 때 정지 그림을 지금 화면으로 바꿀 때. · The document changes in two cases only: when a page stored in it asks through `window.word`, and when the still picture is renewed at saving or printing.
- 페이지가 문서에 넣는 HTML 은 글·표·서식으로만 들어갑니다. 스크립트, 프레임, 외부 파일을 부르는 태그는 넣기 전에 걸러 냅니다. · HTML a page inserts into the document arrives as text, tables and formatting only. Scripts, frames and tags that load outside files are removed first.
- 페이지 파일은 PC 안에서만 통하는 가상 주소(`https://p1-….dochtml.example/`)로 제공됩니다. 페이지 자신이 인터넷 파일을 부르지 않는 한 인터넷으로 나가지 않습니다. · Page files are served from a virtual address that exists only on the PC. Nothing goes to the internet unless the page itself loads internet files.
- Mac 에서는 그림을 두 번 누르면 페이지 파일을 임시 폴더에 풀고(쓸 수 없으면 Office 프로그램들이 함께 쓰는 폴더에, 그것도 안 되면 문서 옆의 `doc-html-files` 폴더에) macOS 의 `open` 명령으로 브라우저를 엽니다. · On a Mac a double click unpacks the page files to a temporary folder (when that cannot be written: to the folder the Office programs share, and then to a folder `doc-html-files` next to the document) and opens the browser with the macOS `open` command.
- 매크로 없이도 정지 그림은 보입니다. · Without the macro the still picture is still shown.

## 문제를 찾았다면 · Reporting a vulnerability

공개 이슈에 올리지 말고 GitHub 의 비공개 신고를 써 주세요.
**[Security → Report a vulnerability](https://github.com/Krocean/DOCHTML-BD/security/advisories/new)**

Please do not open a public issue. Use GitHub's private reporting:
**[Security → Report a vulnerability](https://github.com/Krocean/DOCHTML-BD/security/advisories/new)**

무엇을 했을 때 무슨 일이 일어나는지, 어느 버전([VERSION](VERSION))인지 적어 주시면 됩니다. 혼자 관리하는 저장소라 답이 며칠 걸릴 수 있습니다.

Tell us what you did, what happened, and which version ([VERSION](VERSION)). This is a one-person project, so a reply may take a few days.

## 지원하는 판 · Supported versions

가장 최근 릴리스만 고칩니다. · Only the latest release receives fixes.
