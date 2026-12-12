---
name: PC 실행 결과
about: 내 PC·Mac 에서 돌려 본 결과를 알려 주세요 (확인한 환경이 적어 가장 큰 도움입니다)
title: "[결과] "
---

아래 명령으로 예제 문서를 만들어 Word 에서 열어 보고 결과를 적어 주세요(사용자 이름·경로는 지워 주세요).

```
python scripts/html2word.py examples/quarterly-report/chart --doc examples/quarterly-report/report.docx --at "replace:{{chart}}" -o dochtml-try.docm
```

**환경**: Windows 또는 macOS 버전 / Word 버전 (32/64비트)

**페이지가 문서 안에서 움직였나요** (Windows) / **그림을 두 번 눌렀을 때 브라우저에 열렸나요** (Mac)

**매크로 `DocHtml_Check` 가 보여 준 글** (Windows: Alt+F8, Mac: 도구 > 매크로 > 매크로)
