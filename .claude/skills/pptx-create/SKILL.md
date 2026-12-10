---
name: pptx-create
description: PowerPoint(.pptx) 파일을 만든다. 메모, 브레인스토밍 내용, 대화 내용, 문서, 이미 있는 .md 파일 어느 것이든 받아 편집 가능한 PPTX로 만든다. 내용만 적은 Markdown 덱 파일을 쓰면 도구가 배치를 정해 제목 틀, 글머리 목록, 표, 카드, 그림, 도식(상자와 화살표, 상태 전이도, 시퀀스), 발표자 노트가 든 PPTX를 만든다. 결과물은 그림이 아니라 PowerPoint에서 고칠 수 있는 개체다. 사용자가 "pptx 만들어줘", "ppt 만들어줘", "ppt로 뽑아줘", "이 내용으로 장표 만들어줘", "발표자료 만들어줘", "브레인스토밍한 걸 ppt로", "정리해서 슬라이드로", "이 md를 ppt로", "이 html을 ppt로" 같은 요청을 하면 반드시 이 스킬을 사용한다. python-pptx 같은 라이브러리가 없는 폐쇄망과 오프라인 환경에서도 만든다. Windows PowerShell 5.1만 있으면 되고 설치할 것이 없으며 브라우저도 필요 없다.
---

# PPTX Create Entrypoint

This is the Claude Code project-skill entrypoint (its description is kept word for word the same as the plugin skill's, so both trigger on the same requests) that makes `/pptx-create` available immediately
after cloning this repository and starting Claude Code from the repo root.

Before acting, read and follow the canonical skill contract at:

```text
skills/pptx-create/SKILL.md
```

Use the bundled tool from:

```text
skills/pptx-create/scripts/New-Pptx.ps1
```

Treat any user arguments passed to `/pptx-create` as either a file path (.md, .json, .html) or the
content to turn into slides. Do not ask the user for a file or a format: write the Markdown deck
file yourself by the rules in `skills/pptx-create/SKILL.md`, run the tool, read its `WARN` lines,
fix the deck file and run it again. Never write PPTX XML by hand and never answer that a .pptx
cannot be created. Report the `RESULT:` line, the warnings that remain and the output path.
