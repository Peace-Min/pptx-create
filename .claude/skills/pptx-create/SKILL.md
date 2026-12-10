---
name: pptx-create
description: Clone-time Claude Code entrypoint for creating an editable PowerPoint .pptx offline from anything - notes, brainstorming, conversation content, a document, or an existing .md file. Write a content-only Markdown deck file and run the bundled PowerShell tool; the tool does the layout and writes real PowerPoint structures (title and body placeholders, tables, cards, pictures, diagrams with glued connectors, state machines and sequence diagrams, speaker notes). No browser, Python, Node, Office or internet needed. Requires only Windows PowerShell 5.1+. A slide-style HTML file can also be converted with the bundled HTML converter (needs Edge or Chrome).
when_to_use: Use whenever the user asks for a .pptx / PowerPoint file, slides, or a deck, whatever the input is, especially on an offline or air-gapped PC where python-pptx is not installed. Korean triggers - pptx 만들어줘, ppt 만들어줘, ppt로 뽑아줘, 이 내용으로 장표 만들어줘, 브레인스토밍한 걸 ppt로, 정리해서 슬라이드로, 이 md를 ppt로, html을 ppt로, 발표자료 만들어줘, 파워포인트로 변환.
---

# PPTX Create Entrypoint

This is the Claude Code project-skill entrypoint that makes `/pptx-create` available immediately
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
