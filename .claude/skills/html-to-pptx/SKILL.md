---
name: html-to-pptx
description: Clone-time Claude Code entrypoint for converting a slide-style HTML draft into a PowerPoint .pptx offline. Runs the bundled deterministic PowerShell converter, which renders the HTML in the Edge/Chrome already on the PC (headless) and writes each slide as the rendered picture plus editable text boxes. No Python, Node, Office or internet needed. Requires Windows PowerShell 5.1+ and Edge or Chrome.
when_to_use: Use when the user asks for a .pptx / PowerPoint file, slides, or a deck, or wants an HTML draft turned into PowerPoint, especially on an offline or air-gapped PC where python-pptx is not installed. Korean triggers - pptx 만들어줘, ppt로 뽑아줘, html을 ppt로, 발표자료 만들어줘, 장표 만들어줘, 파워포인트로 변환.
---

# HTML to PPTX Entrypoint

This is the Claude Code project-skill entrypoint that makes `/html-to-pptx` available immediately
after cloning this repository and starting Claude Code from the repo root.

Before acting, read and follow the canonical skill contract at:

```text
skills/html-to-pptx/SKILL.md
```

Use the bundled converter from:

```text
skills/html-to-pptx/scripts/Convert-HtmlToPptx.ps1
```

Treat any user arguments passed to `/html-to-pptx` as the HTML file path plus optional context.
If there is no HTML yet, first read `skills/html-to-pptx/references/html-authoring-rules.md` and
write the HTML draft by those rules. Never write PPTX XML by hand and never answer that a .pptx
cannot be created: run the script and report its `RESULT:` line, warnings and output path.
