---
name: pptx-create
description: PowerPoint(.pptx) 파일을 새로 만든다. 메모, 브레인스토밍, 대화 내용, 문서, .md 파일을 받아 PowerPoint에서 고칠 수 있는 장표(제목 틀, 목록, 표, 카드, 그림, 도식, 발표자 노트)로 만든다. 회사 양식(템플릿 .zip, .potx, .pptx)으로 만들라는 요청도 이 스킬로 처리한다. "pptx 만들어줘", "ppt로 뽑아줘", "이 내용으로 장표 만들어줘", "발표자료 만들어줘", "브레인스토밍한 걸 ppt로", "이 md를 ppt로", "이 html을 ppt로", "회사 양식으로 만들어줘", "템플릿.zip으로 ppt 만들어줘" 같은 요청에는 반드시 이 스킬을 쓴다. 이미 있는 .pptx 파일을 고치는 일에는 쓰지 않는다.
---

# PPTX Create Entrypoint

This is the project-skill entry point that makes `/pptx-create` available right after cloning this
repository and starting Claude Code from the repo root. Its description is kept word for word the
same as the plugin skill's, so both trigger on the same requests.

Before acting, read `skills/pptx-create/SKILL.md` and follow it. Everything (how to write the deck
file, how to run the tool, templates, warnings, exit codes) is there.
