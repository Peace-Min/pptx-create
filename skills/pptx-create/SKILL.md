---
name: pptx-create
description: PowerPoint(.pptx) 파일을 만든다. 메모, 브레인스토밍 내용, 대화 내용, 문서, 이미 있는 .md 파일 어느 것이든 받아 편집 가능한 PPTX로 만든다. 내용만 적은 Markdown 덱 파일을 쓰면 도구가 배치를 정해 제목 틀, 글머리 목록, 표, 카드, 그림, 도식(상자와 화살표, 상태 전이도, 시퀀스), 발표자 노트가 든 PPTX를 만든다. 결과물은 그림이 아니라 PowerPoint에서 고칠 수 있는 개체다. 사용자가 "pptx 만들어줘", "ppt 만들어줘", "ppt로 뽑아줘", "이 내용으로 장표 만들어줘", "발표자료 만들어줘", "브레인스토밍한 걸 ppt로", "정리해서 슬라이드로", "이 md를 ppt로", "이 html을 ppt로" 같은 요청을 하면 반드시 이 스킬을 사용한다. python-pptx 같은 라이브러리가 없는 폐쇄망과 오프라인 환경에서도 만든다. Windows PowerShell 5.1만 있으면 되고 설치할 것이 없으며 브라우저도 필요 없다.
---

# PPTX 만들기

네 일은 **내용을 Markdown 덱 파일로 쓰고 도구를 실행하는 것**이다. 배치, 글자 크기, 장 나누기는 도구가 한다.

## 지켜야 할 원칙

- **"PPTX는 만들 수 없다"고 답하지 않는다.** python-pptx가 없어도 이 도구로 만든다.
- **PPTX 내부 XML을 직접 쓰지 않는다.** 조립은 전부 `scripts/New-Pptx.ps1`이 한다.
- **사용자에게 파일 형식을 묻거나 HTML을 달라고 하지 않는다.** 받은 내용으로 덱 파일을 네가 쓴다.
- **좌표, 글자 크기, 색을 적지 않는다.** 덱 파일에는 내용만 적는다.
- 도구가 출력한 숫자와 경고만 보고한다. 세거나 추정하지 않는다. 실패하면 `ERROR:` 문장을 그대로 전한다.

## 무엇을 받았는지에 따라

| 받은 것 | 할 일 |
|---|---|
| 메모, 브레인스토밍, 대화 내용, 줄글 문서 | 아래 규칙대로 덱 파일(`.md`)을 새로 쓰고 `New-Pptx.ps1` 실행 |
| 이미 덱처럼 생긴 `.md` (`##` 제목과 목록 위주) | 그 파일을 그대로 `New-Pptx.ps1`에 넣는다 |
| 줄글 위주의 `.md` 보고서 | 원본은 두고, 장표용으로 간추린 덱 파일을 새로 써서 넣는다 |
| 슬라이드형 HTML 파일(한 장이 16:9로 나뉜 것) | `references/html-path.md`를 읽고 `Convert-HtmlToPptx.ps1` 실행 |
| 그 밖의 HTML(문서형, 반응형 웹 페이지) | 내용을 읽고 덱 파일로 다시 써서 `New-Pptx.ps1` 실행 |

## 덱 파일 쓰는 법

덱 파일은 보통 Markdown이다. 규칙은 일곱 개다.

1. **`# 제목`은 표지다.** 아래에 쓴 줄은 부제가 된다. 두 번째부터 나오는 `# 제목`은 구역을 나누는 장이 된다.
2. **`## 제목`이 슬라이드 한 장이다.** 다음 `##`가 나올 때까지가 그 장의 내용이다.
3. **목록은 `- 항목`으로 쓴다.** 하위 항목은 두 칸 들여 쓴다(3단계까지). 번호 목록은 `1. 항목`이다.
4. **표는 파이프 표로 쓴다.** 첫 줄이 머리글이고 둘째 줄은 `|---|---|`다.
5. **카드는 `### 카드 제목`으로 쓴다.** 한 장에 `###`가 둘 이상이면 나란한 카드가 된다. 카드 안에는 짧은 글과 목록만 쓴다(2개에서 6개).
6. **그림은 `![설명](파일이름.png)`을 한 줄에 따로 쓴다.** 파일은 덱 파일과 같은 폴더에 둔다. png, jpg, gif, bmp만 된다.
7. **발표자 노트는 `Note:`로 시작한다.** 그 줄부터 그 장 끝까지가 노트다. 화면에는 나오지 않는다.

글자 꾸밈은 `**굵게**`, `*기울임*`, `` `코드` ``, `[글자](https://주소)`를 쓴다.

도식, 코드 상자, 강조 상자, 그림 크기 지정, 두 단 배치는 필요할 때만 쓴다. 쓰기 전에 **`references/deck-markdown.md`를 읽는다.** 도식은 다음처럼 화살표로 쓴다.

````markdown
## 처리 흐름
```diagram
요청 접수 -> 검토 -> 승인
검토 -> 반려: 요건 미달
```
````

### 완성 예시

````markdown
# 2026년 4분기 실적 보고
경영지원팀
2026년 12월

## 실적 요약
- 매출은 전년 대비 **12% 증가**했다
  - 신규 고객 34곳 확보
- 영업이익률은 8.4%로 목표를 넘었다

Note: 수치는 잠정치다.

## 부문별 실적
| 부문 | 매출(억 원) | 전년 대비 |
|---|---|---|
| 방산 | 1,240 | +12% |
| 통신 | 860 | +4% |

## 세 가지 과제
### 품질
불량률을 절반으로 줄인다.
### 납기
평균 납기를 3일 줄인다.
### 원가
구매 단가를 재협상한다.
````

시스템 사이에 메시지가 오가는 순서는 ` ```sequence ` 블록(`A -> B: 요청`, 응답은 `B --> A: 응답`)으로 쓴다. 표로 바꾸지 않는다.

### 이미 있는 문서를 옮길 때: 원본 대조

HTML, 보고서, 설계서처럼 원본이 있으면 덱 파일을 쓰기 **전과 후에** 대조한다.

1. **쓰기 전에 원본의 목록을 만든다.** 원본에 있는 도식(상자와 화살표 그림, 상태 전이도, 시퀀스 그림), 표, 그림을 하나씩 적고, 도식은 상자 수와 화살표 수, 표는 행 수를 센다. 탭이나 접힌 영역에 숨은 내용도 센다.
2. **하나씩 대응시킨다.** 도식은 ` ```diagram `, 시퀀스 그림은 ` ```sequence `, 표는 파이프 표, 그림 파일은 `![](...)`로 옮긴다. 다른 형태로 바꾸지 않는다.
3. **실행한 뒤 도구가 출력한 장별 목록과 맞춘다.** `slide N : ... diagram(4 nodes, 7 links)`, `sequence(3 participants, 6 rows)`, `table(5x3)`의 숫자가 1번에서 센 숫자와 같아야 한다. 다르면 덱 파일을 고친다.
4. **옮기지 못한 것은 숨기지 않는다.** 덱 문법으로 그릴 수 없는 것(차트, 사진이 아닌 그림, 동작)은 사용자에게 무엇을 어떻게 바꿨는지 알린다.

### 장표답게 쓰는 요령

- 한 장에 한 가지 이야기만 담는다. 목록은 **한 장에 3개에서 6개**가 알맞다.
- 문장을 짧게 쓴다. 한 항목이 두 줄을 넘으면 나눈다.
- 줄글 문서를 받았으면 그대로 옮기지 말고 **요점만 뽑는다.** 수치와 고유 명칭은 원문 그대로 옮긴다.
- 원문에 없는 내용을 지어내지 않는다.

## 실행

`<스킬경로>`는 이 SKILL.md가 있는 폴더다. 덱 파일은 UTF-8로 저장한다.

```
powershell -NoProfile -ExecutionPolicy Bypass -File "<스킬경로>\scripts\New-Pptx.ps1" -Path "<덱 파일.md>"
```

출력 파일은 기본으로 덱 파일과 같은 폴더, 같은 이름의 `.pptx`다.

| 파라미터 | 기본값 | 설명 |
|---|---|---|
| `-Path` | (필수) | 덱 파일(`.md`, `.json`) |
| `-OutFile` | 덱 파일 옆 같은 이름 | 만들 `.pptx` 경로 |
| `-Accent` | `2563EB` | 강조색(RRGGBB). 사용자가 색을 말했을 때만 쓴다 |
| `-Font` | `Malgun Gothic` | 글꼴 |
| `-Check` | 끔 | 파일을 만들지 않고 장별 배치와 경고만 본다 |

## 결과 확인과 안내

마지막 줄이 `RESULT: OK slides=N ... warnings=K`이면 성공이다.

- **`warnings=0`이면** 출력 파일 경로와 슬라이드 수를 알린다.
- **`WARN` 줄이 있으면 읽고 덱 파일을 고쳐 다시 실행한다.** 경고에는 덱 파일의 줄 번호와 고치는 방법이 들어 있다. 고칠 수 없는 경고(예: 그림 파일이 없음)는 사용자에게 그대로 전한다.
- 다시 실행해도 같은 덱 파일이면 같은 결과가 나온다.

자주 나오는 경고와 처리는 다음과 같다.

| 경고 | 뜻 | 처리 |
|---|---|---|
| `split into N slides` | 한 장에 안 들어가 도구가 장을 나눴다 | 그대로 둬도 된다. 한 장으로 두려면 내용을 줄이거나 `##`로 직접 나눈다 |
| `picture not found` | 그림 파일이 없어 빈 상자가 들어갔다 | 파일 이름과 위치를 확인한다. 없으면 사용자에게 알린다 |
| `too much text to sit side by side as cards` | 카드 글이 너무 길어 문단으로 바뀌었다 | 카드마다 두세 줄로 줄인다 |
| `two columns do not fit` | 두 단에 안 들어가 위아래로 쌓였다 | 글을 줄인다 |
| `title needs more than two lines` | 제목이 너무 길다 | 제목을 줄인다 |
| `taller than one slide` | 나눌 수 없는 덩어리가 넘친다 | 그 부분을 줄이거나 두 장으로 나눈다 |
| `diagram box '...' still holds arrow text`, `holds a colon`, `holds a bracket` | 도식의 한 줄을 잘못 읽어 상자가 늘었다 | 그 줄을 `A -> B: 글자` 꼴로 고친다. 콜론 뒤에 한 칸 띄운다 |
| `differ only in spaces or case`, `has no arrow` | 같은 상자를 다르게 쓰거나 이름에 오타가 있다 | 이름을 한 가지로 맞춘다 |
| `runs over another box`, `covers a box`, `sits as near another arrow`, `could not be put next to its arrow`, `too crowded there`, `cross, so the flow is hard to follow`, `drawn on top of each other`, `run on top of each other`, `touches the start of`, `no free side`, `runs along the edge`, `reaches outside its place` | 도식이 붐빈다. 화살표 글자가 다른 화살표에 붙으면 엉뚱한 화살표의 글자로 읽히고, 화살촉이 다른 화살표의 출발점에 닿으면 양쪽 화살표처럼 보인다 | 화살표 글자를 줄이거나 도식을 두 개로 나누거나, 도식을 장 하나에 따로 둔다 |
| `subgraph frames are not drawn` | Mermaid `subgraph` 묶음 틀은 그리지 않는다. 안의 상자와 화살표는 그린다 | 묶음 이름이 중요하면 장 본문에 문장으로 쓴다 |
| `does not start and end on its boxes`, `the diagram drew N boxes` | 도구가 그린 결과를 다시 검사해 찾은 도구 결함이다 | 사용자에게 알리고 덱 파일을 보고하게 한다 |
| `sequence line was not understood`, `sends and receives nothing`, `was not declared with` | 시퀀스 줄의 문법 오류, 빠진 콜론, 참여자 이름 오타 | `A -> B: 글자` 꼴로 고치고 이름을 맞춘다 |
| `table row has N cells` | 칸 안의 `\|`를 칸 나눔으로 읽었거나 칸이 빠졌다. 남는 칸은 마지막 칸에 이어 붙였다 | 칸 안의 `\|`는 `\|`로 쓰고 빈 칸도 `\|`로 닫는다 |
| `unpaired **`, `unpaired *`, ``unpaired ` `` | 꾸밈 기호가 닫히지 않아 기호가 그대로 보인다 | 짝을 맞추거나 `\*`로 쓴다 |
| `the last ### card holds`, `after the last ### card`, `after the ### cards` | 카드 뒤에 쓴 내용이 카드에 붙었거나 카드 아래로 빠졌다 | 카드에 넣을 것이 아니면 그 앞에 `<!-- /cards -->`를 넣는다 |
| `does not fit its box` | 상자 이름이 가장 작은 글자로도 상자에 안 들어간다 | 이름을 줄이고 자세한 말은 `이름[설명]`의 둘째 줄로 옮기거나 도식을 나눈다 |
| `cross end (--x)` | Mermaid `--x` 끝은 보통 화살촉으로 그린다 | 막힘이나 중단을 뜻하면 화살표 글자에 쓴다 |
| `has no title`, `has no text`, `nothing under it`, `code block is empty` | 빈 제목, 내용 없는 장, 빈 코드 블록 | 제목이나 내용을 채운다. 제목만 있는 장이 맞으면 `#`으로 써서 구역 장으로 만든다 |
| `starts with # but has no space after it` | `#제목`처럼 `#` 뒤에 띄어쓰기가 없어 제목이 아니라 글로 들어갔다 | `# 제목`처럼 한 칸 띄운다 |
| `a numbered list starts right after the bullets of the last ### card` | 마지막 카드 목록 바로 뒤의 번호 목록이 카드 안에 들어갔다 | 장 전체의 목록이면 그 앞에 `<!-- /cards -->`를 넣는다 |
| `only Mermaid flowchart, stateDiagram and sequenceDiagram` | 그릴 수 없는 Mermaid 종류다 | ` ```diagram `이나 표로 다시 쓴다 |

**경고를 무시하고 끝내지 않는다.** 위 경고는 대부분 결과물이 깨졌다는 뜻이다. 고친 뒤 다시 실행해 `warnings=0`이나 그대로 둬도 되는 경고(`split into`, `picture not found`)만 남았을 때 끝낸다.

사용자에게 **편집 범위**도 알린다. 제목과 본문은 PowerPoint 제목 틀과 본문 틀이라 개요 보기에 잡히고 Tab으로 글머리 수준이 바뀐다. 표는 PowerPoint 표라 행과 열을 추가할 수 있다. 도식의 상자를 옮기면 **곧은 화살표는 따라온다.** 꺾인 화살표, 휘어 돌아가는 화살표, 시작과 끝 점에 이어진 화살표는 상자에 붙지 않은 선이라 상자를 옮긴 뒤 직접 맞춰야 한다.

## 실패했을 때

마지막 줄이 `RESULT: FAIL code=N`이면 실패다.

| code | 원인 | 처리 |
|---|---|---|
| 3 | 입력 문제. 파일이 없거나, 내용이 비었거나, 지원하지 않는 형식 | `ERROR:` 문장대로 고친다. HTML 파일이면 위 표의 HTML 줄을 따른다 |
| 5 | 파일 쓰기 실패 | 같은 이름의 `.pptx`가 PowerPoint에 열려 있으면 닫고 다시 실행한다 |
| 1 | 예상하지 못한 오류 | 출력된 문장과 줄 번호를 그대로 전한다 |

## 파일 안내

- `scripts/New-Pptx.ps1`: 덱 파일을 PPTX로 만드는 도구. 브라우저가 필요 없다.
- `references/deck-markdown.md`: 덱 파일 문법 전체(도식, 그림 속성, 두 단 배치, 코드와 강조 상자).
- `assets/samples/sample-deck.md`: 모든 요소가 든 샘플 덱.
- `scripts/Convert-HtmlToPptx.ps1`, `scripts/extract-layout.js`: 슬라이드형 HTML을 PPTX로 바꾸는 도구(Edge 또는 Chrome 필요).
- `references/html-path.md`, `references/html-authoring-rules.md`: HTML 경로의 사용법과 작성 규칙.
