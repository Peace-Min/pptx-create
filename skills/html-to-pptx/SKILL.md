---
name: html-to-pptx
description: PowerPoint(.pptx) 파일을 만든다. HTML 파일이 없어도 된다. 메모, 브레인스토밍 내용, 대화 내용, 문서만 받아도 슬라이드 HTML을 직접 써서 PPTX로 변환한다. 이미 있는 HTML 시안을 PPTX로 바꿀 때도 쓴다. 카드와 상자는 PowerPoint 도형으로, 표는 PowerPoint 표로, 글자는 텍스트 상자로 들어가므로 결과물을 PowerPoint에서 개체 단위로 옮기고 고칠 수 있다. 사용자가 "pptx 만들어줘", "ppt 만들어줘", "ppt로 뽑아줘", "이 내용으로 장표 만들어줘", "발표자료 만들어줘", "브레인스토밍한 걸 ppt로", "정리해서 슬라이드로", "이 html을 ppt로" 같은 요청을 하면 반드시 이 스킬을 사용한다. python-pptx 같은 라이브러리가 없는 폐쇄망/오프라인 환경에서도 PPTX를 만들 수 있다. Windows PowerShell 5.1과 Edge만 있으면 되고 설치할 것이 없다.
---

# PPTX 만들기 (HTML 시안을 거쳐 변환)

**입력은 무엇이든 된다.** 메모, 브레인스토밍 내용, 대화 내용, 문서, 이미 있는 HTML 모두 받는다. HTML이 없으면 네가 슬라이드 HTML을 직접 쓴다. HTML은 사용자가 준비하는 것이 아니라 PPTX를 만들기 위한 중간 설계도다. 사용자에게 HTML을 달라고 하지 않는다.

슬라이드 HTML을 `.pptx`로 바꾼다. 결과물은 그림 한 장이 아니라 **PowerPoint에서 하나씩 선택해 옮기고 고칠 수 있는 개체**로 이루어진다.

- **도형**: 배경색, 테두리, 둥근 모서리, 그림자가 있는 상자(카드, 태그, 강조 상자)는 PowerPoint 도형이 된다. 상자 안에 글자만 있으면 글자가 든 도형 하나가 된다.
- **표**: `<table>`은 PowerPoint 표가 된다. 칸 색, 선, 병합이 유지되고 행과 열을 추가할 수 있다.
- **그룹**: 카드처럼 상자와 그 안의 내용은 한 그룹으로 묶여 함께 움직인다.
- **텍스트 상자**: 나머지 글자는 같은 위치, 같은 크기, 같은 색의 텍스트 상자가 된다.
- **그림**: 도형으로 옮길 수 없는 것(`<img>`, `<svg>`, 이미지 배경, `::before`와 `::after` 장식)만 개별 그림 개체가 된다. 그림도 옮기고 지울 수 있다.
- **슬라이드 배경**: 단색과 선형 그라데이션은 슬라이드 배경 서식이 된다.

## 지켜야 할 원칙

- **PPTX 내부 XML을 직접 쓰지 않는다.** 변환은 전부 `scripts/Convert-HtmlToPptx.ps1`이 한다. 네 역할은 HTML 시안 작성(또는 수정)과 스크립트 실행, 결과 안내다.
- **"PPTX는 만들 수 없다"고 답하지 않는다.** python-pptx가 없어도 이 스크립트로 만든다.
- 스크립트 출력의 숫자(슬라이드 수, 도형과 표와 그림과 텍스트 상자 수, 경고)만 보고한다. 세거나 추정하지 않는다.
- 실패하면 스크립트가 출력한 `ERROR:` 문장을 그대로 사용자에게 전하고, 아래 "문제 해결"대로 처리한다. 성공한 척하지 않는다.

## 실행 환경

- Windows, PowerShell 5.1 이상, Edge 또는 Chrome. 인터넷, Python, Node, Office 설치가 필요 없다.
- `<스킬경로>`는 이 SKILL.md가 있는 폴더다.

## 워크플로

### 1단계: HTML 시안 준비

- 사용자가 준 HTML이 **슬라이드형**(한 장이 16:9 크기로 나뉜 것)이면 그 파일을 쓴다. 2단계로 간다.
- 사용자가 준 HTML이 **문서형**(세로로 길게 스크롤하는 보고서, 위키 페이지)이면 그대로 변환하지 않는다. 그대로 넣으면 스크립트가 `looks like a document page`, `outside the slide elements` 경고를 낸다. 이때는 **원본을 고치지 말고 사본을 만들어** 내용을 1280x720 슬라이드 여러 장으로 다시 배치한 뒤 그 사본을 변환한다. 문구와 수치는 원본 그대로 옮기고, 한 장에 안 들어가면 장을 나눈다.
- 사용자가 준 HTML이 **반응형 웹 페이지나 대화형 화면**(창 크기에 따라 배치가 바뀌는 페이지, 탭과 버튼으로 내용을 바꾸는 화면, 확대와 이동이 되는 다이어그램)이면 문서형과 똑같이 처리한다. 그대로 변환하면 지금 화면에 보이는 한 상태만 들어가고, 숨은 탭과 접힌 내용은 빠지며, 동작은 전부 사라진다. 사본을 만들어 보여 줄 화면 상태마다 슬라이드 한 장으로 다시 배치한다. `<svg>` 다이어그램은 그림 한 장으로 들어가므로, 상자와 화살표를 PowerPoint에서 고쳐야 하면 상자를 `<div>`로 다시 그린다.
- HTML이 없으면(메모, 브레인스토밍 내용, 대화 내용만 받았으면) 내용을 장별로 나눈 뒤 **먼저 `references/html-authoring-rules.md`를 읽고** 그 규칙대로 HTML 시안을 하나의 파일로 작성한다. 핵심 규칙은 다음 네 가지다.
  1. 슬라이드 하나는 `<section class="slide">` 하나다. 크기는 `1280px x 720px` 고정, `overflow: hidden`.
  2. CSS는 파일 안 `<style>`에 넣는다. CDN, 웹폰트, 외부 스크립트를 쓰지 않는다(폐쇄망에서 안 열린다).
  3. 고쳐 쓸 글자는 반드시 HTML 글자로 쓰고, 표는 `<table>`로, 상자는 배경색과 테두리를 준 `<div>`로 만든다. SVG, canvas, 이미지 안의 글자는 그림으로 남는다.
  4. 내용이 720px를 넘치지 않게 한다. 넘친 부분은 잘린다.

### 2단계: 변환 실행

```
powershell -NoProfile -ExecutionPolicy Bypass -File "<스킬경로>\scripts\Convert-HtmlToPptx.ps1" -Path "<HTML 파일>"
```

출력 파일은 기본으로 HTML과 같은 폴더, 같은 이름의 `.pptx`다.

| 파라미터 | 기본값 | 설명 |
|---|---|---|
| `-Path` | (필수) | HTML 파일 |
| `-OutFile` | HTML 옆 같은 이름 | 만들 `.pptx` 경로 |
| `-Mode` | `native` | `native`는 도형, 표, 그룹, 텍스트 상자로 옮긴다(개체 편집 가능). `hybrid`는 슬라이드 전체를 배경 그림으로 넣고 글자만 텍스트 상자로 올린다(모양은 더 정확하지만 글자만 편집). `image`는 그림만(편집 불가) |
| `-SlideSelector` | 자동 탐지 | 슬라이드 요소의 CSS 선택자. 자동 탐지 순서는 `.slide`, `[data-slide]`, `.reveal .slides > section`, `.page`, `body > section`, `main > section`, `body > article` |
| `-Scale` | `2` | 그림 개체의 선명도 배율(1~4). 파일이 너무 크면 1 |
| `-BrowserPath` | 자동 탐지 | `msedge.exe` 또는 `chrome.exe` 전체 경로 |
| `-DefaultFont` | `Malgun Gothic` | CSS 글꼴이 PC에 없을 때 쓸 글꼴 |
| `-TimeBudgetMs` | `2000` | 페이지 스크립트가 끝나기를 기다리는 시간 |

### 3단계: 결과 확인과 안내

마지막 줄이 `RESULT: OK mode=native slides=N shapes=A tables=B pictures=C textboxes=D warnings=K`이면 성공이다. 사용자에게 다음을 알린다.

- 출력 파일 경로, 슬라이드 수, 도형과 표와 그림과 텍스트 상자 수.
- `WARN:` 또는 `note :` 줄이 있으면 그 내용 그대로.
- **편집 범위**: 도형, 표, 텍스트 상자, 그림을 PowerPoint에서 하나씩 선택해 옮기고 크기와 색을 바꿀 수 있다. 카드는 그룹이므로 한 번 누르면 통째로 움직이고, 한 번 더 누르면 안의 개체가 선택된다. `<svg>`와 이미지 안의 글자는 그림이라 고쳐 쓸 수 없다.

사용자가 "모양이 HTML과 다르다"고 하면 `-Mode hybrid`를 제안한다. hybrid는 모양이 더 정확하지만 글자만 편집된다. 레이아웃을 크게 바꿔 달라는 요청은 **HTML을 수정하고 2단계를 다시 실행한다.** 같은 HTML이면 같은 결과가 나온다.

## 문제 해결

마지막 줄이 `RESULT: FAIL code=N`이면 실패다.

| code | 원인 | 처리 |
|---|---|---|
| 2 | Edge/Chrome을 못 찾음 | 사용자에게 `msedge.exe` 위치를 물어 `-BrowserPath`로 지정 |
| 3 | 입력 문제. HTML이 없거나 슬라이드 표시가 없음 | "No slide elements found"면 출력된 최상위 요소 목록을 보고 `-SlideSelector`를 지정하거나, HTML에 `<section class="slide">`를 넣는다 |
| 4 | 브라우저 실행 실패 | 헤드리스 실행이 보안 정책으로 막혔을 수 있다. 출력된 "Browser said:" 내용을 사용자에게 전한다. 임의로 우회하지 않는다 |
| 5 | 파일 쓰기 실패 | 같은 이름의 `.pptx`가 PowerPoint에 열려 있으면 닫고 다시 실행 |
| 1 | 예상하지 못한 오류 | 출력된 문장과 줄 번호를 그대로 전한다 |

- **`looks like a document page` 또는 `outside the slide elements` 경고**: 문서형 HTML이다. 결과물에 내용이 빠져 있다. 1단계의 문서형 처리대로 슬라이드형 사본을 만들어 다시 변환한다. 경고가 있는 결과물을 완성본이라고 전하지 않는다.
- **도형으로 옮기지 못하는 CSS**: 회전과 기울이기(`transform`), 원형 그라데이션, 여러 겹 배경, 안쪽 그림자, 모서리마다 다른 둥글기, `clip-path`는 그대로 옮겨지지 않는다. 모양이 중요하면 `-Mode hybrid`를 쓰거나 HTML을 단순한 상자로 바꾼다.
- **글자가 두 번 겹쳐 보이거나 빠짐** (`text block count differs` 경고, hybrid 방식): 페이지 스크립트가 화면을 바꾸는 경우다. HTML에서 애니메이션과 스크립트를 빼고 다시 변환한다.
- **글꼴이 다르게 보임** (`CSS fonts not installed` 안내): HTML의 `font-family`를 PC에 설치된 글꼴(예: `"Malgun Gothic"`)로 바꾼다.
- **줄바꿈 위치가 HTML과 조금 다름**: PowerPoint와 브라우저의 글자 폭 계산 차이다. 모양이 꼭 같아야 하면 `-Mode image`를 쓴다.

## 파일 안내

- `scripts/Convert-HtmlToPptx.ps1`: 변환 스크립트(브라우저 실행, 그림 캡처, PPTX 조립, 자체 점검).
- `scripts/extract-layout.js`: 브라우저 안에서 상자, 표, 글자의 위치와 모양을 재는 스크립트. 직접 실행하지 않는다.
- `references/html-authoring-rules.md`: 변환이 잘 되는 HTML 작성 규칙과 뼈대.
- `assets/samples/sample-deck.html`: 자가 시험용 샘플 덱.
