---
name: html-to-pptx
description: 슬라이드 형태의 HTML 시안을 PowerPoint(.pptx) 파일로 변환한다. PC에 이미 있는 Edge(또는 Chrome)로 HTML을 화면 없이 렌더링해, 슬라이드마다 "렌더링된 그림 배경 + 편집 가능한 텍스트 상자"로 옮긴다. 사용자가 "pptx 만들어줘", "ppt로 뽑아줘", "이 html을 ppt로", "발표자료 만들어줘", "장표 만들어줘", "html 시안을 파워포인트로" 같은 요청을 하면 이 스킬을 사용한다. PPTX가 필요한데 python-pptx 같은 라이브러리가 없는 폐쇄망/오프라인 환경에서도 쓴다. Windows PowerShell 5.1과 Edge만 있으면 되고 설치할 것이 없다.
---

# HTML 시안을 PPTX로 변환

HTML로 만든 슬라이드 시안을 `.pptx`로 바꾼다. 결과물의 각 슬라이드는 다음 두 겹이다.

- **배경 그림**: 브라우저가 그린 화면 그대로(배경색, 그라데이션, 그림자, 표 선, 도형, 이미지, SVG).
- **텍스트 상자**: 글자는 같은 위치, 같은 크기, 같은 색으로 올라가며 PowerPoint에서 고쳐 쓸 수 있다.

## 지켜야 할 원칙

- **PPTX 내부 XML을 직접 쓰지 않는다.** 변환은 전부 `scripts/Convert-HtmlToPptx.ps1`이 한다. 네 역할은 HTML 시안 작성(또는 수정)과 스크립트 실행, 결과 안내다.
- **"PPTX는 만들 수 없다"고 답하지 않는다.** python-pptx가 없어도 이 스크립트로 만든다.
- 스크립트 출력의 숫자(슬라이드 수, 텍스트 상자 수, 경고)만 보고한다. 세거나 추정하지 않는다.
- 실패하면 스크립트가 출력한 `ERROR:` 문장을 그대로 사용자에게 전하고, 아래 "문제 해결"대로 처리한다. 성공한 척하지 않는다.

## 실행 환경

- Windows, PowerShell 5.1 이상, Edge 또는 Chrome. 인터넷, Python, Node, Office 설치가 필요 없다.
- `<스킬경로>`는 이 SKILL.md가 있는 폴더다.

## 워크플로

### 1단계: HTML 시안 준비

- 사용자가 준 HTML이 **슬라이드형**(한 장이 16:9 크기로 나뉜 것)이면 그 파일을 쓴다. 2단계로 간다.
- 사용자가 준 HTML이 **문서형**(세로로 길게 스크롤하는 보고서, 위키 페이지)이면 그대로 변환하지 않는다. 그대로 넣으면 스크립트가 `looks like a document page`, `outside the slide elements` 경고를 낸다. 이때는 **원본을 고치지 말고 사본을 만들어** 내용을 1280x720 슬라이드 여러 장으로 다시 배치한 뒤 그 사본을 변환한다. 문구와 수치는 원본 그대로 옮기고, 한 장에 안 들어가면 장을 나눈다.
- HTML이 없으면 **먼저 `references/html-authoring-rules.md`를 읽고** 그 규칙대로 HTML 시안을 하나의 파일로 작성한다. 핵심 규칙은 다음 네 가지다.
  1. 슬라이드 하나는 `<section class="slide">` 하나다. 크기는 `1280px x 720px` 고정, `overflow: hidden`.
  2. CSS는 파일 안 `<style>`에 넣는다. CDN, 웹폰트, 외부 스크립트를 쓰지 않는다(폐쇄망에서 안 열린다).
  3. 고쳐 쓸 글자는 반드시 HTML 글자로 쓴다. SVG, canvas, 이미지 안의 글자는 그림으로 남는다.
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
| `-Mode` | `hybrid` | `hybrid`는 그림 + 편집 가능한 글자. `image`는 그림만(모양은 완전히 같고 편집 불가) |
| `-SlideSelector` | 자동 탐지 | 슬라이드 요소의 CSS 선택자. 자동 탐지 순서는 `.slide`, `[data-slide]`, `.reveal .slides > section`, `.page`, `body > section`, `main > section`, `body > article` |
| `-Scale` | `2` | 배경 그림 선명도 배율(1~4). 파일이 너무 크면 1 |
| `-BrowserPath` | 자동 탐지 | `msedge.exe` 또는 `chrome.exe` 전체 경로 |
| `-DefaultFont` | `Malgun Gothic` | CSS 글꼴이 PC에 없을 때 쓸 글꼴 |
| `-TimeBudgetMs` | `2000` | 페이지 스크립트가 끝나기를 기다리는 시간 |

### 3단계: 결과 확인과 안내

마지막 줄이 `RESULT: OK mode=... slides=N textboxes=M warnings=K`이면 성공이다. 사용자에게 다음을 알린다.

- 출력 파일 경로, 슬라이드 수, 텍스트 상자 수.
- `WARN:` 또는 `note :` 줄이 있으면 그 내용 그대로.
- **편집 범위**: 글자는 고칠 수 있다. 도형, 표 선, 그림, 아이콘은 배경 그림의 일부라서 따로 옮기거나 지울 수 없다. 배치를 바꾸려면 HTML을 고치고 다시 변환한다.

레이아웃을 고쳐 달라는 요청을 받으면 **HTML을 수정하고 2단계를 다시 실행한다.** 같은 HTML이면 같은 결과가 나온다.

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
- **글자가 두 번 겹쳐 보이거나 빠짐** (`text block count differs` 경고): 페이지 스크립트가 화면을 바꾸는 경우다. HTML에서 애니메이션과 스크립트를 빼고 다시 변환한다.
- **글꼴이 다르게 보임** (`CSS fonts not installed` 안내): HTML의 `font-family`를 PC에 설치된 글꼴(예: `"Malgun Gothic"`)로 바꾼다.
- **줄바꿈 위치가 HTML과 조금 다름**: PowerPoint와 브라우저의 글자 폭 계산 차이다. 모양이 꼭 같아야 하면 `-Mode image`를 쓴다.

## 파일 안내

- `scripts/Convert-HtmlToPptx.ps1`: 변환 스크립트(브라우저 실행, 그림 캡처, PPTX 조립, 자체 점검).
- `scripts/extract-layout.js`: 브라우저 안에서 글자 위치와 모양을 재는 스크립트. 직접 실행하지 않는다.
- `references/html-authoring-rules.md`: 변환이 잘 되는 HTML 작성 규칙과 뼈대.
- `assets/samples/sample-deck.html`: 자가 시험용 샘플 덱.
