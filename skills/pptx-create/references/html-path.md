# HTML 경로 (슬라이드형 HTML을 PPTX로)

기본 경로는 덱 파일을 쓰고 `New-Pptx.ps1`을 실행하는 것이다. 이 문서는 다음 두 경우에만 쓴다.

- 사용자가 **슬라이드형 HTML 파일**(한 장이 16:9 크기로 나뉜 것)을 이미 가지고 있다.
- 사용자가 덱 파일의 배치로는 안 되는 **자유로운 모양**을 분명히 요구했다. 이때는 `html-authoring-rules.md`를 읽고 HTML 시안을 쓴다.

문서형 HTML(세로로 긴 보고서, 위키 페이지)과 반응형 웹 페이지는 이 경로에 넣지 않는다. 내용을 읽고 덱 파일로 다시 써서 `New-Pptx.ps1`로 만든다.

## 필요한 것

Windows, PowerShell 5.1 이상, **Edge 또는 Chrome**. 브라우저를 화면 없이 실행해 HTML을 재므로, 사내 정책이 헤드리스 실행을 막으면 이 경로는 쓸 수 없다.

## 실행

```
powershell -NoProfile -ExecutionPolicy Bypass -File "<스킬경로>\scripts\Convert-HtmlToPptx.ps1" -Path "<HTML 파일>"
```

출력 파일은 기본으로 HTML과 같은 폴더, 같은 이름의 `.pptx`다.

| 파라미터 | 기본값 | 설명 |
|---|---|---|
| `-Path` | (필수) | HTML 파일 |
| `-OutFile` | HTML 옆 같은 이름 | 만들 `.pptx` 경로 |
| `-Mode` | `native` | `native`는 도형, 표, 그룹, 텍스트 상자로 옮긴다(개체 편집 가능). `hybrid`는 슬라이드 전체를 배경 그림으로 넣고 글자만 텍스트 상자로 올린다. `image`는 그림만 넣는다(편집 불가) |
| `-SlideSelector` | 자동 탐지 | 슬라이드 요소의 CSS 선택자. 자동 탐지 순서는 `.slide`, `[data-slide]`, `.reveal .slides > section`, `.page`, `body > section`, `main > section`, `body > article` |
| `-Scale` | `2` | 그림 개체의 선명도 배율(1에서 4). 파일이 너무 크면 1 |
| `-BrowserPath` | 자동 탐지 | `msedge.exe` 또는 `chrome.exe` 전체 경로 |
| `-DefaultFont` | `Malgun Gothic` | CSS 글꼴이 PC에 없을 때 쓸 글꼴 |
| `-TimeBudgetMs` | `2000` | 페이지 스크립트가 끝나기를 기다리는 시간 |

## 결과물

- **도형**: 배경색, 테두리, 둥근 모서리, 그림자가 있는 상자는 PowerPoint 도형이 된다.
- **표**: `<table>`은 PowerPoint 표가 된다. 칸 색, 선, 병합이 유지된다.
- **그룹**: 카드처럼 상자와 그 안의 내용은 한 그룹으로 묶인다.
- **텍스트 상자**: 나머지 글자는 같은 위치의 텍스트 상자가 된다.
- **그림**: `<img>`, `<svg>`, 이미지 배경, `::before`와 `::after` 장식은 개별 그림 개체가 된다.

덱 파일 경로와 다른 점이 있다. 이 경로의 결과물에는 **제목 틀과 본문 틀이 없고**, 목록은 항목마다 텍스트 상자가 따로 생기며, 발표자 노트와 하이퍼링크가 없다.

## 결과 확인

마지막 줄이 `RESULT: OK mode=native slides=N shapes=A tables=B pictures=C textboxes=D warnings=K`이면 성공이다. `WARN:`과 `note :` 줄은 그대로 사용자에게 전한다.

## 실패했을 때

| code | 원인 | 처리 |
|---|---|---|
| 2 | Edge와 Chrome을 못 찾음 | 사용자에게 `msedge.exe` 위치를 물어 `-BrowserPath`로 지정한다 |
| 3 | 입력 문제. HTML이 없거나 슬라이드 표시가 없음 | `No slide elements found`면 덱 파일로 다시 써서 `New-Pptx.ps1`로 만든다. 슬라이드형이 맞다면 `-SlideSelector`를 지정한다 |
| 4 | 브라우저 실행 실패 | 헤드리스 실행이 보안 정책으로 막혔을 수 있다. 임의로 우회하지 않는다. 덱 파일로 다시 써서 `New-Pptx.ps1`로 만든다 |
| 5 | 파일 쓰기 실패 | 같은 이름의 `.pptx`가 PowerPoint에 열려 있으면 닫고 다시 실행한다 |
| 1 | 예상하지 못한 오류 | 출력된 문장과 줄 번호를 그대로 전한다 |

- **`looks like a document page` 또는 `outside the slide elements` 경고**: 문서형 HTML이다. 결과물에 내용이 빠져 있다. 덱 파일로 다시 써서 `New-Pptx.ps1`로 만든다. 경고가 있는 결과물을 완성본이라고 전하지 않는다.
- **도형으로 옮기지 못하는 CSS**: 회전과 기울이기(`transform`), 원형 그라데이션, 여러 겹 배경, 안쪽 그림자, 모서리마다 다른 둥글기, `clip-path`. 모양이 중요하면 `-Mode hybrid`를 쓴다.
- **글꼴이 다르게 보임** (`CSS fonts not installed` 안내): HTML의 `font-family`를 PC에 설치된 글꼴로 바꾼다.
