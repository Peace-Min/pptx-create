# html-to-pptx 사용 가이드

슬라이드 형태의 HTML 시안을 PowerPoint(`.pptx`)로 바꾸는 스킬이다. 폐쇄망 PC에서 **설치 없이** 쓰도록 만들었다.

## 왜 이 방식인가

폐쇄망 LLM은 HTML 시안은 잘 만들지만 PPTX는 "python-pptx가 없어서 못 만든다"고 답한다. 그래서 다음 두 가지를 정했다.

- **입력은 HTML.** 모델이 잘하는 것(HTML 작성)만 시키고, PPTX 조립은 스크립트가 결정적으로 한다. 모델이 PPTX 내부 XML을 직접 쓰면 참조 하나만 어긋나도 파일이 깨진다.
- **Windows에 이미 있는 것만 사용.** PowerShell 5.1, .NET Framework, Edge. 반입할 설치 패키지가 없다.

검토한 다른 방식과 버린 이유는 다음과 같다.

| 방식 | 반입할 것 | 버린 이유 |
|---|---|---|
| python-pptx | Python + 휠 4종(lxml, Pillow, XlsxWriter, typing-extensions) | 폐쇄망 PC에 Python이 없을 때가 많고, lxml과 Pillow는 Python 버전과 비트 수가 맞아야 한다 |
| pptxgenjs | Node.js + npm 패키지 | Node.js 반입 필요 |
| Open XML SDK | DLL 2개 | HTML의 모양을 옮기려면 어차피 브라우저 렌더링이 필요하다 |

## 동작 원리

1. Edge를 화면 없이 실행해 HTML을 그린다.
2. 슬라이드마다 요소를 훑어 PowerPoint 개체로 옮길 목록을 만든다.
   - 배경색이나 테두리가 있는 상자는 도형(채우기, 선, 둥근 모서리, 그림자).
   - `<table>`은 표(칸 색, 선, 병합, 안쪽 여백).
   - 글자는 텍스트 상자(위치, 크기, 색, 글꼴, 굵기, 줄 간격). 상자 안에 글자만 있으면 글자가 든 도형 하나.
   - 상자와 그 안의 내용이 여럿이면 그룹.
3. 도형으로 옮길 수 없는 것(`<img>`, `<svg>`, 이미지 배경, 가상 요소 장식)이 있는 슬라이드만, 나머지를 전부 투명하게 만든 뒤 투명 배경으로 한 번 찍는다. 찍은 그림에서 각 개체의 자리만 잘라 그림 개체로 넣는다.
4. 개체들을 `.pptx`로 묶는다. 슬라이드 요소의 단색, 선형 그라데이션 배경은 슬라이드 배경 서식이 된다.
5. 만든 파일을 다시 열어 모든 XML이 올바른지, 슬라이드 수가 맞는지 점검한다.

`-Mode hybrid`는 예전 방식이다. 글자만 투명하게 만들어 슬라이드 전체를 배경 그림으로 찍고, 그 위에 텍스트 상자를 올린다. 모양은 가장 정확하지만 글자만 편집된다.

## 요구 사항

- Windows 10 또는 11, Windows PowerShell 5.1 이상.
- Edge 또는 Chrome(Windows 10, 11에는 Edge가 기본으로 들어 있다).
- 인터넷, Python, Node, Office가 필요 없다. 결과 파일을 여는 PC에만 PowerPoint가 있으면 된다.

## 폐쇄망 반입

- 이 저장소 폴더를 통째로 반입한다. 설치 과정이 없다.
- 반입한 폴더를 로컬 마켓플레이스로 등록하거나(`/plugin marketplace add <폴더 경로>`), 그 폴더에서 Claude Code를 시작하면 `/html-to-pptx`가 바로 보인다. 자세한 절차는 [README](../README.md)의 "설치"에 있다.

## 사용

Claude Code에서:

```text
/html-to-pptx:html-to-pptx C:\work\시안.html
```

플러그인으로 설치하면 위처럼 `html-to-pptx:` 이름공간이 붙는다. 저장소 폴더에서 Claude Code를 시작해 쓰는 경우에는 `/html-to-pptx`다.

HTML 없이 "분기 실적 보고 장표 만들어줘"처럼 요청하면 모델이 [작성 규칙](../skills/html-to-pptx/references/html-authoring-rules.md)대로 HTML 시안을 먼저 만들고 변환한다.

스크립트를 직접 실행할 수도 있다.

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File skills\html-to-pptx\scripts\Convert-HtmlToPptx.ps1 -Path C:\work\시안.html
```

| 파라미터 | 기본값 | 설명 |
|---|---|---|
| `-Path` | (필수) | HTML 파일 |
| `-OutFile` | HTML 옆 같은 이름 | 만들 `.pptx` 경로 |
| `-Mode` | `native` | `native`는 도형, 표, 그룹, 텍스트 상자. `hybrid`는 배경 그림 + 편집 가능한 글자. `image`는 그림만 |
| `-SlideSelector` | 자동 탐지 | 슬라이드 요소의 CSS 선택자 |
| `-Width`, `-Height` | `1280`, `720` | 렌더링 화면 크기(CSS 픽셀) |
| `-Scale` | `2` | 그림 개체의 선명도 배율(1~4) |
| `-BrowserPath` | 자동 탐지 | `msedge.exe` 또는 `chrome.exe` 경로 |
| `-DefaultFont` | `Malgun Gothic` | CSS 글꼴이 없을 때 쓸 글꼴 |
| `-TimeBudgetMs` | `2000` | 페이지 스크립트 대기 시간 |
| `-LayoutJson` | 없음 | 추출한 배치 정보를 JSON으로 저장(문제 분석용) |
| `-KeepTemp` | 꺼짐 | 임시 작업 폴더를 남기고 경로를 출력 |

종료 코드는 `0` 성공, `2` 브라우저 없음, `3` 입력 문제(파일 없음, 슬라이드 표시 없음), `4` 브라우저 실행 실패, `5` 파일 쓰기 실패, `1` 예상하지 못한 오류다. 마지막 줄은 항상 `RESULT: OK ...` 또는 `RESULT: FAIL code=N`이다.

## 한계

- **슬라이드형 HTML이 입력이다.** 세로로 긴 문서형 HTML을 그대로 넣으면 변환은 되지만 `looks like a document page`, `outside the slide elements` 경고가 나오고 내용이 빠진다. 1280x720 슬라이드로 다시 배치한 사본을 변환한다.
- **그림 개체로 들어가는 것이 있다.** `<img>`, `<svg>`, `<canvas>`, 이미지 배경, `::before`와 `::after` 장식이다. 옮기고 지울 수 있지만 안의 글자는 못 고친다.
- **옮겨지지 않는 CSS가 있다.** 회전과 기울이기, 원형 그라데이션과 여러 겹 배경(그림 개체가 된다), 안쪽 그림자, `clip-path`, `filter`, 모서리마다 다른 둥글기(첫 모서리 값만 쓴다). 겹치는 순서는 HTML에 적힌 순서를 따르므로 `z-index`로 순서를 바꾼 요소는 겹침이 달라질 수 있다.
- **표 칸 안의 태그와 그림은 표 위에 따로 놓인다.** PowerPoint 표 칸에는 도형을 넣을 수 없다. 표를 옮기면 이 개체들은 같이 움직이지 않는다.
- **표의 행 높이가 조금 달라질 수 있다.** PowerPoint는 글자가 칸에 안 들어가면 행을 스스로 키운다.
- **한쪽에만 테두리가 있는 상자**는 채우기 도형과 선 도형 여러 개의 그룹이 된다.
- **줄바꿈 위치가 조금 다를 수 있다.** PowerPoint와 브라우저의 글자 폭 계산이 다르다. 모양이 꼭 같아야 하면 `-Mode image`를 쓴다.
- **여러 줄 문단의 세로 위치가 몇 픽셀 어긋날 수 있다.** 줄 간격을 넣는 기준이 프로그램마다 다르다.
- 발표자 노트, 애니메이션, 하이퍼링크, PowerPoint 차트는 만들지 않는다.
- 그림 개체가 있는 슬라이드마다 브라우저를 한 번씩 더 실행한다. 그런 장은 2~3초가 더 걸린다.

## 검증 상태

2026-12-09, 개발 PC(Windows 11, Edge 158, PowerShell 5.1, .NET Framework 4.8)에서 확인했다.

- `tests/html-to-pptx-fixtures.ps1`: 양성 6종(샘플 덱의 native, hybrid, image 방식, 숨김 슬라이드 덱, 1920x1080 덱, 한글과 공백이 든 경로), 경고 1종(문서형 HTML), 음성 4종(슬라이드 표시 없음, 파일 없음, 확장자 오류, 브라우저 경로 오류)이 통과했다. native 시험은 결과 파일을 다시 열어 도형, 표, 그룹, 그림 개체가 실제로 들어 있고 슬라이드 전체를 덮는 배경 그림이 없는지 확인한다.
- native 방식으로 만든 `.pptx` 2종(샘플 덱, 실제 문서 1건을 슬라이드로 옮긴 것)을 LibreOffice 26.2로 열어 PDF로 바꾼 뒤 눈으로 대조했다. 카드, 태그, 표, 글자의 위치와 색이 HTML과 같았다.

**확인하지 못한 것:**

- **Microsoft PowerPoint에서 여는 시험.** 개발 PC에 PowerPoint가 없다. 처음 쓸 때 샘플 덱을 변환해 "복구" 안내 없이 열리는지, 3번 슬라이드의 카드와 표가 선택되고 움직이는지 확인한다. 표의 행 높이와 글자가 든 도형의 글자 위치는 PowerPoint에서 LibreOffice와 조금 다를 수 있다.
- **사내 PC의 Edge 버전과 정책.** 헤드리스 실행이 정책으로 막혀 있으면 종료 코드 `4`로 멈춘다.
- **폐쇄망의 로컬 모델과 Claude Code 조합에서의 스킬 발견과 실행.** 아직 시험하지 않았다.

내부망 첫 실행 점검:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File skills\html-to-pptx\scripts\Convert-HtmlToPptx.ps1 -Path skills\html-to-pptx\assets\samples\sample-deck.html -OutFile "$env:TEMP\sample-deck.pptx"
```

`RESULT: OK mode=native slides=4`가 나오고 PowerPoint에서 4장이 열리면 된다.
