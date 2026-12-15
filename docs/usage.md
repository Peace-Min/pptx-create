# 사용 가이드

이 저장소에는 PPTX를 만드는 도구가 두 개 있다.

| 도구 | 입력 | 필요한 것 | 쓸 때 |
|---|---|---|---|
| `New-Pptx.ps1` | 덱 파일(`.md`, `.json`) | PowerShell 5.1 | 기본. 메모, 문서, `.md`에서 새로 만들 때 |
| `Convert-HtmlToPptx.ps1` | 슬라이드형 HTML | PowerShell 5.1, Edge 또는 Chrome | 슬라이드형 HTML을 이미 가지고 있을 때 |

두 도구 모두 인터넷, Python, Node, Office가 필요 없다. 결과 파일을 여는 PC에만 PowerPoint가 있으면 된다.

## Claude Code에서 쓰기

플러그인으로 설치했으면 "이 내용으로 ppt 만들어줘"처럼 요청한다. 직접 부를 때는 다음과 같다.

```text
/pptx-create:pptx-create C:\work\보고.md
```

저장소 폴더에서 Claude Code를 시작해 쓰는 경우에는 `/pptx-create`다.

모델은 받은 내용을 덱 파일로 쓰고 `New-Pptx.ps1`을 실행한 뒤, 덱에서 해결 가능한 경고만 모아 최대 2회 수정한다. 양식 문제로 원문을 줄이지 않는다.

## New-Pptx.ps1

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File skills\pptx-create\scripts\New-Pptx.ps1 -Path C:\work\보고.md
```

| 파라미터 | 기본값 | 설명 |
|---|---|---|
| `-Path` | (필수) | 덱 파일. `.md`, `.markdown`, `.txt`, `.json` |
| `-OutFile` | 덱 파일 옆 같은 이름 | 만들 `.pptx` 경로 |
| `-Accent` | `2563EB` | 강조색(RRGGBB). 덱 파일의 `accent`보다 우선한다 |
| `-Font` | `Malgun Gothic` | 글꼴. 덱 파일의 `font`보다 우선한다 |
| `-Check` | 끔 | 파일을 만들지 않고 장별 배치와 경고만 출력한다 |
| `-Template` | 없음 | [최초 1회 등록](../skills/pptx-create/references/template.md)한 회사 양식. 양식 `.pptx`나 `.potx` 하나가 든 `.zip`(디스크에 풀지 않고 읽는다), `.pptx`, `.potx`, 또는 양식 폴더에서 찾을 이름 |
| `-InspectTemplate` | 끔 | `-Template`과 함께 사용한다. 등록하지 않고 번호, 해시, 추천값과 기존 등록값을 조회한다 |
| `-RegisterTemplate` | 없음 | 승인한 번호 조합을 저장한다. 조회한 `-TemplateHash`를 같이 전달해 원본 변경을 검사한다 |
| `-ListTemplates` | 끔 | 양식 폴더(`PPTX_TEMPLATES`, 없으면 `%USERPROFILE%\pptx-templates`)의 양식 목록만 출력한다 |

### 출력 읽기

```text
slide 2  : [Title and Content] "실적 요약" text(5)
slide 3  : [Title Only] "부문별 실적" table(4x4)
WARN line 42 slide 5: the content of this slide does not fit on one slide; it was split into 2 slides. ...
output  : C:\work\보고.pptx (38 KB)
RESULT: OK slides=8 placeholders=13 tables=1 pictures=1 shapes=11 connectors=5 notes=1 warnings=0
```

- `slide N` 줄은 장마다 고른 레이아웃, 제목, 들어간 내용이다. `scale=0.8`은 글자를 그만큼 줄였다는 뜻이다.
- `WARN` 줄에는 덱 파일의 줄 번호, 슬라이드 번호, 고치는 방법이 들어 있다.
- 마지막 줄은 항상 `RESULT: OK ...` 또는 `RESULT: FAIL code=N`이다.

종료 코드는 `0` 성공, `3` 입력 문제(파일 없음, 빈 내용, 지원하지 않는 형식, 출력 경로 오류), `5` 파일 쓰기 실패, `6` 양식 선택·등록·읽기 오류 또는 원본과 출력 경로 충돌(파일을 만들지 않는다), `1` 예상하지 못한 오류다. **내용 때문에 실패하지는 않는다.** 넘치거나 모르는 문법은 경고를 내고 계속한다.

덱 파일 문법은 [덱 파일 형식](wiki/pptx-create-deck-format.md)에 있다.

### JSON 입력

사람이나 다른 프로그램이 도구를 직접 부를 때 쓴다. 스킬 문서에서는 모델에게 알리지 않는다. Markdown과 같은 덱 모델로 바뀌므로 결과와 경고가 같다.

```json
{
  "meta": { "accent": "#7C3AED" },
  "slides": [
    { "type": "title", "title": "분기 보고", "subtitle": ["개발팀", "2026년 12월"] },
    { "title": "목록과 표", "notes": "발표자 노트",
      "blocks": [
        { "type": "bullets", "items": ["첫째", { "text": "둘째", "items": ["하위 항목"] }] },
        { "type": "table", "header": ["항목", "값"], "rows": [["가", 10]], "align": ["left", "right"] }
      ] },
    { "title": "도식",
      "blocks": [
        { "type": "diagram", "direction": "LR",
          "nodes": [{ "id": "a", "label": "입력" }, { "id": "b", "label": "출력" }],
          "edges": [{ "from": "a", "to": "b", "label": "pptx", "style": "dashed" }] }
      ] },
    { "type": "section", "title": "끝" }
  ]
}
```

- 슬라이드의 `type`은 `title`, `section`, 또는 생략(보통 슬라이드)이다.
- 블록의 `type`은 `bullets`, `table`, `cards`, `image`, `diagram`, `code`, `quote`, `text`다.
- 전체 예시는 `tests/fixtures/pptx-create/deck.json`에 있다.

## Convert-HtmlToPptx.ps1

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File skills\pptx-create\scripts\Convert-HtmlToPptx.ps1 -Path C:\work\시안.html
```

| 파라미터 | 기본값 | 설명 |
|---|---|---|
| `-Path` | (필수) | HTML 파일 |
| `-OutFile` | HTML 옆 같은 이름 | 만들 `.pptx` 경로 |
| `-Mode` | `native` | `native`는 도형, 표, 그룹, 텍스트 상자. `hybrid`는 배경 그림과 편집 가능한 글자. `image`는 그림만 |
| `-SlideSelector` | 자동 탐지 | 슬라이드 요소의 CSS 선택자 |
| `-Width`, `-Height` | `1280`, `720` | 렌더링 화면 크기(CSS 픽셀) |
| `-Scale` | `2` | 그림 개체의 선명도 배율(1에서 4) |
| `-BrowserPath` | 자동 탐지 | `msedge.exe` 또는 `chrome.exe` 경로 |
| `-DefaultFont` | `Malgun Gothic` | CSS 글꼴이 없을 때 쓸 글꼴 |
| `-TimeBudgetMs` | `2000` | 페이지 스크립트 대기 시간 |
| `-LayoutJson` | 없음 | 추출한 배치 정보를 JSON으로 저장(문제 분석용) |
| `-KeepTemp` | 끔 | 임시 작업 폴더를 남기고 경로를 출력 |

종료 코드는 `0` 성공, `2` 브라우저 없음, `3` 입력 문제, `4` 브라우저 실행 실패, `5` 파일 쓰기 실패, `1` 예상하지 못한 오류다.

Edge를 화면 없이 실행해 HTML을 그린 뒤, 상자는 도형, `<table>`은 표, 글자는 텍스트 상자로 옮긴다. `<img>`, `<svg>`, 가상 요소 장식은 개별 그림 개체가 된다.

### HTML 경로의 한계

- **슬라이드형 HTML만 받는다.** 문서형과 반응형 페이지는 내용이 빠진다. 덱 파일로 다시 써서 `New-Pptx.ps1`로 만든다.
- **제목 틀, 본문 틀, 발표자 노트, 하이퍼링크가 없다.** 목록은 항목마다 텍스트 상자가 따로 생긴다.
- **옮겨지지 않는 CSS가 있다.** 회전, 원형 그라데이션, 안쪽 그림자, `clip-path`, 모서리마다 다른 둥글기다.
- **표 칸 안의 태그와 그림은 표 위에 따로 놓인다.**
- 사내 정책이 헤드리스 실행을 막으면 종료 코드 `4`로 멈춘다.

HTML 작성 규칙은 [html-authoring-rules.md](../skills/pptx-create/references/html-authoring-rules.md)에 있다.

## 검증 상태

검증한 것과 하지 못한 것은 [QA 문서](wiki/pptx-create-qa.md)에 있다.
