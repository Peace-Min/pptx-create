# html-to-pptx

슬라이드 형태의 HTML 시안을 PowerPoint(`.pptx`)로 바꾸는 Claude Code 스킬이다. 폐쇄망 PC에서 **설치 없이** 쓰도록 만들었다.

- PC에 이미 있는 Edge(또는 Chrome)를 화면 없이 실행해 HTML을 그린다.
- 슬라이드마다 **렌더링된 그림 배경 + 편집 가능한 텍스트 상자**로 옮긴다.
- Windows PowerShell 5.1과 .NET Framework만 쓴다. Python, Node, Office, 인터넷이 필요 없다.

## 설치

### 1. 마켓플레이스로 설치 (GitHub에 접근할 수 있는 PC)

```text
/plugin marketplace add Peace-Min/html-to-pptx
/plugin install html-to-pptx@html-to-pptx
/reload-plugins
```

설치 뒤에는 "이 html을 ppt로 뽑아줘"처럼 요청하면 모델이 스킬을 스스로 쓴다. 직접 부를 때는 다음과 같다.

```text
/html-to-pptx:html-to-pptx C:\work\시안.html
```

갱신:

```text
/plugin marketplace update html-to-pptx
/plugin update html-to-pptx@html-to-pptx
/reload-plugins
```

### 2. 폐쇄망 PC (GitHub에 접근할 수 없음)

이 저장소 폴더를 통째로 반입한 뒤 둘 중 하나를 쓴다.

- **로컬 마켓플레이스로 등록**: 반입한 폴더 경로를 그대로 준다.

  ```text
  /plugin marketplace add C:\tools\html-to-pptx
  /plugin install html-to-pptx@html-to-pptx
  /reload-plugins
  ```

- **플러그인 설치 없이 사용**: 반입한 폴더에서 Claude Code를 시작하면 `.claude/skills/`의 진입점으로 `/html-to-pptx`가 바로 보인다. 다른 프로젝트에서 쓰려면 `skills/html-to-pptx` 폴더를 그 프로젝트의 `.claude/skills/` 아래나 `~/.claude/skills/` 아래에 복사한다.

### 3. Claude Code 없이 스크립트만 사용

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File skills\html-to-pptx\scripts\Convert-HtmlToPptx.ps1 -Path C:\work\시안.html
```

## 요구 사항

- Windows 10 또는 11, Windows PowerShell 5.1 이상.
- Edge 또는 Chrome. Windows 10, 11에는 Edge가 기본으로 들어 있다.
- 결과 파일을 여는 PC에만 PowerPoint가 있으면 된다.

## 첫 실행 점검

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File skills\html-to-pptx\scripts\Convert-HtmlToPptx.ps1 -Path skills\html-to-pptx\assets\samples\sample-deck.html -OutFile "$env:TEMP\sample-deck.pptx"
```

`RESULT: OK mode=hybrid slides=4`가 나오고 PowerPoint에서 4장이 열리면 정상이다.

## 알아 둘 한계

- **글자만 편집된다.** 도형, 표 선, 그림, 아이콘은 배경 그림의 일부다.
- **문서형 HTML**(세로로 긴 보고서)은 그대로 넣으면 경고가 나온다. 1280x720 슬라이드로 다시 배치한 사본을 변환해야 한다.
- **Microsoft PowerPoint에서 여는 시험은 아직 하지 않았다.** 개발 PC에서는 LibreOffice로만 확인했다.

자세한 사용법, 옵션, 동작 원리, 검증 상태는 [docs/usage.md](docs/usage.md)에 있다. HTML 작성 규칙은 [html-authoring-rules.md](skills/html-to-pptx/references/html-authoring-rules.md)에 있다.

## 구성

```text
.claude-plugin/
  marketplace.json      # 마켓플레이스 정의 (플러그인 1개)
  plugin.json           # 플러그인 정의
skills/html-to-pptx/
  SKILL.md              # 스킬 계약
  scripts/              # Convert-HtmlToPptx.ps1, extract-layout.js
  references/           # HTML 작성 규칙
  assets/samples/       # 자가 시험용 샘플 덱
.claude/skills/html-to-pptx/SKILL.md   # 클론한 폴더에서 바로 쓰는 진입점
tests/                  # 양성과 음성 경로 시험, 시험용 HTML
docs/usage.md           # 사용 가이드
```

## 검증

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File tests\html-to-pptx-fixtures.ps1
claude plugin validate .
```

## 라이선스

MIT
