# html-to-pptx

슬라이드 형태의 HTML 시안을 PowerPoint(`.pptx`)로 바꾸는 Claude Code 스킬이다. 폐쇄망 PC에서 **설치 없이** 쓰도록 만들었다.

- PC에 이미 있는 Edge(또는 Chrome)를 화면 없이 실행해 HTML을 그린다.
- 결과물은 그림 한 장이 아니다. 카드와 상자는 **PowerPoint 도형**, 표는 **PowerPoint 표**, 글자는 **텍스트 상자**가 되고, 카드는 그룹으로 묶인다. PowerPoint에서 하나씩 선택해 옮기고 고칠 수 있다.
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

`RESULT: OK mode=native slides=4`가 나오고 PowerPoint에서 4장이 열리며, 3번 슬라이드의 카드와 표가 선택되고 움직이면 정상이다.

## 변환 방식 세 가지

| `-Mode` | 결과 | 쓸 때 |
|---|---|---|
| `native` (기본) | 도형, 표, 그룹, 텍스트 상자, 필요한 곳만 그림 개체 | 변환한 뒤 PowerPoint에서 계속 편집할 때 |
| `hybrid` | 슬라이드 전체 배경 그림 + 글자만 텍스트 상자 | 모양이 HTML과 꼭 같아야 하고 글자만 고치면 될 때 |
| `image` | 슬라이드 그림만 | 편집이 필요 없을 때 |

## 알아 둘 한계

- **`<svg>`, `<img>`, `::before`와 `::after` 장식은 그림 개체다.** 옮기고 지울 수 있지만 안의 글자는 못 고친다.
- **옮겨지지 않는 CSS가 있다.** 회전, 원형 그라데이션, 안쪽 그림자, `clip-path`, 모서리마다 다른 둥글기다. 이때는 `-Mode hybrid`를 쓴다.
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
