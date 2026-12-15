# pptx-create

메모, 브레인스토밍 내용, 문서, Markdown 파일을 **편집 가능한 PowerPoint(`.pptx`)**로 만드는 Claude Code 스킬이다. 폐쇄망 PC에서 **설치 없이** 쓰도록 만들었다.

- **모델은 내용만 쓴다.** 제목, 목록, 표 같은 내용을 Markdown 덱 파일로 쓰면 도구(`New-Pptx.ps1`)가 배치와 글자 크기를 정하고, 넘치면 장을 나눈다.
- **결과물은 PowerPoint 고유 구조다.** 제목 틀, 글머리 수준이 든 본문 틀 하나, 진짜 표, 카드 도형, 그림, 상자에 붙은 연결선, 발표자 노트가 들어간다. 그림으로 굽지 않는다.
- **브라우저가 필요 없다.** Windows PowerShell 5.1과 .NET Framework만 쓴다. Python, Node, Office, 인터넷도 필요 없다.
- 슬라이드형 HTML을 이미 갖고 있으면 함께 든 HTML 변환기(`Convert-HtmlToPptx.ps1`)를 쓴다. 이 경로만 Edge 또는 Chrome이 필요하다.

저장소, 마켓플레이스, 플러그인, 스킬 이름이 모두 `pptx-create`다. 2.0.0까지는 저장소와 플러그인 이름이 `html-to-pptx`였다. 그 이름으로 설치했으면 지우고 새 이름으로 다시 설치한다.

[배포 기준과 검증 명령](RELEASE_CRITERIA.md)

## 설치

### 1. 마켓플레이스로 설치 (GitHub에 접근할 수 있는 PC)

```text
/plugin marketplace add Peace-Min/pptx-create
/plugin install pptx-create@pptx-create
/reload-plugins
```

설치 뒤에는 "이 내용으로 ppt 만들어줘"처럼 요청하면 모델이 스킬을 스스로 쓴다. 직접 부를 때는 다음과 같다.

```text
/pptx-create:pptx-create 이번 분기 실적을 5장으로 정리해줘
```

갱신:

```text
/plugin marketplace update pptx-create
/plugin update pptx-create@pptx-create
/reload-plugins
```

### 2. 폐쇄망 PC (GitHub에 접근할 수 없음)

이 저장소 폴더를 통째로 반입한 뒤 둘 중 하나를 쓴다.

- **로컬 마켓플레이스로 등록**: 반입한 폴더 경로를 그대로 준다.

  ```text
  /plugin marketplace add C:\tools\pptx-create
  /plugin install pptx-create@pptx-create
  /reload-plugins
  ```

- **플러그인 설치 없이 사용**: 반입한 폴더에서 Claude Code를 시작하면 `.claude/skills/`의 진입점으로 `/pptx-create`가 바로 보인다. 다른 프로젝트에서 쓰려면 `skills/pptx-create` 폴더를 그 프로젝트의 `.claude/skills/` 아래나 `~/.claude/skills/` 아래에 복사한다.

### 3. Claude Code 없이 도구만 사용

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File skills\pptx-create\scripts\New-Pptx.ps1 -Path C:\work\보고.md
```

## 덱 파일 예시

```markdown
# 2026년 4분기 실적 보고
경영지원팀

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
```

`#`은 표지, `##`은 슬라이드 한 장, 목록은 본문 틀, 표는 PowerPoint 표, `Note:`는 발표자 노트가 된다. 카드, 그림, 도식까지 든 전체 문법은 [덱 파일 문법](skills/pptx-create/references/deck-markdown.md)에 있다.

## 요구 사항

- Windows 10 또는 11, Windows PowerShell 5.1 이상(언어 모드가 `FullLanguage`여야 한다).
- 결과 파일을 여는 PC에만 PowerPoint가 있으면 된다.
- HTML 변환기를 쓸 때만 Edge 또는 Chrome.

## 첫 실행 점검

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File skills\pptx-create\scripts\New-Pptx.ps1 -Path skills\pptx-create\assets\samples\sample-deck.md -OutFile "$env:TEMP\sample-deck.pptx"
```

`RESULT: OK slides=8 ... warnings=0`이 나오고 PowerPoint에서 8장이 열리면 정상이다. PowerPoint에서 볼 것은 [QA 문서](docs/wiki/pptx-create-qa.md)의 "PowerPoint 인수 점검"에 있다.

## 알아 둘 한계

- **모양은 도구가 정한 배치 안에서만 나온다.** 자유로운 디자인이 필요하면 HTML 경로를 쓴다.
- **기본 모양은 한 가지다.** 흰 바탕에 강조색 하나다. 2.7.0부터 회사 양식을 쓰려면 [최초 1회 레이아웃을 확인하고 등록](skills/pptx-create/references/template.md)한다. 등록한 양식은 `-Template`으로 재사용한다([내부망 적용](docs/wiki/pptx-create-internal-network.md)의 "회사 양식 쓰기").
- **이미 있는 `.pptx`를 고치거나 이어 붙이지 못한다.** 새로 만들기만 한다.
- **PowerPoint 차트 개체, 애니메이션은 만들지 않는다.**
- **Microsoft PowerPoint에서 여는 시험은 개발 PC에서 하지 못했다.** LibreOffice와 python-pptx로만 확인했다.

## 문서

- [기획서](docs/pptx-create-plan.md): 목표, 범위, 구조, 결정과 이유. 회사 양식은 [템플릿 기획서](docs/pptx-create-template-plan.md).
- [위키](docs/wiki/pptx-create-home.md): 개요, [덱 파일 형식](docs/wiki/pptx-create-deck-format.md), [QA](docs/wiki/pptx-create-qa.md), [내부망 적용](docs/wiki/pptx-create-internal-network.md).
- [사용 가이드](docs/usage.md): 도구 두 개의 옵션과 종료 코드.

## 구성

```text
.claude-plugin/
  marketplace.json      # 마켓플레이스 정의 (플러그인 1개)
  plugin.json           # 플러그인 정의
skills/pptx-create/
  SKILL.md              # 스킬 계약
  scripts/              # New-Pptx.ps1, TemplateRegistration.ps1, Convert-HtmlToPptx.ps1, extract-layout.js
  references/           # 덱 파일 문법, 회사 양식, HTML 경로, HTML 작성 규칙
  assets/samples/       # 샘플 덱 (md, html)
.claude/skills/pptx-create/SKILL.md   # 클론한 폴더에서 바로 쓰는 진입점
tests/                  # 도구 두 개의 양성과 음성 경로 시험, 시험용 파일
docs/                   # 기획서, 사용 가이드, 위키
```

## 검증

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File tests\pptx-create-fixtures.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File tests\html-to-pptx-fixtures.ps1
claude plugin validate .
```

## 라이선스

MIT
