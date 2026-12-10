# 내부망 적용

폐쇄망 PC에서 pptx-create를 쓰기 위한 절차다. 반입할 설치 패키지는 없다.

## 필요한 것

- Windows 10 또는 11, Windows PowerShell 5.1.
- Claude Code(사내 LLM에 연결된 것).
- 결과를 열 PowerPoint.

Python, Node, 인터넷은 필요 없다. Edge는 HTML 변환기를 쓸 때만 필요하다.

## 1. 반입

이 저장소 폴더를 통째로 반입한다. 예: `C:\tools\html-to-pptx`.

## 2. 사전 확인

PowerShell에서 언어 모드를 확인한다.

```powershell
$ExecutionContext.SessionState.LanguageMode
```

`FullLanguage`가 나와야 한다. `ConstrainedLanguage`가 나오면 도구가 돌지 않는다. 보안 담당자에게 확인해야 하고, 임의로 우회하지 않는다.

도구가 도는지 확인한다.

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File C:\tools\html-to-pptx\skills\pptx-create\scripts\New-Pptx.ps1 -Path C:\tools\html-to-pptx\skills\pptx-create\assets\samples\sample-deck.md -OutFile "$env:TEMP\sample-deck.pptx"
```

마지막 줄이 `RESULT: OK slides=8 ... warnings=0`이면 된다. 만든 파일을 PowerPoint에서 열어 [QA 문서](pptx-create-qa.md)의 인수 점검을 한다.

## 3. Claude Code에 등록

둘 중 하나를 쓴다.

**로컬 마켓플레이스로 등록한다.**

```text
/plugin marketplace add C:\tools\html-to-pptx
/plugin install html-to-pptx@html-to-pptx
/reload-plugins
```

**또는 스킬 폴더만 복사한다.** `skills\pptx-create` 폴더를 `%USERPROFILE%\.claude\skills\` 아래에 복사하면 모든 프로젝트에서 `/pptx-create`가 보인다.

## 4. 써 보기

```text
이번 주 회의 내용을 5장짜리 ppt로 만들어줘. (내용 붙여 넣기)
```

모델이 스킬을 쓰지 않고 "PPTX는 만들 수 없다"고 답하면 직접 부른다.

```text
/pptx-create 이번 주 회의 내용을 5장짜리 ppt로 만들어줘. (내용 붙여 넣기)
```

플러그인으로 설치했으면 `/html-to-pptx:pptx-create`다.

## 모델이 하는 일

1. 받은 내용을 덱 파일(`.md`)로 쓴다.
2. `New-Pptx.ps1`을 실행한다.
3. `WARN` 줄을 읽고 덱 파일을 고쳐 다시 실행한다.
4. 출력 파일 경로와 슬라이드 수를 알려 준다.

덱 파일은 `.pptx` 옆에 남는다. 사람이 직접 고쳐서 도구를 다시 실행해도 된다.

## 문제 해결

| 증상 | 원인과 처리 |
|---|---|
| 모델이 스킬을 쓰지 않는다 | `/pptx-create`로 직접 부른다. 계속 그러면 `/reload-plugins` 후 스킬 목록에 보이는지 확인한다 |
| 모델이 HTML을 쓰려 한다 | "덱 파일(md)로 만들어줘"라고 말한다 |
| 한글이 깨진다 | 덱 파일이 UTF-8이 아니다. 도구가 `not UTF-8` 경고를 낸다. UTF-8로 다시 저장한다 |
| `RESULT: FAIL code=5` | 같은 이름의 `.pptx`가 PowerPoint에 열려 있다. 닫고 다시 실행한다 |
| `RESULT: FAIL code=3` | `ERROR:` 문장에 원인이 있다. 파일 경로와 확장자를 확인한다 |
| 스크립트 실행이 막힌다 | 실행 정책이나 언어 모드 문제다. 보안 담당자에게 확인한다 |
| 장이 너무 많이 나뉜다 | 한 장에 내용이 많다. 모델에게 "장마다 요점 3개에서 5개로 줄여줘"라고 말한다 |
| 글꼴이 다르다 | 맑은 고딕이 기본이다. 다른 글꼴은 `-Font`로 지정한다 |
| PowerPoint가 "복구"를 묻는다 | 아직 PowerPoint에서 확인하지 못한 부분이다. 어느 덱 파일에서 그랬는지 알려 주면 고친다 |

## 처음 적용할 때 확인할 것

개발 PC에서 확인하지 못한 항목이다. 내부망에서 처음 쓸 때 한 번씩 본다.

1. 샘플 덱이 PowerPoint에서 복구 안내 없이 열리는가.
2. 사내 LLM이 "ppt 만들어줘" 요청에 이 스킬을 쓰는가.
3. 사내 LLM이 쓴 덱 파일에서 경고가 얼마나 나오는가.
4. 사내 LLM이 경고를 읽고 덱 파일을 고쳐 다시 실행하는가.
