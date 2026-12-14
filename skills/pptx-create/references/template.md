# 회사 양식(템플릿)으로 만들기

사용자가 양식이나 템플릿을 쓰라고 할 때 읽는다. 덱 파일 쓰는 법은 바뀌지 않는다. 바뀌는 것은 실행 줄의 `-Template` 하나다.

## 양식을 보관하는 방식

- **양식은 zip으로 압축해 보관한다.** 원본 `.pptx`를 그대로 두면 사내 보안 프로그램이 파일을 잠글 수 있기 때문이다. zip 안에는 양식 `.pptx`나 `.potx`를 **하나만** 넣는다.
- 도구는 zip 안의 양식을 **메모리에서 읽고 디스크에 풀지 않는다.**
- `.pptx`, `.potx` 파일을 그대로 줘도 된다.
- **양식 폴더**에 모아 두면 이름만으로 찾는다. 양식 폴더는 환경 변수 `PPTX_TEMPLATES`, 없으면 `%USERPROFILE%\pptx-templates`다.

## 실행

```
powershell -NoProfile -ExecutionPolicy Bypass -File "<스킬경로>\scripts\New-Pptx.ps1" -Path "<덱 파일.md>" -Template "<양식 경로 또는 이름>"
```

| 사용자가 말한 것 | `-Template`에 넘길 값 |
|---|---|
| `C:\templates\회사양식.zip으로 만들어줘` | `C:\templates\회사양식.zip` |
| `회사양식으로 만들어줘` | `회사양식` |
| `보고서 양식으로` | `보고서 양식` |
| `양식으로 만들어줘`(무엇인지 말하지 않음) | 넘기지 않는다. `-ListTemplates`로 목록을 보여 주고 묻는다 |

이름 찾기는 확장자(`.zip`, `.pptx`, `.potx`), 대소문자, 띄어쓰기, `_`, `-`, `.`을 무시한다. `양식_v2.1`의 `.1`처럼 판 번호는 이름의 일부로 본다. 이름이 완전히 같은 양식이 있으면 그것을 쓴다. 없으면 이름의 일부로 찾는다. **하나만 맞을 때만** 쓴다.

양식 목록 보기:

```
powershell -NoProfile -ExecutionPolicy Bypass -File "<스킬경로>\scripts\New-Pptx.ps1" -ListTemplates
```

목록의 `cover=`, `content=`, `section=`, `titleOnly=`는 도구가 표지, 내용 장, 구역 장, 제목만 있는 장에 쓸 양식 레이아웃 이름이다. `footers=`는 결과 장마다 넣을 바닥글(날짜, 바닥글 글, 쪽 번호)이다. 이 도구가 만든 덱을 양식 폴더에 저장해도 목록에는 나오지 않는다.

## 결과

- 성공하면 `template: <이름> (<경로>)` 줄이 나온다. 사용자에게 어느 양식을 썼는지 알린다.
- 장별 줄의 `[Title and Content = 제목 및 내용]`은 도구의 장 종류와 그 장에 쓴 양식 레이아웃 이름이다.

## code 6: 양식을 찾지 못했거나 읽지 못했다

도구는 **파일을 만들지 않고** 끝난다. 양식 없는 기본 모양으로 몰래 만들지 않게 하려는 것이다.

| `ERROR:` 문장 | 뜻 | 할 일 |
|---|---|---|
| `matches more than one template` | 이름에 맞는 양식이 여럿이다 | 후보를 보여 주고 사용자에게 고르게 한다 |
| `not found` | 맞는 양식이 없다 | 양식 폴더의 목록을 보여 주고 묻는다 |
| `holds no .zip, .pptx or .potx file` | 양식 폴더가 없거나 비었다 | 양식 zip을 양식 폴더에 두거나 전체 경로를 달라고 한다 |
| `more than one presentation`, `holds no .pptx or .potx` | zip 안에 양식이 둘 이상이거나 없다 | zip 하나에 양식 하나만 넣어 달라고 한다 |
| `No template name was given` | `-Template` 값이 비었다 | 사용자에게 어느 양식인지 묻는다 |
| `Template file not found` | 준 경로에 파일이 없다 | 경로를 확인해 달라고 한다 |
| `A template must be a .zip, .pptx or .potx file` | 양식이 아닌 파일이다 | 양식 zip이나 `.pptx`를 달라고 한다 |
| `The template zip could not be opened` | zip이 깨졌다 | 다시 압축해 달라고 한다 |
| `could not be read as a presentation` | 양식 파일이 열리지 않는다. 깨졌거나 보안 프로그램이 잠근 파일일 수 있다 | 잠기기 전의 원본을 zip으로 압축하거나, PowerPoint에서 다시 저장해 달라고 한다 |
| `is saved as Strict Open XML` | 양식이 "Strict Open XML" 형식으로 저장됐다 | PowerPoint에서 일반 `.pptx`로 다시 저장해 달라고 한다 |
| `is not a PowerPoint presentation`, `has no slide master` | PowerPoint 파일이 아니거나 마스터가 없다 | 다른 양식을 고르게 한다 |
| `no layout with both a title and a content placeholder` | 양식에 제목과 본문 틀이 함께 있는 레이아웃이 없다 | 다른 양식을 고르게 한다 |

**code 6이 나오면 `-Template` 없이 다시 실행하지 않는다.** 사용자가 "양식 없이 만들어"라고 하면 그때 뺀다.

## 도구가 양식에서 가져오는 것

- 슬라이드 마스터와 레이아웃(배경, 로고, 바닥글, 제목 위치), 테마(색, 글꼴), 슬라이드 크기(4:3도 된다).
- 양식 안의 예시 슬라이드는 가져오지 않는다.
- 내용은 양식의 본문 틀 영역 안에 놓는다. 넘치면 지금처럼 글자를 줄이거나 장을 나눈다.
- 회사 디자인이 여러 마스터 중 하나에 있으면 양식의 예시 슬라이드가 쓰는 마스터를 고른다.
- 장 종류마다 양식 레이아웃을 고른다. 레이아웃 종류가 적혀 있으면(제목 슬라이드, 제목 및 내용 등) 그것으로, PowerPoint의 "레이아웃 삽입"으로 만들어 종류가 없으면(`cust`) 틀의 모양으로 고른다.
  - 내용 장: 제목과 가장 큰 본문 틀이 있는 레이아웃. 출처 칸 같은 작은 틀이 더 있어도 된다. 세로 글 레이아웃은 쓰지 않는다.
  - 표지: 제목 슬라이드, 없으면 제목과 작은 부제 틀만 있는 레이아웃.
  - 구역 장: 구역 머리글, 없으면 제목이 슬라이드 가운데쯤 있고 큰 본문이 없는 레이아웃.
  - 제목만 있는 장(표, 카드, 도식, 그림만 있는 장도 여기 들어간다): 제목만 레이아웃, 없으면 내용 장 레이아웃.
- 양식이 바닥글(보안 등급 같은 바닥글 글, 날짜, 쪽 번호)을 켜 두었으면 결과의 모든 장에 넣는다.
- 양식 본문의 줄 간격(예: 150%)을 재서 넘침을 판단한다.

## 경고

| 경고 | 뜻 | 처리 |
|---|---|---|
| `the template font '...' is not installed` | 양식 글꼴이 이 PC에 없어 맑은 고딕으로 쟀다. 그 글꼴이 있는 PC에서는 줄바꿈이 다를 수 있다 | 사용자에게 알린다 |
| `font '...' is ignored with a template`, `accent is ignored with a template` | 양식을 쓰면 글꼴과 강조색은 양식 것을 쓴다 | 덱 파일의 `font:`, `accent:`를 지우거나 그대로 둔다 |
| `the template's content area is only` | 양식의 본문 영역이 좁아(슬라이드의 30% 미만 등) 장이 자주 나뉜다. 경고에 고른 레이아웃 이름이 나온다 | 사용자에게 알린다. 레이아웃이 잘못 골린 것 같으면 `-ListTemplates` 결과와 함께 알린다 |
| `the template has a dark background` | 진한 바탕 양식인데 덱에 도식, 시퀀스, 코드 상자가 있다. 이것들은 어두운 색으로 그려져 잘 안 보일 수 있다 | 사용자에게 알리거나 밝은 양식을 쓰자고 한다 |

## 한계

- 이미 있는 장표를 고치는 기능은 아니다. 양식의 예시 슬라이드에 내용을 채워 넣지 않는다.
- 진한 바탕의 양식에서는 도구가 그리는 도식, 시퀀스, 코드 상자의 어두운 글자가 잘 안 보일 수 있다. 이때 경고가 나온다.
- LibreOffice로 만든 양식은 본문 틀이 작게 잡혀 있는 경우가 많다. 이때 경고가 나온다.
- 양식으로 만든 결과는 사내 PowerPoint에서 한 번 열어 확인한다.
