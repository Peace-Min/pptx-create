# 회사 양식(템플릿)으로 만들기

사용자가 양식이나 템플릿을 쓰라고 할 때 읽는다. 덱 파일 쓰는 법은 바뀌지 않는다. 2.7.0부터 처음 쓰는 양식에는 한 번의 등록이 필요하다. 이전 버전 사용자도 동일하다.

## 양식을 보관하는 방식

- **양식은 zip으로 압축해 보관한다.** 원본 `.pptx`를 그대로 두면 사내 보안 프로그램이 파일을 잠글 수 있기 때문이다. zip 안에는 양식 `.pptx`나 `.potx`를 **하나만** 넣는다.
- 도구는 zip 안의 양식을 **메모리에서 읽고 디스크에 풀지 않는다.**
- `.pptx`, `.potx` 파일을 그대로 줘도 된다.
- **양식 폴더**에 모아 두면 이름만으로 찾는다. 양식 폴더는 환경 변수 `PPTX_TEMPLATES`, 없으면 `%USERPROFILE%\pptx-templates`다.

## 처음 등록할 때

1. 조회는 파일을 만들지 않는다. 아래 예시에서 도구와 양식 경로를 바꾼다.

```powershell
$tool = 'C:\tools\pptx-create\skills\pptx-create\scripts\New-Pptx.ps1'
$tpl = 'C:\templates\보고서양식.zip'
powershell -NoProfile -ExecutionPolicy Bypass -File $tool -Template $tpl -InspectTemplate
```

2. `LAYOUT`의 번호·이름·마스터·본문 크기를 `SUGGESTED`의 번호와 대조한다. 이름이 같으면 마스터와 레이아웃 경로로 구분한다. 추천은 예시 장수, 종류, 이름, 크기를 참고하며 동점이면 순서에 따라 달라질 수 있다. `UNUSABLE SUGGESTION`이면 해당 조합을 쓰지 않는다. `REGISTERED`가 있으면 등록한 값이 우선한다.
3. 표지(cover), 본문(content), 간지(section), 제목만(titleOnly), 두 단(two), 빈 장(blank)에 쓸 레이아웃과 대체 방식을 보여 주고 사용자에게 확인받는다. 본문은 가로 제목과 슬라이드 안에 있는 폭 200pt 이상, 높이 120pt 이상의 본문 틀이 필요하다. `content=0`은 허용하지 않는다. 다른 역할에서 0은 표지·제목만·두 단은 본문으로, 간지는 표지로, 빈 장은 제목만으로 대체한다는 뜻이다. 두 단을 본문으로 대체하면 그 안에 두 열을 그린다. 같은 번호를 두 역할에 지정하지 않는다.
4. 승인 후에만 아래의 해시와 숫자를 조회한 실제 값으로 바꿔 실행한다. 등록에 덱 경로는 붙이지 않는다. 모든 추천값을 확인한 경우에만 번호 조합 대신 `suggested`를 지정할 수 있다.

```powershell
$hash = '<조회한 SHA256 64자리>'
$map = 'cover=1,content=2,section=3,titleOnly=4,two=0,blank=0'
powershell -NoProfile -ExecutionPolicy Bypass -File $tool -Template $tpl -RegisterTemplate $map -TemplateHash $hash
```

5. 등록 성공 후 아래 생성 명령을 실행한다. 설정은 사용자별 `%LOCALAPPDATA%\pptx-create\layouts`(변경 시 `PPTX_LAYOUTS`)에 저장한다. 원본 프레젠테이션의 SHA-256을 쓰므로 같은 파일을 다시 압축해도 재사용한다. 내용이 바뀐 양식은 새로 등록한다. 등록을 바꾸려면 다시 조회하고 승인받아 같은 절차로 교체한다. JSON을 직접 편집하지 않는다. 체크섬은 실수로 변경된 파일을 찾는 용도다.

## 등록 후 생성

```
powershell -NoProfile -ExecutionPolicy Bypass -File "<스킬경로>\scripts\New-Pptx.ps1" -Path "<덱 파일.md>" -Template "<양식 경로 또는 이름>"
```

| 사용자가 말한 것 | `-Template`에 넘길 값 |
|---|---|
| `C:\templates\회사양식.zip으로 만들어줘` | `C:\templates\회사양식.zip` |
| `회사양식으로 만들어줘` | `회사양식` |
| `보고서 양식으로` | `보고서 양식` |
| `양식으로 만들어줘`(무엇인지 말하지 않음) | 넘기지 않는다. `-ListTemplates`로 목록을 보여 주고 묻는다 |

확장자까지 적은 파일 이름(`회사양식.zip`)은 그 파일을 쓴다. 그 밖에는 확장자(`.zip`, `.pptx`, `.potx`), 대소문자, 띄어쓰기, `_`, `-`, `.`을 무시하고 찾는다. `양식_v2.1`의 `.1`처럼 판 번호는 이름의 일부로 본다. 이름이 완전히 같은 양식이 있으면 그것을 쓴다. 없으면 이름의 일부로 찾는다. **하나만 맞을 때만** 쓴다. 같은 이름의 `.zip`과 `.pptx`가 함께 있으면 code 6이 나오고, 사용자가 고른 쪽을 확장자까지 넘기면 된다.

양식 목록 보기:

```
powershell -NoProfile -ExecutionPolicy Bypass -File "<스킬경로>\scripts\New-Pptx.ps1" -ListTemplates
```

목록의 `cover=`, `content=`, `section=`, `titleOnly=`는 추천값이다. 실제 등록값은 `-InspectTemplate`에서 확인한다. `footers=`는 결과 장마다 넣을 바닥글(날짜, 바닥글 글, 쪽 번호)이다. 이 도구가 만든 덱은 목록에 `(a deck made by this tool; used only when named in full)`로 표시되고, 이름의 일부로는 골리지 않는다. 그 덱을 고쳐 양식으로 쓰려면 전체 이름이나 경로를 넘긴다.

## 결과

- 성공하면 `template: <이름> (<경로>)` 줄이 나온다. 사용자에게 어느 양식을 썼는지 알린다.
- 장별 줄의 `[Title and Content = 제목 및 내용]`은 도구의 장 종류와 그 장에 쓴 양식 레이아웃 이름이다.

## 종료 코드 6 처리

도구는 **파일을 만들지 않고** 끝난다. 양식 없는 기본 모양으로 몰래 만들지 않게 하려는 것이다.

| `ERROR:` 문장 | 뜻 | 할 일 |
|---|---|---|
| `New or changed template`, `Invalid registration` | 미등록, 원본 변경 또는 설정 손상 | 조회 후 사용자 승인을 받아 등록한다 |
| `The output would overwrite the template` | 원본과 출력 경로가 같다 | 다른 `-OutFile`을 지정한다 |
| `matches more than one template` | 이름에 맞는 양식이 여럿이다 | 후보를 보여 주고 사용자에게 고르게 한 뒤, 고른 파일 이름을 확장자까지 넘긴다 |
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
- 승인된 본문 마스터에서 글꼴과 줄 간격을 읽는다. 표지와 간지에는 다른 마스터를 지정할 수 있다. 표·도식·그림 전용 장은 제목만 레이아웃을 사용한다.
- 양식이 바닥글(보안 등급 같은 바닥글 글, 날짜, 쪽 번호)을 켜 두었으면 결과의 모든 장에 넣는다. 마스터나 레이아웃 어느 쪽에서 켜도 된다. 레이아웃이 꺼 둔 장(표지 등)에는 넣지 않는다. 날짜는 오늘 날짜를 보여 주는 날짜 필드로 넣는다(예시 슬라이드에 옛 날짜가 글자로 적혀 있어도).
- 양식 본문의 줄 간격을 재서 넘침을 판단한다. 퍼센트(예: 150%)와 고정 간격(예: 정확히 42pt) 모두 잰다.
- 양식에 포함된 글꼴은 결과 덱에도 포함한다.

## 경고

| 경고 | 뜻 | 처리 |
|---|---|---|
| `the template font '...' is not installed` | 양식 글꼴이 이 PC에 없어 맑은 고딕으로 쟀다. 그 글꼴이 있는 PC에서는 줄바꿈이 다를 수 있다. 양식이 글꼴을 포함하면 `embeds the font`가 붙고, 결과 덱도 그 글꼴을 포함한다 | 사용자에게 알린다 |
| `font '...' is ignored with a template`, `accent is ignored with a template` | 양식을 쓰면 글꼴과 강조색은 양식 것을 쓴다 | 덱 파일의 `font:`, `accent:`를 지우거나 그대로 둔다 |
| `the template's content area is only` | 양식의 본문 영역이 좁아(슬라이드의 30% 미만 등) 장이 자주 나뉜다. 경고에 고른 레이아웃 이름이 나온다 | 사용자에게 알린다. 레이아웃이 잘못 골린 것 같으면 `-ListTemplates` 결과와 함께 알린다 |
| `the template has a dark background` | 진한 바탕 양식(진한 단색, 그라데이션, 사진 배경, 흰 글자 스타일)인데 덱에 도식, 시퀀스, 코드 상자가 있다. 이것들은 어두운 색으로 그려져 잘 안 보일 수 있다 | 사용자에게 알리거나 밝은 양식을 쓰자고 한다 |
| `the template's body placeholder ... covers only` | 양식 본문 틀이 제목 폭보다 많이 좁다(옆에 그림 틀이 있는 레이아웃 등). 표, 카드, 도식이 그 폭에만 놓인다 | 사용자에게 알린다 |

## 한계

- 이미 있는 장표를 고치는 기능은 아니다. 양식의 예시 슬라이드에 내용을 채워 넣지 않는다.
- 진한 바탕의 양식에서는 도구가 그리는 도식, 시퀀스, 코드 상자의 어두운 글자가 잘 안 보일 수 있다. 이때 경고가 나온다. 사진 배경은 평균 밝기로 판단하므로, 부분만 어두운 사진은 경고가 나오지 않을 수 있다.
- 여러 마스터에서 바닥글·글꼴이 다른 경우와 사진·그라데이션의 국소 대비는 실제 화면에서 확인한다.
- LibreOffice에서 다시 저장한 양식은 본문이 작거나 레이아웃 자체가 사라져 등록할 수 없을 수 있다. 이 경우 원래 PowerPoint 양식을 쓴다.
- 큰 슬라이드에서 본문·표·도식 글자가 상대적으로 작아질 수 있다. 사내 PowerPoint에서 열고 편집·저장을 확인한다.
