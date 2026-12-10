# 변환이 잘 되는 HTML 작성 규칙

`Convert-HtmlToPptx.ps1`은 어떤 HTML이든 브라우저가 그린 대로 옮기지만, 아래 규칙을 지키면 결과가 안정적이다.

## 뼈대

```html
<!doctype html>
<html lang="ko">
<head>
<meta charset="utf-8">
<title>제목</title>
<style>
  * { box-sizing: border-box; }
  body { margin: 0; background: #d1d5db; font-family: "Malgun Gothic", sans-serif; color: #1f2937; }
  .slide { width: 1280px; height: 720px; margin: 24px auto; background: #fff;
           position: relative; overflow: hidden; padding: 56px 72px; }
  h1 { font-size: 54px; margin: 0 0 16px; }
  h2 { font-size: 36px; margin: 0 0 28px; }
  p, li { font-size: 22px; line-height: 1.6; }
</style>
</head>
<body>
  <section class="slide">
    <h1>표지 제목</h1>
    <p>부제</p>
  </section>
  <section class="slide">
    <h2>본문 제목</h2>
    <ul><li>항목</li></ul>
  </section>
</body>
</html>
```

## 반드시 지킬 것

1. **슬라이드 하나는 `<section class="slide">` 하나.** 슬라이드 안에 슬라이드를 넣지 않는다.
2. **크기는 `1280px x 720px` 고정.** `overflow: hidden`을 준다. 내용이 넘치면 잘리므로 글자 수를 줄이거나 슬라이드를 나눈다.
3. **한 파일로 완결.** CSS는 `<style>` 안에 쓴다. CDN 링크, 웹폰트, 외부 스크립트, 인터넷 이미지를 쓰지 않는다. 폐쇄망에서는 불러오지 못해 모양이 깨진다.
4. **이미지는 같은 폴더의 상대 경로 또는 data URI.**
5. **글꼴은 PC에 설치된 것.** 한글은 `"Malgun Gothic"`이 안전하다.
6. **고쳐 쓸 글자는 HTML 글자로.** `<h1>`, `<p>`, `<li>`, `<td>`, `<div>`, `<span>` 안의 글자가 텍스트 상자가 된다.

## PowerPoint 개체로 바뀌는 것 (옮기고 고칠 수 있다)

- **도형**: 배경색이나 테두리가 있는 상자. 단색과 선형 그라데이션 채우기, 테두리(실선, 점선), 둥근 모서리, 바깥 그림자가 유지된다.
- **표**: `<table>`. 칸 색, 선, `colspan`과 `rowspan`이 유지된다. 표는 반드시 `<table>`로 만든다. `<div>`로 흉내 낸 표는 도형 여러 개가 된다.
- **그룹**: 상자 안에 내용이 여러 개 있으면(카드) 상자와 내용이 한 그룹이 된다.
- **슬라이드 배경**: 슬라이드 요소의 단색 또는 선형 그라데이션 배경.

## 그림 개체로 들어가는 것 (옮길 수 있지만 내용은 못 고친다)

- `<img>`, `<svg>`(SVG 안의 글자 포함), `<canvas>`.
- `::before`, `::after`로 넣은 글자와 기호, 장식.
- 이미지 배경(`background-image: url(...)`), 원형 그라데이션, 여러 겹 배경.

차트가 필요하면 `<svg>`나 CSS 막대로 그린다. `<svg>`는 그림 한 장으로, CSS 막대는 도형으로 들어간다.

## 옮겨지지 않는 것

- 회전과 기울이기(`transform: rotate`, `skew`), `clip-path`, `filter`, 안쪽 그림자(`inset`), 모서리마다 다른 둥글기(첫 모서리 값만 쓴다).
- 입력 칸(`<input>`, `<textarea>`, `<select>`).

이런 모양이 꼭 필요하면 변환할 때 `-Mode hybrid`를 쓴다. 화면 전체가 배경 그림으로 들어가고 글자만 편집된다.

## 피할 것

- **애니메이션, 전환 효과.** 변환할 때 꺼지지만, 처음에 `opacity: 0`으로 숨겼다가 스크립트로 보여 주는 요소는 빠질 수 있다.
- **스크립트로 크기를 맞추는 구조**(창 크기에 맞춰 `transform: scale()`로 줄이는 덱). 위치가 어긋날 수 있다.
- **스크롤해야 나타나는 내용.** 슬라이드 한 장에 보이는 것만 들어간다.
- **한 줄에 꽉 차게 맞춘 긴 문장.** PowerPoint는 글자 폭을 조금 다르게 계산해 한 단어가 다음 줄로 넘어갈 수 있다. 여백을 둔다.

## 알아 둘 것

- 목록(`<ul>`, `<ol>`)의 기호와 번호는 PowerPoint 글머리 기호로 바뀐다. `list-style: none`이면 기호 없이 들어간다.
- 굵게, 기울임, 밑줄, 취소선, 글자색, 글자 크기, 자간, 위 첨자와 아래 첨자가 유지된다.
- 한 번에 한 장만 보여 주는 덱(나머지는 `display: none`)도 모든 장이 변환된다.
- 슬라이드 바깥에 있는 요소(이전/다음 버튼, 쪽 번호 표시)는 들어가지 않는다.
- 슬라이드가 1920x1080처럼 다른 크기여도 16:9 표준 폭(13.333인치)에 맞춰 축소된다.
