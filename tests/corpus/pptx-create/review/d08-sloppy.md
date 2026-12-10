# 엉성한 입력

## 콜론 띄어쓰기 없음
```diagram
대기 -> 동작:start()
동작 -> 대기:stop()
동작 -> 오류:fail
```

## 같은 상태를 두 가지로
```diagram
시작 대기 -> 처리중
처리 중 -> 완료
시작대기 -> 취소
완료 -> 시작 대기
```

## 화살표 기호 오타
```diagram
A => B
B --> C
C -> D --> E
D ->> F
G <-- H
```

## 닫히지 않은 굵게
- 이 항목은 **굵게 시작하고 닫지 않는다
- 정상 항목 **굵게** 끝
- 기울임 *도 안 닫음

## 시퀀스 오타
```sequence
participant 클라이언트
participant 서버
클라이언트 -> 서버: 요청
서버 -> 클라이언트 응답
서버 --> 클라이언트: 응답
클라리언트 -> 서버: 재요청
```

## 노트 뒤 본문
- 앞 항목

Note: 발표자 메모
- 이 항목은 노트 뒤에 있다

## 4단계 들여쓰기
- 1단계
  - 2단계
    - 3단계
      - 4단계
        - 5단계

<!-- expect-warn: holds a colon -->
<!-- expect-warn: differ only in spaces or case -->
<!-- expect-warn: was not declared with -->
<!-- expect-warn: deeper than 3 levels -->
<!-- expect-warn: unpaired \*\* -->
<!-- expect-warn: unpaired \* -->
