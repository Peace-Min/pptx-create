# 실제 상태도 문법

## 설명과 별칭
```mermaid
stateDiagram-v2
    state "주문 생성됨" as Created
    state "결제 대기 중" as Pending
    state "처리 완료" as Done
    Created : 사용자가 장바구니에서 주문
    Pending : 결제사 응답 대기
    [*] --> Created
    Created --> Pending : 결제 시작
    Pending --> Done : 승인
    Pending --> Created : 실패
    Done --> [*]
```

## 선택과 병렬
```mermaid
stateDiagram-v2
    state 판정 <<choice>>
    [*] --> 측정
    측정 --> 판정
    판정 --> 합격 : 값 < 기준
    판정 --> 불합격 : 값 >= 기준
    state 분기 <<fork>>
    합격 --> 분기
    분기 --> 기록
    분기 --> 통보
    state 합류 <<join>>
    기록 --> 합류
    통보 --> 합류
    합류 --> [*]
    불합격 --> 측정 : 재측정
```

## 메모와 복합 상태
```mermaid
stateDiagram-v2
    [*] --> 꺼짐
    꺼짐 --> 켜짐 : 전원
    state 켜짐 {
        [*] --> 대기
        대기 --> 동작 : 시작
        동작 --> 대기 : 정지
    }
    켜짐 --> 꺼짐 : 전원
    note right of 꺼짐 : 대기 전력 0.5W
```

<!-- expect-warn: a state inside a state is drawn flat: the inner -->
<!-- expect-warn: notes inside a diagram are not drawn\. Put the no -->
<!-- expect-warn: covers a box, another arrow or another arrow tex -->
