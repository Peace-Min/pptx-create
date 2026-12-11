# 실제 시퀀스 문법

## 결제 시퀀스
```mermaid
sequenceDiagram
    autonumber
    actor U as 사용자
    participant W as 웹
    participant P as 결제사
    participant D as DB
    U->>+W: 결제 버튼
    W->>+P: 승인 요청
    alt 승인
        P-->>W: 승인 번호
        W->>D: 주문 저장
    else 거절
        P-->>W: 거절 코드
        W-)U: 실패 안내
    end
    deactivate P
    par 알림
        W-)U: 문자
    and 기록
        W->>D: 이력 저장
    end
    critical 정산
        W->>P: 정산 요청
    option 지연
        W->>W: 재시도 예약
    end
    rect rgb(240,240,255)
    W-->>-U: 완료 화면
    end
    Note over U,W: 30초 안에 응답
```

<!-- expect-warn: loop / alt / opt boxes are not drawn in a sequen -->
