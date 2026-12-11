# 주문 처리 시퀀스

## 주문 생성부터 배송 요청까지
```mermaid
sequenceDiagram
    autonumber
    actor U as 사용자
    participant W as 웹 화면
    participant G as API 게이트웨이
    participant O as 주문 서비스
    participant I as 재고 서비스
    participant P as 결제 서비스
    participant N as 알림 서비스
    U->>W: 장바구니에서 주문 클릭
    W->>G: POST /orders
    G->>G: 토큰 검증
    G->>O: 주문 생성 요청
    activate O
    O->>I: 재고 예약
    I-->>O: 예약 번호
    O->>P: 결제 승인 요청
    alt 승인 성공
        P-->>O: 승인 번호
        O->>I: 예약 확정
        I-->>O: 확정 완료
        O->>N: 주문 완료 알림
        N-->>U: 문자 발송
    else 승인 거절
        P-->>O: 거절 사유
        O->>I: 예약 취소
        I-->>O: 취소 완료
    end
    deactivate O
    O-->>G: 주문 결과
    G-->>W: 201 Created
    W-->>U: 결과 화면
    loop 5분마다
        O->>P: 미확정 결제 재조회
    end
    opt 배송 희망일 지정
        O->>N: 배송 예약 알림
    end
    Note over O,P: 결제 시간 초과는 30초
    Note right of N: 문자 실패 시 메일로 대체
```

<!-- expect-warn: loop / alt / opt -->
<!-- expect-warn: does not fit on one slide -->
