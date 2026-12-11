# 상태도 고급 문법

## 이름 별칭과 선택
```mermaid
stateDiagram-v2
    state "주문 접수됨" as Received
    state "결제 대기" as WaitPay
    state "배송 준비" as Prepare
    state check <<choice>>
    [*] --> Received
    Received --> WaitPay
    WaitPay --> check
    check --> Prepare : 결제 완료
    check --> Canceled : 결제 실패
    Prepare --> Shipped
    Shipped --> [*]
    Canceled --> [*]
    note right of WaitPay : 30분 안에 결제
```

## 병렬과 복합 상태
```mermaid
stateDiagram-v2
    [*] --> Active
    state Active {
        [*] --> Idle
        Idle --> Busy : job
        Busy --> Idle : done
        --
        [*] --> Online
        Online --> Offline : lost
    }
    Active --> Shutdown : stop
    Shutdown --> [*]
```

## fork와 join
```mermaid
stateDiagram-v2
    state fork_state <<fork>>
    [*] --> fork_state
    fork_state --> 빌드
    fork_state --> 문서
    state join_state <<join>>
    빌드 --> join_state
    문서 --> join_state
    join_state --> 배포
    배포 --> [*]
```

<!-- expect-warn: notes inside a diagram -->
<!-- expect-warn: state inside a state -->
