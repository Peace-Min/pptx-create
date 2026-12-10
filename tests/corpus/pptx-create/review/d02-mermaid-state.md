# 링크 관리자 상태도

## 링크 상태 (Mermaid)
```mermaid
stateDiagram-v2
    [*] --> Disconnected
    Disconnected --> Connecting : connect()
    Connecting --> Connected : ack_received
    Connecting --> Disconnected : timeout
    Connected --> Degraded : loss > 5%
    Degraded --> Connected : loss < 1%
    Degraded --> Disconnected : link_lost
    Connected --> Disconnected : disconnect()
    Connected --> Connected : heartbeat
    Disconnected --> [*]
    Connected : 정상 송수신
    Degraded : 재전송 증가
```

## 복합 상태 (Mermaid)
```mermaid
stateDiagram-v2
    [*] --> Off
    Off --> On : power
    state On {
        [*] --> Standby
        Standby --> Active : enable
        Active --> Standby : disable
    }
    On --> Off : power
    On --> Error : fault
    Error --> Off : clear
```

<!-- expect-warn: a state inside a state is drawn flat -->
