## 링크 상태
```mermaid
stateDiagram-v2
    [*] --> Disconnected
    Disconnected --> Connecting : connect()
    Connecting --> Connected : ack_received
    Connecting --> Disconnected : timeout
    Connected --> Disconnected : disconnect()
    Disconnected --> [*]
```
