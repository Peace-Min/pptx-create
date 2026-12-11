# 상태 고리 6개

## 여섯 상태와 제자리 전이
```mermaid
stateDiagram-v2
    [*] --> Boot
    Boot --> SelfTest : power_on
    SelfTest --> Standby : test_ok
    Standby --> Active : activate
    Active --> Degraded : fault_minor
    Degraded --> Recovery : recover
    Recovery --> Boot : reboot
    Active --> Active : heartbeat
    Standby --> Standby : poll
    Degraded --> Standby : manual_reset
    Recovery --> [*] : power_off
```

## 여섯 상태, 시작 점 둘
```mermaid
stateDiagram-v2
    [*] --> A
    A --> B
    B --> C
    C --> D
    D --> E
    E --> F
    F --> A
    [*] --> D
    F --> [*]
```
