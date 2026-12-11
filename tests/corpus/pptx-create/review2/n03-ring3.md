# 상태 고리 3개

## 세 상태 고리와 시작, 끝
```mermaid
stateDiagram-v2
    [*] --> Idle
    Idle --> Running : start
    Running --> Paused : pause
    Paused --> Idle : reset
    Running --> [*] : shutdown
```

## 세 상태 고리, 시작과 끝이 같은 상태
```mermaid
stateDiagram-v2
    [*] --> Closed
    Closed --> Open : open()
    Open --> Locked : lock()
    Locked --> Closed : unlock()
    Closed --> [*]
```
