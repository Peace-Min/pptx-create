# 글자 크기

## 상태
```mermaid
stateDiagram-v2
    [*] --> PowerOff
    PowerOff --> Booting
    Booting --> Ready
    Ready --> Running
    Running --> Ready
    Running --> Fault
    Fault --> PowerOff
```
