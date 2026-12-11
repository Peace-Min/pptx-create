# 시험 장비 상태 전이 인수인계

## 장비 운용 상태 (stateDiagram-v2)
```mermaid
stateDiagram-v2
    [*] --> PowerOff
    PowerOff --> Booting : 전원 인가
    Booting --> SelfTest : 부팅 완료
    SelfTest --> Ready : 점검 통과
    SelfTest --> Fault : 점검 실패
    Ready --> Running : 시험 시작
    Running --> Ready : 시험 종료
    Running --> Paused : 일시 정지
    Paused --> Running : 재개
    Running --> Fault : 과전류
    Fault --> Booting : 재시작
    Ready --> PowerOff : 전원 차단
    Ready --> Ready : 상태 조회
    PowerOff --> [*]
```

- 과전류가 나면 즉시 Fault로 간다
- Fault에서는 재시작만 가능하다

## 통신 링크 상태
```mermaid
stateDiagram-v2
    direction LR
    [*] --> Disconnected
    Disconnected --> Connecting : connect()
    Connecting --> Connected : ack
    Connecting --> Disconnected : timeout
    Connected --> Disconnected : link lost
    Connected --> Connected : heartbeat
```

<!-- expect-warn: covers a box -->
