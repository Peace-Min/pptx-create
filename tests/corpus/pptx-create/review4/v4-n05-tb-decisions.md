# 결정 많은 흐름

## 출입 승인 절차
```mermaid
flowchart TD
    A[출입 신청] --> B{사전 등록?}
    B -->|예| C{신분증 확인}
    B -->|아니오| D[현장 등록]
    D --> C
    C -->|일치| E{보안 구역?}
    C -->|불일치| X[출입 거부]
    E -->|예| F{보안 서약?}
    E -->|아니오| G[일반 출입증 발급]
    F -->|완료| H[보안 출입증 발급]
    F -->|미완료| I[서약서 작성]
    I --> F
    G --> J[출입 기록]
    H --> J
    J --> K{반출 물품?}
    K -->|있음| L[반출 검사]
    K -->|없음| M[퇴실]
    L --> M
```

<!-- expect-warn: runs over another box or arrow\. Reorder the line -->
<!-- expect-warn: covers a box, another arrow or another arrow tex -->
<!-- expect-warn: run on top of each other for about -->
