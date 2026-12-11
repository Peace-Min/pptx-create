# 가로 흐름 결정

## 가로 12상자 결정 2
```mermaid
flowchart LR
    A[신청] --> B[접수] --> C{서류 완비?}
    C -->|예| D[심사]
    C -->|아니오| E[보완 요청] --> B
    D --> F{심사 통과?}
    F -->|예| G[승인] --> H[계약] --> I[지급] --> J[사후 관리] --> K[종결]
    F -->|아니오| L[반려 통지]
```

<!-- expect-warn: cross, so the flow is hard to follow\. Split the -->
