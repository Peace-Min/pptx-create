# 짧은 글자 경고

## 다섯 갈래
```mermaid
flowchart TD
    R[문의 접수] --> T{유형}
    T -->|요금| A[요금팀]
    T -->|장애| B[기술팀]
    T -->|해지| C[해지팀]
    T -->|가입| D[영업팀]
    T -->|기타| E[상담팀]
```

## 선택 상태
```mermaid
stateDiagram-v2
    state 판정 <<choice>>
    [*] --> 측정
    측정 --> 판정
    판정 --> 합격 : 값 < 기준
    판정 --> 불합격 : 값 >= 기준
    불합격 --> 측정 : 재측정
    합격 --> [*]
```

<!-- expect-warn: runs over another box or arrow\. Reorder the line -->
