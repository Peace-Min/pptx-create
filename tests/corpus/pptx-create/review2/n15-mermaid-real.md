# 모델이 흔히 쓰는 Mermaid

## subgraph와 스타일 줄
```mermaid
flowchart LR
    %% 수집 계층
    subgraph 수집
        s1[센서 A] --> g[게이트웨이]
        s2[센서 B] --> g
    end
    subgraph 분석
        g --> p[처리기]
        p --> db[(저장소)]
    end
    p --> ui[대시보드]
    classDef warn fill:#fdd
    class p warn
    style ui fill:#eef
```

## 선택 상태와 메모
```mermaid
stateDiagram-v2
    [*] --> 검사
    state 판정 <<choice>>
    검사 --> 판정
    판정 --> 합격 : 기준 충족
    판정 --> 불합격 : 기준 미달
    불합격 --> 검사 : 재검사
    합격 --> [*]
    note right of 검사 : 자동 검사
```

## 한 줄 여러 화살표와 &
```mermaid
graph LR
    A[시작] --> B[단계 1] & C[단계 2]
    B & C --> D[합류]
    D --> E[끝]
```

<!-- expect-warn: subgraph frames are not drawn -->
<!-- expect-warn: notes inside a diagram are not drawn -->
