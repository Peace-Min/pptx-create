# 실제 Mermaid 문법

## 흔한 문법 모음
```mermaid
%% 로그인 흐름
graph TB;
    start((시작)) --> login[/로그인 화면/];
    login --> check{계정 확인};
    check -- 성공 --> home[홈 화면]:::ok;
    check -- 실패 --> err>오류 표시];
    err -.재시도.-> login;
    home ==>|로그아웃| start;
    classDef ok fill:#cfc,stroke:#393;
    style err fill:#fcc
    linkStyle 0 stroke:#f00
```

## 붙여 쓴 문법
```mermaid
flowchart LR
  a1[요청]-->b1[검증]
  b1-->|통과|c1[저장]
  b1-->|실패|d1[거절]
  c1-.->e1[(DB)]
  c1 --- f1[[로그]]
  d1 --> g1([종료])
  c1 --> g1
```

## 서브그래프와 방향
```mermaid
flowchart TB
  subgraph 프론트
    direction LR
    UI[화면] --> API[API 호출]
  end
  subgraph 백엔드
    SVC[서비스] --> REPO[저장소]
  end
  API --> SVC
  REPO --> DB[(데이터베이스)]
```

<!-- expect-warn: with nothing after the closing bracket -->
<!-- expect-warn: subgraph frames are not drawn: the boxes and arr -->
