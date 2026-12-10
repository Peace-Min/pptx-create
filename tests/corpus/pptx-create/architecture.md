<!-- expect-warn: loop / alt / opt boxes are not drawn -->
<!-- expect-warn: split into 2 slides -->
## 시스템 구성
```diagram
사용자 -> 웹 서버: HTTPS
웹 서버 -> 인증 서버: 토큰 확인
웹 서버 -> 업무 서버
업무 서버 -> DB
사용자 -> DB: 직접 조회 금지
업무 서버 --> 캐시
```

## Mermaid 흐름도
```mermaid
flowchart LR
  A[수집] -- 원본 --> B[정제]
  B --> C[적재]
  C -.-> D[보고서]
  A --> D
```

## 위에서 아래로
```diagram
direction: TB
요구 분석 -> 설계 -> 구현 -> 시험
시험 -> 구현: 결함
시험 -> 배포
```

## 긴 시퀀스
```mermaid
sequenceDiagram
  autonumber
  participant C as 단말
  participant G as 게이트웨이
  participant S as 서비스
  C->>G: 접속 요청
  G->>S: 세션 생성
  S-->>G: 세션 번호
  G-->>C: 접속 완료
  loop 주기 보고
    C->>G: 상태 보고
    G->>S: 상태 저장
    S-->>G: 저장 확인
  end
  C->>G: 종료 요청
  G->>S: 세션 종료
  S-->>G: 종료 확인
  G-->>C: 종료 완료
  Note over C,S: 모든 메시지는 로그에 남는다
  C->>G: 재접속 요청
  G->>S: 세션 복구
  S-->>G: 복구 완료
  G-->>C: 재접속 완료
```
