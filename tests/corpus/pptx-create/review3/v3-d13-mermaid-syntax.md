# Mermaid 흔한 문법

## 모양과 화살표 종류
```mermaid
flowchart LR
    %% 주석 줄
    A((시작)) --> B([입력 받기])
    B --> C[[검증 모듈]]
    C --> D[(데이터베이스)]
    D --> E>결과 표시]
    E --> F{{후처리}}
    F --- G[기록]
    B -.-> H[로그]
    C ==> I[알림]
    I --o J[구독자]
    I --x K[차단 목록]
    classDef warn fill:#f96
    class I warn
    style A fill:#bbf
    click A "https://example.com"
```

## 붙여 쓴 문법
```mermaid
graph TD
A-->B
B-->|ok|C
B-- 실패 -->D
C-->E & F
D-.->|재시도|B
E-->G
F-->G
G-->H[끝]
```

## 체인과 양방향
```mermaid
flowchart LR
    클라이언트 <--> 서버
    서버 --> 캐시 --> 저장소
    저장소 -->|복제| 백업 -->|검증| 저장소
```

<!-- expect-warn: cross end -->
<!-- expect-warn: holds a bracket -->
