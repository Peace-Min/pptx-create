# 연동 시퀀스

## 초기 연동 절차
```mermaid
sequenceDiagram
    autonumber
    participant OP as 운용자 콘솔
    participant GW as 게이트웨이
    participant CS as 제어 서버
    participant DB as 이력 저장소
    OP->>GW: 접속 요청
    GW->>CS: 인증 요청(토큰)
    CS->>DB: 사용자 조회
    DB-->>CS: 사용자 정보
    CS-->>GW: 인증 결과
    GW-->>OP: 접속 승인
    loop 매 1초
        OP->>GW: 상태 조회
        GW->>CS: 상태 조회 전달
        CS-->>GW: 상태 응답
        GW-->>OP: 상태 표시
    end
    Note over GW,CS: 세션은 30분 유지
    OP->>GW: 설정 변경
    GW->>CS: 설정 변경 전달
    CS->>CS: 설정 검증
    alt 검증 성공
        CS->>DB: 설정 저장
        DB-->>CS: 저장 완료
        CS-->>GW: 변경 완료
    else 검증 실패
        CS-->>GW: 오류 코드
    end
    GW-->>OP: 결과 표시
    Note right of DB: 모든 변경은 이력으로 남김
    OP-)GW: 접속 종료
```

<!-- expect-warn: loop / alt / opt boxes are not drawn -->
<!-- expect-warn: split into 2 slides -->
