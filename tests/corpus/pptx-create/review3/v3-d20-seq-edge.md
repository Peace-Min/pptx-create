# 시퀀스 경계

## 긴 메시지와 이름
```mermaid
sequenceDiagram
    participant 매우 긴 이름의 외부 연동 게이트웨이 서버
    participant 짧음
    매우 긴 이름의 외부 연동 게이트웨이 서버->>짧음: 이 메시지는 아주 길어서 화살표 길이를 넘을 정도로 긴 설명을 담고 있으며 줄바꿈이 필요하다
    짧음-->>매우 긴 이름의 외부 연동 게이트웨이 서버: 응답
    짧음-x매우 긴 이름의 외부 연동 게이트웨이 서버: 비동기 실패
    짧음-)매우 긴 이름의 외부 연동 게이트웨이 서버: 비동기 알림
    Note over 매우 긴 이름의 외부 연동 게이트웨이 서버,짧음: 둘 사이 메모
```

## 참여자 10명
```mermaid
sequenceDiagram
    participant P1 as 단말
    participant P2 as 중계
    participant P3 as 인증
    participant P4 as 정책
    participant P5 as 세션
    participant P6 as 과금
    participant P7 as 로그
    participant P8 as 감시
    participant P9 as 백업
    participant P10 as 콘솔
    P1->>P2: 접속
    P2->>P3: 인증 요청
    P3->>P4: 정책 조회
    P4-->>P3: 정책
    P3-->>P2: 인증 성공
    P2->>P5: 세션 생성
    P5->>P6: 과금 시작
    P5->>P7: 접속 기록
    P7->>P9: 백업
    P8->>P10: 상태 보고
    P10->>P1: 공지
    P10->>P10: 화면 갱신
```

<!-- expect-warn: was not understood -->
<!-- expect-warn: participants; the columns -->
