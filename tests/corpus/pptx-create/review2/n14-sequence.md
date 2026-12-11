# 시퀀스 시험

## Mermaid 시퀀스, actor와 alt
```mermaid
sequenceDiagram
    actor 사용자
    participant 앱
    participant 서버
    사용자->>앱: 로그인
    앱->>서버: 인증 요청
    alt 성공
        서버-->>앱: 토큰
        앱-->>사용자: 홈 화면
    else 실패
        서버-->>앱: 오류
        앱-->>사용자: 오류 표시
    end
    Note right of 서버: 실패 5회면 잠금
```

## 선언 없는 시퀀스
```sequence
브라우저 -> 웹 서버: 페이지 요청
웹 서버 -> 캐시: 조회
캐시 --> 웹 서버: 없음
웹 서버 -> 저장소: 조회
저장소 --> 웹 서버: 데이터
웹 서버 --> 브라우저: 페이지
```

## 참여자 별칭과 메모
```sequence
participant 단말 as 현장 단말기
participant 중계 as 중계 서버
participant 본부 as 본부 시스템
단말 -> 중계: 측정값 전송
중계 -> 본부: 묶음 전송
Note over 중계,본부: 10초마다 묶는다
본부 --> 중계: 수신 확인
중계 --> 단말: 수신 확인
```

<!-- expect-warn: loop / alt / opt boxes are not drawn -->
