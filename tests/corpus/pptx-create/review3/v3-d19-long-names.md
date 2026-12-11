# 긴 상자 이름

## 긴 이름 상자들
```diagram
direction: TB
사용자 인증 및 권한 확인 단계[AUTH_CHECK] -> 요청 데이터 형식 검증과 정규화 처리[VALIDATE]
요청 데이터 형식 검증과 정규화 처리[VALIDATE] -> 외부 연동 시스템 호출 및 응답 대기[CALL_EXT]
외부 연동 시스템 호출 및 응답 대기[CALL_EXT] -> 결과 저장과 감사 로그 기록[PERSIST]
외부 연동 시스템 호출 및 응답 대기[CALL_EXT] -> 요청 데이터 형식 검증과 정규화 처리[VALIDATE]: 응답 형식 오류 시 재검증
```

## 영문 식별자 이름
```diagram
direction: LR
auth[인증 서버] -> gw[게이트웨이] -> svc[주문 처리 서비스] -> db[주문 데이터베이스]
svc -> mq[메시지 큐]: 이벤트 발행
mq -> svc: 재처리
```
