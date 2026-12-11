# 제자리와 양방향

## 제자리 많음
```diagram
대기 -> 대기: 폴링
대기 -> 수신: 메시지
수신 -> 수신: 조각 수신
수신 -> 처리: 완료
처리 -> 처리: 재시도
처리 -> 대기: 응답
```

## 양방향 쌍
```diagram
클라이언트 <-> 게이트웨이: TLS
게이트웨이 <-> 인증: 토큰
게이트웨이 <-> 주문: REST
주문 <-> 결제: gRPC
주문 <-> 재고: 메시지 큐
```

<!-- expect-warn: covers a box, another arrow or another arrow tex -->
