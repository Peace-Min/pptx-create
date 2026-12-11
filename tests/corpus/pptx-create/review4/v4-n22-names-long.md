# 긴 상자 이름

## 긴 이름 9개
```diagram
고객정보관리시스템 -> 통합인증게이트웨이 -> 주문처리마이크로서비스 -> 결제승인중계모듈 -> 재고관리데이터베이스 -> 물류연동인터페이스 -> 배송추적서비스 -> 고객알림발송서버 -> 정산배치작업
```

## 영문 긴 식별자
```diagram
direction: LR
UserAuthenticationService -> SessionTokenRepository: issue
SessionTokenRepository -> DistributedCacheCluster: store
DistributedCacheCluster -> UserAuthenticationService: hit
UserAuthenticationService -> AuditEventPublisher: log
```
