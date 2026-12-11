# 상태 고리 5개

## 주문 상태
```mermaid
stateDiagram-v2
    [*] --> Created
    Created --> Paid : 결제 완료
    Paid --> Packed : 포장
    Packed --> Shipped : 출고
    Shipped --> Delivered : 배송 완료
    Delivered --> Created : 재주문
    Paid --> Created : 결제 취소
    Delivered --> [*]
```

## 다섯 상태, 끝이 둘
```diagram
[*] -> 대기
대기 -> 준비: 요청
준비 -> 실행: 시작
실행 -> 정리: 완료
정리 -> 보고: 집계
보고 -> 대기: 초기화
실행 -> [*]: 비상 정지
보고 -> [*]: 종료
```
