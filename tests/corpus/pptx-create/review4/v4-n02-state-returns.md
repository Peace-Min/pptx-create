# 되돌림 많은 상태도

## 주문 상태
```mermaid
stateDiagram-v2
    [*] --> 장바구니
    장바구니 --> 주문됨 : 결제 요청
    주문됨 --> 결제완료 : 승인
    주문됨 --> 장바구니 : 승인 거절
    결제완료 --> 배송중 : 출고
    배송중 --> 배송완료 : 수령 확인
    배송중 --> 결제완료 : 반송
    배송완료 --> 반품요청 : 반품 신청
    반품요청 --> 결제완료 : 반품 거절
    반품요청 --> 환불완료 : 반품 승인
    환불완료 --> [*]
    배송완료 --> [*]
```

## 5상태와 제자리
```mermaid
stateDiagram-v2
    direction LR
    [*] --> Idle
    Idle --> Scanning : scan
    Scanning --> Scanning : next page
    Scanning --> Paused : pause
    Paused --> Scanning : resume
    Paused --> Idle : cancel
    Scanning --> Done : last page
    Done --> Idle : reset
    Done --> Done : reprint
```
