# 작은 상태 고리

## 3상태 문 잠금
```mermaid
stateDiagram-v2
    [*] --> 잠김
    잠김 --> 열림 : 카드 인식
    열림 --> 닫힘 : 30초 경과
    닫힘 --> 잠김 : 자동 잠금
    열림 --> 열림 : 재인식
```

## 3상태 되돌림 둘
```mermaid
stateDiagram-v2
    대기 --> 측정 : 시작
    측정 --> 보고 : 완료
    보고 --> 대기 : 확인
    측정 --> 대기 : 취소
    보고 --> 측정 : 재측정
```

## 4상태 양방향
```diagram
OFF -> STANDBY: 전원
STANDBY -> ON: 기동
ON -> STANDBY: 정지
STANDBY -> OFF: 차단
ON -> FAULT: 이상 감지
FAULT -> OFF: 리셋
```
