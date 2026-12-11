# 큰 고리와 긴 흐름

## 여덟 상태 고리와 제자리 전이
```diagram
[*] -> 전원 꺼짐
전원 꺼짐 -> 부팅: 전원 인가
부팅 -> 자체 점검: 부팅 완료
자체 점검 -> 대기: 점검 통과
대기 -> 준비: 임무 수신
준비 -> 운용: 준비 완료
운용 -> 정지: 정지 명령
정지 -> 종료 처리: 저장 완료
종료 처리 -> 전원 꺼짐: 차단
운용 -> 운용: 주기 보고
대기 -> 대기: 상태 확인
자체 점검 -> [*]: 점검 실패
```

## 일곱 상태 고리
```mermaid
stateDiagram-v2
    [*] --> S1
    S1 --> S2 : 요청
    S2 --> S3 : 승인
    S3 --> S4 : 할당
    S4 --> S5 : 처리
    S5 --> S6 : 검증
    S6 --> S7 : 보고
    S7 --> S1 : 종결
    S7 --> [*]
```

## 위에서 아래 열네 단계
```diagram
direction: TB
1 -> 2 -> 3 -> 4 -> 5 -> 6 -> 7 -> 8 -> 9 -> 10 -> 11 -> 12 -> 13 -> 14
14 -> 1: 다시
7 -> 3: 재검토
```

<!-- expect-warn: taller than one slide -->
<!-- expect-warn: runs over another box or arrow -->
<!-- expect-warn: covers a box -->
<!-- expect-warn: outside its place -->
<!-- expect-warn: drawn on top of each other -->
