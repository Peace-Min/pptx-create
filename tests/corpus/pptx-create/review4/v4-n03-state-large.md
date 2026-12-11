# 큰 상태도

## 8상태 장비
```mermaid
stateDiagram-v2
    [*] --> 전원꺼짐
    전원꺼짐 --> 부팅 : 전원 인가
    부팅 --> 자가진단
    자가진단 --> 대기 : 정상
    자가진단 --> 고장 : 진단 실패
    대기 --> 운전 : 운전 명령
    운전 --> 대기 : 정지 명령
    운전 --> 일시정지 : 일시 정지
    일시정지 --> 운전 : 재개
    운전 --> 고장 : 과부하
    고장 --> 정비 : 정비 요청
    정비 --> 대기 : 정비 완료
    대기 --> 전원꺼짐 : 종료
    전원꺼짐 --> [*]
```

## 10상태 문서 결재
```diagram
초안 -> 검토요청: 제출
검토요청 -> 1차검토
1차검토 -> 초안: 반려
1차검토 -> 2차검토: 통과
2차검토 -> 초안: 반려
2차검토 -> 법무검토: 계약 포함
2차검토 -> 최종승인: 일반 문서
법무검토 -> 최종승인: 이상 없음
법무검토 -> 초안: 수정 필요
최종승인 -> 배포
배포 -> 보관
보관 -> 폐기: 보존 기간 만료
```

<!-- expect-warn: covers a box, another arrow or another arrow tex -->
<!-- expect-warn: runs over another box or arrow\. Reorder the line -->
<!-- expect-warn: run on top of each other for about -->
