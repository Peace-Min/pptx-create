## 설정 변경
```mermaid
sequenceDiagram
    A->>B: 변경 요청
    alt 검증 성공
        B-->>A: 변경 완료
    else 검증 실패
        B-->>A: 오류 코드
    end
```

<!-- expect-warn: loop / alt / opt boxes are not drawn -->
