# 장비 제어기 상태 설계
제어 소프트웨어 설계서 요약

## 운용 상태 전이
```diagram
초기화[INIT] -> 대기[IDLE]: init_done()
대기[IDLE] -> 준비[READY]: cmd_prepare()
준비[READY] -> 운용[RUN]: cmd_start()
운용[RUN] -> 일시정지[PAUSE]: cmd_pause()
일시정지[PAUSE] -> 운용[RUN]: cmd_resume()
운용[RUN] -> 대기[IDLE]: cmd_stop()
준비[READY] -> 대기[IDLE]: cmd_cancel()
운용[RUN] -> 고장[FAULT]: on_error(code)
일시정지[PAUSE] -> 고장[FAULT]: on_error(code)
고장[FAULT] -> 초기화[INIT]: reset()
대기[IDLE] -> 종료[OFF]: shutdown()
```

## 상태 설명
| 상태 | 코드 | 설명 |
|---|---|---|
| 초기화 | INIT | 자체 시험 수행 |
| 대기 | IDLE | 명령 대기 |
| 준비 | READY | 파라미터 적재 완료 |
| 운용 | RUN | 주기 처리 수행 |
| 일시정지 | PAUSE | 출력 중지, 상태 유지 |
| 고장 | FAULT | 오류 코드 기록 |
| 종료 | OFF | 전원 차단 |
<!-- expect-warn: the arrow text 'cmd_pause\(\)' covers -->
