# 서버 (Google Apps Script)

구글 시트 → 확장 프로그램 → Apps Script에서 돈다. 여기 있는 것은 사본이라, 고친 뒤에는 Apps Script에 붙여넣고 새 버전으로 배포해야 반영된다.

| 파일 | 하는 일 | GitHub |
|---|---|---|
| `Code.gs` | 문자 해석, 시세 받기, PIN 확인, API | 있음 |
| `Private.gs` | 가려진 계좌번호 → 계좌 이름 | 없음. `Private.example.gs` 참고 |
| `Seed.gs` | 처음 넣은 거래 기록(`setup`에서만 씀) | 없음. Apps Script에만 있음 |

PIN과 문자 키는 코드가 아니라 스크립트 속성에 있다.

`Code.gs`를 Apps Script에 처음 붙여넣을 때는 `Private.gs`도 같이 만든다. 빠지면 문자가 처리되지 않는다.
