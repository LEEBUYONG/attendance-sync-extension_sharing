# 출결 싱크 헬퍼

백오피스 출결 데이터를 수집하여 Google Sheets에 자동 기록하는 Chrome 확장 프로그램입니다.

초기 세팅과 데이터 전송은 POST body의 `action` 값으로 구분합니다.

```javascript
{ "action": "setup" } // 초기 세팅
{ "action": "sync" }  // 출결 데이터 전송
