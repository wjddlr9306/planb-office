# 플랜비 비서실 실행 API (Google Apps Script)

비서실 웹앱(`https://wjddlr9306.github.io/planb-office/`)이 **구글 시트 조회·행 추가**와 **지메일 발송**을 실제로 실행할 때 부르는 API입니다.

## 배포 정보 (2026-12-02 배포)

- 프로젝트: `플랜비 비서실 실행 API` (Google Apps Script, 소유 `wjddlr9306@gmail.com`)
- 프로젝트 ID: `1E-vxEnuwnh-XNhyWzGfFRcpvM350SBtU2kYRRmC5IsEBw2SErQz1vrnq`
- 웹 앱 URL: `https://script.google.com/macros/s/AKfycbzWv3_zf0G5VU_jz7AqcC_vWycNtoM17nnyuSW_soTrK76lYiPVjPl4vwbWC1f3Tdjl/exec`
- 버전: 7 (2026-12-02 05:38, 같은 URL 유지)
  - 1: 최초 배포 / 2: `sendGmail` 호출명 오타 수정 / 3: 시트 값은 화면 표시값(`getDisplayValues`)
  - 4~6: "최근 5행"을 **값이 있는 마지막 5행**(순번만 채워진 빈 줄 제외)으로 조회
  - 7: `mailStatus`(오늘 발송 통수·남은 한도) 액션 추가 — 실행실 여러 명 시차 발송의 한도 표시용
- 실행 계정: `wjddlr9306@gmail.com` (나)
- 액세스 권한: 모든 사용자
- 실행 토큰: `98m9RIQ2jcyGjqMdoiYY8n25` (`Code.gs`의 `CFG.TOKEN`)
- 보조 검증: 비서실 접속 비밀번호 `1025` (`pin` 파라미터)

## 요청 형식

`GET` 또는 `POST`. POST는 `Content-Type: text/plain`으로 JSON 본문을 보냅니다(CORS 프리플라이트 회피).

```json
{ "action": "ping", "token": "98m9RIQ2jcyGjqMdoiYY8n25" }
```

| action | 파라미터 | 하는 일 |
|---|---|---|
| `ping` | – | 연결 확인(실행 계정·시각) |
| `listRecentGmail` | `limit`(기본 5, 최대 20) | 받은편지함 최근 N건(보낸이·제목·날짜·미리보기) |
| `sendGmail` | `to`, `subject`, `body` | 실제 메일 발송(하루 40통 제한) |
| `mailStatus` | – | 오늘 발송 통수·남은 한도(발송 안 함) |
| `getSheetLatest` | `sheetId`, `tabName`(선택) | 헤더 1행 + 마지막 5행 |
| `appendSheetRow` | `sheetId`, `tabName`(선택), `values[]` | 시트 맨 아래 행 추가 |
| `listTabs` | `sheetId` | 탭 이름 목록 |

응답은 항상 JSON: `{ "ok": true, "action": "...", "data": {...} }` 또는 `{ "ok": false, "error": "..." }`.

## 원칙

- **금액·단가·예산은 서버가 만들지 않습니다.** 앱이 보낸 값만 기록합니다.
- 발송은 하루 40통(`CFG.DAILY_MAIL_CAP`)까지. `Script Properties`의 `mail_YYYYMMDD`에 카운트합니다.
- `getSheetLatest`는 셀의 **화면 표시값**(`getDisplayValues`)을 돌려줍니다. 시트에 보이는 날짜·서식 그대로 앱에 나타납니다.
  "최근 5행"은 마지막 60행을 훑어 **A열(순번) 말고 다른 칸에 값이 있는 행** 5개를 고릅니다(미리 채워 둔 빈 순번 줄 제외).
- `appendSheetRow`는 `appendRow` 대신 `setValues`로 맨 아래 다음 행에 넣습니다(수식 해석 없이 입력).
  `12/02` 같은 값은 구글 시트 설정에 따라 날짜로 저장될 수 있습니다(기존 시트에 손으로 넣을 때와 같음).

## 고칠 때

1. `script.google.com` → `플랜비 비서실 실행 API` → `Code.gs` 수정
2. `배포` → `배포 관리` → 연필(수정) → `버전: 새 버전` → `배포`
   - URL은 그대로 유지됩니다(같은 배포 ID에 새 버전).
3. 앱의 `실행실` 탭 → `🔌 연결 확인`으로 확인
