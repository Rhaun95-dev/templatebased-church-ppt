# 현재 작업 상태
- **목표:** `templatebased-church-ppt` 찬송가 폴더 접근을 `FolderAccess`(핸들+권한만 저장) 상태머신으로 단순화하고 UI/테스트 검증
- **완료된 작업:**
  - `static/js/folder-access.js` 신규: `NO_HANDLE`/`NEEDS_PERMISSION`/`GRANTED` 상태머신 (`check`/`pick`/`connect`/`adopt`/`forget`/`withHandle`, `AbortError`·`NotFoundError` 처리, 기본 권한 `read`)
  - `static/js/hymn-library.js`: `FolderAccess` 연동 (`connect`/`forget`/`accessState` 추가, `restoreIfGranted` 상태·폴더명 유지, 모바일 폴백 유지)
  - `templates/index.html`: `folder-access.js` 로드, 찬송가 탭 `#hymn-folder-bar` 상태바 및 설정 탭 `[기존 폴더 연결]`/`[경로 변경]` 버튼 추가
  - `static/js/service.js`: `updateHymnStatus` 두 탭 동기화, `connectHymnFolder()` 추가, `generatePPT()` 클릭 시 `NEEDS_PERMISSION` 1회 권한 요청
  - `static/js/app.js`: `restoreIfGranted()` 이후 항상 `updateHymnStatus()` 호출
  - `tests/js/folder-access.test.js` 신규 및 검증 통과: JS 2/2, Python 27/27, `localhost:5000` UI 정상(콘솔 에러 없음)
- **남은 작업 (우선순위 순):**
  1. 로컬 PC 브라우저에서 실제 폴더 선택 → 재시작 → `[기존 폴더 연결]` → 권한 허용 흐름 확인
  2. (기존 로컬 환경에 파일이 있다면) Web-7(Supabase 필요 여부) 및 `hangul-ime.js` 제거 여부 결정
  3. Phase 2는 Phase 1 배포·안정화 후 아키텍처 재검토 (보류)
- **핵심 결정 / 제약 조건:**
  - 브라우저는 실제 경로 비공개 → 폴더 핸들만 IndexedDB(`church-ppt`/`handles`)에 저장, 권한 `read`
  - 경로 변경은 `pick()` 재실행으로 핸들 덮어쓰기
  - 이 환경은 `/compact` 내장 명령 미지원 → 새 대화 인계 시 `handoff-compact`(`HANDOFF.md`) 사용
- **다음 대화 첫 지시문:**
  > `share-context/HANDOFF.md`를 읽고, 로컬 브라우저 찬송가 폴더 연결 확인 후 남은 작업을 이어서 진행해줘.