# 현재 작업 상태
- **목표:** 교회 PPT 도구(`C:\Users\sooki\.gemini\antigravity\scratch\church-ppt-tool`)의 찬송가 폴더 접근을 "핸들+권한만 영구 저장" 방식으로 단순화하고 UI 테스트.
- **완료된 작업:**
  - `task.md` 수정: hangul-ime 항목 삭제, Web-7(Supabase 필요성) 리뷰 표시, Phase 2 보류 표기 (업로드 사본만, 원본 미수정)
  - `static/js/folder-access.js` 신규: FolderAccess 상태머신(NO_HANDLE/NEEDS_PERMISSION/GRANTED), pick/connect/adopt/forget/withHandle, AbortError·NotFoundError 처리
  - `static/js/hymn-library.js` 재작성: FolderAccess 사용, 곡 복사 캐시/메타/blob 제거, 구버전 핸들 자동 이관 + `church-ppt-hymns` DB 삭제, 모바일 폴백 유지
  - `service.js`: 상태바 `[기존 폴더 연결]`/`[경로 변경]`만 표시, 생성 클릭 시 권한 1회 요청; `quick.js` 동일
  - `index.html`/`quick.html`에 folder-access.js 추가, JS 테스트 3개 갱신(5개 파일 전부 통과)
  - 스킬 `handoff-compact` SKILL.md 수정(코드블록 닫기, /compact는 사용자 안내) + 전역 `C:\Users\sooki\.agents\skills\`에 복사
  - 개발 서버 `python app.py` http://localhost:5000 (서버 재시작 시 다시 실행 필요)
- **남은 작업 (우선순위 순):**
  1. 브라우저 실제 확인: 폴더 선택 → 재시작 → `[기존 폴더 연결]` → "방문할 때마다 허용" 후 무팝업 [확인 필요]
  2. Python 테스트 2건 `PermissionError`(brain/12601d57…/scratch/test_fixtures) 원래 환경에서 재확인
  3. Web-7 Supabase 필요 여부 재검토; hangul-ime.js 코드/테스트 실제 제거 여부 결정
  4. Phase 2는 Phase 1 배포·안정화 후 아키텍처 재검토 (지금은 보류)
- **핵심 결정 / 제약 조건:**
  - 브라우저는 실제 경로 비공개 → 폴더 핸들만 IndexedDB 저장, 권한 mode `readwrite`(찬송가는 읽기만이라 `read`로 낮출 수 있음)
  - 경로 변경은 pick() 재실행으로 핸들 덮어쓰기
- **다음 대화 첫 지시문:**
  > church-ppt-tool에서 localhost:5000 서버를 다시 띄우고, 찬송가 폴더 선택→재시작→[기존 폴더 연결] 흐름을 UI로 확인한 뒤 남은 작업 2~3번을 진행해줘.