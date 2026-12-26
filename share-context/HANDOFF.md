# 현재 작업 상태
- **목표:** `templatebased-church-ppt` 환경에서 `church-ppt-tool` 찬송가 폴더 연결 흐름 및 테스트 이어서 확인
- **완료된 작업:**
  - `requirements.txt` 설치 및 Python 테스트 27개 전체 통과 (`python3 -m unittest discover -s tests`)
  - `http://localhost:5000` 서버 실행 후 브라우저 UI 확인
  - 현재 레포에는 `folder-access.js` 및 `[기존 폴더 연결]`/`[경로 변경]` UI가 아직 미반영 상태임을 확인 (기존 `⚙️` 설정 내 `📁 찬송가 폴더 선택`만 존재)
- **남은 작업 (우선순위 순):**
  1. 로컬(`C:\Users\sooki\.gemini\antigravity\scratch\church-ppt-tool`)의 `folder-access.js` 등 변경사항을 GitHub에 push 또는 이 레포에 반영
  2. 반영 후 `localhost:5000`에서 폴더 선택 → 재시작 → `[기존 폴더 연결]` UI 재확인
  3. Web-7 Supabase 필요 여부 및 `hangul-ime.js` 제거 여부 결정
- **핵심 결정 / 제약 조건:**
  - 원격 VM 레포(`templatebased-church-ppt`)와 로컬 작업 폴더 간 동기화 필요
- **다음 대화 첫 지시문:**
  > 로컬 변경사항을 push했으니 `git pull` 후 `localhost:5000`에서 `[기존 폴더 연결]` UI와 남은 작업을 이어서 확인해줘.