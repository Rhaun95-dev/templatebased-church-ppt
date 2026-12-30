---
name: continue
description: "이전 작업을 이어서 진행하기 위해 레포지토리의 share-context/ 경로에 있는 HANDOFF.md를 찾아 읽습니다. \"이어서 해줘\", \"continue\", \"핸드오프 읽어줘\" 요청 시 실행합니다."
---

# Continue (작업 이어하기)

레포지토리의 `share-context/` 경로에서 인계서(`HANDOFF.md`)를 찾아 현재 작업 상태를 파악합니다.

## 순서

1. 현재 워크스페이스 내 레포지토리(들)의 `share-context/` 경로를 확인합니다.
   - `share-context/<프로젝트명>/HANDOFF.md` 형태로 여러 프로젝트가 있거나, 여러 레포지토리에 `share-context/HANDOFF.md`가 있는 경우: 선택 가능한 목록을 보여주고 어느 항목을 이어할지 선택하도록 합니다.
   - `share-context/HANDOFF.md`가 1개만 있는 경우: 해당 파일을 바로 진행 대상으로 선택합니다.
   - `share-context/` 또는 `HANDOFF.md`가 없는 경우: 인계서 파일이 없음을 안내합니다.
2. 선택한 `HANDOFF.md`를 읽고 **완료된 작업**, **남은 작업**, **다음 대화 첫 지시문**을 간략하게 정리해 보여줍니다.
