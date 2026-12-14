# CLAUDE.md — 생산·품질 하루 현황 대시보드

`python 도구/make_dashboard.py YYYY-MM-DD` → `docs/index.html` (HTML 한 장, GitHub Pages 공개)

## 작업 순서
- 작업을 시작하면 **prd.md · plan.md · status.md 를 먼저 읽는다.**
- 구현(코드 작성) 전에 **plan 을 사용자에게 확인받는다.**
- 한 단계가 끝나면 **status.md 를 갱신한다** (상태·메모·다음 할 일).

## 데이터
- `데이터/` 는 **읽기 전용**. 수정·저장·이름 변경·삭제 금지.
- 화면과 문서의 **수치는 파이썬으로 계산한 값만** 쓴다. 눈으로 어림하거나 손으로 계산한 숫자를 넣지 않는다.
- 이상값은 숨기지도 고치지도 않고 '데이터 확인 필요'로 표시한다 (prd 6장).
- 기준·정의가 모호하면 **추측하지 말고 묻는다.**

## 공개·보안
- 공개되는 것은 `docs/` 뿐. `데이터/` 는 `.gitignore` 로 제외.
- 공개 저장소에는 **가상 데이터로 만든 결과만** 올린다.
- 토큰·비밀번호·API 키 등 **비밀값은 어떤 파일에도 쓰지 않는다.**
- 서버·DB·API 키를 쓰지 않는다. HTML 은 외부 링크(CDN) 없이 파일 하나로 열려야 한다.

## 환경 메모
- Python: 기본 `python` (3.15, pandas·openpyxl 있음)
- git: FirstProj 자체 저장소에서만 작업한다 (홈 폴더도 상위 저장소로 잡혀 있음).
- 공용 PC: 전역 git 설정·~/.git-credentials 는 다른 사람 것 → 수정·사용 금지. 이 저장소의 local 설정(user.name/email, 빈 credential.helper)만 쓴다.
- GitHub 로그인은 VSCode 에 되어 있음. gh 로그인·재로그인을 시키지 않는다.
