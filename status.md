# STATUS

마지막 갱신: 2026-12-14

| 단계 | 상태 | 메모 |
|---|---|---|
| 0. 문서 작성 (prd·plan·status·CLAUDE) | 완료 | |
| 1. 데이터 열 확인 | 완료 | prd 5장 지표·9장 결정 확정 (0427 둘 다 제외, 0422 표시만) |
| 2. 집계 | 완료 | 도구/make_dashboard.py 집계+터미널 출력, 11-01~11-24 전 날짜 실행 OK |
| 3. HTML 생성 | 완료 | docs/index.html (약 14KB), 외부 참조 0개, 라이트·다크 화면 확인 |
| 4. 검산 | 완료 | 도구/검산.py, 11-01~11-24 24일 × 19항목 전부 일치, 조작 검출 시험 통과 |
| 5. git 초기화·첫 커밋 | 완료 | FirstProj/.git (main), 첫 커밋 4e0fa5b, 8개 파일, 데이터/ 0개, 작성자 zugracefug1 |
| 6. GitHub Pages 공개 | **다음 차례 · 사용자가 VSCode 에서 게시** | VSCode '소스 제어 → Publish Branch → public' → 그다음 Pages(main /docs) |

**진행률: 6단계 중 5단계 완료**

## 지금 폴더 상태
| 경로 | 내용 | 공개 |
|---|---|---|
| CLAUDE.md, prd.md, plan.md, status.md | 프로젝트 문서 | 저장소에 올림 |
| 도구/make_dashboard.py | 집계 + HTML 생성 | 저장소에 올림 |
| 도구/검산.py | 독립 검산 | 저장소에 올림 |
| docs/index.html | 대시보드 (2026-11-24 기준) | GitHub Pages 로 공개 |
| 데이터/ | 원본 엑셀 5개 (읽기 전용) | **올리지 않음** (.gitignore) |
| .vscode/ | 개인 편집기 설정 (git 경고 끄기 1줄) | **올리지 않음** (.gitignore) |
| .gitignore | 데이터/, .vscode/, __pycache__/, *.pyc, ~$*.xlsx 제외 | 저장소에 올림 |

## 실행 방법
```
python 도구/make_dashboard.py 2026-11-24     # → docs/index.html
python 도구/검산.py 2026-11-24               # 19/19 일치면 종료 코드 0
```

## 환경 확인 (2026-12-14)
- git 2.56 설치됨. FirstProj 자체 저장소는 아직 없음 (상위 홈 폴더 저장소만 있음, 커밋 0개)
- GitHub CLI(gh) 2.106 설치됨, **로그인 안 되어 있음** → 6단계 전에 사용자가 직접 `gh auth login` 필요 (토큰을 파일에 쓰지 않기)

## 1단계에서 발견한 것
- 이상값 6건 (prd 6장): 0415 생산량 24070톤, 0416 생산량 빈칸, 0427 중복, 불량이력 1420 로트 없음, 0432 검사 기록 없음, 0422 판정·규격 불일치
- 관리기준 이탈 후보: 0431 비가동 150분·사유 빈칸
- 차주계획_위험.xlsx 는 범위 밖이라 사용하지 않음
- 파이썬: 기본 `python`(3.15) 에 pandas·openpyxl 설치됨. 스크립트 이름을 `inspect.py` 처럼 표준 모듈 이름과 겹치게 지으면 안 됨

## 2단계 결과 (2026-11-24, 파이썬 계산값)
- 19행 중 4행 제외(0415, 0416, 0427×2) → 생산량 354.19톤 / 계획 366.40톤, 달성률 96.7%, 합격률 100.0%(14/14), 불량률 2.00%(7.08톤)
- 관리기준 이탈 3건: 열연2라인 달성률 95.8%, 열연3라인 달성률 96.9%, 0431 비가동 150분 사유 누락
- 데이터 확인 필요 7줄 (prd 6장 6건, 0427은 2행)
- 오류 처리: 형식이 틀린 날짜, 데이터에 없는 날짜 → 메시지 후 종료

## 3단계 결과
- 구성: 카드 5개 → '데이터 확인 필요' 안내 띠 → 라인별 표(이탈 값 ⚠ 빨강) → 가로 막대 SVG 2개(0부터 시작, 기준 점선, 값 라벨은 오른쪽 열) → 관리기준 이탈 → 데이터 확인 필요(노란 행, 합계 제외/포함/미반영 표시)
- 막대에 마우스를 올리면 SVG `<title>` 툴팁이 나옴(JS 없음). 다크 모드는 OS 설정을 따름
- 외부 참조(http, script, link, img, url()) 0개 확인. Edge 헤드리스 스크린샷으로 11-24, 11-01 화면 확인
- 좁은 화면에서는 표가 가로 스크롤됨

## 4단계 결과 (검산)
- `python 도구/검산.py YYYY-MM-DD`: make_dashboard.py 를 import 하지 않고 openpyxl + 순수 파이썬으로 다시 계산해 docs/index.html 과 비교. 불일치 시 종료 코드 1
- 비교 19항목: 카드 5개, 라인별 표 4행(전체 포함)·행 수, 그래프 수·막대 값(달성률·불량률), 이탈 건수·목록, 확인 필요 건수·목록, 제외 안내, 외부 참조 0개
- 2026-11-01 ~ 11-24 24일 모두 생성 → 검산: **전부 19/19 일치**
- 데이터/ 5개 파일 sha256 실행 전후 동일 (읽기 전용 확인)
- 검산기 자체 시험: HTML 생산량·그래프 값·로트번호·이탈 건수를 일부러 바꾸고 외부 script 를 넣었더니 모두 불일치로 잡고 exit 1. 원본으로 다시 생성하면 19/19
- 최종 docs/index.html 은 2026-11-24 기준

## 5단계 결과 (git)
- `git init -b main` 을 FirstProj 안에서 실행 → 이제 FirstProj 명령은 홈 폴더 저장소가 아닌 자체 저장소를 씀
- 커밋 전 확인: `git check-ignore` 로 데이터/·.vscode/ 제외 확인, 올라갈 파일에서 토큰·키·비밀번호·이메일 패턴 검색 → 없음
- `git ls-files` 8개: .gitignore, CLAUDE.md, plan.md, prd.md, status.md, docs/index.html, 도구/make_dashboard.py, 도구/검산.py — 데이터/ 0개
- 첫 커밋 "생산·품질 하루 현황 대시보드 첫 커밋"

## git 계정 설정 (2026-12-14)
- 이 PC는 공용: 전역 .gitconfig 의 user.name/email(whrudwns…)과 ~/.git-credentials(github.com 2개)는 **사용자 것이 아님** → 건드리지 않음
- 이 저장소에만(--local) 설정: user.name=zugracefug1, user.email=zugracefug1@gmail.com
- 이 저장소에만 `credential.helper=` (빈 값) → 남의 저장 토큰을 쓰지 않고, push 때 VSCode 에 로그인된 사용자 계정 사용
- push 전이라 커밋 2개 작성자를 zugracefug1 로 다시 만듦 (파일 내용 동일 확인). 새 해시 4e0fa5b, 4b1b1c8
- Git 2.56.0 (C:\Program Files\Git) 설치·동작 확인, 설치 불필요. gh CLI 는 로그인 안 됨 → 사용하지 않음 (다시 로그인하지 않기로 함)

## 다음 할 일
- 6단계: 사용자가 VSCode 소스 제어에서 **Publish Branch → public** 으로 게시 → remote·push 확인 → GitHub 웹 Settings → Pages 에서 main /docs 설정 → 공개 URL 확인
