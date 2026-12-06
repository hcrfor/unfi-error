# CLAUDE.md

도시 산림자원조사(NFI 도시조사) 엑셀 야장 파일을 규칙에 따라 검수하고, 오류 리포트 엑셀을 만드는 Flask 웹앱입니다.
화면 문구, 주석, 커밋 메시지, 문서는 모두 **한국어**로 씁니다(커밋 접두사는 `feat:`/`fix:`/`chore:`).

## 실행

```powershell
pip install -r requirements.txt   # Flask, openpyxl 뿐
python web_app.py                  # http://127.0.0.1:5000, 브라우저 자동 오픈 (run.bat / 검수프로그램_실행.bat 와 동일)
python excel_inspector.py excel_1-4   # 엔진 단독 CLI 실행, 결과는 ~/Downloads 에 저장
```

테스트 스위트는 없습니다. 규칙을 바꾸면 `python excel_inspector.py excel_1-4`로 샘플 332개 파일을 돌려
오류 건수/규칙별 통계가 의도대로 바뀌었는지 확인합니다.

## 구조

| 파일 | 역할 |
|---|---|
| `excel_inspector.py` | **핵심 엔진.** 헬퍼 함수 → `ReferenceDataLoader` → `SurveyInspector.inspect_file()`(모든 규칙, 약 1,000줄) → 리포트 빌더 → `inspect_files_batch()` / `run_inspection()` |
| `web_app.py` | Flask 서버와 REST API. `IS_VERCEL` 값으로 로컬/클라우드 동작을 나눔 |
| `api/index.py`, `vercel.json` | Vercel 서버리스 진입점 (`web_app.app`을 import 함) |
| `templates/index.html`, `static/js/app.js`, `static/css/style.css` | 대시보드 UI (바닐라 JS, 빌드 과정 없음) |
| `static/manifest.webmanifest`, `static/js/sw.js`, `static/icons/` | 데스크탑 설치 앱(PWA) 구성 파일 (아래 'PWA' 절 참고) |
| `analyze_errors.py` | 예전 단독 CLI 스크립트(`excel_1-4` → `오류_분석_결과.xlsx`). 헬퍼를 중복해서 갖고 있고 기준 파일은 쓰지 않음. **최신 규칙과 완전히 맞춰져 있지 않음** |
| `2026 도시 조사결과표 통합_최종.xlsx` | 기준 마스터 파일. `표본점목록` 시트(좌표 POINT_X/Y, 표고)와 `조사결과표` 시트(팀장/팀원)를 씀. 경로는 `web_app.py`의 `REF_EXCEL_FILE`과 `excel_inspector.py`의 기본 인자에 하드코딩되어 있음 |
| `2026 도시 조사결과표(한성안).xlsx` | 예전 기준 파일(현재 쓰지 않음) |
| `excel_1-4/` | 샘플 조사 파일 332개 (`{표본점번호}_입력중.xlsx`) |
| `엑셀_시트별_오류검수_규칙.txt` | 사용자용 규칙 안내서 (쉬운 말로 작성) |
| `오류처리_정리.txt` | 시스템/성능 개선 이력과 규칙 총정리 (개발자용) |

## 검수 흐름

1. 파일명 앞부분(`_` 앞)을 **표본점번호**로 씀.
2. `일반·토지현황조사표` 1행(헤더)/2행(값)에서 팀장·팀원을 읽고, 없으면 기준 파일 `조사결과표`에서 가져옴.
3. 시트별로 **1행 헤더 이름 → 열 번호** 매핑(`get_sheet_header_map`, 이름이 중복되면 첫 열을 씀)을 만들어 규칙을 적용함. 열 순서가 아니라 열 이름에 의존함.
4. 오류는 `add_error()`로 dict를 쌓음. 키: `표본점번호, 파일명, 팀장, 팀원, 시트명, 행번호, 검증규칙, 오류항목, 오류내용, 입력값_상세`. `rule_stats`는 `검증규칙` 문자열 기준으로 셈.
5. 리포트(`build_excel_report_workbook`)는 시트 3개로 구성: `표본점별_검수요약`, `오류_상세내역`(팀장 기준 정렬), `규칙별_발생통계`.

## 검사하는 시트와 규칙 요약

자세한 내용은 `엑셀_시트별_오류검수_규칙.txt`를 봅니다. **규칙을 추가하거나 바꾸면 이 txt 두 개와 README도 함께 고칩니다.**

- **공통**: 파일 열기 실패, 필수 시트(`일반·토지현황조사표`, `임분현황조사표`) 누락.
- **일반·토지현황조사표**: 표본점유형 누락, 기준 좌표와 10m 이상 차이(유형 5 제외), GPS수신상태가 `양호`인지, 조사가능(%)이 25~100 사이 5 단위인지, 조사가능(m)이 0.5 단위인지(유형 5만), 토지유형 13개 합계가 100인지, 소속이 `산림조합중앙회 산림자원조사본부`인지.
- **임분현황조사표**: 도로거리(유형 5면 반드시 0, 그 외는 정수), 표고(정수, 기준값과 10m 미만 차이), 구조물이 없으면 특이사항에 `구조물없음`, 구조물 거리(소수 1자리)·방위각(0~359 정수), 최대 수고 200cm 기준 상층/하층 필수 기재, 상층/하층 종명이 최대 수고 수종과 일치(동률 허용), 덩굴류 층위 기재 금지, 중층 비정상 조합 A/B/C, 교란 6개 항목(0 허용, 인위적=줄기결함 7·가지결함 4 비율, 덩굴=줄기결함 8 비율, ±0.5% 허용), 전체피도 ≥ 각 층 피도 최댓값, 상층·중층·하층 범위(`시작~끝`)가 끊김 없이 이어지는지.
- **임목조사표(임목조사)**: 결함 열은 정수, 유형 5면 방위각·거리는 빈 칸, 그 외에는 흉고직경·본수·수고·방위각은 정수, 거리는 소수 1자리까지.
- **하층임목조사표(임목조사)**: 근원직경·본수·평균수고는 정수.
- **하층임목조사표(군락조사)**: 평균수고·손실률은 정수, 면적은 소수 1자리까지.

### 도메인 관련 주의점
- **표본점유형 `'5'`** 는 여러 규칙에서 예외나 분기가 되는 값입니다. 문자열로 비교하는지 확인합니다.
- **덩굴류**(`VINE_EXACT_SPECIES`, `is_vine_species`: 칡, 담쟁이덩굴, 노박덩굴, 등나무, 머루 등)는 최대 수고 수종 계산과 층위 계산에서 빠집니다.
- 결함 코드는 여러 자리 값 안에 포함된 숫자로 판정합니다(`has_defect_code`, `is_stem_defect_7/8`, `is_branch_defect_4`). 예: `47`에는 7이 포함되고, `14`·`24`에는 가지결함 4가 포함됩니다.
- 숫자 판정에는 `to_float`, `is_valid_integer`, `is_within_one_decimal`, `is_multiple_of_five`, `is_multiple_of_half`, `is_empty_or_zero`를 씁니다. 셀 값은 str/float/int가 섞여 들어오므로 직접 비교하지 말고 헬퍼를 거칩니다.

## 웹 API (`web_app.py`)

| 엔드포인트 | 용도 |
|---|---|
| `POST /api/inspect-batch` | **주 경로.** 브라우저가 업로드 파일을 배치(≤2MB 또는 ≤25개, 동시 2개)로 나눠 보내면 JSON 결과를 돌려줌. 임시 폴더는 바로 삭제 |
| `POST /api/generate-report` | 브라우저가 합친 `{file_summary, errors, rule_stats}`(1MB를 넘으면 gzip)를 받아 메모리에서 xlsx를 만들어 바로 내려줌. 상태를 저장하지 않음 |
| `POST /api/start-inspection` | (로컬) 폴더 경로를 검수하고 `~/Downloads`에 리포트 저장 |
| `POST /api/select-folder`, `/api/open-folder` | (로컬 전용) Tkinter 폴더 선택 창, 탐색기 열기 |
| `GET /api/download-report` | 디스크에 저장된 리포트 다운로드 (로컬 경로용) |
| `POST /api/upload-and-inspect`, `/api/sample-inspection` | 예전 단일 업로드 방식과 샘플 체험용 엔드포인트 (UI 버튼은 제거됨) |

Vercel 제약(요청 4.5MB, 실행 시간 제한, `/tmp`만 쓰기 가능)이 설계에 영향을 줬습니다. 서버에 상태를 남기지 말고,
기준 파일은 `get_cached_ref_loader()`로 프로세스 안에 캐시합니다. 프론트엔드는 비-JSON 응답(413/504)을
`parseJsonResponseSafely()`로 처리하고, 큰 테이블은 `DocumentFragment`로 한 번에 그립니다.

## 데스크탑 설치 앱 (PWA)

배포 주소(https://unfi-error.vercel.app)를 Edge/Chrome에서 '앱 설치'하면 별도 창 앱으로 쓸 수 있습니다.

- `static/manifest.webmanifest`: 앱 이름·아이콘·`display: standalone`. `templates/index.html`의 `<head>`에서 연결합니다.
- `static/js/sw.js`: 서비스 워커. **`/api/` 요청은 절대 캐시하지 않고**, 화면 파일만 네트워크를 먼저 시도한 뒤 실패하면 캐시를 씁니다. 사이트 전체(`/`)를 담당해야 해서 `web_app.py`의 `/sw.js` 경로로 제공합니다.
- 화면 파일(HTML/CSS/JS)의 목록이나 캐시 방식을 바꾸면 `sw.js`의 `CACHE_VERSION`을 올립니다.
- `static/js/app.js`의 `initPwaInstall()`: 서비스 워커를 등록하고, 브라우저가 설치 가능하다고 알려줄 때(`beforeinstallprompt`) 헤더의 설치 버튼을 보여줍니다.
- `static/icons/`: 아이콘 PNG(일반 192/512, maskable 192/512, apple-touch, favicon).

## 생성 파일
`오류_검수_결과*.xlsx`, `오류_분석_결과.xlsx`는 출력물이므로 `.gitignore` 대상입니다(루트에 남아 있는 파일도 커밋하지 않습니다).
검수 대상 수집 단계에서 `~$` 임시 파일과 `오류_검수_결과`가 들어간 파일명은 제외됩니다.
