# 기여 안내 / Contributing

고맙습니다. 작은 수정도 환영합니다. 처음이라면 [`good first issue`](https://github.com/GeunwooH/webxl-checksum/issues?q=is%3Aissue+is%3Aopen+label%3A%22good+first+issue%22) 라벨이 붙은 이슈부터 보세요.

## 개발 환경

파이썬 3.10 이상이 필요합니다.

```bash
git clone https://github.com/GeunwooH/webxl-checksum.git
cd webxl-checksum
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt pytest
.venv/bin/python -m pytest -q
.venv/bin/python tests/regression/check.py
```

## 바꿀 때 지킬 것

- 코드는 `webxl.py` 한 파일에 있습니다. 새 의존성은 꼭 필요할 때만 추가해 주세요.
- 시험은 네트워크에 접속하지 않습니다. 새 경우는 `tests/data/`에 작은 HTML을 직접 쓰거나, 접속이 필요한 동작은 `tests/test_webxl.py`의 `FakeWeb`처럼 `http_get`을 바꿔 끼워 시험해 주세요. 그 시험은 고치기 전 코드에서 실패해야 합니다.
- **수집 예절은 약속입니다.** robots.txt 확인, 1초 이상 간격, User-Agent, 로그인·쿠키 없음, 401/403/429 재시도 없음을 끄거나 약하게 만드는 옵션은 받지 않습니다. 캡차·유료벽 우회, 로그인 자동화, 프록시 돌리기, User-Agent 위장도 받지 않습니다.
- 검산 결과(`OK`/`확인 필요`)도 약속입니다. 확신할 수 없는 값을 `OK`로 만드는 변경은 받지 않습니다.
- README의 한국어·영어 설명을 함께 고쳐 주세요. 한쪽만 써도 괜찮고, 나머지는 제가 채웁니다.
- CI(GitHub Actions)가 Ubuntu와 Windows, 파이썬 3.10과 3.13에서 시험을 돌립니다. PR에서는 회귀 검사(`tests/regression/check.py`)도 돕니다. `tests/regression/cases.json`의 8가지(저장한 위키백과 표, 합성 페이지)를 직전 릴리스 태그의 `webxl.py`와 지금 코드로 돌려 셀 하나라도 다르면 실패합니다. 기본 출력을 바꾸는 것이 목적인 PR이면 본문에 그렇다고 적어 주세요.
- 회귀용 공개 페이지를 새로 넣을 때는 라이선스가 재배포를 허락하는지 확인하고, 파일 머리 주석에 원본 주소·저장 날짜·라이선스를 적어 주세요.

## 첫 기여자 체크리스트 (PR을 열기 전에)

- [ ] `pytest -q`와 `python tests/regression/check.py`가 내 컴퓨터에서 통과했다.
- [ ] 동작을 바꿨다면 고치기 전 코드에서 실패하는 시험을 하나 넣었다.
- [ ] 시험이 인터넷에 접속하지 않는다.
- [ ] 수집 예절(robots.txt, 간격, User-Agent, 로그인 없음)을 건드리지 않았다.
- [ ] `.github/workflows/`를 고치지 않았다(워크플로 변경은 관리자가 따로 합니다).
- [ ] PR 본문에 무엇을 왜 바꿨는지, 어떤 페이지(또는 저장한 파일)로 확인했는지 적었다.

## 첫 기여자 PR의 CI를 승인하기 전에 관리자가 확인하는 것

첫 기여자의 PR은 제가 CI 실행을 승인해야 돕니다. 승인 전에 diff를 한 줄씩 읽고 아래를 확인합니다.

- `webxl.py` 밖에서 새로 네트워크에 접속(`socket`, `urllib`, `requests` 등)하거나 `subprocess`·`os.system`을 부르지 않는지. 
- `Fetcher`, `http_get`, `UA`, `MIN_DELAY`, `MAX_PAGES`를 바꿨다면 수집 예절이 약해지지 않았는지.
- 새 의존성(`requirements.txt`, `pyproject.toml`)이 없는지. 있으면 이유가 본문에 있는지.
- `.github/workflows/` 파일을 고치지 않았는지.
- 새 시험이 고치기 전 코드에서 실패하고 고친 뒤 통과하는지(제가 새 venv에서 `pytest`와 `tests/regression/check.py`를 직접 돌립니다).

`main`은 보호되어 있어 `test`와 `regression` 체크가 통과해야만 병합됩니다.

## 버그 신고

어떤 페이지에서 어떤 결과가 나왔는지(명령, 출력, 공개 페이지 주소)를 적어 주세요. 로그인해야 보이는 페이지나 개인정보가 든 파일은 올리지 마세요.

---

## English

Thanks, small fixes are welcome. Setup: Python 3.10+, `pip install -r requirements.txt pytest`, `python -m pytest -q`, `python tests/regression/check.py`.

- All code lives in `webxl.py`; avoid new dependencies unless needed.
- Tests never touch the network: add a small HTML file under `tests/data/`, or swap `http_get` like `FakeWeb` in `tests/test_webxl.py`. A behaviour change needs a test that fails on the old code.
- **The fetching rules are a promise.** PRs that disable or weaken robots.txt checks, the 1-second delay, the User-Agent, or the no-login/no-cookie/no-retry rules are not accepted, nor are captcha or paywall bypasses, login automation, proxy rotation or User-Agent spoofing.
- Never turn an uncertain value into `OK` on the checksum sheet.
- CI runs on Ubuntu and Windows with Python 3.10 and 3.13; pull requests also run the regression check (8 saved-page cases compared cell by cell with the latest release tag).
- New regression pages need a licence that allows redistribution and a header comment with source URL, date and licence.

**First-time contributor checklist:** tests and the regression check pass locally; a behaviour change comes with a test that fails before it; tests are offline; fetching rules untouched; no changes under `.github/workflows/`; the description says what changed, why, and which page you checked.

**Before approving CI for a first-time contributor** I read the diff line by line: no new network or subprocess calls outside `webxl.py`; any change to `Fetcher`, `http_get`, `UA`, `MIN_DELAY`, `MAX_PAGES` keeps the rules at least as strict; no new dependencies without a reason; no workflow changes; the new test fails on the old code (I rerun both checks in a fresh venv). `main` is protected: `test` and `regression` must pass before a merge.
