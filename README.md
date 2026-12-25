# webxl-checksum

공개 웹 페이지의 **HTML 표나 목록을 엑셀(.xlsx) 한 파일로 모으고**, 빠진 행과 중복, 숫자로 읽지 못한 값을 보여 주는 **`검산` 시트**를 함께 만드는 파이썬 스크립트입니다. robots.txt를 지키고, 요청 사이에 쉬고, 로그인하지 않습니다.

[English below](#english)

같은 사람이 만든 도구: [pdf2xlsx-checksum](https://github.com/GeunwooH/pdf2xlsx-checksum) (PDF 표 → 엑셀 + 검산 시트), [xlmerge-checksum](https://github.com/GeunwooH/xlmerge-checksum) (여러 엑셀·CSV 합치기 + 검산 시트)

## 1분 안에 해 보기

저장소에 든 예제 표 페이지(`tests/data/stats-table.html`)를 엑셀로 옮깁니다. 네트워크 수집 없이 저장한 HTML 파일을 읽습니다. 빈 폴더에서 아래 네 줄을 그대로 붙여 넣으세요(macOS·Linux, Python 3.10 이상, git 필요). 맥(M4, Python 3.15, pip 캐시 없음)에서 가상환경 만들기부터 결과 파일까지 5.4초 걸렸습니다(2026-12-23 측정). Windows는 아래 [설치](#설치)의 zip을 쓰세요.

```bash
python3 -m venv .venv
.venv/bin/pip install -q "git+https://github.com/GeunwooH/webxl-checksum@v0.1.3"
curl -sLO https://raw.githubusercontent.com/GeunwooH/webxl-checksum/v0.1.3/tests/data/stats-table.html
.venv/bin/webxl out.xlsx stats-table.html
# 읽음 stats-table.html: 6행 ... "check": "확인 필요"
```

결과의 `확인 필요`는 예제에 일부러 넣은 값(`약 67만`) 때문입니다. 도구가 그 칸을 지우지 않고 이유를 적어 둔 모습입니다. 확인할 칸이 있으면 종료 코드가 1이므로, 스크립트에서 `set -e`로 돌리면 마지막 줄에서 멈춘 것처럼 보이지만 `out.xlsx`는 만들어져 있습니다.

![빈 폴더에서 위 명령을 실행한 결과 엑셀의 앞부분](docs/quickstart.png)

## 누구를 위한 도구인가요

- 통계·공공기관·위키 페이지의 표를 엑셀로 복사해 붙이다가 칸이 밀리거나 숫자가 글자로 들어가서 다시 손보는 사람
- 여러 쪽으로 나뉜 공개 목록(1쪽, 2쪽, … 또는 "다음" 링크)을 한 시트로 모아야 하는 사람
- 모은 뒤 "몇 행을 읽었고 몇 행이 빠졌는지, 합계가 맞는지"를 보여 줘야 하는 사람

이럴 때는 맞지 않습니다: 로그인해야 보이는 페이지, 캡차가 있는 페이지, 유료 기사, 자바스크립트로만 그려지는 표(아래 [한계](#한계)를 보세요). 이 도구는 이런 페이지를 우회하지 않습니다.

## 무엇을 하나요

- 주소 하나를 주면 그 페이지에서 칸이 가장 많은 `<table>`을 읽습니다. `--table 3`이나 `--table "#pop"`처럼 표를 고를 수 있습니다. 브라우저에서 저장한 `.html` 파일도 같은 방식으로 읽습니다.
- 두 줄 이상 머리글(`rowspan`/`colspan`)을 `인구(명) / 2024`처럼 한 줄 열 이름으로 펴고, 위아래로 합쳐진 칸은 각 행에 같은 값을 채웁니다. 두 번째 열부터의 숫자 칸을 이렇게 채운 행에는 이중으로 더해질 수 있다는 `확인 필요` 메모를 붙입니다(값은 바꾸지 않음). 각주 번호(`[1]`)는 지웁니다.
- `9,386,034`, `25 863 502`, `△1,200`, `12.5%`, `7,500원`을 엑셀 숫자로 저장합니다. 열의 80% 이상이 숫자이면 숫자 열로 봅니다. `-`, `…`, `N/a`는 빈 칸으로 둡니다. 전각 숫자(`１，２３４`)도 읽습니다. 천 단위 쉼표가 아닌 쉼표(`1,5`), 각주가 붙은 숫자(`1,2341)`), 두 숫자가 줄바꿈으로 붙은 칸(`1,234<br>567`), `▲1,200`(부호 뜻이 표마다 다름), `5만`·`3억`은 추측하지 않고 "숫자가 아님"으로 표시합니다.
- `(17)`처럼 괄호로 감싼 숫자는 기본으로 `확인 필요`입니다. 회계표에서는 음수지만, 통계표에서는 "따로 센 값"(예: 행정구가 아닌 일반구 17개)일 때가 많아서 도구가 정하지 않습니다. 음수가 맞으면 규칙 파일에 `"paren_negative": true`를 적으세요.
- 첫 칸이 `계`, `합계`, `총계`, `Total`인 행은 데이터에 넣지 않고, 그 합계를 같은 페이지 행을 더한 값과 열마다 비교해 `검산`에 적습니다. 페이지의 합계와 행의 합이 다르면(오래된 합계, 빠진 행, 괄호 값) `확인 필요`입니다.
- 숫자 열인데 숫자로 읽지 못한 값(`약 67만`, `문의`)은 지우지 않고 글자 그대로 두고 `확인 필요` 열에 이유를 적어 빨갛게 칠합니다.
- 모든 값이 같은 행(또는 `dedupe_on`으로 정한 열이 같은 행)은 처음 나온 것만 남깁니다.
- 모든 행에 `원본 페이지`와 `원본 행` 번호를 붙입니다.
- 규칙 파일(`rules.json`)로 쪽 번호 주소(`?page={page}`), "다음" 링크, 목록 항목 선택자를 적으면 여러 쪽을 차례로 모읍니다.

## 수집 예절 (옵션으로 끌 수 없습니다)

- 사이트마다 `robots.txt`를 먼저 읽고, 이 도구(`webxl-checksum`)에게 금지한 주소는 **가져오지 않습니다**. 대신 `검산` 시트와 화면에 "robots.txt가 이 주소 수집을 금지해서 가져오지 않음"이라고 적습니다. robots.txt 서버가 오류(5xx)를 내거나 접속이 안 되면 규칙을 알 수 없으므로 그 사이트는 수집하지 않습니다.
- 같은 사이트에 보내는 요청 사이에 1초 이상 쉽니다. robots.txt에 `Crawl-delay`가 있으면 그 값을 따릅니다. 한 번에 200쪽까지만 읽습니다.
- User-Agent는 `webxl-checksum/<버전> (+https://github.com/GeunwooH/webxl-checksum)`입니다. 사이트 운영자가 누가 왔는지 알 수 있습니다.
- 쿠키를 쓰지 않고 로그인하지 않습니다. 401·403(권한 필요)과 429(요청 과다)를 받으면 다시 시도하지 않고 그 페이지를 건너뜁니다.

이 도구를 쓰더라도 각 사이트의 이용약관과 저작권(예: 위키백과는 CC BY-SA 4.0)은 직접 확인해야 합니다.

## 설치

**파이썬 없이 Windows에서:** [릴리스](https://github.com/GeunwooH/webxl-checksum/releases/latest)의 `webxl-<버전>-windows-x64.zip`을 풀고 `collect-here.bat`을 두 번 눌러 주소를 붙여 넣으면 같은 폴더에 `수집결과.xlsx`가 생깁니다. 서명하지 않은 exe라 SmartScreen 경고가 뜰 수 있습니다. 함께 올린 `.sha256` 값과 `Get-FileHash` 결과가 같은지 확인한 뒤 **추가 정보 → 실행**을 누르세요. [docs/windows.md](docs/windows.md)에 정리했습니다.

파이썬으로 쓰려면 3.10 이상이 필요합니다. 아직 PyPI에는 올리지 않았고 GitHub 태그에서 바로 설치합니다.

```bash
pip install "git+https://github.com/GeunwooH/webxl-checksum@v0.1.3"
webxl 결과.xlsx "https://ko.wikipedia.org/wiki/대한민국의_행정_구역"
```

clone해서 쓸 수도 있습니다.

```bash
git clone https://github.com/GeunwooH/webxl-checksum.git
cd webxl-checksum
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt
.venv/bin/python webxl.py 결과.xlsx tests/data/stats-table.html
```

## 사용법

```bash
webxl 결과.xlsx https://example.go.kr/stats/table.html              # 칸이 가장 많은 표
webxl 결과.xlsx https://example.go.kr/stats/table.html --table 2    # 두 번째 표
webxl 결과.xlsx 저장한페이지.html --table "table.wikitable"          # CSS 선택자로 고르기
webxl 결과.xlsx --rules rules.json                                   # 여러 쪽, 목록 페이지
python webxl.py 결과.xlsx tests/data/stats-table.html --labels en    # 저장소에서 영어 라벨로 실행
```

기본값은 한국어(`--labels ko`)입니다. `--labels en`을 쓰면 시트 이름이 `Data`, `Checksum`으로 바뀌고, 도구가 덧붙이는 열 이름(`Source page`, `Source row`, `Check`)과 검산 항목이 영어로 표시됩니다. 원본 표의 열 이름과 값, 페이지별 메모, JSON 요약은 바뀌지 않습니다.

규칙 파일 예시입니다. 쓸 수 있는 키는 `sources`, `pages`, `next`, `max_pages`, `table`, `item`, `fields`, `numbers`, `dedupe_on`, `paren_negative`, `delay_sec`이고, 모르는 키가 있으면 수집을 시작하기 전에 멈춥니다.

```json
{
  "pages": {"url": "https://example.com/list?page={page}", "from": 1, "to": 5},
  "item": "li.item",
  "fields": {"상품": "a.name", "주소": "a.name@href", "가격": "span.price"},
  "numbers": ["가격"],
  "dedupe_on": ["주소"],
  "delay_sec": 2
}
```

- `pages`는 쪽 번호가 들어간 주소, `next`는 "다음" 링크의 CSS 선택자(`"a.next"`)입니다. 둘 중 하나만 써도 됩니다.
- `item`과 `fields`를 쓰면 표 대신 목록을 읽습니다. `"a.name@href"`처럼 `@` 뒤에 속성 이름을 적으면 글자 대신 그 속성(링크는 전체 주소)을 가져옵니다.
- `numbers`를 적으면 자동 판단 대신 그 열만 숫자로 읽습니다.
- `tests/data/list-rules.json`이 저장한 두 쪽(`list-1.html` → "다음" → `list-2.html`)을 읽는 예제입니다.

종료 코드: 0 = 모든 페이지를 읽었고 검산이 모두 OK, 1 = 엑셀은 만들었지만 `검산` 시트에 확인할 곳이 있음(건너뛴 페이지, 숫자로 못 읽은 값), 2 = 엑셀을 만들지 못함(입력 오류, 모든 페이지 금지·실패).

## 결과 엑셀

| 시트 | 내용 |
|---|---|
| `데이터` | 모은 행, 맨 뒤에 `원본 페이지`, `원본 행`, `확인 필요` |
| `검산` | 페이지별 읽은 행·중복·데이터 시트 행·숫자로 못 읽은 행, 숫자 열마다 읽은 값 합계 - 중복 합계 = 데이터 시트 합계 대조와 엑셀 `SUM` 수식, 페이지에 적힌 합계 행과 행을 더한 값의 차이, 확인 항목 OK/확인 필요, 숫자로 못 읽은 값 목록, 수집 방식(User-Agent, 간격) |

예: [tests/data/stats-table.html](tests/data/stats-table.html)(합성 6행, 중복 1, `약 67만` 1개)을 넣으면 `데이터` 5행, `검산`의 "읽은 행 = 중복 + 합계 행 + 데이터 시트 행"이 `6 = 1 + 0 + 5 OK`, "숫자로 못 읽은 행"이 `1 확인 필요`로 나오고 종료 코드는 1입니다.

## 한계

- 자바스크립트가 나중에 그리는 표는 받은 HTML에 없어서 읽지 못합니다. 브라우저에서 페이지를 연 뒤 "다른 이름으로 저장"한 `.html`을 넣으면 읽을 수 있는 경우가 많습니다. 로그인해야 보이는 페이지는 저장해서 넣지 마세요. 이 도구의 목적은 공개 페이지입니다.
- 브라우저 데모는 없습니다. 다른 사이트의 페이지를 브라우저 안에서 가져오는 것은 CORS 때문에 막혀 있어서, pdf2xlsx·xlmerge처럼 Pyodide 데모를 만들 수 없습니다. 명령줄이나 Windows exe로 써 주세요.
- 숫자 열 판단은 어림입니다. 연도(`2024`)나 코드만 있는 열도 숫자 열이 될 수 있습니다. 결과가 이상하면 규칙 파일의 `numbers`로 열을 정하세요.
- 쪽마다 열 이름이 달라지면 첫 쪽과 다른 쪽은 넣지 않고 `검산`에 적습니다.

## 후원 / Sponsor

GitHub Sponsors로 이 도구의 유지보수를 후원할 수 있습니다: https://github.com/sponsors/GeunwooH

- 월 후원: 버그·읽지 못하는 양식 이슈에 우선 대응합니다(이슈 제목 앞에 `[sponsor]`).
- 일회 후원: 공개해도 되는 파일 한 묶음을 변환하고 원본 합계 대조표를 붙여 이슈 댓글로 돌려드립니다. 비공개 문서는 공개 이슈에 올리지 마세요.

## 시험

```bash
.venv/bin/pip install pytest
.venv/bin/python -m pytest -q              # 네트워크 없이 저장한 페이지와 가짜 응답으로 시험
.venv/bin/python tests/regression/check.py # 저장한 공개 페이지 8가지를 직전 릴리스 결과와 셀 단위로 비교
```

`tests/regression/pages/`는 한국어 위키백과 문서 두 개(대한민국의 인구, 대한민국의 행정 구역)의 `table.wikitable` 부분만 2026-12-22에 저장한 것입니다. 위키백과 기여자들의 글이며 [CC BY-SA 4.0](https://creativecommons.org/licenses/by-sa/4.0/)을 따릅니다. 파일 머리의 주석에 원본 주소가 있습니다. 이 파일들은 MIT 라이선스 대상이 아닙니다.

감사: [@Eljees](https://github.com/Eljees) (시트 이름과 라벨 영어 옵션 `--labels en`, [#5](https://github.com/GeunwooH/webxl-checksum/pull/5))

## 라이선스

MIT (`tests/regression/pages/`는 위 CC BY-SA 4.0)

---

## English

**Try it in a minute** (saved HTML table → xlsx): run the four lines under [1분 안에 해 보기](#1분-안에-해-보기) in an empty folder; measured 5.4 s on a Mac from an empty folder with no pip cache.

**webxl-checksum** collects an HTML table (or a paginated list) from public web pages into one Excel workbook and adds a **`검산` (checksum) sheet**: rows read per page, duplicates removed, rows kept, values that did not parse as numbers, and per-column sums (read − duplicates = data sheet) with an Excel `SUM` formula next to them.

**Polite by design, not configurable:** it reads `robots.txt` for every host and refuses any URL disallowed for `webxl-checksum` (the page is listed on the checksum sheet with the reason, never fetched); a robots.txt that errors (5xx) or cannot be reached means the host is skipped. At least 1 second between requests to a host (or the robots.txt `Crawl-delay`), at most 200 pages per run, a User-Agent naming the tool and this repository, no cookies, no login, no retry on 401/403/429. It never bypasses captchas or paywalls. You are still responsible for each site's terms and licence.

```bash
pip install "git+https://github.com/GeunwooH/webxl-checksum@v0.1.3"
webxl out.xlsx https://en.wikipedia.org/wiki/List_of_countries_by_population_(United_Nations)
webxl out.xlsx saved-page.html --table 2        # pick a table by number or CSS selector
webxl out.xlsx --rules rules.json               # pages={page}, a "next" link, list items + fields
```

Workbook labels default to Korean (`--labels ko`). From a source checkout, run `python webxl.py out.xlsx tests/data/stats-table.html --labels en` for English sheet names (`Data`, `Checksum`), added columns (`Source page`, `Source row`, `Check`) and checksum labels. Source headers and values, page notes and the JSON summary stay unchanged. The example reports `6 = 1 + 0 + 5` for “Rows read = duplicates + total rows + data rows” and exits with code 1 because `약 67만` needs a check.

Multi-row headers are flattened (`Population / 2024`), row/colspans are filled (a number repeated from a rowspan cell outside the first column is flagged as a possible double count, value unchanged), footnote markers are dropped. `1,234`, `25 863 502`, `△1,200`, `12.5%` become numbers; values that do not parse stay as text, highlighted, with the reason. A parenthesised number such as `(17)` is flagged rather than guessed (negative in accounts, a separate count in many statistics tables); set `"paren_negative": true` in the rules file when it means negative. A row whose first cell is `계`/`합계`/`전국`/`Total` is kept out of the data and its figures are compared with the sum of that page's rows on the checksum sheet; a `소계` row is compared with the rows since the previous `소계` and is not counted twice. A total that cannot be read as a number is marked 확인 필요, never OK. Comma that is not a thousands group (`1,5`), a footnote glued to a number (`1,2341)`), two numbers split by `<br>`, `▲1,200` (sign means increase or decrease depending on the table), and `5만`/`3억` are flagged, not guessed. A Latin charset label (server default ISO-8859-1) never wins over utf-8/cp949. Exit codes: 0 all OK, 1 workbook written but something to check, 2 nothing written.

Windows without Python: download `webxl-<version>-windows-x64.zip` from [Releases](https://github.com/GeunwooH/webxl-checksum/releases/latest), check its SHA-256 against the `.sha256` file, run `collect-here.bat` and paste a URL (or drop a saved `.html` on it). See [docs/windows.md](docs/windows.md).

**No browser demo:** fetching other sites from a browser page is blocked by CORS, so unlike pdf2xlsx and xlmerge there is no Pyodide demo. Tables drawn by JavaScript are not in the HTML; save the page from your browser and pass the `.html` file.

Tests run offline: `pytest -q` uses saved pages and a fake HTTP layer; `tests/regression/check.py` compares 8 saved-page cases cell by cell with the previous release. The saved Korean Wikipedia tables in `tests/regression/pages/` are CC BY-SA 4.0 (source URL in each file), not MIT.

Sponsor: you can sponsor maintenance on GitHub Sponsors (https://github.com/sponsors/GeunwooH). Monthly sponsors get priority on issues (prefix the title with `[sponsor]`); a one-time tier converts one set of shareable files with a source-total checksum sheet, returned as an issue comment. Do not post private documents in a public issue.

Thanks: [@Eljees](https://github.com/Eljees) (English sheet names and labels with `--labels en`, [#5](https://github.com/GeunwooH/webxl-checksum/pull/5))

Licence: MIT.
