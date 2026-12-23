#!/usr/bin/env python3
"""webxl-checksum: 공개 웹 페이지의 HTML 표나 목록을 모아 검산 시트가 붙은 엑셀 한 파일로 만든다.

usage:
  webxl OUT.xlsx URL_OR_HTML [URL_OR_HTML ...] [--table N|CSS] [--rules rules.json] [--labels ko|en]
  webxl OUT.xlsx --rules rules.json            (페이지 목록·다음 쪽 규칙을 규칙 파일에 적은 경우)

Fetching rules (never relaxed by any option):
  * robots.txt is read for every host; a disallowed page is refused and reported, never fetched.
  * at least 1 second between requests to the same host (more if robots.txt asks via Crawl-delay).
  * a clear User-Agent naming this tool and its homepage; no cookies, no login, no retries on 401/403/429.
  * at most 200 pages per run.
Exit codes: 0 = all pages read and every check OK, 1 = workbook written but the 검산 sheet shows
something to check (refused or failed pages, values that did not parse), 2 = nothing could be written.
"""
import argparse
import io
import json
import re
import sys
import time
import urllib.error
import urllib.request
import urllib.robotparser
from pathlib import Path
from urllib.parse import quote, urljoin, urlparse

from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

__version__ = "0.1.3"
HOMEPAGE = "https://github.com/GeunwooH/webxl-checksum"
UA = f"webxl-checksum/{__version__} (+{HOMEPAGE})"
UA_TOKEN = "webxl-checksum"
MIN_DELAY = 1.0
MAX_PAGES = 200
BOLD = Font(bold=True)
RED = PatternFill("solid", fgColor="FFC7CE")
OK, CHECK = "OK", "확인 필요"


class InputError(Exception):
    pass


def to_ascii_url(url):
    p = urlparse(url)
    return p._replace(netloc=p.netloc.encode("idna").decode("ascii"),
                      path=quote(p.path, safe="/%:@!$&'()*+,;=-._~"),
                      query=quote(p.query, safe="=&%:@!$'()*+,;/?-._~")).geturl()


def http_get(url):
    url = to_ascii_url(url)
    req = urllib.request.Request(url, headers={"User-Agent": UA, "Accept": "text/html,text/plain;q=0.9,*/*;q=0.5"})
    try:
        with urllib.request.urlopen(req, timeout=30) as r:
            return r.status, r.read(), r.headers.get_content_charset()
    except urllib.error.HTTPError as e:
        return e.code, b"", None


sleep = time.sleep
clock = time.monotonic


class Fetcher:
    """Reads robots.txt once per host, refuses disallowed pages and keeps a delay between requests."""

    def __init__(self, delay=MIN_DELAY):
        self.delay = max(MIN_DELAY, float(delay))
        self.robots = {}
        self.last = {}

    def _wait(self, host, extra=0.0):
        gap = max(self.delay, extra)
        if host in self.last:
            left = gap - (clock() - self.last[host])
            if left > 0:
                sleep(left)
        self.last[host] = clock()

    def robots_for(self, url):
        """Return (parser or None, note). None means robots.txt could not be read safely: refuse."""
        p = urlparse(url)
        base = f"{p.scheme}://{p.netloc}"
        if base not in self.robots:
            self._wait(p.netloc)
            try:
                status, body, _ = http_get(base + "/robots.txt")
            except Exception as e:
                self.robots[base] = (None, f"robots.txt를 읽지 못함({type(e).__name__})")
                return self.robots[base]
            rp = urllib.robotparser.RobotFileParser()
            if status >= 500:
                self.robots[base] = (None, f"robots.txt 서버 오류 HTTP {status}")
                return self.robots[base]
            if status >= 400:  # RFC 9309: an unavailable robots.txt (4xx) means no restrictions
                rp.parse([])
                note = f"robots.txt 없음(HTTP {status}), 제한 없음으로 처리"
            else:
                rp.parse(body.decode("utf-8", "replace").splitlines())
                note = "robots.txt 확인"
            self.robots[base] = (rp, note)
        return self.robots[base]

    def get(self, url):
        """Return (html text, None) or (None, reason). Never fetches a page robots.txt disallows."""
        rp, note = self.robots_for(url)
        if rp is None:
            return None, f"수집 안 함: {note}"
        if not rp.can_fetch(UA_TOKEN, url):
            return None, "robots.txt가 이 주소 수집을 금지해서 가져오지 않음"
        crawl = rp.crawl_delay(UA_TOKEN) or 0
        self._wait(urlparse(url).netloc, float(crawl))
        try:
            status, body, charset = http_get(url)
        except Exception as e:
            return None, f"접속 실패: {type(e).__name__}: {e}"
        if status in (401, 403):
            return None, f"HTTP {status}: 로그인이나 권한이 필요한 페이지라 수집하지 않음"
        if status == 429:
            return None, "HTTP 429: 사이트가 요청을 줄여 달라고 해서 멈춤"
        if status >= 400:
            return None, f"HTTP {status}"
        return decode(body, charset), None


LATIN = {"iso-8859-1", "latin-1", "latin1", "windows-1252", "cp1252", "us-ascii", "ascii"}


def decode(body, charset=None):
    m = re.search(rb"<meta[^>]+charset=[\"']?([\w-]+)", body[:4096], re.I)
    labels = [e for e in (charset, m and m.group(1).decode("ascii")) if e]
    latin = [e for e in labels if e.lower() in LATIN]  # often a server default: decodes any bytes, so only a last resort
    for enc in [e for e in labels if e not in latin] + ["utf-8", "cp949"] + latin:
        try:
            return body.decode(enc)
        except (LookupError, UnicodeDecodeError):
            continue
    return body.decode("utf-8", "replace")


def is_url(s):
    return urlparse(str(s)).scheme in ("http", "https")


def read_source(src, fetcher):
    if is_url(src):
        return fetcher.get(src)
    p = Path(src)
    if not p.is_file():
        return None, "파일이 없음"
    return decode(p.read_bytes()), None


class Cell(str):
    """Cell text that remembers how it was read."""
    multi = False  # several numbers in one cell (<br>, nested table, <sup> mark): never one number
    spread = False  # a copy of a cell that spans columns (colspan): the value stands in this column only by repetition


def clean_text(el):
    for junk in el.select("sup.reference, style, script, .sortkey, [style*='display:none']"):
        junk.decompose()
    for br in el.find_all("br"):
        br.replace_with(" ")
    return re.sub(r"\s+", " ", el.get_text(" ")).strip()


def close_omitted_tags(table):
    """HTML lets </td>, </th> and </tr> be left out; html.parser then nests the next cell or row inside the open one."""
    def own(el):  # not an element of a table nested in a cell
        return el.find_parent("table") is table

    for el in table.find_all(["tr", "td", "th"]):
        if own(el):
            inner = ["tr"] if el.name == "tr" else ["tr", "td", "th"]
            while (d := next((d for d in el.find_all(inner) if own(d)), None)) is not None:
                el.insert_after(d.extract())


def is_hidden(el):
    """Rows the browser does not show: a hidden attribute or display:none on the row, its section or the table."""
    return any(a.has_attr("hidden") or re.search(r"display\s*:\s*none", a.get("style") or "", re.I)
               for a in [el, *el.find_parents(["thead", "tbody", "tfoot", "table"])])


def table_grid(table):
    close_omitted_tags(table)
    rows = [tr for tr in table.find_all("tr") if tr.find_parent("table") is table and not is_hidden(tr)]
    grid, pending, th_only, copied = [], {}, [], []
    header_rows = 0
    for ri, tr in enumerate(rows):
        cells = tr.find_all(["td", "th"], recursive=False)
        row, ci, spanned = [], 0, set()
        # a header row may have an empty <td> in its corner: <td></td><th>2023</th><th>2024</th>
        corner = len(cells) > 1 and cells[0].name == "td" and not clean_text(cells[0])
        is_header = bool(cells) and all(c.name == "th" for c in cells[corner:]) and (tr.find_parent("thead") is not None
                                                                                      or ri == header_rows)
        for c in cells + [None]:
            while ci in pending:
                text, left = pending[ci]
                row.append(text)
                spanned.add(ci)
                if left > 1:
                    pending[ci] = (text, left - 1)
                else:
                    del pending[ci]
                ci += 1
            if c is None:
                break
            text = Cell(clean_text(c))
            strings = list(c.stripped_strings)
            text.multi = len(strings) > 1 and all(to_number(s, True) is not None for s in strings)
            span = _int(c.get("colspan"), 1)
            down = _int(c.get("rowspan"), 1)
            for k in range(span):
                if k:
                    text = Cell(text)
                    text.multi, text.spread = text.multi, True
                row.append(text)
                if down > 1:
                    pending[ci] = (text, down - 1)
                ci += 1
        if not any(row):
            continue
        if is_header and header_rows == len(grid):
            header_rows += 1
        grid.append(row)
        th_only.append(bool(cells) and all(c.name == "th" for c in cells))
        copied.append(spanned)
    width = max((len(r) for r in grid), default=0)
    # copied[i]: columns of row i filled from a rowspan cell above (the value is the one above, repeated)
    return [r + [""] * (width - len(r)) for r in grid], header_rows, th_only, copied


def _int(v, default):
    try:
        return max(1, min(int(str(v).strip()), 1000))
    except (TypeError, ValueError):
        return default


def header_names(grid, header_rows):
    if header_rows == 0:
        return [f"열{i + 1}" for i in range(len(grid[0]))] if grid else []
    names = []
    for ci in range(len(grid[0])):
        parts = []
        for r in grid[:header_rows]:
            if r[ci] and (not parts or parts[-1] != r[ci]):
                parts.append(r[ci])
        names.append(" / ".join(parts) or f"열{ci + 1}")
    seen = {}
    for i, n in enumerate(names):
        if n in seen:
            seen[n] += 1
            names[i] = f"{n} ({seen[n]})"
        else:
            seen[n] = 1
    return names


def choose_table(soup, which):
    tables = soup.find_all("table")
    if not tables:
        return None, "표(<table>)가 없음"
    if which is None:
        best = max(tables, key=lambda t: len(t.find_all(["td", "th"])))
        return best, None
    if re.fullmatch(r"\d+", str(which)):
        n = int(which)
        if not 1 <= n <= len(tables):
            return None, f"{n}번째 표가 없음(이 페이지의 표는 {len(tables)}개)"
        return tables[n - 1], None
    t = soup.select_one(str(which))
    if t is None or t.name != "table":
        t = t.find("table") if t is not None else None
    return (t, None) if t is not None else (None, f"선택자 {which!r}에 맞는 표가 없음")


def unread_parts(soup, table, explicit):
    """What the page holds beyond the table that was read: rows outside any table, the same table repeated (a split
    data set), numbers in elements outside every table (a div grid). Each is data that would be dropped silently."""
    out = []
    stray = [tr for tr in soup.find_all("tr") if tr.find_parent("table") is None]
    if stray:
        out.append(f"표 밖에 남은 행 {len(stray)}개")
    head = lambda t: [clean_text(c) for c in (t.find("tr") or t).find_all(["td", "th"])]
    same = [t for t in soup.find_all("table") if t is not table and t.find_parent("table") is None and head(t) == head(table)]
    if same and not explicit:
        out.append(f"머리글이 같은 다른 표 {len(same)}개")
    loose = [e for e in soup.find_all(True) if not e.find(True) and e.name not in ("td", "th", "tr", "style", "script", "title")
             and e.find_parent("table") is None and to_number(clean_text(e), True) is not None]
    if len(loose) >= 4:
        out.append(f"표 밖의 숫자 {len(loose)}개")
    return out


def pick(node, sel, page_url):
    """'css@attr' -> attribute (href/src resolved to an absolute URL), 'css' -> text, '@attr' -> own attribute."""
    css, _, attr = sel.partition("@")
    el = node.select_one(css) if css else node
    if el is None:
        return None
    if attr:
        v = el.get(attr)
        if isinstance(v, list):
            v = " ".join(v)
        return urljoin(page_url, v) if v and attr in ("href", "src") else v
    return clean_text(el)


FULLWIDTH = str.maketrans("０１２３４５６７８９，．", "0123456789,.")
_N = r"(?:[0-9]{1,3}(?:,[0-9]{3})+|[0-9]+)(?:\.[0-9]+)?"  # commas only as exact thousands groups: '1,5' or '12,34' are not 15 / 1234
# ▲ (a decrease in budgets, an increase in statistics) and 만/억 (a x10^4 / x10^8 scale) are left unparsed so they get checked
NUM = re.compile(rf"^(?:\(\s*[₩$€£¥]?\s*{_N}\s*\)|[△▽▼+\-−–－‐‑‒]?\s*[₩$€£¥]?\s*{_N})\s*(%|원|명|개|건|가구|세|km²|㎢)?$")


def to_number(v, paren_negative=False):
    if v is None or getattr(v, "multi", False):
        return None
    s = str(v).translate(FULLWIDTH).strip()
    s = re.sub(r"(?<=\d)[ \u00a0\u2009\u202f](?=\d{3}(?!\d))", "", s)
    if not s or not NUM.match(s):
        return None
    if s[0] == "(" and not paren_negative:  # '(17)' may be a negative amount or a count shown apart: ask
        return None
    neg = s[0] in "(△▽▼−–-－‐‑‒"  # △/▽/▼ mark decreases in Korean statistics
    digits = re.sub(r"[^0-9.]", "", s)
    n = float(digits)
    n = int(n) if n.is_integer() and "." not in digits else n
    return -n if neg else n


TOTAL_LABELS = {"계", "합계", "총계", "전체합계", "전국", "Total", "TOTAL", "total", "Sum"}
SUBTOTAL_LABELS = {"소계", "Subtotal"}
SUM_LABELS = TOTAL_LABELS | SUBTOTAL_LABELS
# a label that reads like a total but is not in the list (총합, Grand Total, 합 계(명)): the row stays data, but is flagged
TOTAL_LIKE = re.compile(r"^(?:총|전체|grand|overall)?(?:합계|총계|합|계|total|sum|subtotal|소계)(?:\(.*\)|\[.*\])?$", re.I)
EMPTY = {"", "-", "–", "—", "…", "x", "X", "n/a", "N/A", "N/a", "— N/a", "– N/a", "- N/a"}


def numeric_columns(names, rows, forced=None):
    if forced is not None:
        unknown = [c for c in forced if c not in names]
        if unknown:
            raise InputError(f"numbers에 적은 열이 표에 없습니다: {', '.join(unknown)} (있는 열: {', '.join(names)})")
        return list(forced)
    out = []
    for i, n in enumerate(names):
        vals = [r[i] for r in rows if r[i] not in EMPTY]
        if len(vals) >= 2 and sum(to_number(v, True) is not None for v in vals) >= 0.8 * len(vals):
            out.append(n)
    return out


def load_rules(path):
    try:
        rules = json.loads(Path(path).read_text(encoding="utf-8-sig"))
    except FileNotFoundError:
        raise InputError(f"규칙 파일이 없습니다: {path}")
    except json.JSONDecodeError as e:
        raise InputError(f"규칙 파일 JSON 오류: {path} {e.lineno}행 {e.colno}열: {e.msg}")
    if not isinstance(rules, dict):
        raise InputError("규칙 파일은 { ... } 객체여야 합니다")
    known = {"sources", "pages", "next", "max_pages", "table", "item", "fields", "numbers", "dedupe_on",
             "paren_negative", "delay_sec", "_comment"}
    extra = sorted(set(rules) - known)
    if extra:
        raise InputError(f"규칙 파일에 모르는 키가 있습니다: {', '.join(extra)} (쓸 수 있는 키: {', '.join(sorted(known))})")
    if "item" in rules and not isinstance(rules.get("fields"), dict):
        raise InputError("item을 쓰면 fields도 {\"열 이름\": \"CSS 선택자\"} 형태로 적어야 합니다")
    base = Path(path).resolve().parent
    rules["sources"] = [s if is_url(s) else str(base / s) for s in rules.get("sources", [])]
    return rules


def page_list(sources, rules):
    pages = list(sources) + list(rules.get("sources", []))
    spec = rules.get("pages")
    if spec:
        if "{page}" not in spec.get("url", ""):
            raise InputError("pages.url에 쪽 번호 자리 {page}가 있어야 합니다")
        a, b = int(spec.get("from", 1)), int(spec["to"])
        if b - a + 1 > MAX_PAGES:
            raise InputError(f"한 번에 {MAX_PAGES}쪽까지만 수집합니다(요청 {b - a + 1}쪽)")
        pages += [spec["url"].replace("{page}", str(n)) for n in range(a, b + 1)]
    if not pages:
        raise InputError("수집할 주소가 없습니다. 주소나 저장한 .html 파일을 적거나 규칙 파일에 sources/pages를 적으세요")
    return pages


def extract(html, page, rules, table_opt):
    soup = BeautifulSoup(html, "html.parser")
    if "item" in rules:
        names = list(rules["fields"])
        items = soup.select(rules["item"])
        rows = [["" if (v := pick(it, s, str(page))) is None else v for s in rules["fields"].values()] for it in items]
        return names, rows, list(range(1, len(rows) + 1)), soup, None, [set() for _ in rows], False
    table, err = choose_table(soup, table_opt if table_opt is not None else rules.get("table"))
    if table is None:
        return [], [], [], soup, err, [], False
    grid, hr, th_only, copied = table_grid(table)
    unread = unread_parts(soup, table, table_opt is not None or rules.get("table") is not None)
    names = header_names(grid, hr)
    keep = [(i + 1, grid[i]) for i in range(hr, len(grid)) if not th_only[i]]
    dropped = len(grid) - hr - len(keep)
    note = f"머리글 칸(<th>)만 있는 행 {dropped}개는 데이터가 아니라서 넣지 않음" if dropped else None
    # a <th>-only row holding numbers may be data: it is not put in, so the 검산 sheet must ask
    numeric = [i + 1 for i in range(hr, len(grid)) if th_only[i] and any(to_number(v, True) is not None for v in grid[i][1:])]
    if numeric:
        note += f"; 숫자가 든 행(원본 행 {', '.join(map(str, numeric))})이 데이터인지 확인 필요"
    if unread:
        note = "; ".join(filter(None, [note, "읽지 않은 부분이 있어 확인 필요: " + ", ".join(unread)]))
    return names, [r for _, r in keep], [i for i, _ in keep], soup, note, [copied[i - 1] for i, _ in keep], bool(numeric or unread)


def next_page(soup, page, rules):
    sel = rules.get("next")
    if not sel:
        return None
    v = pick(soup, sel if "@" in sel else sel + "@href", str(page))
    if not v:
        return None
    if is_url(page) or is_url(v):
        return urljoin(page, v)
    return str((Path(page).parent / v).resolve())


def log_err(msg):
    print(msg, file=sys.stderr)


def collect(sources, rules, table_opt=None, fetcher=None, log=log_err):
    fetcher = fetcher or Fetcher(rules.get("delay_sec", MIN_DELAY))
    queue = page_list(sources, rules) if (sources or rules.get("sources") or rules.get("pages")) else []
    if not queue:
        raise InputError("수집할 주소가 없습니다. 주소나 저장한 .html 파일을 적거나 규칙 파일에 sources/pages를 적으세요")
    limit = min(int(rules.get("max_pages", MAX_PAGES)), MAX_PAGES)
    pages, names, seen_pages = [], None, set()
    while queue and len(pages) < limit:
        page = queue.pop(0)
        if page in seen_pages:
            continue
        seen_pages.add(page)
        html, why = read_source(page, fetcher)
        rec = {"page": page, "status": OK, "note": "", "rows": [], "lines": [], "copied": []}
        pages.append(rec)
        if html is None:
            rec.update(status=CHECK, note=why)
            log(f"건너뜀 {page}: {why}")
            continue
        cols, rows, lines, soup, note, copied, unsure = extract(html, page, rules, table_opt)
        if not cols:
            rec.update(status=CHECK, note=note)
            log(f"건너뜀 {page}: {note}")
        elif names is not None and cols != names:
            rec.update(status=CHECK, note="첫 페이지와 열 이름이 달라서 넣지 않음: " + ", ".join(cols))
            log(f"건너뜀 {page}: 열 이름이 첫 페이지와 다름")
        else:
            names = names or cols
            rec.update(rows=rows, lines=lines, copied=copied, note=note or "", status=CHECK if unsure else OK)
            log(f"읽음 {page}: {len(rows)}행")
        nxt = next_page(soup, page, rules)
        if nxt and nxt not in seen_pages:
            queue.append(nxt)
    if queue:
        pages.append({"page": queue[0], "status": CHECK, "note": f"쪽 수 한도({limit})에 닿아 멈춤", "rows": [], "lines": []})
    return names or [], pages


def build(names, pages, rules, labels="ko"):
    def label(ko, en):
        return en if labels == "en" else ko

    def result(status):
        # Translate workbook cells only; keep the original status in the JSON summary.
        return label(CHECK, "Check") if status == CHECK else status

    # total rows do not vote on which columns are numeric: an unreadable total must not hide its column's check
    body = [r for p in pages for r in p["rows"] if r[0].replace(" ", "") not in SUM_LABELS - {"전국"}]
    numbers = numeric_columns(names, body, rules.get("numbers")) if names else []
    num_idx = [names.index(c) for c in numbers]
    dedupe_cols = rules.get("dedupe_on")
    if dedupe_cols is not None:
        missing = [c for c in dedupe_cols if c not in names]
        if missing:
            raise InputError(f"dedupe_on에 적은 열이 표에 없습니다: {', '.join(missing)}")
    key_idx = [names.index(c) for c in dedupe_cols] if dedupe_cols else list(range(len(names)))
    # a number in a column not taken as numeric is in no sum: say so, unless the rules named the numeric columns
    text_idx = [i for i in range(1, len(names)) if i not in num_idx] if rules.get("numbers") is None else []

    paren = bool(rules.get("paren_negative"))
    maybe_total = 0  # rows kept as data whose first-column label reads like a total
    data, failures, seen, totals, dup_rows = [], [], {}, [], []
    dup_sum: dict[str, float] = {c: 0 for c in numbers}
    raw_sum: dict[str, float] = {c: 0 for c in numbers}
    flagged = 0  # rows kept as data that may double count: a number repeated from a rowspan cell above
    for p in pages:
        p["dups"] = p["fails"] = p["kept"] = p["totals"] = 0
        group: dict[int, float] = dict.fromkeys(num_idx, 0)  # rows since the last 소계, which that 소계 is compared with
        for row, line, copied in zip(p["rows"], p["lines"], p.get("copied") or [set()] * len(p["rows"])):
            first = row[0].replace(" ", "")
            # 전국 is the total row when the first column is the only label column; in a 지역 x 연령 table it is one group
            if names and first in SUM_LABELS and (first != "전국" or len(num_idx) == len(names) - 1):
                sub = first in SUBTOTAL_LABELS
                totals.append((p["page"], line, [row[i] for i in num_idx], dict(group) if sub else None))
                group = dict.fromkeys(num_idx, 0)
                p["totals"] += 1
                continue
            values, why = list(row), []
            if TOTAL_LIKE.match(first):
                maybe_total += 1
                why.append(label("'{}'는 합계 행일 수 있는데 알려진 합계 표기가 아니라 데이터로 넣음(이중 합산 확인)",
                                 "'{}' may be a total row, but is not a known total label, so it is kept as data (check for double counting)"
                                 ).format(row[0]))
            for c, i in zip(numbers, num_idx):
                if row[i] in EMPTY:
                    values[i] = None
                    continue
                n = to_number(row[i], paren)
                if n is None:
                    if getattr(row[i], "multi", False):
                        reason = label("한 칸에 숫자가 여러 개라 하나의 숫자로 읽지 않음({!r})",
                                       "several numbers in one cell, not read as one number ({!r})")
                    elif row[i].strip().startswith("(") and to_number(row[i], True) is not None:
                        reason = label("괄호 숫자라 음수인지 따로 센 값인지 모름({!r})",
                                       "parentheses may indicate a negative number or a separate count ({!r})")
                    else:
                        reason = label("숫자가 아님({!r})", "not a number ({!r})")
                    why.append(f"{c}: {reason.format(row[i])}")
                    failures.append((p["page"], line, c, row[i]))
                else:
                    values[i] = n
                    raw_sum[c] += n
                    group[i] += n
                    if getattr(row[i], "spread", False):
                        why.append(label("{}: 칸을 합친(colspan) 값이 이 열에도 채워짐({!r}), 이중 합산 확인",
                                         "{}: value of a cell spanning columns (colspan) repeated here ({!r}), check for double counting"
                                         ).format(c, row[i]))
            for i in text_idx:
                if row[i] not in EMPTY and (getattr(row[i], "multi", False) or to_number(row[i], True) is not None):
                    why.append(label("{}: 숫자 열로 보지 않은 열의 숫자라 어떤 합계에도 들어가지 않음({!r})",
                                     "{}: number in a column not taken as numeric, in no sum ({!r})").format(names[i], row[i]))
                    failures.append((p["page"], line, names[i], row[i]))
            if why:
                p["fails"] += 1
            flags = [label("{}: 위 칸을 합친 값(rowspan)을 이 행에도 채움(이중 합산 확인)",
                            "{}: value of a merged cell above (rowspan) repeated on this row (check for double counting)"
                            ).format(c) for c, i in zip(numbers, num_idx) if i and i in copied and to_number(row[i], True) is not None]
            if flags:
                flagged += 1
                why += flags
            key = tuple(str(values[i]) for i in key_idx)
            if dedupe_cols != [] and key in seen:
                p["dups"] += 1
                for c, i in zip(numbers, num_idx):
                    if isinstance(values[i], (int, float)):
                        dup_sum[c] += values[i]
                        dup_rows.append((p["page"], values[i], c))
                continue
            seen[key] = (p["page"], line)
            p["kept"] += 1
            data.append((values, p["page"], line, "; ".join(why)))

    wb = Workbook()
    ws = wb.worksheets[0]
    ws.title = label("데이터", "Data")
    ws.append(names + label(["원본 페이지", "원본 행", CHECK], ["Source page", "Source row", "Check"]))
    for values, page, line, why in data:
        ws.append(values + [page, line, why or None])
        if why:
            for c in ws[ws.max_row]:
                c.fill = RED
    ws.freeze_panes = "A2"
    if ws.max_row > 1:
        ws.auto_filter.ref = ws.dimensions

    ck = wb.create_sheet(label("검산", "Checksum"))
    failed_rows = label("숫자로 못 읽은 행", "Rows with non-numeric values")
    ck.append(label(["페이지", "결과", "읽은 행", "중복으로 뺀 행", "데이터 시트 행", failed_rows, "메모"],
                    ["Page", "Result", "Rows read", "Duplicates removed", "Data rows", failed_rows, "Note"]))
    for p in pages:
        ck.append([p["page"], result(p["status"]), len(p["rows"]), p.get("dups", 0), p.get("kept", 0),
                   p.get("fails", 0), p["note"] or None])
    read = sum(len(p["rows"]) for p in pages)
    dups = sum(p.get("dups", 0) for p in pages)
    fails = sum(p.get("fails", 0) for p in pages)
    ntot = len(totals)
    ck.append([label("합계", "Total"), None, read, dups, len(data), fails, None])
    ck.append([])
    ck.append(label(["숫자 열", "읽은 값 합계", "중복으로 뺀 값 합계", "데이터 시트 합계", "읽은 값 - 중복 = 데이터", "엑셀 SUM 수식"],
                    ["Numeric column", "Sum of values read", "Sum of duplicates", "Data sheet sum",
                     "Read - duplicates = data", "Excel SUM formula"]))
    data_sum_ok = True
    for c, i in zip(numbers, num_idx):
        total = sum(v[0][i] for v in data if isinstance(v[0][i], (int, float)))
        ok = abs(raw_sum[c] - dup_sum[c] - total) < 1e-6
        data_sum_ok &= ok
        col = get_column_letter(i + 1)
        ck.append([c, _round(raw_sum[c]), _round(dup_sum[c]), _round(total), OK if ok else result(CHECK),
                   f"=SUM({ws.title}!{col}2:{col}{max(2, len(data) + 1)})"])
    if not numbers:
        ck.append([label("(숫자 열 없음)", "(No numeric columns)")])
    totals_ok = True
    if totals:
        ck.append([])
        ck.append(label(["페이지의 합계 행", "원본 행", "열", "페이지에 적힌 합계", "그 페이지 행을 더한 값", "차이", "결과"],
                        ["Page with total", "Source row", "Column", "Stated total", "Sum of page rows",
                         "Difference", "Result"]))
        for page, line, cells, group in totals:
            for c, i, cell in zip(numbers, num_idx, cells):
                if cell in EMPTY:
                    continue
                s = to_number(cell, paren)
                if s is None:  # a total that cannot be read is not a total that matches
                    totals_ok = False
                    ck.append([page, line, c, cell, None, None, result(CHECK)])
                    continue
                if group is not None:
                    mine = group[i]
                else:
                    mine = sum(v[0][i] for v in data if v[1] == page and isinstance(v[0][i], (int, float)))
                    mine += sum(d[1] for d in dup_rows if d[0] == page and d[2] == c)
                diff = _round(s - mine)
                ok = abs(s - mine) <= 1e-6 * max(1, abs(s))
                totals_ok &= ok
                ck.append([page, line, c, s, _round(mine), diff, OK if ok else result(CHECK)])
    ck.append([])
    refused = sum(1 for p in pages if p["status"] != OK)
    checks = [
        (label("페이지 수", "Pages"), len(pages), None),
        (label("수집하지 않은 페이지(robots.txt 금지·오류 등)", "Skipped pages (robots.txt, errors, etc.)"),
         refused, OK if refused == 0 else CHECK),
        (label("읽은 행 = 중복 + 합계 행 + 데이터 시트 행", "Rows read = duplicates + total rows + data rows"),
         f"{read} = {dups} + {ntot} + {len(data)}",
         OK if read == dups + ntot + len(data) else CHECK),
        (failed_rows, fails, OK if fails == 0 else CHECK),
        *([(label("이중 합산일 수 있는 행(rowspan으로 위 칸 숫자를 채운 행)",
                  "Rows that may double count (number repeated from a rowspan cell above)"), flagged, CHECK)]
          if flagged else []),
        (label("숫자 열 합계 대조", "Numeric column sums"), len(numbers), OK if data_sum_ok else CHECK),
    ]
    if totals:
        checks.append((label("페이지에 적힌 합계(계·합계 행) = 행을 더한 값", "Stated page total = sum of page rows"),
                       ntot, OK if totals_ok else CHECK))
    if maybe_total:
        checks.append((label("합계 표기일 수 있는 라벨이 데이터로 들어간 행", "Rows kept as data whose label may be a total"),
                       maybe_total, CHECK))
    ck.append(label(["확인 항목", "값", "결과"], ["Check", "Value", "Result"]))
    for name, value, status in checks:
        ck.append([name, value, result(status)])
    if failures:
        ck.append([])
        ck.append(label(["숫자로 못 읽은 값", "원본 행", "열", "값"],
                        ["Non-numeric values", "Source row", "Column", "Value"]))
        for f in failures:
            ck.append(list(f))
    ck.append([])
    policy = label(f"robots.txt 확인; 같은 사이트 요청 간격 {MIN_DELAY:g}초 이상; 로그인·쿠키 없음",
                   f"robots.txt checked; at least {MIN_DELAY:g}s between requests to the same host; no login or cookies")
    ck.append([label("수집 방식", "Fetching rules"), f"User-Agent: {UA}; {policy}"])
    for sh in wb.worksheets:
        for cell in sh[1]:
            cell.font = BOLD
        for ci, col in enumerate(sh.columns, start=1):
            w = max(len(str(c.value or "")) for c in col)
            sh.column_dimensions[get_column_letter(ci)].width = min(max(8, w * 1.2), 60)
    status = OK if all(r[2] in (None, OK) for r in checks) else CHECK
    summary = {"pages": len(pages), "refused": refused, "rows_read": read, "duplicates": dups, "rows": len(data),
               "parse_failures": fails, "total_rows": ntot, "possible_double_count": flagged, "numeric_columns": numbers, "check": status}
    return wb, summary


def _round(x):
    return round(x, 6) if isinstance(x, float) else x


def main(argv=None):
    ap = argparse.ArgumentParser(prog="webxl", description="공개 웹 페이지의 표·목록 → 검산 시트가 붙은 엑셀")
    ap.add_argument("out", help="만들 엑셀 파일(.xlsx)")
    ap.add_argument("sources", nargs="*", help="http(s) 주소 또는 브라우저에서 저장한 .html 파일")
    ap.add_argument("--rules", help="쪽 번호·다음 쪽 링크·목록 선택자 등을 적은 rules.json")
    ap.add_argument("--table", help="몇 번째 표인지(1부터) 또는 CSS 선택자. 생략하면 칸이 가장 많은 표")
    ap.add_argument("--delay", type=float, help=f"같은 사이트 요청 간격(초, 최소 {MIN_DELAY:g})")
    ap.add_argument("--labels", choices=("ko", "en"), default="ko", help="시트 이름과 라벨 언어 (기본: ko)")
    ap.add_argument("--version", action="version", version=f"webxl {__version__}")
    for stream in (sys.stdout, sys.stderr):  # a cp1252 Windows console must not turn a page name into a crash
        if isinstance(stream, io.TextIOWrapper):
            stream.reconfigure(errors="replace")
    a = ap.parse_args(argv)
    try:
        if not a.out.lower().endswith(".xlsx"):
            raise InputError(f"결과 파일 이름은 .xlsx로 끝나야 합니다: {a.out}")
        rules = load_rules(a.rules) if a.rules else {}
        if a.delay is not None:
            rules["delay_sec"] = a.delay
        names, pages = collect(a.sources, rules, a.table)
        if not any(p["rows"] for p in pages):
            reasons = "; ".join(f"{p['page']}: {p['note']}" for p in pages if p["note"])
            raise InputError("가져온 행이 없어 엑셀을 만들지 않았습니다. " + reasons)
        wb, summary = build(names, pages, rules, labels=a.labels)
        wb.save(a.out)
    except InputError as e:
        print(f"오류: {e}", file=sys.stderr)
        return 2
    print(json.dumps(summary, ensure_ascii=False))
    return 0 if summary["check"] == OK else 1


if __name__ == "__main__":
    sys.exit(main())
