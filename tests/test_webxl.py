import json
from pathlib import Path

import pytest
from openpyxl import load_workbook

import webxl

DATA = Path(__file__).parent / "data"


def sheet_rows(path, name):
    return [list(r) for r in load_workbook(path)[name].iter_rows(values_only=True)]


def find(rows, label):
    return next(r for r in rows if r and r[0] == label)


def test_table_page_headers_numbers_duplicates_and_failures(tmp_path, capsys):
    out = tmp_path / "out.xlsx"
    code = webxl.main([str(out), str(DATA / "stats-table.html")])
    assert code == 1  # 약 67만 is not a number, so the 검산 sheet asks for a check
    summary = json.loads(capsys.readouterr().out)
    assert summary["rows_read"] == 6 and summary["duplicates"] == 1 and summary["rows"] == 5
    assert summary["parse_failures"] == 1
    data = sheet_rows(out, "데이터")
    assert data[0][:4] == ["시도", "인구(명) / 2023", "인구(명) / 2024", "면적(km²)"]
    assert data[1][:4] == ["서울", 9386034, 9331828, 605.2]
    assert data[4][3] is None  # '-' is an empty value, not a failure
    assert data[5][2] == "약 67만" and "숫자가 아님" in str(data[5][-1])
    check = sheet_rows(out, "검산")
    assert find(check, "인구(명) / 2023")[1:5] == [9386034 + 3293362 * 2 + 2374960 + 386525 + 675252, 3293362,
                                                  9386034 + 3293362 + 2374960 + 386525 + 675252, "OK"]
    assert find(check, "숫자로 못 읽은 행")[1:3] == [1, "확인 필요"]
    assert find(check, "읽은 행 = 중복 + 합계 행 + 데이터 시트 행")[1:3] == ["6 = 1 + 0 + 5", "OK"]


def test_english_workbook_labels(tmp_path):
    out = tmp_path / "out.xlsx"
    assert webxl.main([str(out), str(DATA / "stats-table.html"), "--labels", "en"]) == 1
    data = sheet_rows(out, "Data")
    assert data[0] == ["시도", "인구(명) / 2023", "인구(명) / 2024", "면적(km²)",
                       "Source page", "Source row", "Check"]
    assert data[5][2] == "약 67만" and "not a number" in data[5][-1]
    check = sheet_rows(out, "Checksum")
    assert check[0][:3] == ["Page", "Result", "Rows read"]
    assert find(check, "Rows read = duplicates + total rows + data rows")[1:3] == ["6 = 1 + 0 + 5", "OK"]
    assert find(check, "Rows with non-numeric values")[1:3] == [1, "Check"]
    assert find(check, "인구(명) / 2023")[5] == "=SUM(Data!B2:B6)"


def test_total_row_on_the_page_is_checked_against_the_rows(tmp_path, capsys):
    page = tmp_path / "t.html"
    page.write_text("<table><tr><th>지역</th><th>인구</th><th>구</th></tr>"
                    "<tr><td>가</td><td>100</td><td>3</td></tr><tr><td>나</td><td>250</td><td>(2)</td></tr>"
                    "<tr><td>계</td><td>360</td><td>5</td></tr></table>", encoding="utf-8")
    out = tmp_path / "o.xlsx"
    assert webxl.main([str(out), str(page)]) == 1
    summary = json.loads(capsys.readouterr().out)
    assert (summary["rows"], summary["total_rows"], summary["parse_failures"]) == (2, 1, 1)
    assert [r[0] for r in sheet_rows(out, "데이터")[1:]] == ["가", "나"]
    check = sheet_rows(out, "검산")
    pop = next(r for r in check if r[2] == "인구" and r[1] == 4)
    assert pop[3:7] == [360, 350, 10, "확인 필요"]
    assert "괄호 숫자" in str(sheet_rows(out, "데이터")[2][-1])

    rules = tmp_path / "rules.json"
    rules.write_text('{"paren_negative": true}', encoding="utf-8")
    assert webxl.main([str(out), str(page), "--rules", str(rules)]) == 1
    assert json.loads(capsys.readouterr().out)["parse_failures"] == 0
    assert sheet_rows(out, "데이터")[2][2] == -2


def test_list_pages_follow_next_link_and_dedupe_on_column(tmp_path, capsys):
    out = tmp_path / "list.xlsx"
    code = webxl.main([str(out), "--rules", str(DATA / "list-rules.json")])
    summary = json.loads(capsys.readouterr().out)
    assert code == 1 and summary["pages"] == 2
    assert (summary["rows_read"], summary["duplicates"], summary["rows"], summary["parse_failures"]) == (5, 1, 4, 1)
    data = sheet_rows(out, "데이터")
    assert [r[0] for r in data[1:]] == ["사과", "배", "당근", "감자"]
    assert data[1][2] == 1200
    check = sheet_rows(out, "검산")
    assert find(check, "가격")[1:5] == [1200 + 2500 + 800 + 800, 800, 4500, "OK"]


class FakeWeb:
    def __init__(self, pages):
        self.pages = pages
        self.calls = []

    def __call__(self, url):
        self.calls.append(url)
        if url not in self.pages:
            return 404, b"", None
        status, text = self.pages[url]
        return status, text.encode("utf-8"), "utf-8"


@pytest.fixture
def no_sleep(monkeypatch):
    waits = []
    now = [0.0]
    monkeypatch.setattr(webxl, "sleep", lambda s: (waits.append(s), now.__setitem__(0, now[0] + s)))
    monkeypatch.setattr(webxl, "clock", lambda: now[0])
    return waits


TABLE = (DATA / "stats-table.html").read_text(encoding="utf-8")


def test_robots_disallowed_page_is_refused_and_never_fetched(monkeypatch, tmp_path, capsys, no_sleep):
    web = FakeWeb({
        "https://stats.example/robots.txt": (200, "User-agent: *\nDisallow: /private/\n"),
        "https://stats.example/open/a.html": (200, TABLE),
        "https://stats.example/private/b.html": (200, TABLE),
    })
    monkeypatch.setattr(webxl, "http_get", web)
    out = tmp_path / "o.xlsx"
    code = webxl.main([str(out), "https://stats.example/open/a.html", "https://stats.example/private/b.html"])
    assert code == 1
    assert "https://stats.example/private/b.html" not in web.calls
    assert "robots.txt가 이 주소 수집을 금지" in capsys.readouterr().err
    check = sheet_rows(out, "검산")
    refused = find(check, "https://stats.example/private/b.html")
    assert refused[1] == "확인 필요" and "robots.txt" in str(refused[-1])


def test_everything_disallowed_writes_nothing_and_says_why(monkeypatch, tmp_path, capsys, no_sleep):
    web = FakeWeb({"https://x.example/robots.txt": (200, "User-agent: webxl-checksum\nDisallow: /\n"),
                   "https://x.example/t.html": (200, TABLE)})
    monkeypatch.setattr(webxl, "http_get", web)
    out = tmp_path / "o.xlsx"
    assert webxl.main([str(out), "https://x.example/t.html"]) == 2
    assert not out.exists()
    assert "robots.txt" in capsys.readouterr().err
    assert web.calls == ["https://x.example/robots.txt"]


def test_delay_between_requests_and_crawl_delay(monkeypatch, no_sleep):
    web = FakeWeb({"https://s.example/robots.txt": (200, "User-agent: *\nCrawl-delay: 3\n"),
                   "https://s.example/1": (200, TABLE), "https://s.example/2": (200, TABLE)})
    monkeypatch.setattr(webxl, "http_get", web)
    f = webxl.Fetcher(delay=0.1)  # below the minimum: raised to 1 second
    assert f.delay == 1.0
    f.get("https://s.example/1")
    f.get("https://s.example/2")
    assert web.calls == ["https://s.example/robots.txt", "https://s.example/1", "https://s.example/2"]
    assert no_sleep == [3.0, 3.0]


@pytest.mark.parametrize("status, expect", [(403, "로그인"), (401, "로그인"), (429, "HTTP 429")])
def test_login_or_rate_limited_pages_are_not_retried(monkeypatch, status, expect, no_sleep):
    web = FakeWeb({"https://l.example/robots.txt": (404, ""), "https://l.example/t": (status, "")})
    monkeypatch.setattr(webxl, "http_get", web)
    html, why = webxl.Fetcher().get("https://l.example/t")
    assert html is None and expect in why
    assert web.calls.count("https://l.example/t") == 1


def test_robots_server_error_means_do_not_fetch(monkeypatch, no_sleep):
    web = FakeWeb({"https://e.example/robots.txt": (503, ""), "https://e.example/t": (200, TABLE)})
    monkeypatch.setattr(webxl, "http_get", web)
    html, why = webxl.Fetcher().get("https://e.example/t")
    assert html is None and "robots.txt" in str(why)
    assert "https://e.example/t" not in web.calls


def test_header_only_rows_inside_the_body_are_left_out_and_noted(tmp_path, capsys):
    page = tmp_path / "t.html"
    page.write_text("<table><tr><th>연령</th><th>명</th></tr><tr><td>0-4</td><td>1,000</td></tr>"
                    "<tr><th>Age</th><th>Total</th></tr><tr><td>5-9</td><td>2,000</td></tr></table>", encoding="utf-8")
    out = tmp_path / "o.xlsx"
    assert webxl.main([str(out), str(page)]) == 0
    assert [r[:2] for r in sheet_rows(out, "데이터")] == [["연령", "명"], ["0-4", 1000], ["5-9", 2000]]
    assert "머리글 칸" in str(sheet_rows(out, "검산")[1][-1])


def test_korean_output_on_a_cp1252_console_keeps_exit_code(tmp_path):
    import os
    import subprocess
    import sys
    env = {**os.environ, "PYTHONIOENCODING": "cp1252"}
    page = tmp_path / "표.html"
    page.write_text("<table><tr><th>지역</th><th>인구</th></tr><tr><td>가</td><td>1</td></tr>"
                    "<tr><td>나</td><td>2</td></tr></table>", encoding="utf-8")
    r = subprocess.run([sys.executable, str(Path(webxl.__file__)), str(tmp_path / "o.xlsx"), str(page)],
                       capture_output=True, env=env)
    assert r.returncode == 0, r.stderr.decode("cp1252", "replace")


def test_korean_url_is_percent_encoded_before_the_request():
    url = webxl.to_ascii_url("https://ko.wikipedia.org/wiki/대한민국의_인구?q=서울&a=1")
    assert url == ("https://ko.wikipedia.org/wiki/%EB%8C%80%ED%95%9C%EB%AF%BC%EA%B5%AD%EC%9D%98_%EC%9D%B8%EA%B5%AC"
                   "?q=%EC%84%9C%EC%9A%B8&a=1")
    assert webxl.to_ascii_url(url) == url


def test_user_agent_names_the_tool():
    assert webxl.UA.startswith("webxl-checksum/") and webxl.HOMEPAGE in webxl.UA


@pytest.mark.parametrize("text, value", [("1,234", 1234), ("(5,000)", None), ("△1,200", -1200), ("▲3", None), 
                                         ("12.5%", 12.5), ("25 863 502", 25863502), ("1\u00a0234", 1234),
                                         ("2020 12", None), ("7,500원", 7500), ("−0.5", -0.5), ("약 67만", None),
                                         ("2024년", None), ("", None), ("A-1", None),
                                         ("１，２３４", 1234), ("１２３.５", 123.5),  # full-width digits
                                         ("1,2341)", None), ("12341)", None), ("1,234 1)", None),  # footnote glued on
                                         ("1,234 567", None),  # <br> between two numbers
                                         ("1,5", None), ("12,34", None),  # commas that are not thousands groups
                                         ("5만", None), ("3억", None)])  # a scale of 10^4 / 10^8: not 5 or 3
def test_to_number(text, value):
    assert webxl.to_number(text) == value


def test_parenthesised_number_is_negative_only_when_asked():
    assert webxl.to_number("(5,000)", paren_negative=True) == -5000


def run_page(tmp_path, body, capsys):
    page = tmp_path / "t.html"
    page.write_text(f"<table><tr><th>지역</th><th>값</th></tr>{body}</table>", encoding="utf-8")
    out = tmp_path / "o.xlsx"
    code = webxl.main([str(out), str(page)])
    return code, json.loads(capsys.readouterr().out), sheet_rows(out, "데이터"), sheet_rows(out, "검산")


def row(label, value):
    return f"<tr><td>{label}</td><td>{value}</td></tr>"


def test_page_total_that_cannot_be_read_is_not_a_match(tmp_path, capsys):
    code, summary, data, check = run_page(tmp_path, row("가", 10) + row("나", 20) + row("계", "6만"), capsys)
    assert [r[1] for r in data[1:]] == [10, 20]
    assert code == 1 and summary["check"] == "확인 필요"
    assert find(check, "페이지에 적힌 합계(계·합계 행) = 행을 더한 값")[2] == "확인 필요"


def test_subtotal_rows_are_not_data_and_are_checked_against_their_own_group(tmp_path, capsys):
    body = (row("서울", 10) + row("경기", 20) + row("소계", 30) + row("부산", 5) + row("소계", 5) + row("합계", 35))
    code, summary, data, check = run_page(tmp_path, body, capsys)
    assert code == 0 and (summary["rows"], summary["total_rows"]) == (3, 3)
    assert [r[0] for r in data[1:]] == ["서울", "경기", "부산"]
    assert find(check, "값")[1:5] == [35, 0, 35, "OK"]
    bad = row("서울", 10) + row("경기", 20) + row("소계", 31) + row("합계", 31)
    assert run_page(tmp_path, bad, capsys)[0] == 1


def test_nationwide_row_on_top_is_a_total_not_data(tmp_path, capsys):
    code, summary, data, check = run_page(tmp_path, row("전국", 41) + row("서울", 10) + row("경기", 31), capsys)
    assert code == 0 and (summary["rows"], summary["total_rows"]) == (2, 1)
    assert find(check, "값")[1] == 41
    assert run_page(tmp_path, row("전국", 40) + row("서울", 10) + row("경기", 31), capsys)[0] == 1


def run_table(tmp_path, html, capsys):
    page = tmp_path / "t.html"
    page.write_text(html, encoding="utf-8")
    out = tmp_path / "o.xlsx"
    code = webxl.main([str(out), str(page)])
    return code, json.loads(capsys.readouterr().out), sheet_rows(out, "데이터"), sheet_rows(out, "검산")


def test_rowspan_number_on_a_public_page_is_flagged_on_each_repeated_row(tmp_path, capsys):
    # ko.wikipedia 미국 대통령 선거 (CC BY-SA 4.0): one popular-vote cell spans all running mates of a candidate
    page = Path(__file__).parent / "regression" / "pages" / "kowiki-us-presidential-elections.html"
    out = tmp_path / "o.xlsx"
    webxl.main([str(out), str(page)])
    assert json.loads(capsys.readouterr().out)["possible_double_count"] == 44
    data = sheet_rows(out, "데이터")
    king = [r for r in data if r[2] == "루퍼스 킹" and r[0] == 1816]
    assert [r[4] for r in king] == [34740] * 4
    assert ["rowspan" in str(r[-1]) for r in king] == [False, True, True, True]


@pytest.mark.parametrize("label", ["iso-8859-1", "utf-8"])
def test_euc_kr_page_is_not_decoded_as_latin_when_the_label_says_so(label):
    html = "<html><head><meta charset='euc-kr'></head><table><tr><td>서울</td></tr></table></html>"
    assert "서울" in webxl.decode(html.encode("euc-kr"), label)
    assert "서울" in webxl.decode(html.replace("euc-kr", "iso-8859-1").encode("euc-kr"))


def test_pages_rule_expands_page_numbers():
    pages = webxl.page_list([], {"pages": {"url": "https://a.example/list?page={page}", "from": 1, "to": 3}})
    assert pages == [f"https://a.example/list?page={n}" for n in (1, 2, 3)]
    with pytest.raises(webxl.InputError):
        webxl.page_list([], {"pages": {"url": "https://a.example/list", "to": 2}})


def test_bad_rules_file_is_an_input_error(tmp_path, capsys):
    bad = tmp_path / "rules.json"
    bad.write_text('{"sources": ["a.html"], "login": "me"}', encoding="utf-8")
    assert webxl.main([str(tmp_path / "o.xlsx"), "--rules", str(bad)]) == 2
    assert "모르는 키" in capsys.readouterr().err


def test_cells_with_several_numbers_or_numbers_outside_numeric_columns_are_flagged(tmp_path, capsys):
    cases = {  # <br>, nested table, footnote <sup>, a lone number in a mostly empty column, a single row, U+FF0D minus
        "br": "<tr><td>가</td><td>100<br>200</td><td>1</td></tr><tr><td>나</td><td>300<br>400</td><td>2</td></tr>",
        "nested": "<tr><td>가</td><td>5</td><td><table><tr><td>123</td><td>456</td></tr></table></td></tr>"
                  "<tr><td>나</td><td>6</td><td><table><tr><td>78</td><td>9</td></tr></table></td></tr>",
        "sup": "<tr><td>가</td><td>1,234<sup>1</sup></td><td>5</td></tr><tr><td>나</td><td>2,345<sup>2)</sup></td><td>6</td></tr>",
        "sparse": "<tr><td>가</td><td>100</td><td>-</td></tr><tr><td>나</td><td>200</td><td>-</td></tr>"
                  "<tr><td>다</td><td>300</td><td>1,234</td></tr>",
        "single-row": "<tr><td>서울</td><td>1,234</td><td>5,678</td></tr>",
    }
    for name, rows in cases.items():
        page = tmp_path / f"{name}.html"
        page.write_text(f"<table><tr><th>구분</th><th>가</th><th>나</th></tr>{rows}</table>", encoding="utf-8")
        out = tmp_path / f"{name}.xlsx"
        assert webxl.main([str(out), str(page)]) == 1, name
        capsys.readouterr()
        assert any(r[-1] for r in sheet_rows(out, "데이터")[1:]), name
    page = tmp_path / "minus.html"
    page.write_text("<table><tr><th>구분</th><th>가</th></tr><tr><td>가</td><td>1,234</td></tr><tr><td>나</td><td>－50</td></tr>"
                    "<tr><td>다</td><td>‑7</td></tr></table>", encoding="utf-8")
    assert webxl.main([str(tmp_path / "m.xlsx"), str(page)]) == 0
    assert [r[1] for r in sheet_rows(tmp_path / "m.xlsx", "데이터")[1:]] == [1234, -50, -7]
def test_omitted_end_tags_are_read_as_html_defines_them(tmp_path, capsys):
    code, summary, data, check = run_table(tmp_path, "<table><tr><th>구분<th>가<th>나<tr><td>서울<td>100<td>10"
                                           "<tr><td>부산<td>50<td>20<tr><td>대구<td>30<td>3</table>", capsys)
    assert code == 0 and summary["rows"] == 3
    assert [r[:3] for r in data] == [["구분", "가", "나"], ["서울", 100, 10], ["부산", 50, 20], ["대구", 30, 3]]


def test_header_cell_row_with_numbers_is_not_dropped_silently(tmp_path, capsys):
    code, summary, data, check = run_table(tmp_path, "<table><tr><th>구분</th><th>가</th><th>나</th></tr>"
                                           "<tr><td>서울</td><td>100</td><td>10</td></tr>"
                                           "<tr><th>부산</th><th>200</th><th>20</th></tr>"
                                           "<tr><td>대구</td><td>300</td><td>30</td></tr></table>", capsys)
    assert code == 1 and summary["check"] == "확인 필요"
    assert [r[0] for r in data] == ["구분", "서울", "대구"]
    assert "숫자가 든 행" in str(check[1][-1])
@pytest.mark.parametrize("html", [
    "<table><tr><th>구분</th><th>가</th></tr><tr><td>1월</td><td>10</td></tr><tr><td>2월</td><td>20</td></tr></table>"
    "<table><tr><th>구분</th><th>가</th></tr><tr><td>7월</td><td>70</td></tr></table>",
    "<table><tr><th>구분</th><th>가</th></tr><tr><td>서울</td><td>100</td></tr></table><tr><td>부산</td><td>50</td></tr></table>",
    "".join(f"<div class='r'><div>{n}</div><div>{n * 10}</div></div>" for n in (1, 2, 3, 4))
    + "<table><tr><td>● 확정</td><td>○ 잠정</td></tr></table>",
])
def test_data_outside_the_table_that_was_read_is_not_dropped_silently(tmp_path, capsys, html):
    code, summary, data, check = run_table(tmp_path, html, capsys)
    assert code == 1 and summary["check"] == "확인 필요"
    assert "읽지 않은 부분" in str(check[1][-1])
def test_hidden_rows_are_not_data(tmp_path, capsys):
    code, summary, data, check = run_table(tmp_path, "<table><tr><th>구분</th><th>가</th></tr>"
                                           "<tr><td>가</td><td>10</td></tr><tr style='display:none'><td>숨김1</td><td>999</td></tr>"
                                           "<tr><td>나</td><td>20</td></tr><tr hidden><td>숨김2</td><td>888</td></tr>"
                                           "<tbody style='display: none'><tr><td>숨김3</td><td>777</td></tr></tbody>"
                                           "<tr><td>다</td><td>30</td></tr></table>", capsys)
    assert code == 0 and summary["rows"] == 3
    assert [r[:2] for r in data[1:]] == [["가", 10], ["나", 20], ["다", 30]]


def test_number_spread_over_columns_by_colspan_is_flagged(tmp_path, capsys):
    code, summary, data, check = run_table(tmp_path, "<table><tr><th>구분</th><th>가</th><th>나</th></tr>"
                                           "<tr><td>가</td><td>10</td><td>20</td></tr><tr><td>나</td><td colspan='2'>30</td></tr>"
                                           "<tr><td>다</td><td>5</td><td>6</td></tr></table>", capsys)
    assert code == 1 and summary["check"] == "확인 필요"
    assert [bool(r[-1]) for r in data[1:]] == [False, True, False]
    assert "colspan" in data[2][-1]


def test_header_row_with_an_empty_corner_cell_is_the_header(tmp_path, capsys):
    code, summary, data, check = run_table(tmp_path, "<table><tr><td></td><th>2023</th><th>2024</th></tr>"
                                           "<tr><td>서울</td><td>100</td><td>110</td></tr>"
                                           "<tr><td>부산</td><td>50</td><td>55</td></tr></table>", capsys)
    assert code == 0 and summary["rows"] == 2
    assert data[0][:3] == ["열1", "2023", "2024"] and [r[:3] for r in data[1:]] == [["서울", 100, 110], ["부산", 50, 55]]


@pytest.mark.parametrize("label", ["총합", "Grand Total", "합 계(명)", "Sum"])
def test_unlisted_total_label_is_flagged_not_summed_silently(tmp_path, capsys, label):
    code, summary, data, check = run_table(tmp_path, f"<table><tr><th>구분</th><th>가</th><th>나</th></tr>"
                                           f"<tr><td>서울</td><td>100</td><td>10</td></tr><tr><td>부산</td><td>200</td><td>20</td></tr>"
                                           f"<tr><td>{label}</td><td>300</td><td>30</td></tr></table>", capsys)
    if label == "Sum":  # a listed label stays a real total row, compared with the rows above
        assert code == 0 and summary["total_rows"] == 1
    else:
        assert code == 1 and summary["total_rows"] == 0
        assert "합계 행일 수 있는데" in data[3][-1]
