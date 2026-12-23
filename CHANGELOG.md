# Changelog

## v0.1.3 (2026-12-23)

- 위 칸을 rowspan으로 합친 숫자가 아래 행에도 채워지면(첫 열 제외), 그 행에 `확인 필요`로 "이중 합산 확인"을 적고 검산 시트에 `이중 합산일 수 있는 행`을 셉니다. 값은 바꾸지 않습니다. 위키백과 `미국 대통령 선거` 표에서 216행 중 44행이 표시됩니다(#12, #13).
- JSON 요약에 `possible_double_count`가 생깁니다.
- 회귀 검사의 공개 페이지 7개는 v0.1.2와 셀이 모두 같습니다.
- A number repeated from a rowspan cell (outside the first column) is flagged as a possible double count; values unchanged. Default output on the 7 regression workbooks is unchanged from v0.1.2.

## v0.1.2 (2026-12-23)

어려운 입력에서 숫자가 조용히 틀리거나 검산이 거짓으로 OK가 되던 경우를 고쳤습니다(#10).
- 전각 숫자(`１２３.５`, `12３`)를 숫자로 읽습니다. 전에는 멈추거나 12가 됐습니다.
- `1,5`, `12,34`(자리 구분이 틀린 쉼표), 숫자에 붙은 각주(`1,2341)`), 줄바꿈으로 갈라진 숫자(`1,234<br>567`), `5만`·`3억`, `▲`(표마다 증가/감소 뜻이 다름)는 숫자로 바꾸지 않고 `확인 필요`로 표시합니다.
- 라벨 열이 하나인 표의 `전국` 행을 합계 행으로 봅니다. `소계` 행은 데이터에서 빼고 바로 앞 묶음의 합과 대조합니다.
- 합계 칸을 숫자로 읽지 못하면(`6만`) 건너뛰지 않고 `확인 필요`로 표시합니다.
- 서버가 `charset=ISO-8859-1`로 보낸 EUC-KR 페이지의 한글이 깨지지 않습니다.
- 회귀 검사의 공개 페이지 7개는 v0.1.1과 셀이 모두 같습니다.
- Full-width digits, misplaced commas, glued footnotes, split numbers, 만/억 units and ▲ are no longer silently misread; 전국/소계 rows and unreadable total cells are handled; EUC-KR pages labelled ISO-8859-1 decode correctly. Default output on the 7 regression workbooks is unchanged from v0.1.1.

## v0.1.1 (2026-12-22)

- `--labels en`: 시트 이름(`Data`, `Checksum`), 도구가 붙이는 열 이름, 검산 항목을 영어로 씁니다. 기본값은 지금처럼 한국어(`--labels ko`)이고, 원본 표의 열 이름과 값, 페이지 메모, JSON 요약은 바뀌지 않습니다. 엑셀 SUM 수식은 실제 데이터 시트 이름을 가리킵니다. ([#5](https://github.com/GeunwooH/webxl-checksum/pull/5), [@Eljees](https://github.com/Eljees))
- `--labels en` writes English sheet names, added columns and checksum labels; Korean stays the default. (#5, @Eljees)

## v0.1.0 (2026-12-22)

첫 릴리스. / First release.

- 공개 페이지의 HTML 표(가장 큰 표, 번호, CSS 선택자) 또는 목록(`item` + `fields`)을 엑셀로, `검산` 시트(페이지별 행, 중복, 숫자로 못 읽은 행, 숫자 열 합계 대조)
- 여러 쪽: `pages`(`{page}`), `next` 링크, 최대 200쪽
- robots.txt 금지 주소 거부, 같은 사이트 1초 이상 간격(`Crawl-delay` 따름), 도구 이름이 든 User-Agent, 로그인·쿠키 없음, 401/403/429 재시도 없음
- Windows exe(zip + SHA-256), `collect-here.bat`
