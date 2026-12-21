# Changelog

## v0.1.0 (2026-12-22)

첫 릴리스. / First release.

- 공개 페이지의 HTML 표(가장 큰 표, 번호, CSS 선택자) 또는 목록(`item` + `fields`)을 엑셀로, `검산` 시트(페이지별 행, 중복, 숫자로 못 읽은 행, 숫자 열 합계 대조)
- 여러 쪽: `pages`(`{page}`), `next` 링크, 최대 200쪽
- robots.txt 금지 주소 거부, 같은 사이트 1초 이상 간격(`Crawl-delay` 따름), 도구 이름이 든 User-Agent, 로그인·쿠키 없음, 401/403/429 재시도 없음
- Windows exe(zip + SHA-256), `collect-here.bat`
