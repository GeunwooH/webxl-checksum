# 파이썬 없이 Windows에서 쓰기 (webxl)

파이썬을 설치하지 않아도 됩니다. 압축을 풀고 `collect-here.bat`을 두 번 눌러 표가 있는 공개 페이지 주소를 붙여 넣으면, 같은 폴더에 검산 시트가 붙은 `수집결과.xlsx`가 생깁니다.

## 1. 내려받기

[릴리스 페이지](https://github.com/GeunwooH/webxl-checksum/releases/latest)에서 `webxl-<버전>-windows-x64.zip`을 내려받아 원하는 곳에 압축을 풉니다. 같은 이름의 `.sha256` 파일은 내려받은 zip이 올린 것과 같은지 확인할 때 씁니다(아래 4번).

## 2. 주소 붙여 넣기 또는 저장한 페이지 끌어다 놓기

- `collect-here.bat`을 두 번 누르면 검은 창이 "주소:"를 묻습니다. 브라우저 주소창의 주소를 붙여 넣고 Enter를 누르세요. 결과는 `.bat`과 같은 폴더의 `수집결과.xlsx`입니다.
- 자바스크립트로 그려지는 표라서 주소로 읽히지 않으면, 브라우저에서 그 페이지를 연 뒤 Ctrl+S로 "웹페이지, 전체" 또는 "HTML만"으로 저장하고 그 `.html` 파일을 `collect-here.bat` 위에 끌어다 놓으세요. 결과는 `.html`과 같은 폴더에 생깁니다.

같은 이름의 결과가 이미 있으면 덮어쓰지 않고 `수집결과-1.xlsx`처럼 번호를 붙입니다. robots.txt가 막은 페이지는 가져오지 않고, 검은 창에 그 이유가 나옵니다.

## 3. 결과 확인

`검산` 시트에서 페이지별 읽은 행, 중복으로 뺀 행, 숫자로 못 읽은 행과 숫자 열 합계 대조를 확인하세요. 두 번째 표를 원하거나 여러 쪽을 모으려면 명령 프롬프트에서 씁니다.

```bat
webxl\webxl.exe 결과.xlsx "https://주소" --table 2
webxl\webxl.exe 결과.xlsx --rules rules.json
```

## 4. "Windows의 PC 보호" 경고가 뜨면

이 exe는 유료 코드 서명 인증서로 서명하지 않았습니다. 그래서 처음 실행할 때 SmartScreen이 "Windows의 PC 보호" 창을 띄울 수 있습니다. 내려받은 파일이 릴리스에 올린 파일과 같은지 먼저 확인한 뒤 **추가 정보 → 실행**을 누르세요. PowerShell에서 아래 명령으로 나온 값이 같은 릴리스의 `.sha256` 파일 안 값과 같아야 합니다.

```powershell
Get-FileHash .\webxl-<버전>-windows-x64.zip -Algorithm SHA256
```

exe는 GitHub Actions(windows-latest)가 이 저장소의 코드로 직접 만들었습니다. 같은 작업에서 저장한 페이지 8가지를 exe로 돌려 Linux 명령줄 결과와 셀 하나까지 같은지 확인하고, 저장한 위키백과 페이지를 `.bat`에 넘겨 `수집결과.xlsx`의 시트가 `데이터`, `검산`인지 확인합니다(`.github/workflows/windows-exe.yml`).

---

**English.** Unzip `webxl-<version>-windows-x64.zip`, double-click `collect-here.bat` and paste a public page URL, or drop a saved `.html` on it; `수집결과.xlsx` appears next to it. The exe is unsigned, so SmartScreen may warn: compare `Get-FileHash` with the release's `.sha256` first, then **More info → Run anyway**. Built by GitHub Actions from this repository; the same job checks the exe against the Linux CLI on 8 saved pages, cell by cell.
