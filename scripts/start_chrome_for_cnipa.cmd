@echo off
setlocal
set "CHROME=C:\Program Files\Google\Chrome\Application\chrome.exe"
if not exist "%CHROME%" set "CHROME=C:\Program Files (x86)\Google\Chrome\Application\chrome.exe"
if not exist "%CHROME%" (
  echo Chrome executable not found.
  exit /b 1
)

echo Starting Chrome with remote debugging on port 9222...
echo This uses an isolated Chrome profile under work\chrome-cnipa-profile.
set "USER_DATA_DIR=%CD%\work\chrome-cnipa-profile"
start "" "%CHROME%" --remote-debugging-port=9222 --user-data-dir="%USER_DATA_DIR%" --start-maximized "https://ggfw.cnipa.gov.cn/poam/txnqueryAgencyOrg.do"

node -e "setTimeout(()=>fetch('http://127.0.0.1:9222/json/version').then(r=>r.text()).then(t=>{console.log('Remote debugging port is open. Keep Chrome open, then run: node work\\cnipa_human_scraper.js')}).catch(e=>{console.error('Port 9222 is not open. Close Chrome windows that were started by this script and run work\\start_chrome_for_cnipa.cmd again.'); process.exit(1)}),3000)"
