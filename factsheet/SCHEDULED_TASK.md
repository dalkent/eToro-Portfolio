# Monthly Factsheet draft: scheduled task prompt

Claude desktop scheduled task on the Mac, task id `monthly-factsheet-draft`.
Schedule: every Saturday 09:30 Europe/London (cron `30 9 * * 6`). The prompt exits
quietly unless the date is the 1st to the 7th, so it runs on the first Saturday
after month end. The task needs the eToro connector, so cron or launchd won't work.
If the task is lost, recreate it in the app (Scheduled → New task) with the prompt below.

---

Monthly Factsheet draft for Neil's eToro portfolio (Dalkent13). Draft only: never publish.

0. Date gate. Check today's date in Europe/London. If the day of the month is greater than 7, reply "Not the first Saturday of the month, nothing to do." and stop.

1. Fetch inputs through the eToro connector (execute-read tool). Never use the rankings-based summary tool for returns.
   a. GET /api/v2/portfolios/dalkent13/gain/monthly
   b. GET /api/v2/portfolios/dalkent13/rankings with query period=CurrYear, and read data.riskScore.
   If either call has statusCode other than 200 or isSuccess false, or riskScore is missing, stop and report the error. Write nothing.
   Write the file ~/ClaudeCode/eToro/factsheet/inputs/YYYY-MM-DD.json (today's date) containing exactly:
   {"gains": <parsed JSON body of call a>, "risk_score": <riskScore>}
   Do not save any other field from the rankings response (it contains AUM; no money amounts anywhere).

2. In ~/ClaudeCode/eToro (shell):
   a. git status must be clean apart from untracked files. If tracked files are modified, stop and report.
   b. python3 scripts/run_guard.py status. If a lock is held, stop and report.
   c. git pull --ff-only origin mac-setup (must be on branch mac-setup). If it fails, stop and report.
   d. .venv/bin/python scripts/generate_factsheet.py --inputs factsheet/inputs/YYYY-MM-DD.json --strict
      The script adds only the newly completed month (never the current partial month). It stops before writing anything if eToro revised a past month, if Yahoo has not got the month-end yet, or if a month is missing. If it exits non-zero, stop and report its last lines. Do not retry with other flags, and do not edit returns_history.csv by hand.
   Outputs (Upload folder only): Dalkent13_Factsheet_DRAFT.html, Dalkent13_Factsheet_mobile_DRAFT.html, "Factsheet change note YYYY-MM-DD.md". Previous drafts are moved into "Upload/Factsheet drafts archive/" by the script.

3. Commit: git add factsheet/returns_history.csv factsheet/inputs/YYYY-MM-DD.json, then git commit -m "Factsheet: add <month> return". Do NOT push. Neil pushes, or tells Claude to, after approving the draft.

4. Never: overwrite or rename Dalkent13_Factsheet.html, Dalkent13_Factsheet_mobile.html or their " (1)" copies; run website.bat, website.command or build_site.py; touch the daleyvaluations-site repo; publish or post anything.

5. Reply with: the month added and its return, the headline figures from the script's JSON output (total, CAGR, S&P 500, FTSE 100, Sharpe, VaR, profitable months, beta), the full paths of the three files written, any "note:" lines the script printed, and the commit hash. End with: "Draft ready for review. Nothing published."
