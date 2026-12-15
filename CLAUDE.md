# Project: Plusch\Attendance Mumbai

## IDs
- Script ID: 14VLpMu5rVzlT7TQVC8kH6Lc6HXcs_i9xqD4xSyM0fl-WxjIFS8YquQtA
- Script editor: https://script.google.com/d/14VLpMu5rVzlT7TQVC8kH6Lc6HXcs_i9xqD4xSyM0fl-WxjIFS8YquQtA/edit
- Google Sheet ID: 1U-wkFrWsMobVUWISvljo4ok3irwXN_ReI3wH3N2R4-c
- Sheet URL: https://docs.google.com/spreadsheets/d/1U-wkFrWsMobVUWISvljo4ok3irwXN_ReI3wH3N2R4-c/edit
- Web app deployment ID: [not set - fill in once the web app is deployed]
- Google account: plusch (saved clasp login)

## Sheet structure
- [Tabs and key columns - fill in, or ask Claude to document them after reading the code]

## Workflow rules
- Always use `clasp --user plusch` for every clasp command in this project.
- Run `clasp --user plusch pull` before editing (the online copy may have changed).
- Commit to git before every push.
- After edits, run `clasp --user plusch push`. Never delete or rename files unless asked.
- Deploy only when asked, reusing the existing deployment so the URL stays the same:
  `clasp --user plusch deploy -i <deploymentId> -d "short note"`

## Stack notes
- Google Apps Script with HtmlService; Google Sheets as the database.
