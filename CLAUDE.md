# Project: Fitpack\MansarovarAttendance

## IDs
- Script ID: 10vvXxTen6qkBISz3jKXeX-qvzbgFFNO-cnkd3YVoUK7xlTUDZ9gf7Q4K
- Script editor: https://script.google.com/d/10vvXxTen6qkBISz3jKXeX-qvzbgFFNO-cnkd3YVoUK7xlTUDZ9gf7Q4K/edit
- Google Sheet ID: 1yFJ3rx-QakyifGBOrgSffWhHubHOmYSksUUfH1eEFYU
- Sheet URL: https://docs.google.com/spreadsheets/d/1yFJ3rx-QakyifGBOrgSffWhHubHOmYSksUUfH1eEFYU/edit
- Web app deployment ID: [not set - fill in once the web app is deployed]
- Google account: fitpack (saved clasp login)

## Sheet structure
- [Tabs and key columns - fill in, or ask Claude to document them after reading the code]

## Workflow rules
- Always use `clasp --user fitpack` for every clasp command in this project.
- Run `clasp --user fitpack pull` before editing (the online copy may have changed).
- Commit to git before every push.
- After edits, run `clasp --user fitpack push`. Never delete or rename files unless asked.
- Deploy only when asked, reusing the existing deployment so the URL stays the same:
  `clasp --user fitpack deploy -i <deploymentId> -d "short note"`

## Stack notes
- Google Apps Script with HtmlService; Google Sheets as the database.
