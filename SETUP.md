# Game Questionnaire

The repository contains the Super Street Racer 2 playtest form and a Google Apps Script backend. The public player link comes from the Apps Script deployment. Keep the response spreadsheet private.

1. Create a private Google Sheet. Copy its ID from the URL between `/d/` and `/edit`.
2. Create an Apps Script project. Put `Code.gs` into its script file and add an HTML file named `Index` with the contents of `Index.html`.
3. In Project Settings, set script properties `SPREADSHEET_ID` to the sheet ID and `RECIPIENT` to `Superfastgameteam@gmail.com`.
4. Run `installEmailRetry_` in the editor and authorize the script as the account that owns or can edit the private spreadsheet.
5. Select **Deploy → New deployment → Web app**. Execute as yourself and allow **Anyone** if testers should be able to open it without signing in. Share the resulting `/exec` link.
6. Open the live link in a signed-out window and submit a clearly labeled test. Verify both the spreadsheet row and the email with its two cumulative CSV attachments.

**Responses** has one row per session with ratings and comments by category. **Issues** has one row per issue with its type, category, impact and matching response ID. Every email includes the latest response and cumulative CSV exports for both tabs. Failed emails remain pending for an hourly retry. The Google account's mail quotas and attachment limits apply.
