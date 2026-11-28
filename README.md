# Daily Sheet Summary Automation

A sample Google Apps Script that formats a daily operations tracker and emails a short HTML summary of the current day's rows. It also shows how to install a once-a-day time trigger.

This is a demo built for a freelance portfolio. It is not connected to a live Google account, and the numbers in the mock-up are invented sample data.

## What the script does

- Adds a **Daily summary** menu in the spreadsheet
- Formats the header, date and currency columns, zebra stripes, a filter, and status colors
- Reads today's rows, totals orders / revenue / refunds / net by channel, and flags open rows or refunds as exceptions
- Emails an HTML summary to the account that runs the script (or to `CONFIG.EMAIL_TO`)
- Can install a daily 8:00 AM trigger in the script timezone (`America/Denver` in the sample manifest)

## Use it in Google Sheets

1. Create a spreadsheet with a tab named `Daily Tracker`.
2. Paste the header and rows from `sample-data.csv`, or use your own columns as long as they match the names in the sample (`Date`, `Channel`, `Orders`, `Revenue`, `Refunds`, `Net`, `Notes`, `Status`).
3. Extensions → Apps Script, paste `Code.gs`, and save the project. `appsscript.json` is the optional manifest.
4. Run **Format the sheet** and **Email today's summary** from the new menu. Google will ask for spreadsheet and mail permission the first time.

The script only uses `spreadsheets.currentonly` and `script.send_mail` scopes.

## Local mock-up

`mockup/sheet.html` and `mockup/email-and-script.html` are static pages that render the sample workbook and the email plus script side by side. They are for screenshots and review; they do not call Google APIs.

```bash
python -m http.server -d mockup 8080
```
