# Epistole

A free, open-source mail merge for Gmail that runs inside Google Sheets.
Your recipients live in a spreadsheet, your email is an ordinary Gmail draft,
and one click sends a personalized copy to every row.

*Epistole* (ἐπιστολή) is Greek for "letter."

> **Status: early.** The merge logic passes an automated test suite that runs
> against simulated Sheets and Gmail services. Send yourself a test merge
> before you rely on it for anything important.

## What it does

- Uses a Gmail draft as the template, with `{{Column Header}}` markers in the
  subject or body.
- Keeps the draft's formatting, links, inline images and attachments.
- Sends a test to yourself before anything goes out.
- Writes `EMAIL_SENT` in a **Merge status** column and never emails a row
  that already has a status, so running it twice is safe.
- Skips rows hidden by a filter, so a filter is how you pick a segment.
- Uses columns named `CC` and `BCC` if they exist.
- Checks for replies and bounces and updates the status column.
- Refuses to send if the draft has a marker with no matching column.
- Stops cleanly at Gmail's daily limit and picks up where it left off.

## Set up (about two minutes, on a computer)

1. Open the Google Sheet that holds your recipients. Row 1 is column headers
   (for example `Email`, `First Name`, `Chapter`), one recipient per row.
2. **Extensions > Apps Script.** Delete what is in the editor, paste in
   [`Code.gs`](Code.gs), and save.
3. Reload the spreadsheet. A **Mail Merge** menu appears next to Help.
4. **Mail Merge > Start mail merge.** The first time, Google asks you to
   authorize the script. Because this is your own unpublished copy, Google
   shows an "unverified app" screen: choose **Advanced**, then continue.

## Send a merge

1. Write your email in Gmail as a draft. Leave **To** empty. Put
   `{{First Name}}` (or any column header) wherever a value should go.
2. In the sheet: **Mail Merge > Start mail merge**, pick the draft, and check
   the email column.
3. **Send a test to me.** It fills the draft with the first pending row.
4. **Send**, then confirm.

Later, **Mail Merge > Check replies & bounces** updates the status column.

## Limits you should know about

- Google caps script-sent mail at 100 recipients a day on gmail.com accounts
  and 1,500 a day on Google Workspace accounts. See
  [Google's quota table](https://developers.google.com/apps-script/guides/services/quotas).
- No open tracking, click tracking or scheduled sends.
- The menu appears in Sheets on a computer, not in the Sheets phone apps.
- To retry a row, clear its Merge status cell. Rows marked `ERROR` are
  retried automatically on the next send.

## Permissions

The script runs entirely inside your own Google account. Nothing is sent to
any outside server. It asks for:

- **Gmail**, to read your draft, send the merged emails, and look at the
  resulting threads for replies and bounces.
- **The current spreadsheet only**, to read recipients and write statuses.

## For Google Workspace admins

A Workspace organization can publish this as a private Sheets add-on so staff
install it in one click, with no copy and paste and no unverified-app screen.
Private add-ons are not reviewed by Google and are visible only inside your
domain. Start with Google's guide:
[Publish an add-on](https://developers.google.com/apps-script/add-ons/publish).

## Tests

```
node test/run.js
```

Runs the merge, quota, retry and tracking logic against mocked services.

## License

[MIT](LICENSE). Free to use, change and share.
