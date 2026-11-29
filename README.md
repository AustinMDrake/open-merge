<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="brand/logo-dark.svg">
    <img src="brand/logo.svg" alt="Open Merge" width="380">
  </picture>
</p>

# Open Merge

A free, open-source mail merge for Gmail that runs inside Google Sheets.
Your recipients live in a spreadsheet, your email is an ordinary Gmail draft,
and one click sends a personalized copy to every row.

> **Status: early.** Sending, scheduling, drafts mode, and open, reply and
> bounce tracking were tested end to end on a real Gmail account in November
> 2026, and the logic is covered by an automated test suite. It has not had
> wide use yet. Send yourself a test merge before you rely on it.

## What it does

- Uses a Gmail draft as the template, with `{{Column Header}}` markers in the
  subject or body.
- Keeps the draft's formatting, links, inline images and attachments.
- Sends a test to yourself before anything goes out.
- **Schedules** a merge for later. It runs by itself, with the spreadsheet
  closed, and emails you a report.
- **Continues tomorrow** by itself when Gmail's daily limit is reached, if you
  tick that option.
- **Drafts mode**: creates a draft per recipient for you to review, instead of
  sending.
- **Follow-ups**: sends a second email into the same conversation as the
  first, only to people who have not replied (or not opened).
- Writes `EMAIL_SENT` in a **Merge status** column and never emails a row
  that already has a status, so running it twice is safe.
- Tracks **replies and bounces** by itself, and optionally **opens**, and
  colors the status column so replies and bounces stand out.
- Labels every sent thread `Open Merge` in Gmail.
- Skips rows hidden by a filter, so a filter is how you pick a segment.
- Uses columns named `CC` and `BCC` if they exist, and an optional reply-to
  address.
- Refuses to send if the draft has a marker with no matching column.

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
4. **Send**, then confirm. Or pick a date and time and press **Schedule**.

A scheduled merge reads the draft at the moment it runs, so keep the draft
until then. One merge can be scheduled per spreadsheet at a time.

## Follow up

A follow-up is a second email that arrives as part of the earlier
conversation, the way a reply would, instead of as a new email.

One-time setup per spreadsheet: in the Apps Script editor, click **+** next to
**Services**, choose **Gmail API**, and click **Add**. Gmail's basic script
tools cannot address a reply in your own conversation to the other person, so
follow-ups go through the Gmail API. It runs inside your Google account like
everything else here.

1. Write the follow-up as a new Gmail draft. Its subject is not used; the
   conversation keeps the original subject.
2. In the sidebar, pick that draft and tick **Send as a follow-up**.
3. Choose who gets it: people who have not replied, people who have not
   opened it, or everyone you emailed except bounces.
4. Send it now, or **Schedule** it for a few days out.

Good to know:

- Each row's conversation is read again just before its follow-up goes out.
  Anyone who has replied or bounced in the meantime is marked `RESPONDED` or
  `BOUNCED` and skipped.
- A row never gets the same follow-up draft twice, so running it again is
  safe. A second follow-up is a different draft.
- The status stays as it was. The follow-up is recorded in the note on the
  status cell (hover over it).
- Filtered-out rows are skipped, as with any merge.
- A follow-up counts toward Gmail's daily limit like any other email, and it
  cannot be combined with drafts mode.

## Status values

| Status | Meaning |
|---|---|
| `EMAIL_SENT` | Sent. |
| `EMAIL_OPENED` | The tracking image was loaded (only with open tracking on). |
| `RESPONDED` | Someone replied in the thread. |
| `BOUNCED` | A delivery failure came back. |
| `DRAFT_CREATED` | Drafts mode made a draft for this row. |
| `ERROR: …` | This row failed. It is retried on the next run. |

`RESPONDED` and `BOUNCED` appear by themselves. After a send, the script
checks for replies and bounces every five minutes, with the spreadsheet closed, for
10 days, then stops. **Mail Merge > Check replies & bounces** runs the same
check right away, on every row regardless of age.

Opened and replied rows are filled green, bounced and failed rows red. The
colors are ordinary conditional formatting on the status column, so you can
change or remove them under **Format > Conditional formatting**.

To send to a row again, clear its Merge status cell.

## Open tracking (optional)

Off by default. It needs a one-time extra step, because a recipient's mail
program has to be able to reach your script:

1. In the Apps Script editor: **Deploy > New deployment > Web app**.
2. Set **Execute as** to *Me* and **Who has access** to *Anyone*. Deploy.
3. Copy the web app URL. In the sidebar, click **Set up** next to
   *Track opens*, paste it, and save.
4. Tick **Track opens** when you send.

Read this before you trust the numbers:

- Opens are approximate. Some mail programs block images, so real opens are
  missed. Others load images automatically, so some opens are false.
- Image requests in the first minute after sending are ignored, because some
  mail systems fetch every image the moment a message is delivered. A real
  open that fast is only counted if the person opens the email again later.
- Looking at your own sent copy counts as an open.
- The web app URL is public. All it can do is mark a row as opened when it is
  given that row's random ID.
- If you paste in a newer `Code.gs` later, publish it under
  **Deploy > Manage deployments > Edit > New version**.
- There is no click tracking.

## Limits you should know about

- Google caps script-sent mail at 100 recipients a day on gmail.com accounts
  and 1,500 a day on Google Workspace accounts. See
  [Google's quota table](https://developers.google.com/apps-script/guides/services/quotas).
- A scheduled merge starts within about 15 minutes of the time you pick.
- The menu appears in Sheets on a computer, not in the Sheets phone apps.

## Permissions

The script runs entirely inside your own Google account, on Google's servers.
Nothing is sent to any other service. It asks for:

- **Gmail**, to read your draft, send the merged emails, label them, and look
  at the resulting threads for replies and bounces.
- **The current spreadsheet only**, to read recipients and write statuses.
- **Triggers**, so a scheduled merge and the automatic reply check can run while
  you are away. To stop the automatic check early, delete `openMergeAutoTrack`
  under **Triggers** in the Apps Script editor.

## For Google Workspace admins

A Workspace organization can publish this as a private Sheets add-on so staff
install it in one click, with no copy and paste and no unverified-app screen.
Private add-ons are not reviewed by Google and are visible only inside your
domain. Start with Google's guide:
[Publish an add-on](https://developers.google.com/apps-script/add-ons/publish).

Open tracking as written depends on a web app deployed from the copy of the
script attached to the spreadsheet. It will need rework to run from a
centrally published add-on; everything else is expected to carry over.

## Tests

```
node test/run.js
```

Runs the merge, scheduling, daily-limit, drafts, open-tracking,
reply-tracking, automatic-tracking and follow-up logic against mocked
services.

## License

[MIT](LICENSE). Free to use, change and share.
