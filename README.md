# SP Maroochydore Email Marketing

A Google Apps Script app for Studio Pilates Maroochydore's email campaigns, starting with the **Two Week Unlimited Trial**:

> Our Two Week Unlimited Trial gives you as many classes as you like for 14 days from your first class, for just $45.

Emails go from the studio's own Google account (maroochydore@studiopilates.com), one email per person, never BCC.

## What it does

- **Editable drafts.** Five trial emails are loaded to start. Edit the subject, preview text, message, button, image and attachments in the dashboard with a live preview beside it.
- **Send now.** Two taps sends an email straight away to everyone in its audience who hasn't had it yet.
- **Schedule.** Tick "Send automatically", pick a time (Queensland time) and turn on scheduled sending.
- **Send me a test.** Sends the email exactly as it looks in the editor to the test address.
- **Uploads.** Member lists (Mindbody .xls, .xlsx or .csv), images for under the header, and attachments such as a PDF timetable.
- **Audiences.** All members, everyone who hasn't started a trial, or a group you tag when uploading a list (for example "Leads").
- **Unsubscribes.** The Unsubscribe link opens an email to the studio. Every 10 minutes the app checks the inbox and stops emailing those people.

## Files

| File | What it is |
| --- | --- |
| `Code.gs` | Sending, scheduling, uploads and the dashboard's server side |
| `Emails.gs` | The five starter trial emails (only used the first time you set up) |
| `Dashboard.html` | The dashboard (Migra palette: #341102, #703105, #664728, #FFF8E8, #CFAC75) |
| `appsscript.json` | Project settings (Brisbane time zone, Gmail service, web app) |

## Setup (about 10 minutes, once)

1. Sign in to Google as **maroochydore@studiopilates.com** and create a new Google Sheet called "Email Marketing".
2. In the Sheet: **Extensions > Apps Script**.
3. In the Apps Script editor:
   - Paste `Code.gs` into the existing Code.gs file.
   - **+ > Script**, name it `Emails`, paste `Emails.gs`.
   - **+ > HTML**, name it `Dashboard`, paste `Dashboard.html`.
   - **Project Settings (gear) > tick "Show appsscript.json"**, then paste `appsscript.json` over it.
   - **Services (+) > Gmail API > Add** (if it isn't already listed).
4. Save, reload the Sheet, then **Email Marketing > 1. Set up sheets**. Approve the permissions.
5. **Deploy > New deployment > Web app**. Execute as: **Me**. Who has access: **Only myself**. Deploy and bookmark the URL. That's the dashboard.
6. In the dashboard:
   - **Settings:** set the default button link to the trial purchase or booking page.
   - **Members:** upload your list (tag it with a group if you like).
   - **Editor:** check each email, then **Send me a test**.

After changing the code later: **Deploy > Manage deployments > Edit > Version: New version > Deploy** so the bookmarked URL picks it up.

## Writing emails

| Type this | You get |
| --- | --- |
| a blank line | a new paragraph |
| `## How it works` | a small heading |
| `- Book your first class` | a bullet point |
| `1. Arrive early` | a numbered list |
| `**$45**` | bold |
| `[our timetable](https://...)` | a link |
| `{client_name}` | their first name ("Hi {client_name}," becomes "Hi there," if we have no name) |

The buttons above the message box add these for you.

## Good to know

- Nobody gets the same email twice, even if you press Send now again.
- A scheduled email that can't start within 8 hours of its time (for example, scheduled sending was off) is skipped rather than sent late.
- Mark people as **Trial Started** in the Members tab so "not started" emails stop going to them.
- Google allows about 1,500 recipients a day from a Workspace account. Big sends carry on the next day.
