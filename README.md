# Outlook OTP

A small web page that signs in to your Outlook mailbox with Playwright, finds
the newest one-time code (OTP) in your inbox and shows it in big type, with a
Copy button.

It runs on your own computer. Your email and password stay in a local `.env`
file. Nothing is sent anywhere except to Microsoft.

```
Browser page  ──►  local Node server  ──►  Playwright (Chromium)  ──►  Outlook on the web
 (localhost)        src/server.mjs          src/outlook.mjs             signs in, reads inbox
```

## Set up

You need Node.js 20.12 or newer.

```bash
git clone https://github.com/Nilesh1735/kl.git
```

```bash
cd kl
```

```bash
npm install
```

```bash
npx playwright install chromium
```

```bash
cp .env.example .env
```

Open `.env` and fill in `OUTLOOK_EMAIL` and `OUTLOOK_PASSWORD`. Leave
`HEADLESS=false` for now.

```bash
npm start
```

Open http://localhost:3000.

## First run

With `HEADLESS=false`, a browser window opens when you click **Get latest
code**, so you can watch the sign-in. Microsoft may:

- **Ask for a verification code** (if your account has two-step
  verification). The web page shows a box for it. Type the code there.
- **Ask you to approve the sign-in in Microsoft Authenticator.** The page
  shows the number to tap.
- **Show a puzzle or "prove you're human" check.** Solve it in the browser
  window.

After one successful sign-in, the session is saved in `.auth/profile`. Later
fetches open the inbox directly, without the password. Then set
`HEADLESS=true` in `.env` and restart, and the window no longer appears.

## Using it

- **Get latest code** checks the newest messages (`SCAN_COUNT`, default 5)
  and shows the first code it finds. It checks the Focused tab first, then
  Other.
- **Wait for a new code** remembers what is in your inbox now, then shows the
  first code from a message that arrives after that. Click it, then ask the
  website to send you the code.
- The browser tab title changes to the code, so you can see it from another
  tab.
- **Sign out and forget the saved session** deletes `.auth/`, so the next
  fetch signs in with your password again.

To only look at certain senders or subjects, set `OTP_FROM` or `OTP_SUBJECT`
in `.env` (comma-separated words; any one matching is enough).

## Opening it from your phone

By default only this computer can open the page. To reach it from another
device on the same network, set in `.env`:

```
HOST=0.0.0.0
APP_PIN=a-long-pin-only-you-know
```

The server won't start on a network address without `APP_PIN` (6 or more
characters). After 5 wrong PINs it locks for 5 minutes.

Don't put this on the public internet. Anyone who gets past the PIN can read
your codes, and the server holds a signed-in Outlook session.

## Security

- `.env` holds your password in plain text, and `.auth/` holds cookies that
  open your mailbox. Both are git-ignored. Keep them off shared machines and
  out of backups you share.
- When something fails, a screenshot of what the browser showed is saved to
  `.auth/last-error.png`. It can show your inbox; delete it when you're done.
- The page makes no third-party requests and has a strict Content Security
  Policy. The API rejects requests from other websites (Host and Origin
  checks plus a custom header), so a page open in another tab can't read
  your codes.

## When it breaks

Microsoft changes its sign-in pages and Outlook's layout without notice, and
it may decide an automated browser looks suspicious. If a fetch fails:

1. Read the error on the page and the **Activity** list.
2. Look at `.auth/last-error.png`.
3. Set `HEADLESS=false`, restart, and watch what happens.
4. If Microsoft's pages changed, the selectors to update are at the top of
   `src/outlook.mjs` (`SEL` and `TEXT`).

Work or school accounts that sign in through another company's page (Okta,
ADFS and similar) are not handled.

## Tests

```bash
npm test
```

The tests cover code extraction (`test/otp.test.mjs`), the server's access
checks (`test/server.test.mjs`) and the full Playwright flow against a fake
Microsoft sign-in and inbox (`test/mock-microsoft.mjs`). The fake is built
from Microsoft's known page structure; it shows the logic works, but not that
today's live pages still match.

## A sturdier alternative

Microsoft's official way for a program to read your mail is the Microsoft
Graph API with OAuth. You register a free app in Azure once, and then there
is no password in a file, no page scraping, and nothing breaks when Outlook's
layout changes. If this Playwright version keeps breaking, switch to Graph.
