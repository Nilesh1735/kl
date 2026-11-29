// Drives Outlook on the web with Playwright: signs in when needed, then
// reads the newest messages and pulls a one-time code out of them.
//
// The browser profile is kept on disk (PROFILE_DIR), so Microsoft only asks
// for the password, an MFA code or "Stay signed in?" the first time. Later
// runs open the mailbox directly.
//
// Microsoft changes its pages often. Selectors below cover the classic
// sign-in page (loginfmt / passwd / idSIButton9) and the newer one
// (usernameEntry / passwordEntry / data-testid="primaryButton"); the login
// loop looks at whatever screen is showing and reacts, so the order of
// screens doesn't matter.

import { mkdirSync } from "node:fs";
import { dirname, join } from "node:path";
import { chromium } from "playwright";
import { extractOtp } from "./otp.mjs";

export class Cancelled extends Error {
  constructor() {
    super("Cancelled");
    this.name = "Cancelled";
  }
}

function sleep(ms, signal) {
  return new Promise((resolve, reject) => {
    if (signal?.aborted) return reject(new Cancelled());
    const onAbort = () => {
      clearTimeout(timer);
      reject(new Cancelled());
    };
    const timer = setTimeout(() => {
      signal?.removeEventListener("abort", onAbort);
      resolve();
    }, ms);
    signal?.addEventListener("abort", onAbort, { once: true });
  });
}

function checkAbort(signal) {
  if (signal?.aborted) throw new Cancelled();
}

// Work accounts can be redirected between these after sign-in.
const OUTLOOK_HOSTS = new Set([
  "outlook.live.com",
  "outlook.office.com",
  "outlook.office365.com",
  "outlook.cloud.microsoft",
]);

// Microsoft's own sign-in pages.
const LOGIN_HOST_RE =
  /^(login\.(live|microsoftonline|microsoft)\.com|account\.live\.com)$/i;

// Sign-in pages keep decoy fields for password managers: the email screen
// on login.microsoftonline.com has a password box moved off-screen, hidden
// from screen readers and fully transparent. Playwright counts it as
// visible, so form-field selectors skip fields hidden that way.
function fields(selector) {
  const notHidden =
    ':not([aria-hidden="true"]):not([tabindex="-1"]):not(.moveOffScreen)';
  return selector
    .split(",")
    .map((part) => `${part.trim()}${notHidden}`)
    .join(", ");
}

const SEL = {
  email: fields(
    'input[name="loginfmt"], input#usernameEntry, input[type="email"], input#i0116',
  ),
  password: fields(
    'input[name="passwd"], input#passwordEntry, input[type="password"], input#i0118',
  ),
  code: fields(
    'input[name="otc"], input#idTxtBx_SAOTCC_OTC, input[autocomplete="one-time-code"], input[id^="codeEntry-"], input[name="iOttText"]',
  ),
  primary:
    '#idSIButton9, #idSubmit_SAOTCC_Continue, [data-testid="primaryButton"], button[type="submit"], input[type="submit"]',
  rememberDevice: "#idChkBx_SAOTCC_TD",
  kmsiCheckbox: '#KmsiCheckboxField, [data-testid="checkbox"] input',
  approveNumber: '#idRichContext_DisplaySign, [data-testid="displaySign"]',
  errors:
    '#usernameError, #passwordError, #i0116Error, #i0118Error, #idSpan_SAOTCC_Error_OTC, [data-testid="usernameError"], [data-testid="passwordError"], [id$="__validationMessage"], [role="alert"]',
  mailbox:
    '[data-convid], [aria-label="Message list"], [role="listbox"], [data-app-section="MessageList"], button[aria-label="New mail"]',
  messageItem:
    '[aria-label="Message list"] [role="option"], [role="listbox"] [role="option"], [data-convid][role="option"]',
  messageBody: '[aria-label="Message body"], [role="document"]',
};

const TEXT = {
  usePassword:
    /^(use (your|my|a) password( instead)?|sign in with (a|your) password|password)$/i,
  otherWays:
    /^(other ways to sign in|sign in another way|use another method|try another way)$/i,
  skip: /^(skip for now.*|skip|not now|maybe later|no,? thanks|ask (me )?later|remind me later|(i('|’)ll )?do (it|this) later)$/i,
  // Microsoft asking to add a backup email or phone to the account
  securityInfo:
    /(help protect your account|let('|’)s protect your account|add (a |an )?(backup |recovery |alternate |security )?(email|phone)|add security info)/i,
  looksGood: /^looks good!?$/i,
  kmsi: /stay signed in\?/i,
  pickAccount: /(pick|choose) an account/i,
  approve:
    /(approve sign[- ]?in( request)?|open your authenticator app|check your authenticator|approve the request|tap the number|enter the number shown)/i,
  captcha:
    /(solve (this|the) puzzle|prove you('|’)re (human|not a robot)|help us beat the robots|enter the characters you see|verify you('|’)re human)/i,
  blocked:
    /(your account has been locked|account is locked|sign-?in (is|was) blocked|we('|’)ve blocked)/i,
  loginError:
    /(incorrect|doesn('|’)t exist|does not exist|wrong|invalid|couldn('|’)t|could not|try again|locked|too many)/i,
  dismiss:
    /^(got it|ok|close|dismiss|maybe later|not now|skip|no thanks|continue)$/i,
};

async function firstVisible(page, selector) {
  const loc = page.locator(selector).filter({ visible: true }).first();
  return (await loc.count()) > 0 ? loc : null;
}

async function visibleByRole(page, roles, name) {
  for (const role of roles) {
    const loc = page
      .getByRole(role, { name })
      .filter({ visible: true })
      .first();
    if ((await loc.count()) > 0) return loc;
  }
  return null;
}

async function findSkip(page) {
  return (
    (await visibleByRole(page, ["button", "link"], TEXT.skip)) ??
    (await firstVisible(page, "#iShowSkip"))
  );
}

async function bodyText(page) {
  return page
    .locator("body")
    .innerText({ timeout: 3000 })
    .catch(() => "");
}

async function settle(page, signal) {
  await page
    .waitForLoadState("domcontentloaded", { timeout: 15_000 })
    .catch(() => {});
  await sleep(1200, signal);
}

async function clickPrimary(page, field) {
  const button = await firstVisible(page, SEL.primary);
  if (button) await button.click();
  else if (field) await field.press("Enter");
}

// After submitting a field, wait until the page moves on or shows an error,
// so a slow page doesn't get the same form submitted twice.
async function submitAndWait(page, field, signal) {
  await clickPrimary(page, field);
  await Promise.race([
    field.waitFor({ state: "hidden", timeout: 12_000 }),
    page
      .locator(SEL.errors)
      .filter({ visible: true })
      .first()
      .waitFor({ state: "visible", timeout: 12_000 }),
  ]).catch(() => {});
  await settle(page, signal);
}

async function loginErrorText(page) {
  const els = page.locator(SEL.errors).filter({ visible: true });
  const count = await els.count();
  for (let i = 0; i < count; i++) {
    const text = (
      await els
        .nth(i)
        .innerText()
        .catch(() => "")
    ).trim();
    if (text && TEXT.loginError.test(text)) return text.slice(0, 300);
  }
  return "";
}

function promptText(text) {
  return text.replace(/\s+/g, " ").trim().slice(0, 280);
}

// The sentence that says where Microsoft sent the code, if there is one.
async function codeScreenHint(page) {
  const el =
    (await firstVisible(
      page,
      '#idDiv_SAOTCC_Description, [data-testid="description"], #otcDesc',
    )) ??
    page
      .locator("p")
      .filter({ visible: true, hasText: /(sent|texted|emailed|code)/i })
      .first();
  const text = await el.innerText({ timeout: 1000 }).catch(() => "");
  return promptText(text);
}

const TIME_RE =
  /^(\d{1,2}:\d{2}(\s?[AP]M)?|(Mon|Tue|Wed|Thu|Fri|Sat|Sun)\b.*|\d{1,2}\/\d{1,2}(\/\d{2,4})?|\d{4}-\d{2}-\d{2}|(Yesterday|Today)\b.*)$/i;

/** Splits a message-list row into sender, subject, time and preview. */
export function describeItem(item) {
  const lines = item.text
    .split("\n")
    .map((s) => s.trim())
    // Drop avatar initials like "MA".
    .filter((s) => s && !/^[A-Z]{1,2}$/.test(s));
  const received = lines.find((l) => TIME_RE.test(l)) ?? "";
  const rest = lines.filter((l) => l !== received);
  return {
    from: rest[0] ?? "",
    subject: rest[1] ?? "",
    preview: rest.slice(2).join(" "),
    received,
  };
}

export class OutlookClient {
  constructor(config) {
    this.config = config;
    this.context = null;
    this.page = null;
    this.idleTimer = null;
    this.lastLoad = 0;
  }

  async open() {
    clearTimeout(this.idleTimer);
    if (this.context && this.page && !this.page.isClosed()) return this.page;
    await this.close();
    mkdirSync(this.config.profileDir, { recursive: true, mode: 0o700 });
    const context = await chromium.launchPersistentContext(
      this.config.profileDir,
      {
        headless: this.config.headless,
        channel: this.config.channel,
        viewport: { width: 1280, height: 900 },
        locale: "en-US",
      },
    );
    context.on("close", () => {
      if (this.context === context) {
        this.context = null;
        this.page = null;
      }
    });
    this.context = context;
    this.page = context.pages()[0] ?? (await context.newPage());
    return this.page;
  }

  async close() {
    clearTimeout(this.idleTimer);
    const context = this.context;
    this.context = null;
    this.page = null;
    await context?.close().catch(() => {});
  }

  scheduleIdleClose() {
    clearTimeout(this.idleTimer);
    this.idleTimer = setTimeout(
      () => this.close(),
      this.config.idleMinutes * 60_000,
    );
    this.idleTimer.unref?.();
  }

  /** Saves what the browser showed when something went wrong (local only). */
  async saveErrorScreenshot() {
    const path = join(dirname(this.config.profileDir), "last-error.png");
    try {
      await this.page?.screenshot({ path, timeout: 5000 });
      return path;
    } catch {
      return null;
    }
  }

  /**
   * @param {object} job
   * @param {"latest"|"watch"} job.mode
   * @param {AbortSignal} job.signal
   * @param {(msg: string) => void} job.report   progress line for the UI
   * @param {(prompt: object) => Promise<string>} job.ask   asks the user for input
   * @param {(prompt: object) => void} job.notify  shows a prompt that needs no reply
   */
  async getCode(job) {
    job.report("Starting the browser…");
    const page = await this.open();
    await this.ensureSignedIn(page, job);
    return job.mode === "watch"
      ? this.watchForNewCode(page, job)
      : this.findLatestCode(page, job);
  }

  isMailHostUrl(url) {
    try {
      const host = new URL(url).host;
      return (
        host === new URL(this.config.mailUrl).host || OUTLOOK_HOSTS.has(host)
      );
    } catch {
      return false;
    }
  }

  isOnMailHost(page) {
    return this.isMailHostUrl(page.url());
  }

  isOnLoginHost(page) {
    try {
      return LOGIN_HOST_RE.test(new URL(page.url()).hostname);
    } catch {
      return false;
    }
  }

  // Signed out, outlook.live.com/mail sends you to a product page on
  // microsoft.com. Adding prompt=select_account sends you to Microsoft's
  // sign-in page instead; it's where that page's own "Sign in" buttons lead
  // (via a go.microsoft.com redirect). Checked against the live site on
  // 29 Nov 2026. On that page "Sign in" is a link; on sign-in screens it's a
  // submit button, which must not count. Returns the sign-in address, or
  // null if this isn't such a page.
  async signInTarget(page) {
    const signIn = await visibleByRole(page, ["link"], /^sign in\b/i);
    if (!signIn) return null;
    const url = new URL(this.config.mailUrl);
    url.searchParams.set("prompt", "select_account");
    return url.href;
  }

  async isMailboxReady(page) {
    return this.isOnMailHost(page) && (await firstVisible(page, SEL.mailbox));
  }

  async ensureSignedIn(page, { signal, report, ask, notify }) {
    const fresh = Date.now() - this.lastLoad > 60_000;
    if (!(await this.isMailboxReady(page)) || fresh) {
      report("Opening Outlook…");
      await page.goto(this.config.mailUrl, {
        waitUntil: "domcontentloaded",
        timeout: 60_000,
      });
      await settle(page, signal);
    }

    const { email, password, headless } = this.config;
    // 4 minutes, extended while you finish something in the browser window
    // yourself (a captcha, adding a backup email), up to 15 minutes in all.
    const startedAt = Date.now();
    let deadline = startedAt + 4 * 60_000;
    const waitingForPerson = () => {
      deadline = Math.min(
        startedAt + 15 * 60_000,
        Math.max(deadline, Date.now() + 3 * 60_000),
      );
    };
    const tries = {};
    let passwordSent = false;
    let triedOtherWays = false;

    const attempt = (screen, limit = 4) => {
      tries[screen] = (tries[screen] ?? 0) + 1;
      if (tries[screen] > limit) {
        throw new Error(
          `Sign-in got stuck on the "${screen}" screen. Run once with HEADLESS=false to see what Microsoft is showing.`,
        );
      }
    };

    while (true) {
      checkAbort(signal);
      if (Date.now() > deadline) {
        throw new Error(
          "Sign-in didn't finish in time. Run once with HEADLESS=false to see what Microsoft is showing.",
        );
      }

      if (page.url().startsWith("chrome-error://")) {
        throw new Error(
          "The browser couldn't load a Microsoft page. Check your internet connection (and any VPN or firewall), then try again.",
        );
      }

      if (await this.isMailboxReady(page)) {
        this.lastLoad = Date.now();
        report("Signed in to Outlook.");
        return;
      }

      if (this.isOnMailHost(page)) {
        // Outlook itself is loading, or showing a first-run dialog.
        const tz = await bodyText(page);
        if (/time zone/i.test(tz)) {
          const save = await visibleByRole(page, ["button"], /^save$/i);
          if (save) {
            attempt("time zone");
            report("Confirming Outlook's language and time zone…");
            await save.click();
            await settle(page, signal);
            continue;
          }
        }
        const dialog = await firstVisible(page, '[role="dialog"]');
        if (dialog) {
          const btn = dialog
            .getByRole("button", { name: TEXT.dismiss })
            .filter({ visible: true })
            .first();
          if ((await btn.count()) > 0) {
            attempt("Outlook dialog");
            await btn.click();
            await sleep(800, signal);
            continue;
          }
        }
        const signIn = await visibleByRole(
          page,
          ["link", "button"],
          /^sign in$/i,
        );
        if (signIn) {
          attempt("Outlook landing page");
          await signIn.click();
          await settle(page, signal);
          continue;
        }
        await sleep(1000, signal);
        continue;
      }

      // Checked before any form filling, so the email address never goes
      // into a box on a product page (a newsletter sign-up, say).
      if (!this.isOnLoginHost(page)) {
        const target = await this.signInTarget(page);
        if (target) {
          attempt("Outlook start page", 3);
          report(
            "Microsoft showed its Outlook start page. Going to the sign-in page…",
          );
          await page.goto(target, {
            waitUntil: "domcontentloaded",
            timeout: 60_000,
          });
          await settle(page, signal);
          continue;
        }
      }

      // ---- Microsoft sign-in pages ----
      const text = await bodyText(page);

      if (TEXT.blocked.test(text)) {
        throw new Error(
          `Microsoft says: ${promptText(text.match(TEXT.blocked)[0])}. Sign in at outlook.com in your own browser to sort it out.`,
        );
      }

      const captchaFrame = await page
        .locator(
          'iframe[src*="arkoselabs"], iframe[src*="hsprotect"], iframe[src*="captcha"], iframe[title*="Verification"]',
        )
        .count();
      if (captchaFrame > 0 || TEXT.captcha.test(text)) {
        if (headless) {
          throw new Error(
            "Microsoft wants a human check (puzzle or captcha). Set HEADLESS=false, restart, and solve it once in the browser window. The saved session will be reused after that.",
          );
        }
        notify({
          kind: "browser",
          message:
            "Microsoft wants a human check. Solve it in the browser window that opened on this computer.",
        });
        waitingForPerson();
        await sleep(2000, signal);
        continue;
      }

      // "Help protect your account": Microsoft wants a backup email or phone
      // on the account. Skip it when allowed. Otherwise only you can do it
      // (Microsoft sends a code to the new address), so nothing on these
      // screens is ever filled in automatically.
      if (TEXT.securityInfo.test(text)) {
        const skip = await findSkip(page);
        if (skip) {
          attempt("skip prompt", 6);
          report(
            "Skipping Microsoft's request to add a backup email or phone…",
          );
          await skip.click();
          await settle(page, signal);
          continue;
        }
        if (headless) {
          throw new Error(
            "Microsoft wants a backup email or phone number added to this account before it opens the inbox. Add one once (account.microsoft.com, then Security), or set HEADLESS=false and do it in the browser window. Then try again.",
          );
        }
        notify({
          kind: "browser",
          message:
            "Microsoft wants a backup email or phone number added to this account. It's a one-time step: finish it in the browser window that opened on this computer (Microsoft sends a code to the address you add). This page carries on by itself afterwards.",
        });
        waitingForPerson();
        await sleep(2000, signal);
        continue;
      }

      if (TEXT.pickAccount.test(text) && email) {
        const tile = page.getByText(email, { exact: false }).first();
        if (await tile.isVisible().catch(() => false)) {
          attempt("pick an account");
          report("Choosing your account…");
          await tile.click();
          await settle(page, signal);
          continue;
        }
      }

      // Prefer the password over a code Microsoft emails to this same inbox.
      if (password && !passwordSent) {
        const usePw = await visibleByRole(
          page,
          ["button", "link", "radio", "option"],
          TEXT.usePassword,
        );
        if (usePw) {
          attempt("use your password");
          report("Choosing to sign in with your password…");
          await usePw.click();
          await settle(page, signal);
          continue;
        }
      }

      const codeField = await firstVisible(page, SEL.code);
      if (codeField) {
        attempt("verification code", 3);
        const err = await loginErrorText(page);
        const hint = await codeScreenHint(page);
        const code = await ask({
          kind: "code",
          message: err
            ? `That code didn't work (${err}). Enter the new code Microsoft sent you.`
            : `Microsoft is asking for a verification code.${hint ? ` It says: "${hint}"` : ""}`,
        });
        report("Entering the verification code…");
        const boxes = page
          .locator('input[id^="codeEntry-"]')
          .filter({ visible: true });
        if ((await boxes.count()) > 1) {
          await boxes.first().click();
          await page.keyboard.type(code, { delay: 40 });
        } else {
          await codeField.fill(code);
        }
        const remember = await firstVisible(page, SEL.rememberDevice);
        if (remember) await remember.check().catch(() => {});
        await submitAndWait(page, codeField, signal);
        continue;
      }

      const err = await loginErrorText(page);
      if (err) throw new Error(`Microsoft says: ${err}`);

      if (TEXT.approve.test(text)) {
        const numberEl = await firstVisible(page, SEL.approveNumber);
        const number = numberEl
          ? (await numberEl.innerText()).trim()
          : (text.match(/\b(\d{2,3})\b/)?.[1] ?? "");
        notify({
          kind: "approve",
          number,
          message: number
            ? "Approve the sign-in in Microsoft Authenticator and tap this number:"
            : "Approve the sign-in request in Microsoft Authenticator.",
        });
        await sleep(2000, signal);
        continue;
      }

      if (TEXT.kmsi.test(text)) {
        attempt("stay signed in");
        report('Answering "Stay signed in?" with Yes…');
        const box = await firstVisible(page, SEL.kmsiCheckbox);
        if (box) await box.check().catch(() => {});
        const yes =
          (await visibleByRole(page, ["button"], /^yes$/i)) ??
          (await firstVisible(page, "#acceptButton, #idSIButton9"));
        if (yes) await yes.click();
        else await clickPrimary(page);
        await settle(page, signal);
        continue;
      }

      const pwField = await firstVisible(page, SEL.password);
      if (pwField) {
        if (!password) {
          throw new Error(
            "Microsoft is asking for your password, but OUTLOOK_PASSWORD is empty in .env.",
          );
        }
        attempt("password", 2);
        report("Entering your password…");
        await pwField.fill(password);
        passwordSent = true;
        await submitAndWait(page, pwField, signal);
        continue;
      }

      const emailField = await firstVisible(page, SEL.email);
      if (emailField) {
        attempt("email", 3);
        report("Entering your email address…");
        await emailField.fill(email);
        await submitAndWait(page, emailField, signal);
        continue;
      }

      const looksGood = await visibleByRole(
        page,
        ["button", "link"],
        TEXT.looksGood,
      );
      if (looksGood) {
        attempt("security info check");
        report("Confirming your security info…");
        await looksGood.click();
        await settle(page, signal);
        continue;
      }

      const skip = await findSkip(page);
      if (skip) {
        attempt("skip prompt", 6);
        report("Skipping an optional Microsoft prompt…");
        await skip.click();
        await settle(page, signal);
        continue;
      }

      // Passkey or "send a code" screens: go to the list of other options.
      if (password && !passwordSent && !triedOtherWays) {
        const other = await visibleByRole(
          page,
          ["button", "link"],
          TEXT.otherWays,
        );
        if (other) {
          triedOtherWays = true;
          report("Looking for the password option…");
          await other.click();
          await settle(page, signal);
          continue;
        }
      }

      await sleep(1000, signal);
    }
  }

  async waitForList(page, timeout = 20_000) {
    await page
      .locator(SEL.messageItem)
      .first()
      .waitFor({ state: "visible", timeout })
      .catch(() => {});
  }

  // waitMs: how long to wait for rows to appear. Long right after Outlook
  // loads, short while polling (an empty "Other" tab has no rows at all).
  async listMessages(page, max, waitMs = 15_000) {
    await this.waitForList(page, waitMs);
    const rows = await page
      .locator(SEL.messageItem)
      .evaluateAll(
        (els, limit) =>
          els.slice(0, limit).map((el) => ({
            id: el.getAttribute("data-convid") || el.id || "",
            label: el.getAttribute("aria-label") || "",
            text: el.innerText || "",
          })),
        max,
      )
      .catch(() => []);
    return rows.map((row, index) => ({
      ...row,
      index,
      // A new message in an existing conversation keeps the conversation id
      // but changes the row text, so both go into the key.
      key: `${row.id}|${row.text}`,
    }));
  }

  matchesFilters(item) {
    const hay = `${item.text}\n${item.label}`.toLowerCase();
    const { fromFilters, subjectFilters } = this.config;
    const fromOk =
      fromFilters.length === 0 || fromFilters.some((f) => hay.includes(f));
    const subjectOk =
      subjectFilters.length === 0 ||
      subjectFilters.some((f) => hay.includes(f));
    return fromOk && subjectOk;
  }

  async codeFromItem(page, item, signal) {
    const info = describeItem(item);
    const quick = extractOtp(
      [info.subject, info.preview, item.label].filter(Boolean).join("\n"),
    );
    if (quick) return { code: quick.code, ...info, source: "preview" };

    // Not in the preview: open the message and read the body.
    checkAbort(signal);
    const row = page.locator(SEL.messageItem).nth(item.index);
    await row.click().catch(() => {});
    const body = page.locator(SEL.messageBody).filter({ visible: true });
    await body
      .first()
      .waitFor({ state: "visible", timeout: 8000 })
      .catch(() => {});
    const texts = await body.allInnerTexts().catch(() => []);
    const hit = extractOtp(texts.join("\n"));

    // With the reading pane turned off, the message replaces the list.
    if (!(await firstVisible(page, SEL.messageItem))) {
      await page.goBack().catch(() => {});
      await this.waitForList(page);
    }
    return hit ? { code: hit.code, ...info, source: "body" } : null;
  }

  async switchTab(page, name) {
    const tab = page
      .getByRole("tab", { name: new RegExp(`^${name}`, "i") })
      .filter({ visible: true })
      .first();
    if ((await tab.count()) === 0) return false;
    if ((await tab.getAttribute("aria-selected")) !== "true") {
      await tab.click();
      await sleep(1200);
    }
    return true;
  }

  async inboxTabs(page) {
    const hasOther = await page
      .getByRole("tab", { name: /^other/i })
      .filter({ visible: true })
      .count();
    return hasOther > 0 ? ["Focused", "Other"] : [null];
  }

  async findLatestCode(page, { signal, report }) {
    const { scanCount, fromFilters, subjectFilters } = this.config;
    const tabs = await this.inboxTabs(page);
    for (const [n, tab] of tabs.entries()) {
      checkAbort(signal);
      if (tab) await this.switchTab(page, tab);
      report(
        `Reading the newest ${scanCount} messages${tab ? ` in ${tab}` : ""}…`,
      );
      const rows = await this.listMessages(page, scanCount, n ? 4000 : 15_000);
      const items = rows.filter((i) => this.matchesFilters(i));
      for (const item of items) {
        const hit = await this.codeFromItem(page, item, signal);
        if (hit) {
          if (tab === "Other") await this.switchTab(page, "Focused");
          return hit;
        }
      }
    }
    const filtered = fromFilters.length || subjectFilters.length;
    throw new Error(
      `No code found in the newest ${scanCount} messages${filtered ? " that match OTP_FROM / OTP_SUBJECT" : ""}. Try "Wait for a new code" and then request the code.`,
    );
  }

  async watchForNewCode(page, { signal, report }) {
    const { watchSeconds } = this.config;
    const tabs = await this.inboxTabs(page);
    const seen = new Set();
    for (const [n, tab] of tabs.entries()) {
      if (tab) await this.switchTab(page, tab);
      const rows = await this.listMessages(page, 25, n ? 4000 : 15_000);
      for (const item of rows) seen.add(item.key);
    }

    report(
      `Watching for a new code for up to ${Math.round(watchSeconds / 60) || 1} min. Ask the website to send it now.`,
    );
    const deadline = Date.now() + watchSeconds * 1000;
    let round = 0;
    while (Date.now() < deadline) {
      checkAbort(signal);
      const tab = tabs[round % tabs.length];
      round++;
      if (tab) await this.switchTab(page, tab);

      for (const item of await this.listMessages(page, 10, 1500)) {
        if (seen.has(item.key)) continue;
        seen.add(item.key);
        if (!this.matchesFilters(item)) continue;
        const hit = await this.codeFromItem(page, item, signal);
        if (hit) {
          if (tab === "Other") await this.switchTab(page, "Focused");
          return hit;
        }
      }

      await sleep(3000, signal);
      // Outlook pushes new mail on its own; a reload is a safety net.
      if (Date.now() - this.lastLoad > 60_000) {
        await page.reload({ waitUntil: "domcontentloaded" }).catch(() => {});
        await this.waitForList(page);
        this.lastLoad = Date.now();
      }
    }
    throw new Error(`No new code arrived within ${watchSeconds} seconds.`);
  }
}
