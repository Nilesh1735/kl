// Runs the real Playwright automation against test/mock-microsoft.mjs.
// This checks the sign-in loop and inbox reading logic; it can't prove the
// selectors match Microsoft's live pages, which change without notice.

import assert from "node:assert/strict";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { describe, test } from "node:test";
import { OutlookClient } from "../src/outlook.mjs";
import { startMock } from "./mock-microsoft.mjs";

const msg = (
  id,
  from,
  subject,
  preview,
  body = preview,
  time = "10:42 AM",
) => ({
  id,
  from,
  subject,
  preview,
  body,
  time,
});

const newsletter = msg(
  "n1",
  "Daily Digest",
  "Your weekly roundup",
  "Top stories for order 123456 this week",
);
const microsoft = msg(
  "c1",
  "Microsoft account team",
  "Microsoft account security code",
  "Please use the following security code for the Microsoft account ab***@example.org. Security code: 330192",
);

async function setup(t, mockOptions, configOverrides = {}) {
  const mock = await startMock(mockOptions);
  const dir = await mkdtemp(join(tmpdir(), "otp-test-"));
  const config = {
    email: "me@example.org",
    password: "right-pass",
    mailUrl: mock.mailUrl,
    headless: true,
    channel: undefined,
    fromFilters: [],
    subjectFilters: [],
    scanCount: 5,
    watchSeconds: 30,
    idleMinutes: 1,
    profileDir: join(dir, "profile"),
    ...configOverrides,
  };
  const client = new OutlookClient(config);
  t.after(async () => {
    await client.close();
    await mock.close();
    await rm(dir, { recursive: true, force: true });
  });
  return { mock, client, config };
}

function job(mode, { answers = [] } = {}) {
  const log = [];
  const asked = [];
  return {
    log,
    asked,
    mode,
    signal: new AbortController().signal,
    report: (m) => log.push(m),
    notify: (p) => log.push(`notify: ${p.message}`),
    ask: async (p) => {
      asked.push(p);
      return answers.shift() ?? "000000";
    },
  };
}

describe("Outlook automation against the mock", { timeout: 300_000 }, () => {
  test("classic sign-in, skips a newsletter, then reuses the saved session", async (t) => {
    const { client, mock } = await setup(t, {
      variant: "classic",
      focused: [newsletter, microsoft],
    });

    const first = job("latest");
    const hit = await client.getCode(first);
    assert.equal(hit.code, "330192");
    assert.equal(hit.from, "Microsoft account team");
    assert.equal(hit.subject, "Microsoft account security code");
    assert.equal(hit.received, "10:42 AM");
    assert.equal(hit.source, "preview");
    assert.ok(
      first.log.includes("Entering your password…"),
      first.log.join("\n"),
    );
    assert.equal(mock.stats.passwordPosts, 1);

    // Restart the browser: the saved profile should skip sign-in.
    await client.close();
    const second = job("latest");
    assert.equal((await client.getCode(second)).code, "330192");
    assert.ok(
      !second.log.includes("Entering your password…"),
      second.log.join("\n"),
    );
    assert.equal(mock.stats.passwordPosts, 1);
  });

  test("product page first: goes to the sign-in page, not back to the product page", async (t) => {
    const { client, mock } = await setup(t, {
      variant: "classic",
      landing: true,
      focused: [microsoft],
    });
    const run = job("latest");
    assert.equal((await client.getCode(run)).code, "330192");
    assert.ok(
      run.log.some((l) => l.includes("Outlook start page")),
      run.log.join("\n"),
    );
    assert.equal(mock.stats.passwordPosts, 1);
  });

  test("an unknown email stops with Microsoft's message, ignoring the decoy password box", async (t) => {
    const { client, mock } = await setup(
      t,
      { variant: "classic", focused: [microsoft] },
      { email: "nobody@example.org" },
    );
    const run = job("latest");
    await assert.rejects(client.getCode(run), /couldn't find an account/);
    assert.ok(
      run.log.includes("Entering your email address…"),
      run.log.join("\n"),
    );
    assert.ok(!run.log.includes("Entering your password…"), run.log.join("\n"));
    assert.equal(mock.stats.passwordPosts, 0);
  });

  test("skips Microsoft's add-a-backup-email screen when it can be skipped", async (t) => {
    const { client, mock } = await setup(t, {
      variant: "classic",
      interrupt: "skippable",
      focused: [microsoft],
    });
    const run = job("latest");
    assert.equal((await client.getCode(run)).code, "330192");
    assert.ok(
      run.log.some((l) => l.startsWith("Skipping Microsoft's request")),
      run.log.join("\n"),
    );
    assert.equal(mock.stats.addEmailPosts, 0);
  });

  test("a required backup email stops with a clear message and fills nothing in", async (t) => {
    const { client, mock } = await setup(t, {
      variant: "classic",
      interrupt: "required",
      focused: [microsoft],
    });
    await assert.rejects(
      client.getCode(job("latest")),
      /backup email or phone/,
    );
    assert.equal(mock.stats.addEmailPosts, 0);
  });

  test("modern sign-in: avoids 'send a code', asks for MFA, skips the prompt", async (t) => {
    const { client, mock } = await setup(t, {
      variant: "modern",
      mfa: true,
      focused: [microsoft],
    });
    const run = job("latest", { answers: ["777111"] });
    const hit = await client.getCode(run);
    assert.equal(hit.code, "330192");
    assert.equal(run.asked.length, 1);
    assert.equal(run.asked[0].kind, "code");
    assert.equal(mock.stats.codePosts, 1);
    assert.ok(
      run.log.includes("Looking for the password option…"),
      run.log.join("\n"),
    );
    assert.ok(
      run.log.some((l) => l.startsWith("Skipping Microsoft's request")),
      run.log.join("\n"),
    );
  });

  test("classic MFA: a wrong code is asked for again", async (t) => {
    const { client, mock } = await setup(t, {
      variant: "classic",
      mfa: true,
      focused: [microsoft],
    });
    const run = job("latest", { answers: ["111111", "777111"] });
    assert.equal((await client.getCode(run)).code, "330192");
    assert.equal(run.asked.length, 2);
    assert.match(run.asked[1].message, /didn't work/);
    assert.equal(mock.stats.codePosts, 2);
  });

  test("a wrong password stops right away", async (t) => {
    const { client, mock } = await setup(
      t,
      { variant: "modern", focused: [microsoft] },
      { password: "nope" },
    );
    await assert.rejects(client.getCode(job("latest")), /incorrect/);
    assert.equal(mock.stats.passwordPosts, 1);
  });

  test("finds a code that is only in the body of a message in Other", async (t) => {
    const hidden = msg(
      "o1",
      "Shop",
      "Your sign-in link",
      "Hi, here is what you asked for",
      "Hi,\n\nYour one-time code is 615243.\n\nIt expires in 10 minutes.",
    );
    const { client } = await setup(t, {
      variant: "classic",
      focused: [newsletter],
      other: [hidden],
    });
    const hit = await client.getCode(job("latest"));
    assert.equal(hit.code, "615243");
    assert.equal(hit.source, "body");
  });

  test("OTP_FROM picks the matching sender", async (t) => {
    const bank = msg("b1", "Big Bank", "Your OTP", "Your OTP is 902211");
    const { client } = await setup(
      t,
      { variant: "classic", focused: [bank, microsoft] },
      { fromFilters: ["microsoft"] },
    );
    assert.equal((await client.getCode(job("latest"))).code, "330192");
  });

  test("watch mode catches a new code in an existing conversation", async (t) => {
    const { client, mock } = await setup(t, {
      variant: "classic",
      focused: [microsoft, newsletter],
    });
    const run = job("watch");
    const pending = client.getCode(run);
    // Wait until the watcher has taken its baseline, then deliver.
    while (!run.log.some((l) => l.startsWith("Watching"))) {
      await new Promise((r) => setTimeout(r, 200));
    }
    mock.deliver("focused", {
      ...microsoft,
      time: "10:51 AM",
      preview: microsoft.preview.replace("330192", "478120"),
    });
    const hit = await pending;
    assert.equal(hit.code, "478120");
    assert.equal(hit.received, "10:51 AM");
  });

  test("cancelling stops a watch", async (t) => {
    const { client } = await setup(t, {
      variant: "classic",
      focused: [newsletter],
    });
    const controller = new AbortController();
    const run = { ...job("watch"), signal: controller.signal };
    const pending = client.getCode(run);
    while (!run.log.some((l) => l.startsWith("Watching"))) {
      await new Promise((r) => setTimeout(r, 200));
    }
    controller.abort();
    await assert.rejects(pending, { name: "Cancelled" });
  });
});
