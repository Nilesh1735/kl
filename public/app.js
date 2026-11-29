// Polls the local server and shows the latest code.

const $ = (id) => document.getElementById(id);
const els = {
  account: $("account"),
  pinView: $("pin-view"),
  pinForm: $("pin-form"),
  pin: $("pin"),
  pinError: $("pin-error"),
  mainView: $("main-view"),
  code: $("code"),
  copy: $("copy"),
  meta: $("meta"),
  from: $("from"),
  subject: $("subject"),
  received: $("received"),
  age: $("age"),
  prompt: $("prompt"),
  promptText: $("prompt-text"),
  promptNumber: $("prompt-number"),
  inputForm: $("input-form"),
  mfaCode: $("mfa-code"),
  error: $("error"),
  status: $("status"),
  step: $("step"),
  cancel: $("cancel"),
  latest: $("latest"),
  watch: $("watch"),
  hint: $("hint"),
  log: $("log"),
  forget: $("forget"),
};

const PIN_KEY = "outlook-otp-pin";
let pin = "";
try {
  pin = sessionStorage.getItem(PIN_KEY) ?? "";
} catch {}

let state = null;
let pollTimer = null;
let lastPromptKey = "";
let lastCode = "";

class AuthError extends Error {}

async function api(path, body) {
  const headers = { "x-otp-client": "1" };
  if (pin) headers["x-app-pin"] = pin;
  if (body !== undefined) headers["content-type"] = "application/json";
  const res = await fetch(path, {
    method: body === undefined ? "GET" : "POST",
    headers,
    body: body === undefined ? undefined : JSON.stringify(body),
    cache: "no-store",
  });
  const data = await res.json().catch(() => ({}));
  if (res.status === 401 || res.status === 429) {
    throw new AuthError(data.error || "PIN required.");
  }
  if (!res.ok) throw new Error(data.error || `Request failed (${res.status}).`);
  return data;
}

function showPin(message) {
  clearTimeout(pollTimer);
  els.mainView.hidden = true;
  els.pinView.hidden = false;
  els.pinError.hidden = !message || !pin;
  els.pinError.textContent = message ?? "";
  els.pin.focus();
}

function ago(ms) {
  const s = Math.max(0, Math.round(ms / 1000));
  if (s < 5) return "just now";
  if (s < 60) return `${s} seconds ago`;
  const m = Math.round(s / 60);
  if (m < 60) return m === 1 ? "1 minute ago" : `${m} minutes ago`;
  const h = Math.round(m / 60);
  return h === 1 ? "1 hour ago" : `${h} hours ago`;
}

let clockOffset = 0;

function renderAge() {
  const result = state?.result;
  if (!result) return;
  els.age.textContent = ago(Date.now() + clockOffset - result.foundAt);
}

function render(next) {
  state = next;
  clockOffset = next.now - Date.now();
  els.pinView.hidden = true;
  els.mainView.hidden = false;
  els.account.textContent = next.account ? `Signed in as ${next.account}` : "";

  const busy = next.status === "running" || next.status === "waiting_input";
  const result = next.result;

  els.code.textContent = result?.code ?? "––––––";
  els.code.classList.toggle("empty", !result);
  els.code.classList.toggle("stale", Boolean(result) && busy);
  els.copy.disabled = !result;
  els.meta.hidden = !result;
  if (result) {
    els.from.textContent = result.from || "—";
    els.subject.textContent = result.subject || "—";
    els.received.textContent = result.received || "—";
    renderAge();
  }
  if (result && result.code !== lastCode) {
    lastCode = result.code;
    els.copy.textContent = "Copy";
  }
  document.title =
    result && !busy ? `${result.code} · Outlook OTP` : "Outlook OTP";

  els.status.hidden = !busy;
  els.step.textContent =
    next.status === "waiting_input"
      ? "Waiting for you…"
      : next.step || "Working…";
  els.latest.disabled = busy;
  els.watch.disabled = busy;

  const prompt = next.prompt;
  els.prompt.hidden = !prompt;
  if (prompt) {
    els.promptText.textContent = prompt.message;
    els.promptNumber.hidden = !prompt.number;
    els.promptNumber.textContent = prompt.number ?? "";
    const wantsInput =
      next.status === "waiting_input" && prompt.kind === "code";
    els.inputForm.hidden = !wantsInput;
    const key = `${prompt.kind}|${prompt.message}`;
    if (wantsInput && key !== lastPromptKey) {
      els.mfaCode.value = "";
      els.mfaCode.focus();
    }
    lastPromptKey = key;
  } else {
    lastPromptKey = "";
  }

  els.error.hidden = next.status !== "error";
  els.error.textContent = next.error ?? "";

  const s = next.settings;
  const filters = [...s.fromFilters, ...s.subjectFilters];
  els.hint.textContent =
    `"Wait for a new code" watches your inbox for up to ${Math.round(s.watchSeconds / 60) || 1} min.` +
    (filters.length ? ` Only messages mentioning: ${filters.join(", ")}.` : "");

  const items = next.log.slice().reverse();
  els.log.replaceChildren(
    ...items.map((entry) => {
      const li = document.createElement("li");
      const time = document.createElement("time");
      time.textContent = new Date(entry.at - clockOffset).toLocaleTimeString();
      li.append(time, " ", entry.message);
      return li;
    }),
  );
}

async function poll() {
  clearTimeout(pollTimer);
  try {
    render(await api("/api/state"));
  } catch (err) {
    if (err instanceof AuthError) return showPin(err.message);
    els.error.hidden = false;
    els.error.textContent =
      "Can't reach the Outlook OTP server. Is it still running?";
  }
  const busy =
    state && (state.status === "running" || state.status === "waiting_input");
  pollTimer = setTimeout(poll, busy ? 1000 : 4000);
}

async function action(path, body) {
  try {
    render(await api(path, body));
  } catch (err) {
    if (err instanceof AuthError) return showPin(err.message);
    els.error.hidden = false;
    els.error.textContent = err.message;
  }
  poll();
}

els.pinForm.addEventListener("submit", (event) => {
  event.preventDefault();
  pin = els.pin.value;
  try {
    sessionStorage.setItem(PIN_KEY, pin);
  } catch {}
  els.pin.value = "";
  poll();
});

els.latest.addEventListener("click", () =>
  action("/api/run", { mode: "latest" }),
);
els.watch.addEventListener("click", () =>
  action("/api/run", { mode: "watch" }),
);
els.cancel.addEventListener("click", () => action("/api/cancel", {}));

els.inputForm.addEventListener("submit", (event) => {
  event.preventDefault();
  action("/api/input", { value: els.mfaCode.value });
});

els.forget.addEventListener("click", () => {
  const ok = confirm(
    "Sign out? The saved Outlook session is deleted, so the next fetch signs in again with your password.",
  );
  if (ok) action("/api/forget", {});
});

els.copy.addEventListener("click", async () => {
  const code = state?.result?.code;
  if (!code) return;
  try {
    await navigator.clipboard.writeText(code);
    els.copy.textContent = "Copied";
  } catch {
    const range = document.createRange();
    range.selectNodeContents(els.code);
    const sel = getSelection();
    sel.removeAllRanges();
    sel.addRange(range);
    els.copy.textContent = "Press Ctrl+C";
  }
});

setInterval(renderAge, 1000);
poll();
