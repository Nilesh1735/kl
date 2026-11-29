// A stand-in for Microsoft sign-in and Outlook on the web, for tests only.
// Sign-in pages are served on http://localhost:PORT and the mailbox on
// http://127.0.0.1:PORT, the way login.live.com and outlook.live.com are
// separate hosts. Two sign-in styles are mimicked:
//   classic: loginfmt / passwd / idSIButton9 / otc, one form per page
//   modern:  usernameEntry / passwordEntry / data-testid buttons, a
//            "send a code" screen first, six code boxes, a skip prompt
// With `landing: true`, a signed-out visit to the mailbox goes to a product
// page on http://127.0.0.2:PORT, like microsoft.com's Outlook page, unless
// the address has prompt=select_account. That matches the live site as
// checked on 29 Nov 2026, including /owa/ bouncing back to the product page.

import { randomUUID } from "node:crypto";
import http from "node:http";

const page = (title, body) =>
  `<!doctype html><html><head><meta charset="utf-8"><title>${title}</title></head><body>${body}</body></html>`;

function readForm(req) {
  return new Promise((resolve) => {
    let data = "";
    req.on("data", (c) => {
      data += c;
    });
    req.on("end", () => resolve(Object.fromEntries(new URLSearchParams(data))));
  });
}

function cookies(req) {
  return Object.fromEntries(
    (req.headers.cookie ?? "")
      .split(/;\s*/)
      .filter(Boolean)
      .map((c) => c.split("=")),
  );
}

export async function startMock({
  variant = "classic",
  mfa = false,
  password = "right-pass",
  mfaCode = "777111",
  focused = [],
  other = [],
  landing = false,
  email = "me@example.org",
  // "skippable" or "required": after the password, Microsoft asks to add a
  // backup email ("Help protect your account"), as seen on 29 Nov 2026.
  interrupt = null,
} = {}) {
  const inbox = { focused: [...focused], other: [...other] };
  const sessions = new Set();
  const stats = { passwordPosts: 0, codePosts: 0, addEmailPosts: 0 };
  let port = 0;
  const loginBase = () => `http://localhost:${port}`;
  const mailBase = () => `http://127.0.0.1:${port}`;
  const landingBase = () => `http://127.0.0.2:${port}`;

  const modern = variant === "modern";

  const emailPage = (error = "") =>
    modern
      ? page(
          "Sign in",
          `<h1>Sign in</h1><form method="post" action="/login/email"><input id="usernameEntry" name="loginfmt" type="email"><button type="submit" data-testid="primaryButton">Next</button></form><a href="#">Create account</a>`,
        )
      : page(
          "Sign in",
          `<div>Sign in</div>${error ? `<div id="usernameError">${error}</div>` : ""}<form method="post" action="/login/email"><input type="email" name="loginfmt" id="i0116"><input name="passwd" type="password" id="i0118" class="moveOffScreen" aria-hidden="true" tabindex="-1" style="position:fixed;right:0;bottom:0;width:10px;height:13px;opacity:0"><input type="submit" id="idSIButton9" value="Next"></form>`,
        );

  const passwordPage = (error = "") =>
    modern
      ? page(
          "Enter password",
          `<h1>Enter your password</h1>${error ? `<div data-testid="passwordError" role="alert">${error}</div>` : ""}<form method="post" action="/login/password"><input id="passwordEntry" name="passwd" type="password"><button type="submit" data-testid="primaryButton">Next</button></form><button type="button">Forgot password?</button>`,
        )
      : page(
          "Enter password",
          `<div>Enter password</div>${error ? `<div id="passwordError">${error}</div>` : ""}<form method="post" action="/login/password"><input type="email" name="loginfmt" style="display:none"><input type="password" name="passwd" id="i0118"><input type="submit" id="idSIButton9" value="Sign in"></form>`,
        );

  const codePage = (error = "") =>
    modern
      ? page(
          "Enter code",
          `<h1>Enter your code</h1><p>We sent a code to ab*****@example.org</p>${error ? `<div role="alert">${error}</div>` : ""}<form method="post" action="/login/otc" id="f">${[0, 1, 2, 3, 4, 5].map((i) => `<input id="codeEntry-${i}" maxlength="1" inputmode="numeric">`).join("")}<input type="hidden" name="otc" id="otc"><button type="submit" data-testid="primaryButton">Next</button></form>
<script>
const boxes=[...document.querySelectorAll('[id^=codeEntry-]')];
boxes.forEach((b,i)=>b.addEventListener('input',()=>{if(b.value&&boxes[i+1])boxes[i+1].focus();}));
document.getElementById('f').addEventListener('submit',()=>{document.getElementById('otc').value=boxes.map(b=>b.value).join('');});
</script>`,
        )
      : page(
          "Enter code",
          `<div id="idDiv_SAOTCC_Description">Enter the code we texted to your phone ***-***-12</div>${error ? `<div id="idSpan_SAOTCC_Error_OTC">${error}</div>` : ""}<form method="post" action="/login/otc"><input name="otc" id="idTxtBx_SAOTCC_OTC"><label><input type="checkbox" id="idChkBx_SAOTCC_TD" name="remember">Don't ask again</label><input type="submit" id="idSubmit_SAOTCC_Continue" value="Verify"></form>`,
        );

  const kmsiPage = () =>
    modern
      ? page(
          "Stay signed in?",
          `<h1>Stay signed in?</h1><form method="post" action="/login/kmsi"><label data-testid="checkbox"><input type="checkbox" name="dontshow">Don't show this again</label><button type="submit" data-testid="secondaryButton" name="answer" value="no">No</button><button type="submit" data-testid="primaryButton" name="answer" value="yes">Yes</button></form>`,
        )
      : page(
          "Stay signed in?",
          `<div>Stay signed in?</div><form method="post" action="/login/kmsi"><input type="checkbox" id="KmsiCheckboxField" name="dontshow"><input type="button" id="idBtn_Back" value="No"><input type="submit" id="idSIButton9" name="answer" value="Yes"></form>`,
        );

  const helpProtectPage = () =>
    page(
      "Help protect your account",
      `<h1>Help protect your account</h1><p>Add an email so you can safely sign in to your Microsoft account if you ever get locked out. <a href="#">Learn more</a></p><button type="button" data-testid="primaryButton" onclick="location.href='/login/add-email'">Add email</button>${interrupt === "skippable" ? '<a href="/login/kmsi-page">Not now</a>' : ""}`,
    );

  const afterPassword = () =>
    interrupt
      ? helpProtectPage()
      : mfa
        ? codePage()
        : modern
          ? protectPage()
          : kmsiPage();

  const protectPage = () =>
    page(
      "Protect your account",
      `<h1>Let's protect your account</h1><p>Add another way to verify it's you.</p><button type="button" data-testid="primaryButton" onclick="alert('should not click')">Next</button><a href="/login/kmsi-page">Skip for now (7 days until this is required)</a>`,
    );

  const inboxPage = () =>
    page(
      "Mail - Outlook",
      `<div role="tablist"><button role="tab" id="t-focused" aria-selected="true">Focused</button><button role="tab" id="t-other" aria-selected="false">Other</button></div>
<button aria-label="New mail">New mail</button>
<div aria-label="Message list" role="listbox" id="list"></div>
<div id="reading"></div>
<script>
let tab='focused', data=null, last='';
const list=document.getElementById('list'), reading=document.getElementById('reading');
function row(m){const el=document.createElement('div');el.setAttribute('role','option');el.dataset.convid=m.id;el.tabIndex=0;
 for(const t of [m.from.slice(0,2).toUpperCase(),m.from,m.subject,m.time,m.preview]){const d=document.createElement('div');d.textContent=t;el.append(d);}
 el.addEventListener('click',()=>{const b=document.createElement('div');b.setAttribute('aria-label','Message body');b.textContent=m.body;reading.replaceChildren(b);});
 return el;}
function render(){const items=data[tab];const key=tab+JSON.stringify(items);if(key===last)return;last=key;list.replaceChildren(...items.map(row));}
async function load(){data=await (await fetch('/test/inbox')).json();render();}
for(const name of ['focused','other'])document.getElementById('t-'+name).addEventListener('click',()=>{tab=name;document.getElementById('t-focused').setAttribute('aria-selected',String(name==='focused'));document.getElementById('t-other').setAttribute('aria-selected',String(name==='other'));reading.replaceChildren();render();});
load();setInterval(load,700);
</script>`,
    );

  const send = (res, html, headers = {}) => {
    res.writeHead(200, {
      "Content-Type": "text/html; charset=utf-8",
      ...headers,
    });
    res.end(html);
  };
  const redirect = (res, location, headers = {}) => {
    res.writeHead(302, { Location: location, ...headers });
    res.end();
  };

  const server = http.createServer(async (req, res) => {
    const url = new URL(req.url, "http://x");
    const onMailHost = req.headers.host?.startsWith("127.0.0.1");
    const onLandingHost = req.headers.host?.startsWith("127.0.0.2");
    const path = url.pathname;

    if (onLandingHost) {
      // Like go.microsoft.com/fwlink/p/?LinkID=2125442, which the real
      // page's "Sign in to Outlook" buttons use.
      if (path === "/fwlink") {
        return redirect(
          res,
          `${mailBase()}/mail/?prompt=select_account&deeplink=mail%2F0%2F`,
        );
      }
      // The header "Sign in" signs in to the product site and comes back
      // here; the /owa/ link bounces back here too.
      return send(
        res,
        page(
          "Microsoft Outlook: AI Email & Calendar",
          `<header><a href="/">Microsoft</a> <a href="${loginBase()}/login?wreply=landing">Sign in</a></header>
<main><h1>Microsoft Outlook</h1><p>Manage email and calendar.</p>
<a href="${mailBase()}/owa/?nlp=1" aria-label="Sign in to Outlook" style="padding:12px;background:#000;color:#fff">Sign in</a> <a href="#">Download</a>
<section><h2>What happened to Hotmail?</h2><a href="/fwlink" aria-label="Sign in to Outlook">Sign in</a></section></main>
<footer><form onsubmit="alert('newsletter');return false"><input type="email" placeholder="Email address"><button>Subscribe</button></form></footer>`,
        ),
      );
    }

    if (onMailHost) {
      if (path === "/test/inbox") {
        res.writeHead(200, { "Content-Type": "application/json" });
        return res.end(JSON.stringify(inbox));
      }
      if (path === "/auth") {
        const token = url.searchParams.get("token");
        if (!sessions.has(token)) return redirect(res, `${loginBase()}/login`);
        return redirect(res, "/mail/0/", {
          "Set-Cookie": `sid=${token}; Path=/; Max-Age=86400; HttpOnly`,
        });
      }
      const signedIn = sessions.has(cookies(req).sid);
      if (path === "/owa/") return redirect(res, "/mail/");
      if (path.startsWith("/mail/")) {
        if (!signedIn) {
          const prompt = url.searchParams.get("prompt") === "select_account";
          return redirect(
            res,
            landing && !prompt
              ? `${landingBase()}/en-us/microsoft-365/outlook?deeplink=%2Fmail%2F0%2F`
              : `${loginBase()}/login`,
          );
        }
        return send(res, inboxPage());
      }
      res.writeHead(404);
      return res.end();
    }

    if (req.method === "GET" && path === "/login") {
      const back = url.searchParams.get("wreply") === "landing";
      return send(res, emailPage(), {
        "Set-Cookie": back ? "ret=landing; Path=/" : "ret=; Path=/; Max-Age=0",
      });
    }
    if (req.method === "POST" && path === "/login/email") {
      const form = await readForm(req);
      if (form.loginfmt !== email) {
        return send(
          res,
          emailPage(
            "We couldn't find an account with that username. Try another, or get a new Microsoft account.",
          ),
        );
      }
      if (modern) {
        return send(
          res,
          page(
            "Get a code",
            `<h1>Get a code to sign in</h1><p>We'll send a code to your email.</p><button type="button" data-testid="primaryButton" onclick="alert('should not send')">Send code</button><a href="/login/options">Other ways to sign in</a>`,
          ),
        );
      }
      return send(res, passwordPage());
    }
    if (path === "/login/options") {
      return send(
        res,
        page(
          "Choose a way",
          `<h1>Other ways to sign in</h1><div role="listbox"><a role="option" href="/login/pw">Use your password</a><a role="option" href="#">Send a code to ab*****@example.org</a></div>`,
        ),
      );
    }
    if (path === "/login/pw") return send(res, passwordPage());
    if (req.method === "POST" && path === "/login/password") {
      stats.passwordPosts++;
      const form = await readForm(req);
      if (form.passwd !== password) {
        return send(
          res,
          passwordPage("Your account or password is incorrect."),
        );
      }
      return send(res, afterPassword());
    }
    if (req.method === "POST" && path === "/login/otc") {
      stats.codePosts++;
      const form = await readForm(req);
      if (form.otc !== mfaCode)
        return send(
          res,
          codePage("That code didn't work. Check the code and try again."),
        );
      return send(res, modern ? protectPage() : kmsiPage());
    }
    if (path === "/login/kmsi-page") return send(res, kmsiPage());
    if (path === "/login/add-email" && req.method === "GET") {
      return send(
        res,
        page(
          "Help protect your account",
          `<h1>Help protect your account</h1><form method="post" action="/login/add-email"><input type="email" name="EmailAddress" placeholder="someone@example.com"><button type="submit" data-testid="primaryButton">Next</button></form>`,
        ),
      );
    }
    if (path === "/login/add-email" && req.method === "POST") {
      stats.addEmailPosts++;
      await readForm(req);
      return send(res, kmsiPage());
    }
    if (req.method === "POST" && path === "/login/kmsi") {
      if (cookies(req).ret === "landing") {
        return redirect(res, `${landingBase()}/en-us/microsoft-365/outlook`);
      }
      const token = randomUUID();
      sessions.add(token);
      return redirect(res, `${mailBase()}/auth?token=${token}`);
    }
    res.writeHead(404);
    res.end();
  });

  await new Promise((resolve) => server.listen(0, resolve));
  port = server.address().port;

  return {
    mailUrl: `${mailBase()}/mail/0/`,
    stats,
    deliver(tab, message) {
      const list = inbox[tab];
      const i = list.findIndex((m) => m.id === message.id);
      if (i !== -1) list.splice(i, 1);
      list.unshift(message);
    },
    close: () =>
      new Promise((resolve) => {
        server.closeAllConnections();
        server.close(resolve);
      }),
  };
}
