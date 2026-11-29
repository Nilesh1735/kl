// Small HTTP server for the web page. No framework, no third-party requests.
//
// Protection, in order:
//  - Host header allowlist, so a malicious site can't reach this server
//    through DNS rebinding.
//  - API calls need the x-otp-client header and a same-origin Origin, so
//    other sites open in your browser can't call it (the header forces a
//    CORS preflight, which this server never approves).
//  - APP_PIN, required whenever HOST lets other devices connect.

import { createHash, timingSafeEqual } from "node:crypto";
import { readFile } from "node:fs/promises";
import http from "node:http";
import { join } from "node:path";
import { pathToFileURL } from "node:url";
import { configProblems, isLoopback, loadConfig, ROOT } from "./config.mjs";
import { JobRunner } from "./jobs.mjs";
import { OutlookClient } from "./outlook.mjs";

const PUBLIC = join(ROOT, "public");
const STATIC = {
  "/": ["index.html", "text/html; charset=utf-8"],
  "/app.js": ["app.js", "text/javascript; charset=utf-8"],
  "/style.css": ["style.css", "text/css; charset=utf-8"],
};

const SECURITY_HEADERS = {
  "Content-Security-Policy":
    "default-src 'none'; script-src 'self'; style-src 'self'; img-src 'self' data:; connect-src 'self'; form-action 'self'; frame-ancestors 'none'; base-uri 'none'",
  "X-Content-Type-Options": "nosniff",
  "X-Frame-Options": "DENY",
  "Referrer-Policy": "no-referrer",
  "Cache-Control": "no-store",
  "Cross-Origin-Opener-Policy": "same-origin",
  "Cross-Origin-Resource-Policy": "same-origin",
};

const MAX_PIN_FAILURES = 5;
const LOCKOUT_MS = 5 * 60_000;

function digest(value) {
  return createHash("sha256").update(String(value)).digest();
}

function send(res, status, body, type = "application/json; charset=utf-8") {
  const payload =
    typeof body === "string" || Buffer.isBuffer(body)
      ? body
      : JSON.stringify(body);
  res.writeHead(status, { ...SECURITY_HEADERS, "Content-Type": type });
  res.end(payload);
}

async function readJson(req) {
  let size = 0;
  const chunks = [];
  for await (const chunk of req) {
    size += chunk.length;
    if (size > 4096)
      throw Object.assign(new Error("Too large"), { status: 413 });
    chunks.push(chunk);
  }
  if (chunks.length === 0) return {};
  try {
    return JSON.parse(Buffer.concat(chunks).toString("utf8"));
  } catch {
    throw Object.assign(new Error("Invalid JSON"), { status: 400 });
  }
}

export function createApp(config, runner) {
  const port = () => app.address()?.port ?? config.port;
  const allowedHosts = () => {
    if (config.allowedHosts.length) return new Set(config.allowedHosts);
    if (isLoopback(config.host)) {
      const p = port();
      return new Set([`localhost:${p}`, `127.0.0.1:${p}`, `[::1]:${p}`]);
    }
    return null; // reachable from the network: rely on APP_PIN
  };
  const failures = new Map();

  function hostAllowed(req) {
    const allowed = allowedHosts();
    if (!allowed) return true;
    return allowed.has((req.headers.host ?? "").toLowerCase());
  }

  function sameOrigin(req) {
    const origin = req.headers.origin;
    if (!origin) return true;
    try {
      return new URL(origin).host === req.headers.host;
    } catch {
      return false;
    }
  }

  function pinCheck(req) {
    if (!config.pin) return { ok: true };
    const ip = req.socket.remoteAddress ?? "?";
    const entry = failures.get(ip);
    if (entry && entry.until > Date.now()) {
      return {
        ok: false,
        status: 429,
        error: "Too many wrong PINs. Wait 5 minutes.",
      };
    }
    const given = req.headers["x-app-pin"];
    if (
      typeof given === "string" &&
      timingSafeEqual(digest(given), digest(config.pin))
    ) {
      failures.delete(ip);
      return { ok: true };
    }
    if (!given)
      return {
        ok: false,
        status: 401,
        error: "PIN required.",
        pinRequired: true,
      };

    const count = (entry?.count ?? 0) + 1;
    const locked = count >= MAX_PIN_FAILURES;
    failures.set(ip, {
      count: locked ? 0 : count,
      until: locked ? Date.now() + LOCKOUT_MS : 0,
    });
    return { ok: false, status: 401, error: "Wrong PIN.", pinRequired: true };
  }

  async function handleApi(req, res, path) {
    if (req.headers["x-otp-client"] !== "1" || !sameOrigin(req)) {
      return send(res, 403, { error: "Forbidden" });
    }
    const auth = pinCheck(req);
    if (!auth.ok) {
      return send(res, auth.status, {
        error: auth.error,
        pinRequired: auth.pinRequired,
      });
    }

    if (req.method === "GET" && path === "/api/state") {
      return send(res, 200, runner.snapshot());
    }
    if (req.method !== "POST")
      return send(res, 405, { error: "Method not allowed" });

    const body = await readJson(req);
    switch (path) {
      case "/api/run": {
        const mode = body.mode === "watch" ? "watch" : "latest";
        if (!runner.start(mode)) {
          return send(res, 409, { error: "Already working on it." });
        }
        return send(res, 202, runner.snapshot());
      }
      case "/api/input": {
        const value = String(body.value ?? "").trim();
        if (!/^[A-Za-z0-9-]{4,12}$/.test(value)) {
          return send(res, 400, {
            error: "Enter the code Microsoft sent you.",
          });
        }
        if (!runner.provideInput(value.replace(/-/g, ""))) {
          return send(res, 409, { error: "Nothing is waiting for a code." });
        }
        return send(res, 200, runner.snapshot());
      }
      case "/api/cancel":
        runner.cancel();
        return send(res, 200, runner.snapshot());
      case "/api/forget":
        await runner.forget();
        return send(res, 200, runner.snapshot());
      default:
        return send(res, 404, { error: "Not found" });
    }
  }

  const app = http.createServer(async (req, res) => {
    try {
      if (!hostAllowed(req)) {
        return send(res, 421, "Unknown host", "text/plain; charset=utf-8");
      }
      const path = new URL(req.url ?? "/", "http://x").pathname;
      if (path.startsWith("/api/")) return await handleApi(req, res, path);

      const file = STATIC[path];
      if (!file || (req.method !== "GET" && req.method !== "HEAD")) {
        return send(res, 404, "Not found", "text/plain; charset=utf-8");
      }
      const content = await readFile(join(PUBLIC, file[0]));
      return send(res, 200, req.method === "HEAD" ? "" : content, file[1]);
    } catch (err) {
      const status = err?.status ?? 500;
      if (status === 500) console.error(err);
      if (!res.headersSent)
        send(res, status, {
          error: status === 500 ? "Server error" : err.message,
        });
    }
  });
  return app;
}

async function main() {
  const config = loadConfig();
  const problems = configProblems(config);
  if (problems.length) {
    console.error(
      `Can't start:\n- ${problems.join("\n- ")}\nSee .env.example.`,
    );
    process.exit(1);
  }
  if (!config.password) {
    console.warn(
      "OUTLOOK_PASSWORD is empty. That's fine only if a saved session exists.",
    );
  }

  const client = new OutlookClient(config);
  const runner = new JobRunner(client, config);
  const app = createApp(config, runner);

  app.listen(config.port, config.host, () => {
    const shown = config.host.includes(":") ? `[${config.host}]` : config.host;
    const address = `http://${shown === "127.0.0.1" ? "localhost" : shown}:${app.address().port}`;
    console.log(`Outlook OTP is running at ${address}`);
    if (!config.headless)
      console.log(
        "HEADLESS=false: a browser window opens when you fetch a code.",
      );
  });

  let closing = false;
  const stop = async () => {
    if (closing) return;
    closing = true;
    console.log("\nShutting down…");
    app.close();
    await runner.shutdown();
    process.exit(0);
  };
  process.on("SIGINT", stop);
  process.on("SIGTERM", stop);
}

if (
  process.argv[1] &&
  import.meta.url === pathToFileURL(process.argv[1]).href
) {
  main();
}
