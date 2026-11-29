import assert from "node:assert/strict";
import http from "node:http";
import { describe, test } from "node:test";
import { createApp } from "../src/server.mjs";

function fakeRunner() {
  const calls = [];
  return {
    calls,
    snapshot: () => ({ status: "idle", result: { code: "123456" } }),
    start: (mode) => {
      calls.push(["start", mode]);
      return true;
    },
    provideInput: (v) => {
      calls.push(["input", v]);
      return true;
    },
    cancel: () => calls.push(["cancel"]),
    forget: async () => calls.push(["forget"]),
  };
}

async function serve(t, overrides = {}) {
  const runner = fakeRunner();
  const config = {
    host: "127.0.0.1",
    port: 0,
    allowedHosts: [],
    pin: "",
    ...overrides,
  };
  const app = createApp(config, runner);
  await new Promise((r) => app.listen(0, "127.0.0.1", r));
  t.after(() => new Promise((r) => app.close(r)));
  return { runner, port: app.address().port };
}

function request(port, path, { method = "GET", headers = {}, body } = {}) {
  return new Promise((resolve, reject) => {
    const req = http.request(
      {
        host: "127.0.0.1",
        port,
        path,
        method,
        headers: { host: `localhost:${port}`, ...headers },
      },
      (res) => {
        let data = "";
        res.on("data", (c) => {
          data += c;
        });
        res.on("end", () => {
          let json = null;
          try {
            json = JSON.parse(data);
          } catch {}
          resolve({
            status: res.statusCode,
            headers: res.headers,
            json,
            text: data,
          });
        });
      },
    );
    req.on("error", reject);
    if (body !== undefined) req.write(JSON.stringify(body));
    req.end();
  });
}

const api = { "x-otp-client": "1" };

describe("server", () => {
  test("serves the page with a strict CSP", async (t) => {
    const { port } = await serve(t);
    const res = await request(port, "/");
    assert.equal(res.status, 200);
    assert.match(res.headers["content-security-policy"], /default-src 'none'/);
    assert.match(res.text, /Outlook OTP/);
  });

  test("rejects unknown Host headers (DNS rebinding)", async (t) => {
    const { port } = await serve(t);
    const res = await request(port, "/api/state", {
      headers: { ...api, host: "evil.example:80" },
    });
    assert.equal(res.status, 421);
  });

  test("API needs the client header and a same-origin Origin", async (t) => {
    const { port } = await serve(t);
    assert.equal((await request(port, "/api/state")).status, 403);
    const cross = await request(port, "/api/state", {
      headers: { ...api, origin: "https://evil.example" },
    });
    assert.equal(cross.status, 403);
    const ok = await request(port, "/api/state", {
      headers: { ...api, origin: `http://localhost:${port}` },
    });
    assert.equal(ok.status, 200);
    assert.equal(ok.json.result.code, "123456");
  });

  test("PIN: missing, wrong, locked out, right", async (t) => {
    const { port } = await serve(t, { pin: "correct-horse" });
    const missing = await request(port, "/api/state", { headers: api });
    assert.equal(missing.status, 401);
    assert.equal(missing.json.pinRequired, true);
    assert.equal(missing.json.result, undefined);

    for (let i = 0; i < 4; i++) {
      const wrong = await request(port, "/api/state", {
        headers: { ...api, "x-app-pin": "guess" },
      });
      assert.equal(wrong.status, 401);
    }
    const fifth = await request(port, "/api/state", {
      headers: { ...api, "x-app-pin": "guess" },
    });
    assert.equal(fifth.status, 401);
    const locked = await request(port, "/api/state", {
      headers: { ...api, "x-app-pin": "correct-horse" },
    });
    assert.equal(locked.status, 429);
  });

  test("PIN: the right one works", async (t) => {
    const { port } = await serve(t, { pin: "correct-horse" });
    const res = await request(port, "/api/state", {
      headers: { ...api, "x-app-pin": "correct-horse" },
    });
    assert.equal(res.status, 200);
  });

  test("run, input and cancel reach the runner", async (t) => {
    const { port, runner } = await serve(t);
    const post = (path, body) =>
      request(port, path, {
        method: "POST",
        headers: { ...api, "content-type": "application/json" },
        body,
      });
    assert.equal((await post("/api/run", { mode: "watch" })).status, 202);
    assert.equal((await post("/api/input", { value: "77-71-11" })).status, 200);
    assert.equal((await post("/api/input", { value: "<script>" })).status, 400);
    assert.equal((await post("/api/cancel", {})).status, 200);
    assert.deepEqual(runner.calls, [
      ["start", "watch"],
      ["input", "777111"],
      ["cancel"],
    ]);
  });
});
