import { existsSync } from "node:fs";
import { dirname, join, resolve } from "node:path";
import { fileURLToPath } from "node:url";

export const ROOT = resolve(dirname(fileURLToPath(import.meta.url)), "..");

const LOOPBACK = new Set(["127.0.0.1", "localhost", "::1"]);

export function isLoopback(host) {
  return LOOPBACK.has(host);
}

function bool(value, fallback) {
  if (value === undefined || value === "") return fallback;
  return /^(1|true|yes|on)$/i.test(value.trim());
}

function int(value, fallback, min, max) {
  const n = Number.parseInt(value ?? "", 10);
  if (!Number.isFinite(n)) return fallback;
  return Math.min(max, Math.max(min, n));
}

function list(value) {
  return (value ?? "")
    .split(",")
    .map((s) => s.trim().toLowerCase())
    .filter(Boolean);
}

/** Reads settings from the environment, loading `.env` first if present. */
export function loadConfig(env = process.env) {
  const envFile = join(ROOT, ".env");
  if (env === process.env && existsSync(envFile)) process.loadEnvFile(envFile);

  return {
    email: env.OUTLOOK_EMAIL?.trim() ?? "",
    password: env.OUTLOOK_PASSWORD ?? "",
    mailUrl: env.OUTLOOK_URL?.trim() || "https://outlook.live.com/mail/0/",
    host: env.HOST?.trim() || "127.0.0.1",
    port: int(env.PORT, 3000, 0, 65535),
    allowedHosts: list(env.ALLOWED_HOSTS),
    pin: env.APP_PIN ?? "",
    headless: bool(env.HEADLESS, true),
    channel: env.BROWSER_CHANNEL?.trim() || undefined,
    fromFilters: list(env.OTP_FROM),
    subjectFilters: list(env.OTP_SUBJECT),
    scanCount: int(env.SCAN_COUNT, 5, 1, 25),
    watchSeconds: int(env.WATCH_TIMEOUT_SECONDS, 180, 10, 1800),
    idleMinutes: int(env.IDLE_CLOSE_MINUTES, 10, 1, 1440),
    profileDir: resolve(ROOT, env.PROFILE_DIR || ".auth/profile"),
  };
}

/** Returns a list of problems that stop the server from starting safely. */
export function configProblems(config) {
  const problems = [];
  if (!config.email) problems.push("OUTLOOK_EMAIL is not set.");
  if (!isLoopback(config.host) && config.pin.length < 6) {
    problems.push(
      `HOST is ${config.host}, so other devices can reach this page. Set APP_PIN (6+ characters) so they can't read your codes.`,
    );
  }
  return problems;
}

export function maskEmail(email) {
  const [user = "", domain = ""] = email.split("@");
  if (!domain) return email ? `${email.slice(0, 2)}…` : "";
  return `${user.slice(0, 2)}${"•".repeat(Math.max(1, user.length - 2))}@${domain}`;
}
