// Runs one fetch at a time and keeps the state the web page polls.

import { rm } from "node:fs/promises";
import { dirname } from "node:path";
import { maskEmail } from "./config.mjs";
import { Cancelled } from "./outlook.mjs";

const MAX_LOG = 40;
const INPUT_TIMEOUT_MS = 5 * 60_000;

export class JobRunner {
  #client;
  #config;
  #abort = null;
  #running = null;
  #pending = null;
  #state = {
    status: "idle", // idle | running | waiting_input | done | error
    mode: null,
    step: "",
    prompt: null,
    result: null,
    error: null,
    log: [],
    startedAt: null,
    finishedAt: null,
  };

  constructor(client, config) {
    this.#client = client;
    this.#config = config;
  }

  get busy() {
    return this.#running !== null;
  }

  snapshot() {
    const { fromFilters, subjectFilters, headless, watchSeconds } =
      this.#config;
    return {
      ...this.#state,
      log: [...this.#state.log],
      account: maskEmail(this.#config.email),
      settings: { fromFilters, subjectFilters, headless, watchSeconds },
      now: Date.now(),
    };
  }

  /** @returns {boolean} false if a job is already running */
  start(mode) {
    if (this.busy) return false;
    const abort = new AbortController();
    this.#abort = abort;
    Object.assign(this.#state, {
      status: "running",
      mode,
      step: "Starting…",
      prompt: null,
      error: null,
      log: [],
      startedAt: Date.now(),
      finishedAt: null,
    });
    this.#running = this.#run(mode, abort.signal).finally(() => {
      this.#running = null;
    });
    return true;
  }

  /** @returns {boolean} false if nothing is waiting for input */
  provideInput(value) {
    if (!this.#pending) return false;
    const { resolve } = this.#pending;
    this.#pending = null;
    resolve(value);
    return true;
  }

  cancel() {
    if (!this.busy) return false;
    this.#state.step = "Stopping…";
    this.#abort?.abort();
    return true;
  }

  /** Closes the browser and deletes the saved session (cookies). */
  async forget() {
    this.cancel();
    await this.#running?.catch(() => {});
    await this.#client.close();
    await rm(dirname(this.#config.profileDir), {
      recursive: true,
      force: true,
    });
    Object.assign(this.#state, {
      status: "idle",
      step: "",
      prompt: null,
      result: null,
      error: null,
      log: [],
    });
    this.#log("Signed out. The saved session was deleted.");
  }

  async shutdown() {
    this.cancel();
    await this.#running?.catch(() => {});
    await this.#client.close();
  }

  #log(message) {
    this.#state.log.push({ at: Date.now(), message });
    if (this.#state.log.length > MAX_LOG) this.#state.log.shift();
  }

  #report(message) {
    if (this.#state.step === message) return;
    this.#state.status = "running";
    this.#state.step = message;
    this.#state.prompt = null;
    this.#log(message);
  }

  #notify(prompt) {
    const changed =
      JSON.stringify(this.#state.prompt) !== JSON.stringify(prompt);
    this.#state.prompt = prompt;
    if (changed) this.#log(prompt.message);
  }

  #ask(prompt, signal) {
    return new Promise((resolve, reject) => {
      const timer = setTimeout(() => {
        this.#pending = null;
        reject(new Error("Nobody entered the verification code in time."));
      }, INPUT_TIMEOUT_MS);
      const done = (fn) => (value) => {
        clearTimeout(timer);
        signal.removeEventListener("abort", onAbort);
        fn(value);
      };
      const onAbort = () => {
        this.#pending = null;
        done(reject)(new Cancelled());
      };
      signal.addEventListener("abort", onAbort, { once: true });
      this.#pending = { resolve: done(resolve) };
      this.#state.status = "waiting_input";
      this.#state.prompt = prompt;
      this.#log(prompt.message);
    });
  }

  async #run(mode, signal) {
    try {
      const hit = await this.#client.getCode({
        mode,
        signal,
        report: (m) => this.#report(m),
        notify: (p) => this.#notify(p),
        ask: (p) => this.#ask(p, signal),
      });
      this.#state.result = { ...hit, foundAt: Date.now() };
      this.#finish(
        "done",
        `Found the code${hit.from ? ` from ${hit.from}` : ""}.`,
      );
    } catch (err) {
      if (err instanceof Cancelled) {
        this.#finish("idle", "Cancelled.");
        return;
      }
      const message = err?.message?.split("\n")[0] || String(err);
      this.#state.error = message;
      const shot = await this.#client.saveErrorScreenshot();
      this.#finish(
        "error",
        shot ? `${message} (Screenshot saved to ${shot}.)` : message,
      );
    } finally {
      this.#pending = null;
      this.#client.scheduleIdleClose();
    }
  }

  #finish(status, message) {
    this.#state.status = status;
    this.#state.step = "";
    this.#state.prompt = null;
    this.#state.finishedAt = Date.now();
    this.#log(message);
  }
}
