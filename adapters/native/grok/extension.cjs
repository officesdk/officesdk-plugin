var __create = Object.create;
var __defProp = Object.defineProperty;
var __getOwnPropDesc = Object.getOwnPropertyDescriptor;
var __getOwnPropNames = Object.getOwnPropertyNames;
var __getProtoOf = Object.getPrototypeOf;
var __hasOwnProp = Object.prototype.hasOwnProperty;
var __export = (target, all) => {
  for (var name in all)
    __defProp(target, name, { get: all[name], enumerable: true });
};
var __copyProps = (to, from, except, desc) => {
  if (from && typeof from === "object" || typeof from === "function") {
    for (let key of __getOwnPropNames(from))
      if (!__hasOwnProp.call(to, key) && key !== except)
        __defProp(to, key, { get: () => from[key], enumerable: !(desc = __getOwnPropDesc(from, key)) || desc.enumerable });
  }
  return to;
};
var __toESM = (mod, isNodeMode, target) => (target = mod != null ? __create(__getProtoOf(mod)) : {}, __copyProps(
  // If the importer is in node compatibility mode or this is not an ESM
  // file that has been converted to a CommonJS file using a Babel-
  // compatible transform (i.e. "__esModule" has not been set), then set
  // "default" to the CommonJS "module.exports" for node compatibility.
  isNodeMode || !mod || !mod.__esModule ? __defProp(target, "default", { value: mod, enumerable: true }) : target,
  mod
));
var __toCommonJS = (mod) => __copyProps(__defProp({}, "__esModule", { value: true }), mod);

// src/extension.mjs
var extension_exports = {};
__export(extension_exports, {
  activate: () => activate,
  deactivate: () => deactivate
});
module.exports = __toCommonJS(extension_exports);
var vscode = __toESM(require("vscode"), 1);
var import_node_path3 = __toESM(require("node:path"), 1);
var import_promises5 = __toESM(require("node:fs/promises"), 1);
var import_node_crypto6 = require("node:crypto");

// ../../output/officesdk-dsh-update-close-20261127/packages/kit-host/src/frames.mjs
var PROTOCOL = "5";
var MAX_FRAME = 67108864;
var MAX_IN_FLIGHT = 8;
var FrameError = class extends Error {
  constructor(message) {
    super(message);
    this.name = "FrameError";
  }
};
function encodeFrame(command) {
  const body = Buffer.from(JSON.stringify(command), "utf8");
  if (body.length > MAX_FRAME) throw new FrameError("frame exceeds 64 MiB");
  const header = Buffer.alloc(4);
  header.writeUInt32BE(body.length, 0);
  return Buffer.concat([header, body]);
}
var FrameDecoder = class {
  #buffer = Buffer.alloc(0);
  push(chunk) {
    this.#buffer = this.#buffer.length ? Buffer.concat([this.#buffer, chunk]) : Buffer.from(chunk);
    const frames = [];
    while (this.#buffer.length >= 4) {
      const length = this.#buffer.readUInt32BE(0);
      if (length > MAX_FRAME) throw new FrameError("response frame exceeds 64 MiB");
      if (this.#buffer.length < 4 + length) break;
      const body = this.#buffer.subarray(4, 4 + length);
      this.#buffer = this.#buffer.subarray(4 + length);
      let frame;
      try {
        frame = JSON.parse(body.toString("utf8"));
      } catch {
        throw new FrameError("response frame is not JSON");
      }
      if (!frame || typeof frame !== "object" || Array.isArray(frame)) throw new FrameError("response frame is not an object");
      frames.push(frame);
    }
    return frames;
  }
};
var idKey = (id) => `${typeof id}:${id}`;

// ../../output/officesdk-dsh-update-close-20261127/packages/kit-host/src/side-stream.mjs
var import_node_stream = require("node:stream");
var MAX_SIDE_BODY = 268435456;
var STREAM = /^[0-9]{1,20}$/;
function createSideStream(input, output = input) {
  let buffer = Buffer.alloc(0), failed = null, writing = Promise.resolve();
  let parse = { mode: "header" };
  const slots = /* @__PURE__ */ new Map(), early = /* @__PURE__ */ new Map();
  const fail2 = (error) => {
    if (failed) return;
    failed = error;
    for (const slot of slots.values()) slot.output?.destroy(error);
    slots.clear();
    early.clear();
  };
  const keepEarly = (id, chunk, done) => {
    const queued = early.get(id) ?? { chunks: [], done: false };
    if (chunk.length) queued.chunks.push(chunk);
    queued.done ||= done;
    early.set(id, queued);
  };
  const deliver = (id, chunk, done) => {
    const slot = slots.get(id);
    if (!slot) return keepEarly(id, chunk, done);
    slot.received += chunk.length;
    if (slot.received > slot.length) {
      slot.output?.destroy(new Error("side stream body longer than announced"));
      slot.output = null;
    }
    if (chunk.length) slot.output?.write(chunk);
    if (done) {
      if (slot.received !== slot.length) slot.output?.destroy(new Error("side stream body length mismatch"));
      else slot.output?.end();
      slots.delete(id);
    }
  };
  const consume = () => {
    while (!failed) {
      if (parse.mode === "header") {
        if (buffer.length < 16) return;
        const id2 = buffer.readBigUInt64BE(0).toString();
        const length = buffer.readBigUInt64BE(8);
        buffer = buffer.subarray(16);
        if (length > BigInt(MAX_SIDE_BODY)) return fail2(new Error("side stream body exceeds 256 MiB"));
        parse = { mode: "body", id: id2, remaining: Number(length) };
        if (!parse.remaining) {
          deliver(id2, Buffer.alloc(0), true);
          parse = { mode: "header" };
        }
        continue;
      }
      if (!buffer.length) return;
      const take = Math.min(buffer.length, parse.remaining);
      const chunk = Buffer.from(buffer.subarray(0, take));
      buffer = buffer.subarray(take);
      parse.remaining -= take;
      const { id } = parse, done = parse.remaining === 0;
      if (done) parse = { mode: "header" };
      deliver(id, chunk, done);
    }
  };
  input.on("data", (chunk) => {
    if (failed) return;
    buffer = buffer.length ? Buffer.concat([buffer, chunk]) : Buffer.from(chunk);
    consume();
  });
  input.on("error", fail2);
  input.on("end", () => fail2(new Error("side stream closed")));
  if (output !== input) output.on("error", fail2);
  return {
    get failed() {
      return failed;
    },
    /** The body Kit announced as `stream`/`length`; cancelling the reader still drains the shared channel. */
    openBody(stream, length) {
      const output2 = new import_node_stream.PassThrough();
      if (failed || !STREAM.test(String(stream)) || !Number.isSafeInteger(length) || length < 0 || length > MAX_SIDE_BODY || slots.has(String(stream))) {
        output2.destroy(failed ?? new Error("side stream unavailable"));
        return output2;
      }
      const id = String(stream);
      const slot = { length, received: 0, output: output2 };
      slots.set(id, slot);
      output2.on("close", () => {
        slot.output = null;
      });
      const queued = early.get(id);
      early.delete(id);
      if (queued) {
        for (const chunk of queued.chunks) if (slots.has(id)) deliver(id, chunk, false);
        if (queued.done && slots.has(id)) deliver(id, Buffer.alloc(0), true);
      }
      return output2;
    },
    discardBody(stream, length) {
      this.openBody(stream, length).on("error", () => {
      }).resume();
    },
    /** Writes one framed body for a `begin-media-write` stream; writes never interleave. */
    writeBody(stream, bytes) {
      if (failed) return Promise.reject(failed);
      if (!STREAM.test(String(stream)) || bytes.length > MAX_SIDE_BODY) return Promise.reject(new Error("side stream unavailable"));
      const header = Buffer.alloc(16);
      header.writeBigUInt64BE(BigInt(stream), 0);
      header.writeBigUInt64BE(BigInt(bytes.length), 8);
      const run = writing.then(() => new Promise((resolve2, reject) => {
        output.write(Buffer.concat([header, Buffer.from(bytes)]), (error) => error ? reject(error) : resolve2());
      }));
      writing = run.catch(() => {
      });
      return run;
    }
  };
}

// ../../output/officesdk-dsh-update-close-20261127/packages/kit-host/src/client.mjs
var UNKNOWN = Object.freeze({ ok: false, unknown: true });
var KitClient = class {
  #decoder = new FrameDecoder();
  #pending = /* @__PURE__ */ new Map();
  #waiting = [];
  #inFlight = 0;
  #nextId = 1;
  #ready;
  #readyFrame;
  #broken = null;
  constructor({ stdin, stdout, side = null, onBroken = () => {
  } }) {
    this.stdin = stdin;
    this.side = side;
    this.onBroken = onBroken;
    this.#ready = new Promise((resolve2, reject) => {
      this.#readyFrame = { resolve: resolve2, reject };
    });
    this.#ready.catch(() => {
    });
    stdout.on("data", (chunk) => this.#consume(chunk));
    stdout.on("end", () => this.#break(new Error("Kit closed stdout")));
    stdout.on("error", (error) => this.#break(error));
    stdin.on("error", (error) => this.#break(error));
  }
  get broken() {
    return this.#broken;
  }
  /** Resolves once Kit announced protocol "5"; rejects for any other first frame. */
  ready() {
    return this.#ready;
  }
  request(op, fields = {}, { signal } = {}) {
    if (this.#broken) return Promise.resolve({ ok: false, code: "kit-unavailable", error: "The document service is not running." });
    return new Promise((resolve2) => {
      const entry = { op, fields, resolve: resolve2, written: false, signal };
      const abort = () => {
        if (entry.written) return;
        this.#waiting = this.#waiting.filter((item) => item !== entry);
        resolve2({ ok: false, code: "cancelled", error: "The request was cancelled before it reached the document service." });
      };
      if (signal?.aborted) return abort();
      signal?.addEventListener("abort", abort, { once: true });
      entry.done = (frame) => {
        signal?.removeEventListener("abort", abort);
        resolve2(frame);
      };
      this.#waiting.push(entry);
      this.#pump();
    });
  }
  /** Every command waits for `ready`; at most 8 are written and unanswered at once. */
  async #pump() {
    try {
      await this.#ready;
    } catch {
      return;
    }
    while (!this.#broken && this.#inFlight < MAX_IN_FLIGHT && this.#waiting.length) {
      const entry = this.#waiting.shift();
      const id = String(this.#nextId++);
      let bytes;
      try {
        bytes = encodeFrame({ ...entry.fields, op: entry.op, id });
      } catch (error) {
        entry.done({ ok: false, code: "frame-too-large", error: error.message });
        continue;
      }
      entry.written = true;
      this.#inFlight++;
      this.#pending.set(idKey(id), entry);
      try {
        this.stdin.write(bytes);
      } catch (error) {
        this.#break(error);
      }
    }
  }
  #consume(chunk) {
    let frames;
    try {
      frames = this.#decoder.push(chunk);
    } catch (error) {
      return this.#break(error instanceof FrameError ? error : new FrameError(String(error)));
    }
    for (const frame of frames) {
      if (this.#broken) return;
      if (!this.#readyFrame.settled) {
        this.#readyFrame.settled = true;
        if (frame.ready === true && frame.protocolVersion === PROTOCOL && !("id" in frame)) this.#readyFrame.resolve(frame);
        else {
          const error = new Error(frame.ready === true ? `Kit speaks protocol ${frame.protocolVersion}, expected ${PROTOCOL}` : "Kit did not become ready");
          this.#readyFrame.reject(error);
          this.#break(error);
        }
        continue;
      }
      if (typeof frame.id !== "string" && typeof frame.id !== "number") return this.#break(new FrameError("response without id"));
      const entry = this.#pending.get(idKey(frame.id));
      if (!entry) {
        if (frame.ok && typeof frame.stream === "string" && Number.isSafeInteger(frame.length)) this.side?.discardBody(frame.stream, frame.length);
        continue;
      }
      this.#pending.delete(idKey(frame.id));
      this.#inFlight--;
      entry.done(frame);
      this.#pump();
    }
  }
  #break(error) {
    if (this.#broken) return;
    this.#broken = error;
    if (!this.#readyFrame.settled) {
      this.#readyFrame.settled = true;
      this.#readyFrame.reject(error);
    }
    for (const entry of this.#pending.values()) entry.done(UNKNOWN);
    this.#pending.clear();
    for (const entry of this.#waiting.splice(0)) entry.done({ ok: false, code: "kit-unavailable", error: "The document service stopped before the request was sent." });
    this.#inFlight = 0;
    this.onBroken(error);
  }
  /** Stops using the channel; callers end the process separately. */
  close() {
    this.#break(new Error("Kit client closed"));
  }
};

// ../../output/officesdk-dsh-update-close-20261127/packages/kit-host/src/process.mjs
var import_node_child_process = require("node:child_process");
var import_node_events = require("node:events");
var import_node_crypto = require("node:crypto");
var import_node_fs = require("node:fs");
var nodePath = __toESM(require("node:path"), 1);
var RESTART_MS = [500, 1e3, 2e3, 5e3, 1e4];
var MAX_RESTARTS = 5;
var LOCK = ".officesdk-kit.lock";
var RUNNING = ".officesdk-kit.running";
var alive = (pid) => {
  try {
    process.kill(pid, 0);
    return true;
  } catch (error) {
    return error.code === "EPERM";
  }
};
function lockFile(file2, mine) {
  for (let attempt = 0; attempt < 2; attempt++) {
    try {
      (0, import_node_fs.writeFileSync)(file2, mine, { flag: "wx" });
      return () => {
        try {
          if ((0, import_node_fs.readFileSync)(file2, "utf8") === mine) (0, import_node_fs.rmSync)(file2);
        } catch {
        }
      };
    } catch (error) {
      if (error.code !== "EEXIST") throw error;
      const owner = Number((0, import_node_fs.readFileSync)(file2, "utf8").split(":")[0]);
      if (Number.isSafeInteger(owner) && owner > 0 && alive(owner)) throw Object.assign(new Error(`The document work root is in use by process ${owner}.`), { code: "work-root-locked" });
      (0, import_node_fs.rmSync)(file2, { force: true });
    }
  }
  throw Object.assign(new Error("The document work root could not be locked."), { code: "work-root-locked" });
}
function lockWorkRoot(work, holder = (0, import_node_crypto.randomUUID)()) {
  (0, import_node_fs.mkdirSync)(work, { recursive: true });
  const mine = `${process.pid}:${holder}`;
  return lockFile(nodePath.join(work, LOCK), mine);
}
var KitProcess = class extends import_node_events.EventEmitter {
  #child = null;
  #client = null;
  #generation = 0;
  #release = null;
  #stopping = false;
  #restartTimer = null;
  #attempt = 0;
  #starting = null;
  #suspended = false;
  /** `platform` picks the side-stream pipes and how Kit is ended; it is Node's `process.platform`. */
  constructor({ binary, work, spawn = import_node_child_process.spawn, restartMs = RESTART_MS, maxRestarts = MAX_RESTARTS, killGraceMs = 2e3, platform = process.platform }) {
    super();
    Object.assign(this, { binary, work, spawn, restartMs, maxRestarts, killGraceMs, platform });
  }
  get generation() {
    return this.#generation;
  }
  /** The current Kit process id, if one was started. */
  get pid() {
    return this.#child?.pid;
  }
  /** The live client, or null while Kit is starting, restarting or stopped. */
  get client() {
    return this.#client && !this.#client.broken ? this.#client : null;
  }
  /** Starts Kit unless one is already running; concurrent callers (a restart timer, a request) share one launch. */
  start() {
    if (this.#suspended) return Promise.reject(Object.assign(new Error("The document service is stopped while the plugin updates."), { code: "kit-suspended" }));
    this.#stopping = false;
    if (this.client) return Promise.resolve(this.client);
    this.#release ??= lockWorkRoot(this.work);
    clearTimeout(this.#restartTimer);
    this.#starting ??= this.#launch().finally(() => {
      this.#starting = null;
    });
    return this.#starting;
  }
  /** Resolves with a live client, starting Kit if needed. */
  async ready() {
    return this.client ?? await this.start();
  }
  async #launch() {
    const windows = this.platform === "win32";
    const binary = typeof this.binary === "function" ? await this.binary() : this.binary;
    if (this.#stopping || this.#suspended) throw Object.assign(new Error("The document service was stopped while it was being prepared."), { code: "kit-suspended" });
    const child = this.spawn(binary, ["serve", "--work", this.work], { stdio: windows ? ["pipe", "pipe", "pipe", "pipe", "pipe"] : ["pipe", "pipe", "pipe", "pipe"], env: { ...process.env }, windowsHide: true });
    this.#child = child;
    try {
      (0, import_node_fs.writeFileSync)(nodePath.join(this.work, RUNNING), JSON.stringify({ pid: child.pid ?? null, binary }));
    } catch {
    }
    const exited = new Promise((resolve2) => child.once("exit", (code, signal) => resolve2({ code, signal })));
    child.exited = exited;
    child.stderr?.setEncoding("utf8");
    child.stderr?.on("data", (text) => this.emit("log", text));
    const side = windows ? child.stdio?.[3] && child.stdio?.[4] ? createSideStream(child.stdio[4], child.stdio[3]) : null : child.stdio?.[3] ? createSideStream(child.stdio[3]) : null;
    const generation = this.#generation + 1;
    const client = new KitClient({ stdin: child.stdin, stdout: child.stdout, side, onBroken: (error) => this.#lost(child, generation, error) });
    child.once("error", (error) => client.close(error));
    exited.then(({ code, signal }) => {
      if (!client.broken) client.close();
      this.#lost(child, generation, new Error(`Kit exited (${signal ?? code})`));
    });
    try {
      await client.ready();
    } catch (error) {
      await this.#end(child);
      throw error;
    }
    this.#client = client;
    this.#generation = generation;
    this.#attempt = 0;
    this.emit("ready", { generation });
    return client;
  }
  #lost(child, generation, error) {
    if (child.lost) return;
    child.lost = true;
    if (this.#child === child) {
      this.#client = null;
    }
    if (generation <= this.#generation) this.emit("down", { generation, error });
    void this.#end(child);
    if (this.#stopping || this.#child !== child) return;
    if (this.#attempt >= this.maxRestarts) {
      this.emit("gave-up", { error });
      return;
    }
    const delay = this.restartMs[Math.min(this.#attempt++, this.restartMs.length - 1)];
    clearTimeout(this.#restartTimer);
    this.#restartTimer = setTimeout(() => {
      this.start().catch(() => this.#lost(this.#child ?? child, this.#generation, error));
    }, delay);
    this.#restartTimer.unref?.();
  }
  /**
   * Ends one process and waits for its exit: stdin closed, then SIGTERM and SIGKILL after the grace period.
   * Windows has no SIGTERM — kill() terminates at once — so there Kit gets the grace period after stdin
   * closes to leave on its own, and is killed only then.
   */
  #end(child) {
    if (child.exitCode !== null || child.signalCode !== null) return child.exited;
    child.ending ??= this.#terminate(child);
    return child.ending;
  }
  async #terminate(child) {
    try {
      child.stdin?.end();
    } catch {
    }
    const windows = this.platform === "win32";
    if (!windows) try {
      child.kill("SIGTERM");
    } catch {
    }
    const timer = setTimeout(() => {
      try {
        windows ? child.kill() : child.kill("SIGKILL");
      } catch {
      }
    }, this.killGraceMs);
    timer.unref?.();
    await child.exited;
    clearTimeout(timer);
  }
  get suspended() {
    return this.#suspended;
  }
  /** Stops Kit and keeps it stopped: requests fail with `kit-suspended` and no restart runs until `resume`. */
  async suspend() {
    this.#suspended = true;
    await this.stop();
  }
  /** Lets Kit start again; the next request starts it. */
  resume() {
    this.#suspended = false;
  }
  async stop() {
    this.#stopping = true;
    clearTimeout(this.#restartTimer);
    const child = this.#child;
    this.#client?.close();
    this.#client = null;
    if (child) await this.#end(child);
    this.#release?.();
    this.#release = null;
  }
};

// ../../output/officesdk-dsh-update-close-20261127/packages/kit-host/src/documents.mjs
var import_node_crypto2 = require("node:crypto");
var import_node_fs2 = require("node:fs");
var import_promises = require("node:fs/promises");
var nodePath2 = __toESM(require("node:path"), 1);
var KitError = class extends Error {
  constructor(code, message, details) {
    super(message);
    this.name = "KitError";
    this.code = code;
    if (details) this.details = details;
  }
};
var fail = (code, message, details) => {
  throw new KitError(code, message, details);
};
var KIT_CODES = {
  "file-changed": ["source-changed", "The file changed on disk since it was opened.", { overwrite: true }],
  "target-in-use": ["exists", "Another open document is bound to that file."],
  "need-password": ["password-protected", "Password-protected files are not supported yet."],
  "wrong-password": ["password-protected", "Password-protected files are not supported yet."],
  "path-missing": ["not-found", "The file no longer exists."],
  "unsupported-format": ["unsupported-format", "That file format cannot be written; the edits are kept."],
  "protection-unsupported": ["unsupported-operation", "This document's editing restrictions cannot be written back offline; the edits are kept."],
  "media-kind-rejected": ["invalid-body", "The document service refused that kind of media."],
  "change-body-rejected": ["invalid-body", "The document service refused an edit."]
};
function kitFailure(frame, what) {
  if (frame.unknown) return new KitError("unavailable", `The document service stopped while ${what}; the document is being reopened.`, { rebuild: true });
  const known = KIT_CODES[frame.code];
  if (known) return new KitError(known[0], known[1], { kitCode: frame.code, ...known[2] });
  if (frame.code === "kit-unavailable" || frame.code === "cancelled") return new KitError("unavailable", "The document service is not available right now.", { kitCode: frame.code });
  return new KitError("unavailable", `The document service could not finish ${what}.`, { kitCode: frame.code ?? "unknown" });
}
var PRIVATE_KEYS = /* @__PURE__ */ new Set(["workdir", "workingdirectory", "modocpath", "cachedir", "cachepath", "contentpath", "directory", "password", "sessionpassword"]);
var SUITES = {
  document: { extension: ".docx", format: "mow-v1", kinds: ["image", "embedding"], type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" },
  sheet: { extension: ".xlsx", format: "modoc-v1", kinds: [void 0], type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" },
  presentation: { extension: ".pptx", format: "mop-v1", kinds: ["media", "embeddings"], type: "application/vnd.openxmlformats-officedocument.presentationml.presentation" }
};
var suiteOf = (filePath) => Object.keys(SUITES).find((suite) => filePath.toLowerCase().endsWith(SUITES[suite].extension));
var contentTypeOf = (suite) => SUITES[suite]?.type ?? "application/octet-stream";
var slashed = (relative2, sep3 = nodePath2.sep) => sep3 === "/" ? relative2 : relative2.split(sep3).join("/");
var KitDocuments = class {
  views = /* @__PURE__ */ new Map();
  downloads = /* @__PURE__ */ new Map();
  /**
   * Documents whose Kit record differs from the file only by the editor's own load-time changes (`inert`): Kit
   * calls them unsaved, but nothing was edited, so they are neither marked unsaved nor written back. In memory only;
   * closing the last view puts the disk copy back into Kit (`import`), so a later open or Kit restart starts clean.
   */
  #inert = /* @__PURE__ */ new Set();
  constructor({ kit, authorize, stat: stat2, writeAccess, exportRoot, now = () => Date.now(), viewTtlMs = 15 * 6e4, warn, platform = process.platform, rename: renameFile = import_promises.rename }) {
    Object.assign(this, { kit, stat: stat2, writeAccess, exportRoot, now, viewTtlMs, warn, platform, renameFile });
    this.authorize = (peer, scope, signal, request) => authorize(peer, scope, signal ?? peer?.signal ?? new AbortController().signal, request);
    kit.on?.("down", ({ generation }) => {
      for (const view of this.views.values()) if (view.generation <= generation) view.stale = true;
    });
  }
  async #client() {
    try {
      return await this.kit.ready();
    } catch (error) {
      const explained = ["kit-suspended", "download-failed", "denied", "kit-selftest", "kit-downgrade", "still-downloading", "unsupported-platform"].includes(error?.code);
      fail("unavailable", explained ? error.message : "The document service could not start.", { cause: error?.message, ...explained && error.code !== "kit-suspended" && { engine: error.code } });
    }
  }
  /** Every command to Kit for a document goes through its view; a stale view never reaches Kit. */
  view(viewId, peer) {
    const view = this.views.get(viewId);
    if (!view || view.closed) fail("lease-unavailable", "The document view is no longer open.");
    if (peer && view.peerId !== peer.id) fail("lease-unavailable", "The document view belongs to another tab.");
    if (view.stale) fail("edit-conflict", "The document service restarted; reopen the document.", { rebuild: true });
    view.expires = this.now() + this.viewTtlMs;
    return view;
  }
  #writerOf(documentId) {
    for (const view of this.views.values()) if (!view.closed && view.documentId === documentId && view.writer && !view.stale) return view;
    return void 0;
  }
  /**
   * Opens `path` of the Session for one tab. The first edit-mode view of a document is its writer; any
   * other view — another tab, conversation or principal — is read only.
   */
  async open(scope, filePath, peer, { mode = "edit", signal, bundledPreview } = {}) {
    if (bundledPreview) mode = "view";
    await this.authorize(peer, scope, signal, { action: mode === "edit" ? "edit" : "open", path: filePath });
    const { absolutePath, version } = bundledPreview ? { absolutePath: bundledPreview, version: "bundled-blank-presentation" } : await this.stat(scope, filePath, signal);
    const real = await (0, import_promises.realpath)(absolutePath);
    const client = await this.#client();
    const generation = this.kit.generation;
    const opened = await client.request("open", { path: real }, { signal });
    if (opened.code === "unsupported-format") fail("unsupported-format", "The document service cannot open this file format.", { kitCode: opened.code });
    if (!opened.ok) throw kitFailure(opened, "opening the file");
    for (const key of Object.keys(opened)) if (PRIVATE_KEYS.has(key.toLowerCase())) fail("unavailable", "The document service returned a private field.");
    const expected = suiteOf(real);
    if (!expected || opened.suite !== expected) fail("unsupported-format", `This file opened as ${opened.suite}, not as ${expected ?? "a supported document"}.`);
    if (typeof opened.content !== "string" || !opened.content.trim()) fail("invalid-format", "The document service returned no content.");
    const previous = this.#writerOf(opened.documentId);
    if (mode === "edit" && previous?.peerId === peer.id) {
      previous.closed = true;
      this.views.delete(previous.id);
    }
    const writer = mode === "edit" && !this.#writerOf(opened.documentId);
    const view = {
      id: (0, import_node_crypto2.randomUUID)(),
      peerId: peer.id,
      principal: peer.principal ?? "owner",
      peer,
      scope,
      path: filePath,
      realPath: real,
      ...bundledPreview && { preparingPresentation: true },
      documentId: opened.documentId,
      suite: opened.suite,
      writer,
      generation,
      nextSeq: 0,
      accepted: 0,
      queue: Promise.resolve(),
      // Kit restarted between the request and now: the document id may belong to the old process.
      stale: this.kit.generation !== generation || Boolean(client.broken) || this.kit.client !== void 0 && this.kit.client !== client,
      fault: null,
      unknown: false,
      holds: /* @__PURE__ */ new Set(),
      aiActive: 0,
      diskChanged: opened.diskChanged === true,
      unsaved: this.#unsaved(opened.documentId, opened.unsaved),
      // The Session's version of the file as opened (and after each save): the tab tells its own writes from others'.
      version,
      expires: this.now() + this.viewTtlMs,
      initial: { content: opened.content, nextChangeSetRevision: opened.nextChangeSetRevision }
    };
    this.views.set(view.id, view);
    return {
      id: view.id,
      suite: view.suite,
      mode: writer ? "edit" : "view",
      version,
      content: opened.content,
      nextChangeSetRevision: opened.nextChangeSetRevision,
      unsaved: view.unsaved,
      diskChanged: view.diskChanged
    };
  }
  /**
   * Content for the page to mount. The first call returns what `open` read; later calls are a rebuild:
   * queued changes finish, Kit's composed content comes back with its next revision, and the change
   * sequence restarts at 0 for the new editor.
   */
  async content(viewId, peer) {
    const view = this.view(viewId, peer);
    if (view.initial) {
      const first = view.initial;
      view.initial = void 0;
      return first;
    }
    await this.whenIdle(view.id);
    if (view.unknown) fail("edit-conflict", "The document service restarted; reopen the document.", { rebuild: true });
    const client = await this.#client();
    const read = await client.request("content", { documentId: view.documentId });
    if (!read.ok) throw kitFailure(read, "reading the document");
    view.nextSeq = 0;
    view.fault = null;
    view.unsaved = this.#unsaved(view.documentId, read.unsaved);
    return { content: read.content, nextChangeSetRevision: read.nextChangeSetRevision };
  }
  /** The page's changes, numbered from 0 without gaps; one `change` at a time, in that order. */
  change(viewId, peer, change) {
    try {
      return this.#enqueue(viewId, peer, change);
    } catch (error) {
      return Promise.reject(error);
    }
  }
  /** The last open view of a document whose Kit record holds nothing but the editor's housekeeping. */
  #onlyInert(view) {
    return !view.unsaved && this.#inert.has(view.documentId) && !view.stale && !view.fault && !view.unknown && ![...this.views.values()].some((other) => other !== view && !other.closed && other.documentId === view.documentId);
  }
  /** Kit's own unsaved flag, unless all Kit holds beyond the file is the editor's load-time housekeeping. */
  #unsaved(documentId, reported) {
    return reported === true && !this.#inert.has(documentId);
  }
  #enqueue(viewId, peer, { seq, format, body, inert = false }) {
    const view = this.view(viewId, peer);
    if (!view.writer) fail("read-only", "Only the editing tab can change this document.");
    if (view.tableLock) fail("busy", "A table is being safely applied; wait for it to finish.");
    if (view.fault) fail("edit-conflict", "The editor must reload from the document service.", { rebuild: true });
    if (typeof body !== "string" || !body) fail("invalid-body", "A change must be the suite change text.");
    if (format !== SUITES[view.suite].format) fail("invalid-body", `A ${view.suite} change must be ${SUITES[view.suite].format}.`);
    if (seq !== view.nextSeq) {
      view.fault = new KitError("edit-conflict", `Change ${seq} arrived, ${view.nextSeq} was expected.`, { rebuild: true });
      throw view.fault;
    }
    view.nextSeq++;
    const run = view.queue.then(async () => {
      if (view.fault) throw view.fault;
      const client = await this.#client();
      const result = await client.request("change", { documentId: view.documentId, body });
      if (!result.ok) {
        view.unknown ||= Boolean(result.unknown);
        view.fault = kitFailure(result, "recording the change");
        view.fault.details.rebuild = true;
        throw view.fault;
      }
      if (inert) {
        if (!view.unsaved) this.#inert.add(view.documentId);
      } else {
        view.unsaved = true;
        view.accepted++;
        this.#inert.delete(view.documentId);
      }
      for (const reference of view.holds) if (body.includes(reference)) view.holds.delete(reference);
      return { accepted: seq };
    });
    view.queue = run.catch(() => {
    });
    return run;
  }
  /** Resolves when every change already queued for this view has its Kit result. */
  whenIdle(viewId) {
    return this.views.get(viewId)?.queue ?? Promise.resolve();
  }
  /** Any view of the document still waiting for an inserted picture to reach Kit through a change. */
  #held(documentId) {
    for (const other of this.views.values()) if (!other.closed && other.documentId === documentId && other.holds.size) return true;
    return false;
  }
  /** A recovered page starts a new change sequence on a fresh view of the same document. */
  #ready(view, what) {
    if (view.fault) fail("edit-conflict", "The editor must reload from the document service.", { rebuild: true });
    if (view.unknown) fail("unavailable", "The document service result is unknown; reopen the document.", { rebuild: true });
    if (view.aiActive) fail("busy", `An AI edit is running; ${what} after it finishes.`);
    if (this.#held(view.documentId)) fail("busy", `An inserted picture is not in the document yet; ${what} in a moment.`);
  }
  /**
   * Writes the document to its own file. The target is always this view's authorized real path, so a
   * rebinding by another opener can never redirect the write; Kit still refuses a changed file without
   * `overwrite`.
   */
  async save(viewId, peer, { approved = false, overwrite = false, signal } = {}) {
    const view = this.view(viewId, peer);
    if (!view.writer) fail("read-only", "Only the editing tab can save this document.");
    this.#ready(view, "save");
    await this.authorize(peer, view.scope, signal, { action: "save", path: view.path });
    await this.#mayWrite(view, view.realPath, approved && view.principal === "owner");
    await this.whenIdle(view.id);
    this.#ready(view, "save");
    const client = await this.#client();
    const accepted = view.accepted;
    const writing = (async () => {
      const saved = await client.request("save", { documentId: view.documentId, target: view.realPath, ...overwrite && { overwrite: true } }, { signal });
      if (!saved.ok) {
        if (saved.unknown) view.unknown = true;
        throw kitFailure(saved, "saving");
      }
      if (view.accepted === accepted) view.unsaved = false;
      this.#inert.delete(view.documentId);
      const after = await this.stat(view.scope, view.path, signal).catch((error) => {
        this.warn?.(`could not read the version of ${view.path} after saving: ${error?.message}`);
        return void 0;
      });
      view.version = after?.version;
    })();
    const settled = writing.catch(() => {
    });
    view.writing = settled;
    try {
      await writing;
    } finally {
      if (view.writing === settled) view.writing = void 0;
    }
    return { saved: true, path: view.realPath, ...view.version !== void 0 && { version: view.version } };
  }
  async #mayWrite(view, target, approved) {
    const access = await this.writeAccess(view.scope, target);
    if (access === "denied") fail("sandbox-denied", "This Session cannot write that file (read only).");
    if (access === "outside" && !approved) fail("sandbox-denied", "The file is outside the workspace; saving it needs the user's approval.", { outside: true });
    if (access !== "allowed" && access !== "outside") fail("sandbox-denied", "The file cannot be written from this Session.");
  }
  /**
   * Where a picked path really is, before the tab opens or writes it: the same read authorization as `open`, the
   * canonical path (workspace-relative inside the workspace, absolute outside) and the real path, which tells one
   * file under two spellings apart. A folder also reports whether this Session may write into it.
   */
  async probe(scope, filePath, peer, { kind = "file", signal } = {}) {
    if (typeof filePath !== "string" || !filePath || /[\0-\x1f]/.test(filePath)) fail("invalid-path", "That path is not valid.");
    await this.authorize(peer, scope, signal, { action: "open", path: filePath });
    let real;
    if (kind === "folder") {
      real = await (0, import_promises.realpath)(nodePath2.resolve(scope.workspaceRoot, filePath)).catch(() => fail("not-found", "That folder does not exist."));
      if (!(await (0, import_promises.stat)(real)).isDirectory()) fail("not-found", "That is not a folder.");
    } else {
      const { absolutePath } = await this.stat(scope, filePath, signal);
      real = await (0, import_promises.realpath)(absolutePath);
      if (!suiteOf(real)) fail("unsupported-format", "Only Word, Excel and PowerPoint files open here.");
      const handle = await (0, import_promises.open)(real, "r");
      try {
        const head = Buffer.alloc(4);
        const { bytesRead } = await handle.read(head, 0, 4, 0);
        if (bytesRead < 4 || head.readUInt32LE(0) !== 67324752) fail("invalid-format", "The file is damaged or not a Word, Excel or PowerPoint file.");
      } finally {
        await handle.close();
      }
    }
    const root = await (0, import_promises.realpath)(scope.workspaceRoot).catch(() => scope.workspaceRoot);
    const relative2 = nodePath2.relative(root, real);
    const inside = relative2 === "" || !relative2.startsWith("..") && !nodePath2.isAbsolute(relative2);
    return {
      realPath: real,
      path: inside ? slashed(relative2) : real,
      inWorkspace: inside,
      ...kind === "folder" && { access: await this.writeAccess(scope, real).catch(() => "denied") }
    };
  }
  /** One workspace folder's subfolders and Office files, for a picker without the desktop's own; never outside it. */
  async browse(scope, folder, peer, { signal } = {}) {
    await this.authorize(peer, scope, signal, { action: "open", path: folder || "." });
    const root = await (0, import_promises.realpath)(scope.workspaceRoot);
    const real = await (0, import_promises.realpath)(nodePath2.resolve(root, folder || ".")).catch(() => fail("not-found", "That folder does not exist."));
    const relative2 = nodePath2.relative(root, real);
    if (relative2.startsWith("..") || nodePath2.isAbsolute(relative2)) fail("forbidden", "Only folders inside the workspace can be browsed here.");
    const entries = [];
    for (const entry of await (0, import_promises.readdir)(real, { withFileTypes: true })) {
      if (entry.name.startsWith(".")) continue;
      if (entry.isDirectory()) entries.push({ name: entry.name, kind: "folder" });
      else if (entry.isFile() && suiteOf(entry.name)) entries.push({ name: entry.name, kind: "file" });
    }
    entries.sort((a, b) => (a.kind === b.kind ? 0 : a.kind === "folder" ? -1 : 1) || a.name.localeCompare(b.name));
    return { path: slashed(relative2), entries };
  }
  /**
   * Exports to a Session path or, for a download, to a Host-private file the caller streams and deletes. A path that
   * exists is replaced only with `overwrite` (through a temporary file in the same folder, renamed over it) and never
   * when it is this view's own file. `approved`: the owner chose this place in the Save As panel, which allows it
   * outside the workspace; a read-only Session still refuses.
   */
  async export(viewId, peer, { target, signal } = {}) {
    const view = this.view(viewId, peer);
    this.#ready(view, "export");
    const { extension } = SUITES[view.suite];
    let file2, replaced;
    if (target === "download") {
      (0, import_node_fs2.mkdirSync)(this.exportRoot, { recursive: true, mode: 448 });
      file2 = nodePath2.join(this.exportRoot, `${(0, import_node_crypto2.randomUUID)()}${extension}`);
    } else {
      if (typeof target?.path !== "string" || !target.path.toLowerCase().endsWith(extension)) fail("invalid-path", `Save a copy as a ${extension} file.`);
      await this.authorize(peer, view.scope, signal, { action: "save", path: target.path });
      const absolute = nodePath2.resolve(view.scope.workspaceRoot, target.path);
      file2 = nodePath2.join(await (0, import_promises.realpath)(nodePath2.dirname(absolute)).catch(() => fail("not-found", "That folder does not exist.")), nodePath2.basename(absolute));
      const approved = target.approved === true && view.principal === "owner";
      if ((0, import_node_fs2.existsSync)(file2)) {
        const [existing, own] = await Promise.all([(0, import_promises.stat)(file2), (0, import_promises.stat)(view.realPath).catch(() => void 0)]);
        if (own && existing.dev === own.dev && existing.ino === own.ino || await (0, import_promises.realpath)(file2) === view.realPath) fail("same-file", "That is this document itself; use Save instead.");
        if (target.overwrite !== true) fail("exists", "A file with that name already exists.");
        replaced = file2;
        file2 = nodePath2.join(nodePath2.dirname(file2), `.${nodePath2.basename(file2, extension)}.${(0, import_node_crypto2.randomUUID)()}.tmp${extension}`);
        await this.#mayWrite(view, replaced, approved);
      }
      await this.#mayWrite(view, file2, approved);
    }
    await this.whenIdle(view.id);
    this.#ready(view, "export");
    const client = await this.#client();
    const exported = await client.request("export", { documentId: view.documentId, target: file2 }, { signal }).catch((error) => ({ ok: false, error }));
    if (!exported.ok) {
      if (target === "download" || replaced) (0, import_node_fs2.rmSync)(file2, { force: true });
      if (exported.error) throw exported.error;
      throw kitFailure(exported, "exporting");
    }
    if (replaced) {
      try {
        await this.renameFile(file2, replaced);
      } catch (error) {
        await (0, import_promises.rm)(file2, { force: true });
        if (this.platform === "win32" && (error.code === "EPERM" || error.code === "EBUSY")) fail("target-busy", "Another program has that file open; close it there, then save again.");
        fail("unavailable", `The file could not be replaced: ${error.code ?? error.message}`);
      }
      file2 = replaced;
    }
    return { file: file2, name: nodePath2.basename(view.path), contentType: contentTypeOf(view.suite) };
  }
  /** A download: the export waits under a one-time token the same tab redeems once. */
  async exportDownload(viewId, peer, { signal } = {}) {
    const { file: file2, name, contentType } = await this.export(viewId, peer, { target: "download", signal });
    const token2 = (0, import_node_crypto2.randomUUID)();
    this.downloads.set(token2, { file: file2, name, contentType, viewId, peerId: peer.id, expires: this.now() + 5 * 6e4 });
    return { token: token2, name };
  }
  takeDownload(viewId, peer, token2) {
    const download = this.downloads.get(token2);
    if (!download || download.viewId !== viewId || download.peerId !== peer?.id) fail("not-found", "The download is no longer available.");
    this.downloads.delete(token2);
    return download;
  }
  /** The disk copy changed while edits were kept: use the disk (`import`) or keep editing (local only). */
  async resolveDiskChange(viewId, peer, { useDisk, signal } = {}) {
    const view = this.view(viewId, peer);
    if (!useDisk) {
      view.diskChanged = false;
      return { kept: true };
    }
    if (!view.writer) fail("read-only", "Only the editing tab can replace the document with the disk copy.");
    this.#ready(view, "reload");
    await this.authorize(peer, view.scope, signal, { action: "edit", path: view.path });
    await this.whenIdle(view.id);
    const client = await this.#client();
    const imported = await client.request("import", { documentId: view.documentId }, { signal });
    if (!imported.ok) throw kitFailure(imported, "reading the disk copy");
    this.#inert.delete(view.documentId);
    view.stale = true;
    return { imported: true };
  }
  /**
   * The tab's file may have been rewritten by someone else: the Session's current version must be the one
   * this view opened or last saved, else `source-changed` (the tab reopens; Kit reloads or asks).
   */
  async checkDisk(viewId, peer, signal) {
    const view = this.view(viewId, peer);
    await view.writing;
    const { version } = await this.stat(view.scope, view.path, signal);
    if (version === void 0 || version !== view.version) fail("source-changed", "The file changed on disk since this view opened or saved it.");
    return { version };
  }
  /** AI applies are serialized by the page; while one runs the document cannot be saved or exported. */
  aiBegin(viewId, peer) {
    const view = this.view(viewId, peer);
    if (!view.writer) fail("read-only", "Only the editing tab can be edited by AI.");
    view.aiActive++;
    return () => {
      view.aiActive = Math.max(0, view.aiActive - 1);
    };
  }
  /** Media bytes for the page; the reference stays exactly as the suite wrote it. */
  async readMedia(viewId, peer, { reference, purpose = "display", range }) {
    const view = this.view(viewId, peer);
    const client = await this.#client();
    const opened = await client.request("open-media-read", { documentId: view.documentId, reference, purpose, ...range && { range } });
    if (opened.code === "media-range-unsatisfiable") fail("range-unsatisfiable", "The requested byte range is outside the media.");
    if (!opened.ok) throw kitFailure(opened, "reading media");
    return {
      body: client.side.openBody(opened.stream, opened.length),
      contentType: opened.contentType,
      length: opened.length,
      ...opened.totalLength !== void 0 && { offset: opened.offset, totalLength: opened.totalLength }
    };
  }
  /** Stores inserted bytes in Kit; saving waits until a change that references them has reached Kit. */
  async writeMedia(viewId, peer, { bytes, extension, kind }) {
    const view = this.view(viewId, peer);
    if (!view.writer) fail("read-only", "Only the editing tab can insert media.");
    if (!/^[a-z0-9]{1,8}$/i.test(extension ?? "")) fail("invalid-body", "The file extension is not supported.");
    const { kinds } = SUITES[view.suite];
    if (!kinds.includes(kind ?? void 0)) fail("invalid-body", kinds[0] === void 0 ? `A ${view.suite} media write takes no kind.` : `A ${view.suite} media kind must be ${kinds.join(" or ")}.`);
    const pending = `pending:${(0, import_node_crypto2.randomUUID)()}`;
    view.holds.add(pending);
    try {
      const client = await this.#client();
      const begun = await client.request("begin-media-write", { documentId: view.documentId, extension: extension.toLowerCase(), ...kind && { kind } });
      if (!begun.ok) throw kitFailure(begun, "storing media");
      await client.side.writeBody(begun.stream, bytes);
      const finished = await client.request("finish-media-write", { documentId: view.documentId, stream: begun.stream });
      if (!finished.ok) throw kitFailure(finished, "storing media");
      view.holds.add(finished.reference);
      return { reference: finished.reference };
    } finally {
      view.holds.delete(pending);
    }
  }
  cancelMedia(viewId, peer, reference) {
    const view = this.view(viewId, peer);
    if (!view.writer) fail("read-only", "Only the editing tab can insert media.");
    view.holds.delete(reference);
    return { cancelled: true };
  }
  async fontCatalog() {
    const client = await this.#client();
    const catalog = await client.request("font-catalog");
    if (!catalog.ok) throw kitFailure(catalog, "listing fonts");
    return { ok: true, pending: catalog.pending, schemaVersion: catalog.schemaVersion, catalogVersion: catalog.catalogVersion, fonts: catalog.fonts };
  }
  async readFont(resourceId) {
    const client = await this.#client();
    const font = await client.request("font-read", { resourceId });
    if (!font.ok) throw kitFailure(font, "reading a font");
    return { body: client.side.openBody(font.stream, font.length), contentType: font.contentType, length: font.length };
  }
  /**
   * The tab is gone. Closing never discards: unsaved edits stay in Kit's work root for the next open.
   * `autosave` saves first when the owner may write the file without asking.
   */
  async close(viewId, peer, { autosave = true } = {}) {
    const view = this.views.get(viewId);
    if (!view || view.closed || peer && view.peerId !== peer.id) return { closed: true };
    let saved = false;
    try {
      if (autosave && view.writer && !view.stale && view.unsaved && view.principal === "owner" && !view.fault && !view.unknown && !view.aiActive && !view.holds.size && await this.authorize(view.peer, view.scope, void 0, { action: "save", path: view.path }).then(() => true, () => false) && await this.writeAccess(view.scope, view.realPath).catch(() => "denied") === "allowed") {
        await this.whenIdle(view.id);
        const client = await this.#client();
        saved = (await client.request("save", { documentId: view.documentId, target: view.realPath })).ok === true;
        if (saved) this.#inert.delete(view.documentId);
      } else if (this.#onlyInert(view)) {
        await this.whenIdle(view.id);
        const client = await this.#client();
        if (this.#onlyInert(view) && (await client.request("import", { documentId: view.documentId })).ok === true) this.#inert.delete(view.documentId);
      }
    } catch {
    }
    view.closed = true;
    this.views.delete(view.id);
    return { closed: true, saved };
  }
  /**
   * The page could not mount an editor for this view: it closes without autosaving or discarding, so the
   * tab can fall back to a read-only preview of the disk copy while Kit keeps any earlier unsaved edits.
   */
  abandon(viewId, peer) {
    const view = this.view(viewId, peer);
    view.closed = true;
    this.views.delete(view.id);
    return { closed: true, unsaved: view.unsaved };
  }
  /** Views whose tab stopped renewing are closed (without discarding). */
  async expire() {
    for (const view of [...this.views.values()]) if (view.expires <= this.now()) await this.close(view.id, void 0, { autosave: true });
    for (const [token2, download] of this.downloads) if (download.expires <= this.now()) {
      this.downloads.delete(token2);
      (0, import_node_fs2.rmSync)(download.file, { force: true });
    }
  }
  async dispose() {
    for (const view of [...this.views.values()]) await this.close(view.id, void 0, { autosave: true });
    for (const download of this.downloads.values()) (0, import_node_fs2.rmSync)(download.file, { force: true });
    this.downloads.clear();
    await this.kit.stop?.();
  }
};

// ../../output/officesdk-dsh-update-close-20261127/packages/kit-host/src/http.mjs
var import_node_fs3 = require("node:fs");
var import_promises2 = require("node:fs/promises");
var nodePath3 = __toESM(require("node:path"), 1);
var import_promises3 = require("node:stream/promises");
var KIT_CSP = "default-src 'self'; script-src 'self' 'unsafe-inline' 'unsafe-eval' 'wasm-unsafe-eval' blob:; style-src 'self' 'unsafe-inline'; connect-src 'self' blob: data:; img-src 'self' data: blob:; font-src 'self' data: blob:; media-src 'self' blob:; worker-src 'self' blob: data:; frame-src 'self' blob:; object-src 'none'; base-uri 'self'; form-action 'none'; frame-ancestors 'self'";
var STATUS = {
  forbidden: 403,
  "sandbox-denied": 403,
  "invalid-path": 400,
  "invalid-body": 400,
  "unsupported-format": 400,
  "password-protected": 422,
  "invalid-format": 422,
  busy: 429,
  "source-changed": 409,
  "edit-conflict": 409,
  exists: 409,
  "lease-unavailable": 404,
  "not-found": 404,
  "read-only": 405,
  unavailable: 503,
  "input-too-large": 413
};
var TYPES = {
  ".html": "text/html; charset=utf-8",
  ".js": "text/javascript; charset=utf-8",
  ".mjs": "text/javascript; charset=utf-8",
  ".css": "text/css; charset=utf-8",
  ".json": "application/json; charset=utf-8",
  ".wasm": "application/wasm",
  ".png": "image/png",
  ".jpg": "image/jpeg",
  ".jpeg": "image/jpeg",
  ".gif": "image/gif",
  ".webp": "image/webp",
  ".svg": "image/svg+xml",
  ".woff": "font/woff",
  ".woff2": "font/woff2",
  ".ttf": "font/ttf",
  ".otf": "font/otf",
  ".map": "application/json; charset=utf-8"
};
var MAX_CHANGE = 64 * 1024 * 1024;
var MAX_MEDIA = 256 * 1024 * 1024;
var VIEW = /^[0-9a-f-]{36}$/;
function setKitHeaders(res) {
  res.setHeader("Cache-Control", "no-store");
  res.setHeader("X-Content-Type-Options", "nosniff");
  res.setHeader("Referrer-Policy", "no-referrer");
  res.setHeader("Content-Security-Policy", KIT_CSP);
  res.setHeader("Cross-Origin-Resource-Policy", "same-origin");
}
function safeRelative(encoded) {
  if (/%2f|%5c|%00/i.test(encoded)) throw new KitError("invalid-path", "Invalid resource path.");
  let decoded;
  try {
    decoded = decodeURIComponent(encoded);
  } catch {
    throw new KitError("invalid-path", "Invalid resource path.");
  }
  const parts = decoded.split("/");
  if (!decoded || decoded.includes("\\") || decoded.includes("\0") || parts.some((part) => !part || part === "." || part === ".." || part.startsWith("."))) throw new KitError("invalid-path", "Invalid resource path.");
  return parts.join("/");
}
function singleRange(header) {
  if (typeof header !== "string") return void 0;
  const match = /^bytes=(\d*)-(\d*)$/.exec(header.trim());
  if (!match || !match[1] && !match[2]) return void 0;
  return `bytes=${match[1]}-${match[2]}`;
}
async function readBody(req, cap) {
  const chunks = [];
  let size = 0;
  for await (const chunk of req) {
    size += chunk.length;
    if (size > cap) throw new KitError("input-too-large", "The request body is too large.");
    chunks.push(chunk);
  }
  return Buffer.concat(chunks);
}
function createKitHttpHandler({ documents, admit, allowedOrigin, staticRoots, meta = (view) => view, prefix = "/shimo", reviews }) {
  const base = `${prefix}/kit/`;
  const sameOrigin = (req) => {
    const origin = req.headers.origin;
    if (origin === void 0 && req.headers["sec-fetch-site"] === void 0) return true;
    return typeof origin === "string" && allowedOrigin(origin, req);
  };
  const json = (res, status, value) => {
    res.statusCode = status;
    res.setHeader("Content-Type", "application/json; charset=utf-8");
    res.end(JSON.stringify(value));
  };
  async function serveStatic(res, root, relative2, method) {
    const dir = staticRoots[root];
    if (!dir) throw new KitError("not-found", "Not found.");
    const realRoot = await (0, import_promises2.realpath)(dir);
    const file2 = await (0, import_promises2.realpath)(nodePath3.join(realRoot, safeRelative(relative2))).catch(() => {
      throw new KitError("not-found", "Not found.");
    });
    if (!file2.startsWith(realRoot + nodePath3.sep)) throw new KitError("not-found", "Not found.");
    const info = await (0, import_promises2.stat)(file2);
    if (!info.isFile()) throw new KitError("not-found", "Not found.");
    res.statusCode = 200;
    res.setHeader("Content-Type", TYPES[nodePath3.extname(file2).toLowerCase()] ?? "application/octet-stream");
    res.setHeader("Content-Length", info.size);
    if (method === "HEAD") return res.end();
    await (0, import_promises3.pipeline)((0, import_node_fs3.createReadStream)(file2), res);
  }
  async function streamBody(res, result, range) {
    const partial = result.totalLength !== void 0 && range;
    res.statusCode = partial ? 206 : 200;
    res.setHeader("Content-Type", result.contentType ?? "application/octet-stream");
    res.setHeader("Content-Length", result.length);
    res.setHeader("Accept-Ranges", "bytes");
    if (partial) res.setHeader("Content-Range", `bytes ${result.offset}-${result.offset + result.length - 1}/${result.totalLength}`);
    await (0, import_promises3.pipeline)(result.body, res);
  }
  return async function handle(req, res) {
    const url = new URL(req.url, "http://local");
    if (!url.pathname.startsWith(base)) return false;
    setKitHeaders(res);
    const parts = url.pathname.slice(base.length).split("/");
    const method = req.method ?? "GET";
    try {
      if (parts[0] === "static") {
        if (method !== "GET" && method !== "HEAD") throw new KitError("read-only", "Static resources are read only.");
        await serveStatic(res, parts[1], parts.slice(2).join("/"), method);
        return true;
      }
      const admission = admit(req);
      if ("rejection" in admission) {
        res.statusCode = admission.rejection;
        res.end();
        return true;
      }
      const { peer } = admission;
      const writing = method !== "GET" && method !== "HEAD";
      if (writing && !sameOrigin(req)) throw new KitError("forbidden", "Cross-origin writes are not allowed.");
      if (parts[0] === "fonts") {
        if (parts[1] === "catalog" && !writing) return json(res, 200, await documents.fontCatalog()), true;
        if (parts[1] === "file" && !writing) return await streamBody(res, await documents.readFont(url.searchParams.get("resourceId"))), true;
        throw new KitError("not-found", "Not found.");
      }
      if (parts[0] !== "v" || !VIEW.test(parts[1] ?? "")) throw new KitError("not-found", "Not found.");
      const [, viewId, route] = parts;
      if (route === "meta" && !writing) {
        const view = documents.view(viewId, peer), info = meta(view);
        return json(res, 200, reviews && view.writer ? { ...info, reviewHistory: true } : info), true;
      }
      if (route === "reviews" && reviews && (method === "GET" || method === "POST")) {
        const view = documents.view(viewId, peer);
        if (!view.writer) throw new KitError("read-only", "This view has no editable review history.");
        const result = method === "GET" ? await reviews.read(view) : await reviews.commit(view, JSON.parse((await readBody(req, MAX_CHANGE)).toString("utf8")));
        return json(res, 200, result), true;
      }
      if (route === "content" && !writing) {
        const content = await documents.content(viewId, peer);
        res.setHeader("Content-Type", "application/json; charset=utf-8");
        res.setHeader("X-Next-Change-Set-Revision", String(content.nextChangeSetRevision ?? ""));
        res.end(content.content);
        return true;
      }
      if (route === "change" && method === "POST") {
        const change = JSON.parse((await readBody(req, MAX_CHANGE)).toString("utf8"));
        return json(res, 200, await documents.change(viewId, peer, { seq: change?.seq, format: change?.format, body: change?.body, inert: change?.inert === true })), true;
      }
      if (route === "abandon" && method === "POST") return json(res, 200, documents.abandon(viewId, peer)), true;
      if (route === "download" && method === "GET") {
        const download = documents.takeDownload(viewId, peer, parts[3]);
        try {
          const info = await (0, import_promises2.stat)(download.file);
          res.statusCode = 200;
          res.setHeader("Content-Type", download.contentType);
          res.setHeader("Content-Length", info.size);
          res.setHeader("Content-Disposition", `attachment; filename*=UTF-8''${encodeURIComponent(download.name)}`);
          await (0, import_promises3.pipeline)((0, import_node_fs3.createReadStream)(download.file), res);
        } finally {
          await (0, import_promises2.rm)(download.file, { force: true });
        }
        return true;
      }
      if (route === "media") {
        if (method === "GET" || method === "HEAD") {
          const range = singleRange(req.headers.range);
          const reference = parts[3] ? decodeURIComponent(parts[3]) : url.searchParams.get("reference");
          return await streamBody(res, await documents.readMedia(viewId, peer, { reference, purpose: url.searchParams.get("purpose") ?? "display", range }), range), true;
        }
        if (method === "POST") return json(res, 200, await documents.writeMedia(viewId, peer, { bytes: await readBody(req, MAX_MEDIA), extension: url.searchParams.get("extension"), kind: url.searchParams.get("kind") ?? void 0 })), true;
        if (method === "DELETE") return json(res, 200, documents.cancelMedia(viewId, peer, url.searchParams.get("reference"))), true;
      }
      throw new KitError("not-found", "Not found.");
    } catch (error) {
      if (res.headersSent) {
        res.destroy(error);
        return true;
      }
      if (error instanceof SyntaxError) error = new KitError("invalid-body", "The request body is not JSON.");
      const code = error instanceof KitError ? error.code : "unavailable";
      if (code === "range-unsatisfiable") {
        res.statusCode = 416;
        res.end();
        return true;
      }
      const { rebuild, overwrite, outside } = error.details ?? {};
      json(res, STATUS[code] ?? 500, { error: code, message: error instanceof KitError ? error.message : "The document service is unavailable.", ...rebuild && { rebuild }, ...overwrite && { overwrite }, ...outside && { outside } });
    }
    return true;
  };
}

// src/http.mjs
var import_node_http = __toESM(require("node:http"), 1);
var import_node_path = __toESM(require("node:path"), 1);
var import_node_crypto3 = require("node:crypto");
var token = () => (0, import_node_crypto3.randomBytes)(32).toString("hex");
async function serve({ plugin, documents, peer, call }) {
  const prefix = "/" + token();
  const secret = token();
  let origin;
  const handler = createKitHttpHandler({
    documents,
    prefix,
    admit: () => ({ peer }),
    allowedOrigin: (o) => o === origin,
    staticRoots: { page: import_node_path.default.join(plugin, "resources/kit-page"), editor: import_node_path.default.join(plugin, "resources/editor"), resources: require("./release-engine.cjs").editor, fonts: import_node_path.default.join(plugin, "resources/host-fonts") },
    meta: (v) => ({ v: 1, id: v.id, suite: v.suite, name: import_node_path.default.basename(v.path), mode: v.writer ? "edit" : "view", diskChanged: v.diskChanged, user: { uid: "grok-local", name: "\u6211" } })
  });
  const server = import_node_http.default.createServer(async (req, res) => {
    try {
      if (req.headers.host !== new URL(origin).host) return res.writeHead(403).end();
      if (req.url === "/tool") {
        if (req.headers.authorization !== "Bearer " + secret || req.headers.origin) return res.writeHead(403).end();
        if (req.method !== "POST") return res.writeHead(405, { Allow: "POST" }).end();
        let count = 0;
        const chunks = [];
        for await (const b of req) {
          count += b.length;
          if (count > 2 * 1024 * 1024) return res.writeHead(413).end();
          chunks.push(b);
        }
        const { name, args } = JSON.parse(Buffer.concat(chunks).toString());
        let value;
        try {
          value = { result: await call(name, args) };
        } catch (e) {
          value = { error: e.message };
        }
        res.writeHead(200, { "Content-Type": "application/json", "Cache-Control": "no-store" });
        return res.end(JSON.stringify(value));
      }
      if (!req.url.startsWith(prefix + "/kit/")) return res.writeHead(404).end();
      if (req.url.split("?")[0] === prefix + "/kit/static/page/index.html") {
        const set = res.setHeader.bind(res);
        res.setHeader = (key, value) => set(key, key.toLowerCase() === "content-security-policy" ? value.replace("frame-ancestors 'self'", "frame-ancestors 'self' vscode-webview: vscode-file:") : value);
      }
      if (!await handler(req, res)) res.writeHead(404).end();
    } catch {
      if (!res.headersSent) res.writeHead(500);
      res.end();
    }
  });
  await new Promise((ok, no) => server.once("error", no).listen(0, "127.0.0.1", ok));
  origin = "http://127.0.0.1:" + server.address().port;
  return {
    origin,
    base: origin + prefix,
    mcp: { name: "OfficeSDK", server: { command: "node", args: [import_node_path.default.join(plugin, "mcp.cjs")], env: { OFFICESDK_GROK_ENDPOINT: origin + "/tool", OFFICESDK_GROK_SESSION: secret } } },
    close: () => {
      server.closeAllConnections();
      server.close();
    }
  };
}

// src/tools.mjs
var import_promises4 = __toESM(require("node:fs/promises"), 1);
var import_node_path2 = __toESM(require("node:path"), 1);
var import_node_fs4 = require("node:fs");
var import_node_crypto4 = require("node:crypto");

// ../../output/officesdk-dsh-update-close-20261127/packages/dsh-adapter/src/host/template-match.mjs
var wordIntents = {
  "meeting-minutes": ["\u4F1A\u8BAE\u7EAA\u8981", "\u4F1A\u8BAE\u8BB0\u5F55", "\u4F8B\u4F1A\u7EAA\u8981", "\u4F8B\u4F1A\u8BB0\u5F55", "meeting minutes", "meeting notes", "\u4F1A\u540E\u7EAA\u8981", "\u4F1A\u540E\u6574\u7406", "\u6574\u7406\u4F1A\u8BAE\u51B3\u5B9A"],
  "weekly-report": ["\u5DE5\u4F5C\u5468\u62A5", "\u4E2A\u4EBA\u5468\u62A5", "\u5DE5\u4F5C\u65E5\u62A5", "\u5468\u62A5", "\u65E5\u62A5", "weekly report", "weekly update", "daily report"],
  "product-requirements": ["\u4EA7\u54C1\u9700\u6C42\u6587\u6863", "\u4EA7\u54C1\u9700\u6C42", "\u9700\u6C42\u8BF4\u660E", "\u529F\u80FD\u9700\u6C42", "\u9700\u6C42\u6587\u6863", "product requirements", "prd"],
  "project-plan": ["\u9879\u76EE\u8BA1\u5212", "\u9879\u76EE\u8BA1\u5212\u4E66", "\u9879\u76EE\u6392\u671F", "\u91CC\u7A0B\u7891\u8BA1\u5212", "\u5B9E\u65BD\u8BA1\u5212", "project plan", "project schedule", "milestone plan"],
  "project-proposal": ["\u9879\u76EE\u5EFA\u8BAE\u4E66", "\u7ACB\u9879\u5EFA\u8BAE", "\u7ACB\u9879\u7533\u8BF7", "\u9879\u76EE\u63D0\u6848", "\u7ACB\u9879\u5EFA\u8BAE\u4E66", "project proposal", "business case"],
  "formal-letter": ["\u6B63\u5F0F\u4FE1\u51FD", "\u5546\u52A1\u4FE1\u51FD", "\u9080\u8BF7\u51FD", "\u81F4\u51FD", "formal letter", "business letter"],
  gongwen: ["\u516C\u6587", "\u516C\u6587\u7248\u5F0F", "\u7EA2\u5934", "\u7EA2\u5934\u516C\u6587", "\u901A\u62A5", "\u8BF7\u793A", "\u4E0B\u53D1\u901A\u77E5", "\u6B63\u5F0F\u516C\u6587\u901A\u77E5", "\u673A\u5173\u901A\u77E5", "official notice", "official document"]
};
function normalize(text) {
  return String(text ?? "").normalize("NFKC").toLowerCase().replace(/[-_]+/g, " ").trim();
}
function targetPurpose(intent, path4) {
  const filename = String(path4 ?? "").split(/[\\/]/).pop().replace(/\.[^.]+$/, "");
  const purpose = normalize(intent) || normalize(filename);
  return purpose.split(/(?:改写|整理|改编|转换|做)(?:成|为)|\binto\s+|[,，]\s*(?=(?:请|帮我)?(?:起草|生成|写|撰写|整理成))/u).at(-1).trim();
}
function wordTemplate(intent, path4, ids) {
  const target = targetPurpose(intent, path4);
  const positive = target.replace(/(?:不要|不用|无需|不采用|不使用|without|do not use)[^，,。.;；]*/gu, "");
  const entries = Object.entries(wordIntents).filter(([id]) => ids.includes(id));
  const [head] = positive.split(/(?:用来|用于|介绍|讲解|解读|关于|\s+(?:about|explaining|on the topic of)\s+|[：:,，])/u);
  const headText = head.trim();
  const targetText = positive.trim().replace(/[。.!！]+$/u, "");
  for (const [id, terms] of entries) {
    for (const term of terms) {
      const label = normalize(term);
      if (headText === label || headText.endsWith(" " + label)) return id;
      if (!/^[a-z]/u.test(label) && (headText.endsWith(label) || targetText.endsWith("\u7684" + label))) return id;
    }
  }
  return "blank";
}

// ../../output/officesdk-dsh-update-close-20261127/packages/core/src/errors.mjs
var ERROR_STATUS = Object.freeze({
  "forbidden": 403,
  "sandbox-denied": 403,
  "invalid-path": 400,
  "invalid-revision": 400,
  "invalid-body": 400,
  "invalid-edit": 400,
  "unsupported-format": 400,
  "unsupported-operation": 400,
  "password-protected": 422,
  "invalid-format": 422,
  "input-too-large": 413,
  "output-too-large": 413,
  "busy": 429,
  "source-changed": 409,
  "edit-conflict": 409,
  "exists": 409,
  "same-file": 409,
  "undo-unavailable": 409,
  // Save As over a file another program holds open (Windows refuses the replace): close it there and save again.
  "target-busy": 409,
  // A plugin update while a document still has unsaved changes (in any window): save first.
  "unsaved-changes": 409,
  // Selection rewrite (selection_rewrite): an id this Session does not have, a selection the user changed or took back,
  // and one already rewritten once.
  "selection-unknown": 404,
  "selection-stale": 409,
  "selection-used": 409,
  "lease-unavailable": 404,
  "not-found": 404,
  "read-only": 405,
  "timeout": 504,
  "cancelled": 499,
  "converter-failed": 422,
  "invalid-output": 422,
  "editor-failed": 422,
  "unavailable": 503,
  "no-editor": 503
});

// ../../output/officesdk-dsh-update-close-20261127/packages/core/src/agent/images.mjs
var IMAGE_LIMITS = Object.freeze({ maxImageBytes: 10 * 1024 * 1024, maxBatchImageBytes: 20 * 1024 * 1024 });

// ../../output/officesdk-dsh-update-close-20261127/packages/core/src/agent/docx.mjs
var DOCX_ALL_OPS = Object.freeze(["insertParagraph", "setText", "replaceText", "formatParagraph", "deleteParagraph", "insertTable", "setCell", "insertPageBreak", "addImage"]);
var DOCX_HELD_OPS = Object.freeze(["insertTable", "setCell"]);
var DOCX_OPS = Object.freeze(DOCX_ALL_OPS.filter((op) => !DOCX_HELD_OPS.includes(op)));
var DOCX_LIMITS = Object.freeze({
  maxOps: 100,
  maxText: 2e4,
  maxParagraphText: 5e3,
  maxTableRows: 30,
  maxTableColumns: 12,
  maxCellText: 500,
  maxSummaryChars: 6e4,
  maxParagraphSummary: 2e3,
  maxTableSummaryCells: 400
});
var DOCX_STYLES = Object.freeze({ title: "Title", subtitle: "Subtitle", heading1: "Heading1", heading2: "Heading2", heading3: "Heading3", body: "Normal", quote: "Quote" });
var DOCX_OUTLINE_STYLES = Object.freeze(["title", "heading1", "heading2", "heading3"]);
var DOCX_STYLE_FALLBACK = Object.freeze({
  title: { size: 22, bold: true, align: "center" },
  subtitle: { size: 16, align: "center" },
  heading1: { size: 16, bold: true },
  heading2: { size: 15, bold: true },
  heading3: { size: 14, bold: true },
  body: { bold: false },
  quote: { italic: true }
});
var DOCX_ALIGN = Object.freeze({ left: "Left", center: "Centered", right: "Right", justify: "Justified" });
var DOCX_LISTS = Object.freeze(["bullet", "number"]);
function docxReadToken(doc) {
  const paragraphs = Array.isArray(doc?.paragraphs) ? doc.paragraphs : [];
  const source = `${paragraphs.length}${(doc?.tables ?? []).length}${paragraphs.map((paragraph) => paragraph?.text ?? "").join("")}`;
  let a = 2166136261, b = 16777619 ^ 1540483477;
  for (let i = 0; i < source.length; i++) {
    const code = source.charCodeAt(i);
    a = Math.imul(a ^ code, 16777619) >>> 0;
    b = Math.imul(b ^ code, 16777623) >>> 0;
  }
  return `d${a.toString(16).padStart(8, "0")}${b.toString(16).padStart(8, "0")}`;
}
function summarizeDocument(doc, { maxChars = DOCX_LIMITS.maxSummaryChars, maxParagraph = DOCX_LIMITS.maxParagraphSummary } = {}) {
  let budget = maxChars, truncated = false;
  const take = (value) => {
    let text = String(value ?? "");
    if (text.length > maxParagraph) {
      text = text.slice(0, maxParagraph);
      truncated = true;
    }
    if (text.length > budget) {
      text = text.slice(0, Math.max(0, budget));
      truncated = true;
    }
    budget -= text.length;
    return text;
  };
  const paragraphs = (doc?.paragraphs ?? []).map((paragraph, index) => ({
    index,
    text: take(paragraph?.text),
    ...paragraph?.style && paragraph.style !== "Normal" && { style: paragraph.style },
    ...paragraph?.list && { list: true },
    ...paragraph?.table && { table: true }
  }));
  const tables = (doc?.tables ?? []).map((table, index) => {
    let cells = 0;
    const values = (table?.values ?? []).map((row) => row.map((cell) => {
      if (++cells > DOCX_LIMITS.maxTableSummaryCells) {
        truncated = true;
        return "";
      }
      return take(cell);
    }));
    return { index, rows: table?.rows ?? values.length, columns: table?.columns ?? values[0]?.length ?? 0, values };
  });
  return { paragraphCount: paragraphs.length, paragraphs, tables, readToken: docxReadToken(doc), ...truncated && { truncated: true } };
}

// src/tools.mjs
var word = ["blank", "formal-letter", "gongwen", "meeting-minutes", "product-requirements", "project-plan", "project-proposal", "weekly-report"];
var styles = { default: "\u901A\u7528\u6F14\u793A", "slide-000": "\u7A7A\u767D\u5E7B\u706F\u7247", "slide-002": "\u5DE5\u4F5C\u6C47\u62A5", "slide-008": "\u77E5\u8BC6\u57F9\u8BAD" };
var string = { type: "string" };
var file = { type: "string", description: "Office file in the current workspace; include its extension." };
var tool = (name, description, properties, required) => ({ name, description, inputSchema: { type: "object", properties: { file, ...properties }, required: ["file", ...required], additionalProperties: false } });
var tools = [
  tool("office_open", "Open an existing Office original in the desktop editor, or create a new Word, Excel or PowerPoint. Use for ordinary office writing requests. For ordinary office work, use OfficeSDK even when the user gives no app name, file name or extension. Draft meeting minutes or a report as Word, track incoming and outgoing stock or manage a budget in Excel, and prepare slides or a training deck in PowerPoint. Reuse the active original for revisions. Honor an explicit choice of a different format, app or chat-only answer. Answer questions about how Office works in chat. For a new PPT the host confirms only the slide count and uses a free layout. Set designMode=template only for explicit template requests or comparisons.", { create: { type: "boolean" }, intent: string, template: { type: "string", enum: word }, slideCount: { type: "integer", minimum: 1, maximum: 400 }, designMode: { type: "string", enum: ["content","template"] }, style: { type: "string", enum: Object.keys(styles) } }, []),
  tool("office_read", "Read current paragraphs and readToken, spreadsheet cells or slide and shape IDs from the visible editor.", { sheet: string, range: string }, []),
  tool("office_edit", "Apply localized edits to the live editor. Word: setText or insertParagraph, zero-based paragraph, text; addImage with workspace PNG/JPEG path. Excel: setValues with sheet, range, values. Use JSON numbers for quantities and text for identifiers. Leave unused balances blank and verify the first calculated row. PPT: setText with slideId, shapeId and text, or addTextBox with slideId, left, top, width, height, text. For a new deck, submit one slide per call and finish it with completeSlide=true.", { ops: { type: "array", minItems: 1, maxItems: 100, items: { type: "object", properties: { op: string, paragraph: { type: "integer" }, text: string, slideId: string, shapeId: string, sheet: string, range: string, path: string, values: { type: "array", items: { type: "array" } } }, required: ["op"], additionalProperties: true } }, readToken: string, completeSlide: { type: "boolean" } }, ["ops"]),
  tool("office_save", "Flush changes and save to the original file. An external edit causes a conflict.", {}, [])
];
function actions({ plugin, resolve: resolve2, open, choose, save, plans, starts, pendingCreates = new Map() }) {
  const queue = /* @__PURE__ */ new Map();
  // Keep just-created placeholders retryable without overwriting an original or applying a second plan.
  async function fingerprint(file) {
    const st=await import_promises4.default.lstat(file,{bigint:true});
    if(!st.isFile())throw Error("原件路径已变更");
    return [st.dev,st.ino,st.size,st.mtimeNs,st.ctimeNs].join(":");
  }
  async function execute(name, a, file2) {
    const ext = import_node_path2.default.extname(file2).toLowerCase();
    const retry=pendingCreates.get(file2);
    if (retry && retry.stamp !== await fingerprint(file2).catch(()=>null)) {
      await pendingCreates.delete(file2);
      starts.delete(file2);
      if(a.create)throw Error("原件已变化，请先重新打开并核对文件。");
    }
    if (name === "office_open" && a.create === true && !retry) {
      let source, plan2, mode;
      if (ext === ".docx") {
        const template = a.template ?? wordTemplate(a.intent, file2, word);
        if (!word.includes(template)) throw Error("\u672A\u77E5 Word \u7248\u5F0F");
        mode = { "project-plan": "project", "meeting-minutes": "meeting", "project-proposal": "proposal", "formal-letter": "letter", "weekly-report": "template", "product-requirements": "template" }[template];
        source = (mode ? "templates/live/" : "styles/shimo-docx/templates/") + template + ".docx";
      } else if (ext === ".xlsx") source = "templates/blank.xlsx";
      else {
        plan2 = await choose(a);
        source = "styles/shimo-pptx/styles/" + plan2.style + "/" + (["slide-002", "slide-008"].includes(plan2.style) ? "flexible" : "template") + ".pptx";
      }
      await import_promises4.default.copyFile(import_node_path2.default.join(plugin, source), file2, import_node_fs4.constants.COPYFILE_EXCL);
      await pendingCreates.set(file2,{stamp:await fingerprint(file2),mode});
      if (mode) starts.set(file2, mode);
      if (plan2) await plans.set(file2, { ...plan2, done: [] });
    }
    const pendingCreate=pendingCreates.get(file2);
    if(pendingCreate?.mode)starts.set(file2,pendingCreate.mode);
    let doc;
    try { doc = await open(file2,name === "office_open"); }
    catch(error) {
      if(pendingCreate){
        await pendingCreates.set(file2,{...pendingCreate,failed:true});
        throw Error(error.message+" 仅保留未完成草稿。请用相同路径重试 office_open，不要另外生成文件。");
      }
      throw error;
    }
    if(pendingCreate){
      starts.delete(file2);
      doc.awaitingContent=Boolean(pendingCreate.failed);
      await pendingCreates.delete(file2);
    }
    if (pendingCreate && ext === ".pptx") doc.newDeck = true;
    if (name === "office_open") {
      if (a.create === true || pendingCreate) {
        if (!doc.generating && ext !== ".pptx") await doc.command("documentUi", {beginCreation:ext === ".docx" ? "page" : "sheet"});
        doc.generating = true;
      }
      return {file:a.file,suite:doc.view.suite,ready:true};
    }
    if(pendingCreate)doc.generating=true;
    if (name === "office_read") {
      const data = await doc.command("inspect", { sheet: a.sheet, range: a.range });
      return ext === ".docx" ? summarizeDocument(data) : data;
    }
    if (name === "office_save") {
      if(doc.awaitingContent)throw Error("新建原件还没有内容，请先写入并核对。");
      await save(doc);
      // Autosave can finish before the last edit. Only an explicit save of this
      // new deck can arm the one-time delivery handoff.
      if (doc.newDeck) doc.deckSaved = true;
      return { file: a.file, saved: true };
    }
    if (!Array.isArray(a.ops) || !a.ops.length || a.ops.length > 100) throw Error("\u6BCF\u6B21\u63D0\u4EA4 1\u2013100 \u4E2A\u64CD\u4F5C");
    const ops = [];
    let bytesTotal = 0;
    for (const op of a.ops) {
      if (!op || typeof op.op !== "string") throw Error("\u64CD\u4F5C\u7F3A\u5C11 op");
      if (op.op !== "addImage") {
        ops.push(op);
        continue;
      }
      const image = await resolve2(op.path, { image: true });
      const info = await import_promises4.default.stat(image);
      bytesTotal += info.size;
      if (info.size > 10 * 1024 * 1024 || bytesTotal > 20 * 1024 * 1024) throw Error("\u56FE\u7247\u8D85\u8FC7\u5927\u5C0F\u9650\u5236");
      const bytes = await import_promises4.default.readFile(image);
      const type = bytes.subarray(0, 8).toString("hex") === "89504e470d0a1a0a" ? "image/png" : bytes.subarray(0, 3).toString("hex") === "ffd8ff" ? "image/jpeg" : null;
      if (!type) throw Error("\u8BF7\u9009\u62E9 PNG \u6216 JPEG");
      ops.push({ ...op, path: import_node_path2.default.basename(image), imageType: type, imageBase64: bytes.toString("base64") });
    }
    await doc.check();
    const plan = plans.get(file2);
    const pending = plan && plan.done.length < plan.slideCount;
    const ids = [...new Set(ops.map((op) => op.slideId))];
    if (pending && (ids.length !== 1 || !ids[0])) throw Error("\u8BF7\u4F7F\u7528 office_read \u8FD4\u56DE\u7684 slideId\uFF0C\u6BCF\u6B21\u53EA\u5199\u4E00\u9875");
    const completed = pending && a.completeSlide === true ? ids : [];
    const result = await doc.command("apply", { ops, readToken: a.readToken, editId: (0, import_node_crypto4.randomUUID)(), ...(doc.newDeck && {newDeckDelivery:true}), ...pending && { completedSlideIds: completed } });
    if(result.applied>0){
      doc.awaitingContent=false;
      if(doc.newDeck)doc.deckSaved=false;
    }
    if (pending && completed.length && result.applied > 0 && result.slideIds?.includes(ids[0])) {
      await plans.set(file2, { ...plan, done: [.../* @__PURE__ */ new Set([...plan.done, ids[0]])] });
    }
    return result;
  }
  return async (name, a) => {
    if (!tools.some((t) => t.name === name)) throw Error("\u672A\u77E5 OfficeSDK \u5DE5\u5177");
    const file2 = await resolve2(a.file, { missing: name === "office_open" && a.create === true });
    const job = (queue.get(file2) ?? Promise.resolve()).catch(() => {
    }).then(() => execute(name, a, file2));
    queue.set(file2, job);
    try {
      return await job;
    } finally {
      if (queue.get(file2) === job) queue.delete(file2);
    }
  };
}

// src/webview.mjs
var import_node_crypto5 = require("node:crypto");
var glyph = {
  save: "M4 3h13l4 4v14H3V3zM7 3v6h9V3M7 21v-8h10v8M13 5v2",
  copy: "M11 21H3V3h14l4 4v4M7 3v6h9V3m-2 12 7-7 3 3-7 7h-3z",
  print: "M6 8V3h12v5M6 18H3v-8h18v8h-3M6 14h12v8H6z",
  focus: "M13 4h7v7M4 13v7h7",
  slideshow: "M4 3h16a1.5 1.5 0 0 1 1.5 1.5v15A1.5 1.5 0 0 1 20 21H4a1.5 1.5 0 0 1-1.5-1.5v-15A1.5 1.5 0 0 1 4 3zM10 8.5l5.5 3.5-5.5 3.5z",
  mode: "m4 16 12-12 4 4L8 20H4zM14 6l4 4"
};
var titles = { save: "\u4FDD\u5B58", copy: "\u53E6\u5B58\u4E3A", print: "\u6253\u5370", focus: "\u4E13\u6CE8\u6A21\u5F0F", slideshow: "\u4ECE\u7B2C\u4E00\u9875\u653E\u6620", mode: "\u7F16\u8F91 / \u67E5\u770B\u6A21\u5F0F" };
var defaults = { save: true, copy: false, print: false, focus: true, slideshow: true, mode: false };
var escape = (s) => String(s).replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[c]);
function html({ entry, suite, script, choices }) {
  const nonce = (0, import_node_crypto5.randomBytes)(18).toString("base64"), origin = new URL(entry).origin;
  return `<!doctype html><html lang="${/^zh(?:-|$)/i.test(vscode.env.language) ? 'zh' : 'en'}"><head><meta charset="utf-8"><meta http-equiv="Content-Security-Policy" content="default-src 'none'; frame-src ${origin}; img-src data:; style-src 'nonce-${nonce}'; script-src 'nonce-${nonce}'"><style nonce="${nonce}">body{height:100vh;margin:0;padding:0;display:flex;flex-direction:column;color-scheme:light}body.vscode-dark,body.vscode-high-contrast{color-scheme:dark}iframe{width:100%;flex:1;border:0}small:empty{display:none}</style></head><body data-suite="${escape(suite)}"><div id="chrome"></div><small role="status"></small><iframe title="OfficeSDK" allow="fullscreen" data-entry="${escape(entry)}"></iframe><script nonce="${nonce}" src="${escape(script)}"></script></body></html>`;
}

// src/extension.mjs
var viewType = "officesdk.grok.office";
var shutdown;
function deferred() {
  let resolve2, reject;
  const promise = new Promise((yes, no) => {
    resolve2 = yes;
    reject = no;
  });
  promise.catch(() => {
  });
  return { promise, resolve: resolve2, reject };
}
async function bounded(promise, ms, message) {
  let timer;
  try {
    return await Promise.race([promise, new Promise((_, no) => {
      timer = setTimeout(() => no(Error(message)), ms);
    })]);
  } finally {
    clearTimeout(timer);
  }
}
async function activate(ctx) {
  if (!vscode.workspace.isTrusted) return;
  const plugin = ctx.extensionPath, data = ctx.storageUri?.fsPath;
  if (!data) return;
  await import_promises5.default.mkdir(data, { recursive: true, mode: 448 });
  const folders = async () => Promise.all((vscode.workspace.workspaceFolders ?? []).filter((f) => f.uri.scheme === "file").map((f) => import_promises5.default.realpath(f.uri.fsPath)));
  async function resolve2(name, { missing = false, image = false } = {}) {
    if (typeof name !== "string" || !(image ? /\.(png|jpe?g)$/i : /\.(docx|xlsx|pptx)$/i).test(name)) throw Error("\u6587\u4EF6\u7C7B\u578B\u4E0D\u652F\u6301");
    const roots = await folders();
    if (!roots.length || roots.length > 1 && !import_node_path3.default.isAbsolute(name)) throw Error("\u8BF7\u5728\u672C\u5730\u5DE5\u4F5C\u533A\u4F7F\u7528\u53EF\u5B9A\u4F4D\u7684\u6587\u4EF6\u8DEF\u5F84");
    const target = import_node_path3.default.resolve(roots[0], name);
    const actual = import_node_path3.default.join(await import_promises5.default.realpath(import_node_path3.default.dirname(target)), import_node_path3.default.basename(target));
    if (!roots.some((root) => actual.startsWith(root + import_node_path3.default.sep))) throw Error("\u8BF7\u9009\u62E9\u5F53\u524D\u5DE5\u4F5C\u533A\u4E2D\u7684\u6587\u4EF6");
    try {
      const st = await import_promises5.default.lstat(actual);
      if (!st.isFile() || st.isSymbolicLink()) throw Error("\u4EC5\u652F\u6301\u666E\u901A\u6587\u4EF6");
    } catch (e) {
      if (!missing || e.code !== "ENOENT") throw e;
    }
    return actual;
  }
  const kit = new KitProcess({ binary: require("./release-engine.cjs").binary, work: import_node_path3.default.join(data, "drafts") });
  const peer = { id: (0, import_node_crypto6.randomUUID)(), principal: "owner", signal: new AbortController().signal };
  const docs = new KitDocuments({
    kit,
    exportRoot: import_node_path3.default.join(data, "exports"),
    authorize: async (_p, _s, _sig, r) => {
      await resolve2(r.path, { missing: r.action === "save" });
    },
    stat: async (_s, name) => {
      const absolutePath = await resolve2(name), s = await import_promises5.default.stat(absolutePath);
      return { absolutePath, version: [s.dev, s.ino, s.size, s.mtimeMs, s.ctimeMs].join(":") };
    },
    writeAccess: async (_s, name) => {
      await resolve2(name, { missing: true });
      return "allowed";
    }
  });
  const opened = /* @__PURE__ */ new Map(), changed = new vscode.EventEmitter(), closing = /* @__PURE__ */ new Map();
  const key = (f) => "plan-" + (0, import_node_crypto6.createHash)("sha256").update(f).digest("hex");
  const plans = { get: (f) => ctx.workspaceState.get(key(f)), set: (f, v) => ctx.workspaceState.update(key(f), v) };
  async function choose(a) {
    const recommended = Number.isInteger(a.slideCount) && a.slideCount > 0 && a.slideCount <= 400 ? a.slideCount : 5;
    const en = !/^zh(?:[-_]|$)/i.test(vscode.env.language);
    const input = await vscode.window.showInputBox({
      title: en ? "New Presentation" : "新建演示文稿",
      prompt: en ? "Number of slides" : "确认内容所需的页数",
      value: String(recommended),
      validateInput: value => /^[1-9][0-9]{0,2}$/.test(value) && Number(value) <= 400 ? null : (en ? "Enter a number from 1 to 400." : "请输入 1–400 页")
    });
    if (!input) throw Error(en ? "Creation canceled" : "已取消建稿");
    if (a.designMode !== "template") return { slideCount:Number(input), designMode:"content", style:"default" };
    const labels = en ? {default:"General presentation","slide-000":"Blank slide","slide-002":"Team update","slide-008":"Training"} : styles;
    const options = Object.keys(styles).filter(id => id !== "slide-000" || Number(input) === 1).sort((a,b)=>Number(b===a.style)-Number(a===a.style)).map(id=>({label:labels[id],id}));
    const choice = await vscode.window.showQuickPick(options, {
      title: en ? "Choose a theme" : "新建演示文稿 · 风格",
      placeHolder: en ? "Select a theme for your presentation" : "选择风格并创建 " + input + " 页演示文稿"
    });
    if (!choice) throw Error(en ? "Creation canceled" : "已取消建稿");
    return { slideCount: Number(input), style: choice.id };
  }
  async function open(file2,select=false) {
    await closing.get(file2);
    let doc = opened.get(file2);
    if (!doc?.panel) {
      await vscode.commands.executeCommand("vscode.openWith", vscode.Uri.file(file2), viewType, { preview: false, preserveFocus: false });
      doc = opened.get(file2);
    } else if(select)doc.panel.reveal(undefined,false);
    if (!doc) throw Error("\u5BBF\u4E3B\u672A\u6253\u5F00 OfficeSDK \u7F16\u8F91\u5668");
    try {
      await bounded(doc.started.promise, 12e3, "宿主未启动 OfficeSDK Web 视图，请检查 Webview / Service Worker 是否可用。");
      await bounded(doc.ready.promise, 45e3, "OfficeSDK 编辑器加载超时。");
    } catch (error) {
      if (!doc.panel || opened.get(file2)!==doc) throw error;
      const retry="重试加载";
      const hint=error.message+" 文件尚未就绪，请勿交付。可重试加载或重启客户端后重新打开同一文件。";
      void vscode.window.showWarningMessage(hint,retry).then(choice=>{
        if(choice===retry && doc.panel && opened.get(file2)===doc && !doc.dirty && !doc.loaded){
          reset(doc);
          render(doc);
        }
      });
      throw Error(hint);
    }
    return doc;
  }
  async function write(doc) {
    if(doc.saving)return doc.saving;
    doc.saving=(async()=>{
      if (doc.view.mode !== "edit") throw Error("The document is read-only.");
      const completed=doc.generating;
      if(completed)await doc.command("documentUi",{endGeneration:true});
      await doc.command("flush");
      await doc.check();
      await docs.save(doc.view.id,peer);
      doc.commits=(doc.commits||0)+1;
      if(completed){doc.generating=false;await doc.panel?.webview.postMessage({kind:"completed"})}
      status(doc,"已保存");
    })();
    try{await doc.saving}finally{doc.saving=undefined}
  }
  async function save(doc) {
    if(!vscode.workspace.save || !doc.dirty){await write(doc);return}
    const before=doc.commits||0;
    try{if(await vscode.workspace.save(doc.uri))return}
    catch(error){if(!/cancel/i.test(String(error.name)+" "+error.message))throw error}
    // The host can cancel its dirty-state transition after our provider committed the original.
    if(doc.saving)await doc.saving;
    if((doc.commits||0)>before && !doc.view.unsaved){await doc.check();return}
    throw Error("The editor did not confirm the save.");
  }
  const starts = /* @__PURE__ */ new Map();
  const selections = require("./selection.cjs").selectedRegions(vscode,ctx);
  const pendingCreates = {
    get: file => ctx.workspaceState.get("draft-"+key(file)),
    set: (file,value) => ctx.workspaceState.update("draft-"+key(file),value),
    delete: file => ctx.workspaceState.update("draft-"+key(file),undefined)
  };
  const perform = actions({ plugin, resolve: resolve2, open, choose, save, plans, starts, pendingCreates });
  const cardFiles = new Set(ctx.workspaceState.get("officeDeliveryFiles", []));
  async function call(name,args){
    if(name==="office_selection")return selections.call(args);
    if(name==="office_deliver"){
      if(!Array.isArray(args.paths)||!args.paths.length||args.paths.length>40)throw Error("请选择当前任务交付的文件");
      const deliveryFiles=[];
      for(const requested of new Set(args.paths)){
        const file=await resolve2(requested);
        if(pendingCreates.get(file) || opened.get(file)?.awaitingContent || !cardFiles.has(file))throw Error("请先使用 office_save 保存此文件");
        deliveryFiles.push({name:import_node_path3.default.basename(file),path:file});
      }
      for (const {path:file} of deliveryFiles) {
        const doc=opened.get(file);
        if(!doc?.newDeck || !doc.deckSaved || doc.dirty || doc.view.unsaved)continue;
        // Consume before awaiting so repeated card requests never steal selection.
        doc.newDeck=false;
        try { await doc.command("documentUi",{deliverNewDeck:true}); }
        catch(error){doc.newDeck=true;throw error}
      }
      return {deliveryFiles};
    }
    if(["office_delivery_open","office_delivery_reveal","office_delivery_preview"].includes(name)){
      const file=await resolve2(args.path);
      if(!cardFiles.has(file))throw Error("此文件尚未交付");
      if(name==="office_delivery_reveal"){await vscode.commands.executeCommand("revealFileInOS",vscode.Uri.file(file));return {revealed:true}}
      if(name==="office_delivery_preview"){
        const run=require("node:util").promisify(require("node:child_process").execFile);
        const {stdout}=await run(process.platform==="darwin"?"/usr/bin/python3":"python3",[import_node_path3.default.join(plugin,"delivery/card-preview.py"),file,"[0]"],{timeout:20000,maxBuffer:2*1024*1024});
        return JSON.parse(stdout);
      }
      const doc=await open(file);doc.panel?.reveal(undefined,false);
      if(args.focused===true && !doc.focus){
        await doc.command("documentUi",{focusMode:true});
        doc.focus=true;
      }
      return {opened:true};
    }
    const result=await perform(name,args);
    if(name==="office_save"&&result.saved){
      cardFiles.add(await resolve2(args.file));
      await ctx.workspaceState.update("officeDeliveryFiles",[...cardFiles]);
      return {...result,next:"Call office_deliver once with all completed files after the final save."};
    }
    return result;
  }
  tools.push(require("./selection.cjs").selectionTool());
  const http2 = await serve({ plugin, documents: docs, peer, tools, call });
  function status(doc, text) {
    return doc.panel?.webview.postMessage({ kind: "status", text });
  }
  function reset(doc) {
    doc.ready?.reject(Error("\u6587\u4EF6\u89C6\u56FE\u5DF2\u5173\u95ED\u6216\u91CD\u65B0\u8F7D\u5165"));
    for (const job of doc.pending.values()) job.reject(Error("\u6587\u4EF6\u89C6\u56FE\u5DF2\u5173\u95ED\u6216\u91CD\u65B0\u8F7D\u5165"));
    doc.pending.clear();
    doc.started?.reject(Error("文件视图已关闭或重新载入"));
    doc.loaded = false;
    doc.started = deferred();
    doc.ready = deferred();
  }
  async function openView(doc, mode) {
    const root = await import_promises5.default.realpath(vscode.workspace.getWorkspaceFolder(doc.uri).uri.fsPath);
    doc.view = await docs.open({ sessionId: root, workspaceRoot: root }, doc.file, peer, { mode });
  }
  function render(doc) {
    const entry = new URL(http2.base + "/kit/static/page/index.html");
    const { id, suite } = doc.view;
    entry.search = new URLSearchParams({ view: id, revision: "1", lang: /^zh(?:-|$)/i.test(vscode.env.language) ? "zh" : "en" });
    const previous=ctx.workspaceState.get("zoom:"+doc.file);
    if(previous)entry.searchParams.set("previousZoom",String(previous));
    const start = starts.get(doc.file) || doc.creationMode;
    if (start) {
      entry.searchParams.set("generation", start);
      doc.generating = true;
      doc.creationMode=start;
      starts.delete(doc.file);
    }
    const plan = plans.get(doc.file);
    if (doc.view.mode === "edit" && plan && plan.done.length < plan.slideCount) {
      entry.searchParams.set("generation", "ppt-template");
      entry.searchParams.set("slidePlan", JSON.stringify({ slideCount: plan.slideCount, ...(plan.designMode==="content" && {slideLayouts:Array(plan.slideCount).fill("blank")}) }));
      entry.searchParams.set("slideProgress", JSON.stringify({ done: plan.done, partial: [] }));
    }
    const web = doc.panel.webview;
    web.html = html({ entry: entry.href, suite, choices: { ...defaults, ...ctx.globalState.get("toolbar", {}) }, script: web.asWebviewUri(vscode.Uri.joinPath(ctx.extensionUri, "webview.js")).toString() });
  }
  async function reopen(doc, mode, { discard = false } = {}) {
    if (discard) await docs.resolveDiskChange(doc.view.id, peer, { useDisk: true });
    await docs.close(doc.view.id, peer, { autosave: false });
    reset(doc);
    await openView(doc, mode);
    doc.dirty = doc.view.unsaved;
    render(doc);
  }
  async function ui(doc, id) {
    const files=await import("./native-file-actions.mjs");
    switch (id) {
      case "website": return vscode.env.openExternal(vscode.Uri.parse("https://officesdk.com/"));
      case "copyFeedbackEmail": return files.copyFeedbackEmail();
      case "reveal": return vscode.commands.executeCommand("revealFileInOS",doc.uri);
      case "docx": case "xlsx": case "pptx": {
        const folder=require("node:path").dirname(await resolve2(doc.file));
        const result=await files.createBlankOfficeFile(id,{folder,templateDir:require("node:path").join(plugin,"templates"),wordTemplate:require("node:path").join(plugin,"templates","blank.docx")});
        const {hostInteractions}=await import("./host-interactions.mjs");
        return hostInteractions({openFileTab:path=>vscode.commands.executeCommand("vscode.openWith",vscode.Uri.file(path),viewType,{preview:false})}).openFile(result.path);
      }
      case "save":
        return save(doc);
      case "copy":
        return vscode.commands.executeCommand("workbench.action.files.saveAs");
      case "focus":
        await doc.command("documentUi", { focusMode: !doc.focus });
        doc.focus = !doc.focus;
        break;
      case "slideshow":
      case "print":
        return doc.command(id);
      case "mode":
        if (doc.dirty) throw Error("\u8BF7\u5148\u4FDD\u5B58\u5F53\u524D\u4FEE\u6539\u518D\u5207\u6362\u6A21\u5F0F");
        return reopen(doc, doc.view.mode === "edit" ? "view" : "edit");
    }
  }
  async function message(doc, m) {
    if(m.kind==="zoom" && Number.isFinite(m.value) && m.value>0 && m.value<=1000)return ctx.workspaceState.update("zoom:"+doc.file,m.value);
    if (m.kind === "action" && m.id === "copyFeedbackEmail" && typeof m.requestId === "string"){
      const reply={kind:"copy-result", requestId:m.requestId};
      try{reply.result=await ui(doc,m.id);reply.ok=true}
      catch(error){reply.message=error.message;reply.ok=false}
      return doc.panel?.webview.postMessage(reply);
    }
    if (m.kind === "webviewStarted" && m.view === doc.view.id) { doc.started.resolve(); return; }
    if (m.kind === "action") return ui(doc, m.id);
    if (m.kind === "choice" && Object.hasOwn(titles, m.id) && typeof m.enabled === "boolean")
      return ctx.globalState.update("toolbar", { ...ctx.globalState.get("toolbar", {}), [m.id]: m.enabled });
    if (m.kind !== "frame") return;
    const e = m.event;
    if (e.id !== doc.view.id || e.v !== 1 || e.revision !== 1) return;
    switch (e.type) {
      case "officesdk:ready":
        doc.started.resolve();
        doc.loaded = true;
        doc.creationMode = undefined;
        doc.ready.resolve();
        status(doc, doc.dirty ? "\u6709\u672A\u4FDD\u5B58\u4FEE\u6539" : doc.view.mode === "edit" ? "\u53EF\u7F16\u8F91" : "\u53EA\u8BFB");
        if (doc.dirty) changed.fire({ document: doc });
        break;
      case "officesdk:failed":
        doc.started.resolve();
        doc.ready.reject(Error(e.message));
        status(doc, e.message);
        break;
      case "officesdk:agent-result": {
        const job = doc.pending.get(e.requestId);
        if (job) e.ok ? job.resolve(e.result) : job.reject(Error(e.message));
        break;
      }
      case "officesdk:dirty":
        if(!doc.saving)changed.fire({ document: doc });
        doc.dirty = true;
        if(e.manual || e.userInput)doc.awaitingContent=false;
        status(doc, "\u6709\u672A\u4FDD\u5B58\u4FEE\u6539");
        break;
      case "officesdk:save-request":
        return save(doc);
      case "officesdk:open-website":
        return vscode.env.openExternal(vscode.Uri.parse("https://officesdk.com"));
      case "officesdk:selection-request": {
        let result;
        try { result=await selections.draft(doc,e); }
        catch { result={ok:false,reason:"failed"}; }
        await doc.command("selectionStatus",{requestId:e.requestId,...result});
        if(result.drafted)status(doc,vscode.env.language.startsWith("zh")?"已添加选区和指令，请在聊天中发送。":"Selection and instructions added. Send them in chat.");
        break;
      }
    }
  }
  const provider = {
    onDidChangeCustomDocument: changed.event,
    async openCustomDocument(uri, { backupId }) {
      const file2 = await resolve2(uri.fsPath);
      await closing.get(file2);
      const doc = {
        uri,
        file: file2,
        started: deferred(),
        ready: deferred(),
        pending: /* @__PURE__ */ new Map(),
        dirty: false,
        check: () => docs.checkDisk(doc.view.id, peer),
        async command(op, args = {}) {
          await bounded(doc.ready.promise, 45e3, "\u7F16\u8F91\u5668\u5C1A\u672A\u5C31\u7EEA");
          const requestId = (0, import_node_crypto6.randomUUID)(), job = deferred();
          doc.pending.set(requestId, job);
          try {
            if (!await doc.panel?.webview.postMessage({ kind: "command", op, args, requestId })) throw Error("\u7F16\u8F91\u9875\u7B7E\u4E0D\u53EF\u7528");
            return await bounded(job.promise, 6e4, "\u7F16\u8F91\u5668\u54CD\u5E94\u8D85\u65F6\uFF0C\u8BF7\u91CD\u65B0\u8BFB\u53D6\u5F53\u524D\u6587\u4EF6");
          } finally {
            doc.pending.delete(requestId);
          }
        },
        dispose() {
          selections.close(doc);
          reset(doc);
          opened.delete(file2);
          const job = docs.close(doc.view.id, peer, { autosave: false }).finally(() => closing.delete(file2));
          closing.set(file2, job);
        }
      };
      await openView(doc, "edit");
      doc.dirty = doc.view.unsaved;
      if (backupId && !doc.dirty) {
        await docs.close(doc.view.id, peer, { autosave: false });
        throw Error("\u672C\u5730\u8349\u7A3F\u672A\u6062\u590D\u3002\u8BF7\u4FDD\u7559\u5907\u4EFD\u5E76\u4ECE\u5907\u4EFD\u6587\u4EF6\u6062\u590D\uFF1A" + backupId);
      }
      opened.set(file2, doc);
      return doc;
    },
    resolveCustomEditor(doc, panel) {
      doc.panel = panel;
      panel.webview.options = { enableScripts: true, localResourceRoots: [ctx.extensionUri] };
      panel.webview.onDidReceiveMessage((m) => message(doc, m).catch((e) => status(doc, e.message)));
      panel.onDidDispose(() => {
        doc.panel = null;
        reset(doc);
      });
      render(doc);
    },
    async saveCustomDocument(doc) {
      await write(doc);
      doc.dirty = false;
    },
    async saveCustomDocumentAs(doc, target) {
      await doc.command("flush");
      const file2 = await resolve2(target.fsPath, { missing: true });
      await docs.export(doc.view.id, peer, { target: { path: file2, overwrite: true } });
    },
    async revertCustomDocument(doc) {
      await reopen(doc, "edit", { discard: true });
    },
    async backupCustomDocument(doc, { destination }) {
      await doc.command("flush");
      const copy = await docs.export(doc.view.id, peer, { target: "download" });
      try {
        await import_promises5.default.mkdir(import_node_path3.default.dirname(destination.fsPath), { recursive: true });
        await import_promises5.default.copyFile(copy.file, destination.fsPath);
      } finally {
        await import_promises5.default.unlink(copy.file);
      }
      return { id: destination.fsPath, delete: () => import_promises5.default.rm(destination.fsPath, { force: true }) };
    }
  };
  ctx.subscriptions.push(changed, vscode.window.registerCustomEditorProvider(viewType, provider, { webviewOptions: { retainContextWhenHidden: true }, supportsMultipleEditorsPerDocument: false }));
  const projectPort=await require("./cursor-project.cjs").serveProject(vscode,call);
  if(projectPort)ctx.subscriptions.push(projectPort);
  const api = vscode.cursor;
  const definition = http2.mcp.server;
  if (api?.mcp?.registerServer) {
    await api.mcp.registerServer(http2.mcp);
    ctx.subscriptions.push({ dispose: () => api.mcp.unregisterServer("OfficeSDK") });
  } else if (vscode.lm?.registerMcpServerDefinitionProvider && vscode.McpStdioServerDefinition) {
    ctx.subscriptions.push(vscode.lm.registerMcpServerDefinitionProvider("officesdk.local", {
      provideMcpServerDefinitions: () => [new vscode.McpStdioServerDefinition(
        "OfficeSDK", definition.command, definition.args, definition.env, ctx.extension.packageJSON.version)]
    }));
  } else {
    throw Error("Grok Build 未提供本地 MCP 注册接口");
  }
  const agent = import_node_path3.default.join(plugin, "agent");
  api?.plugins?.registerPath?.(agent);
  shutdown = async () => {
    api?.plugins?.unregisterPath?.(agent);
    http2.close();
    await Promise.allSettled([...opened.values()].map((doc) => docs.close(doc.view.id, peer, { autosave: false })));
    await kit.stop();
  };
  return { callTool: call };
}
async function deactivate() {
  await shutdown?.();
}
// Annotate the CommonJS export names for ESM import in node:
0 && (module.exports = {
  activate,
  deactivate
});
