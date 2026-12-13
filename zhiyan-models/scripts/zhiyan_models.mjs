#!/usr/bin/env node
// Hopkit 多模型：把平台的模型清单接入 Codex，让 /model 能选 Claude、Gemini、国产模型。
// 用法：node zhiyan_models.mjs <install|update|sync|check|status|list|prices|uninstall> [--force]

import { appendFileSync, copyFileSync, existsSync, mkdirSync, readFileSync, readdirSync, realpathSync, renameSync, statSync, unlinkSync, writeFileSync } from "node:fs";
import { homedir } from "node:os";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";
import { execFileSync, execSync, spawn } from "node:child_process";
import { createHash, randomBytes } from "node:crypto";
import { gateOrExit } from "./zhiyan_gate.mjs";

// 本站接入地址的摘要（清单和算法见 skills/build.py），只认这些地址才发送密钥
const RELAY_HOST_HASHES = new Set(["8de64b9334afcb25", "1eaba668ecb1eefb", "99ca21d7655aadae", "5fe3484d0494d82a", "49bd01165e73e582", "9e4a519c5aec2311"]);
const isRelayHost = (host) => RELAY_HOST_HASHES.has(createHash("sha256").update("zhiyan-relay:" + host).digest("hex").slice(0, 16));
const CODEX_HOME = process.env.CODEX_HOME || join(homedir(), ".codex");
const CONFIG = join(CODEX_HOME, "config.toml");
// 清单和价格从本人接入的地址取（封了境外网站的学校网络里接的是国内入口）；还没接入时用主站
const SITE = (() => {
  try {
    const info = scan(readFileSync(CONFIG, "utf-8").split(/\r?\n/));
    const provider = topValue(info, "model_provider");
    const base = new URL(tableValue(info, `model_providers.${provider}`, "base_url"));
    if (isRelayHost(base.hostname)) return base.origin;
  } catch {}
  return "https://hopkit.ai";
})();
const CATALOG_URL = process.env.ZHIYAN_CATALOG_URL ?? `${SITE}/guide/codex/zhiyan-models.json`;
const VERSION_URL = process.env.ZHIYAN_VERSION_URL ?? CATALOG_URL.replace(/\.json$/, ".version.json");
const CATALOG = join(CODEX_HOME, "zhiyan-models.json");
// 没设 CODEX_HOME 时写成和使用指南一致的 ~ 路径，Windows 上 Codex 也能展开
const CATALOG_SETTING = process.env.CODEX_HOME ? CATALOG.replaceAll("\\", "/") : "~/.codex/zhiyan-models.json";
const MANAGED = { model_catalog_json: CATALOG_SETTING, web_search: "disabled" };
const MIN_MODELS = 5;
const IS_WIN = process.platform === "win32";
const SCRIPT = fileURLToPath(import.meta.url);
const SYNC_MINUTES = 30;
const SYNC_LOG = join(CODEX_HOME, "zhiyan-models-sync.log");
const TASK_NAME = "ZhiyanModelsSync";
const LAUNCHD_LABEL = "com.zhiyan.models-sync";
const LEGACY_PLIST_SUFFIX = ".zhiyan-models-sync.plist"; // 旧版的任务，按后缀找到后换掉
const PLIST = join(homedir(), "Library", "LaunchAgents", `${LAUNCHD_LABEL}.plist`);
const CRON_MARK = "# zhiyan-models-sync";

function fail(msg) {
  process.stderr.write(`错误：${msg}\n`);
  process.exit(1);
}

// ---- config.toml：只做按行的最小改动，保留用户原有的注释、顺序和换行符 ----

function unquote(v) {
  v = v.replace(/\s+#.*$/, "").trim();
  if (/^".*"$/.test(v)) {
    try { return JSON.parse(v); } catch { return v.slice(1, -1); }
  }
  if (/^'.*'$/.test(v)) return v.slice(1, -1);
  return v;
}

function bracketDelta(s) {
  let d = 0, q = null;
  for (let i = 0; i < s.length; i++) {
    const c = s[i];
    if (q) {
      if (c === "\\" && q === '"') i++;
      else if (c === q) q = null;
    } else if (c === '"' || c === "'") q = c;
    else if (c === "#") break;
    else if (c === "[") d++;
    else if (c === "]") d--;
  }
  return d;
}

// 每行标注：所在表、键名、值，以及它是不是多行字符串/数组的续行
function scan(lines) {
  let table = null, ml = null, depth = 0;
  return lines.map((raw) => {
    const info = { raw, table, key: null, value: null, header: null, cont: false };
    if (ml) {
      info.cont = true;
      if (raw.split(ml).length % 2 === 0) ml = null;
      return info;
    }
    if (depth > 0) {
      info.cont = true;
      depth += bracketDelta(raw);
      return info;
    }
    const t = raw.trim();
    const h = t.match(/^\[\[?\s*([^\[\]]+?)\s*\]\]?\s*(#.*)?$/);
    if (h) {
      table = h[1].replace(/\s*\.\s*/g, ".").replace(/"/g, "");
      info.header = table;
      info.table = table;
      return info;
    }
    const kv = t.match(/^([A-Za-z0-9_-]+|"[^"]*")\s*=\s*(.*)$/);
    if (kv) {
      info.key = kv[1].replace(/"/g, "");
      info.value = kv[2];
      for (const d of ['"""', "'''"]) {
        if (kv[2].split(d).length % 2 === 0) { ml = d; break; }
      }
      if (!ml && kv[2].trimStart().startsWith("[")) depth = Math.max(0, bracketDelta(kv[2]));
    }
    return info;
  });
}

function readConfig() {
  if (!existsSync(CONFIG)) {
    fail(`没找到 Codex 配置文件 ${CONFIG}。请先按 Hopkit 使用指南接入 Codex（https://hopkit.ai/guide/#codex），再运行本命令。`);
  }
  const text = readFileSync(CONFIG, "utf-8");
  const eol = text.includes("\r\n") ? "\r\n" : "\n";
  const lines = text.split(/\r?\n/);
  return { text, eol, lines, info: scan(lines) };
}

function topValue(info, key) {
  const i = info.find((l) => l.table === null && l.key === key);
  return i ? unquote(i.value) : undefined;
}

function tableValue(info, table, key) {
  const i = info.find((l) => l.table === table && l.key === key);
  return i ? unquote(i.value) : undefined;
}

// 放错位置的托管键：在普通表里（如 [model_providers.xxx]）不生效，删掉；profiles.* 和 [tools] 不动
function misplaced(l) {
  return l.table !== null && Object.hasOwn(MANAGED, l.key) && !l.table.startsWith("profiles.") && l.table !== "tools";
}

function editConfig(cfg, mode) {
  const out = [];
  const seen = new Set();
  for (const l of cfg.info) {
    if (!l.cont && Object.hasOwn(MANAGED, l.key) && (l.table === null || misplaced(l))) {
      if (l.table === null && mode === "install" && !seen.has(l.key)) {
        out.push(`${l.key} = ${JSON.stringify(MANAGED[l.key])}`);
        seen.add(l.key);
      }
      continue;
    }
    out.push(l.raw);
  }
  if (mode === "install") {
    const missing = Object.keys(MANAGED).filter((k) => !seen.has(k)).map((k) => `${k} = ${JSON.stringify(MANAGED[k])}`);
    if (missing.length) {
      // 插在最后一个顶层键（含其续行）后面，也就是第一个 [表] 之前
      const info = scan(out);
      let at = 0;
      for (let i = 0; i < info.length; i++) {
        if (info[i].header) break;
        if (info[i].key || info[i].cont) at = i + 1;
      }
      out.splice(at, 0, ...missing);
    }
  }
  return out.join(cfg.eol);
}

function writeConfig(cfg, text) {
  if (text === cfg.text) return null;
  const d = new Date();
  const stamp = [d.getFullYear(), d.getMonth() + 1, d.getDate(), d.getHours(), d.getMinutes(), d.getSeconds()]
    .map((n) => String(n).padStart(2, "0")).join("");
  // 同一秒内连跑两次不能覆盖掉最早那份备份
  let backup = `${CONFIG}.bak-zhiyan-${stamp}`;
  for (let i = 2; existsSync(backup); i++) backup = `${CONFIG}.bak-zhiyan-${stamp}-${i}`;
  copyFileSync(CONFIG, backup);
  writeFileSync(`${CONFIG}.tmp`, text, "utf-8");
  renameSync(`${CONFIG}.tmp`, CONFIG);
  return backup;
}

function checkProvider(cfg, force) {
  const provider = topValue(cfg.info, "model_provider");
  const base = provider ? tableValue(cfg.info, `model_providers.${provider}`, "base_url") : undefined;
  let host = "";
  try { host = new URL(base).hostname; } catch {}
  const ok = isRelayHost(host);
  if (!ok && !force) {
    fail(
      `Codex 还没有接入 Hopkit（当前 model_provider = ${provider ?? "未设置"}，base_url = ${base ?? "未设置"}）。` +
      "模型清单里的模型只有 Hopkit 提供，请先按使用指南接入：https://hopkit.ai/guide/#codex",
    );
  }
  return { provider, base, ok };
}

// ---- 模型清单 ----

function parseCatalog(text) {
  let data;
  try { data = JSON.parse(text); } catch { return null; }
  if (!Array.isArray(data?.models)) return null;
  const slugs = data.models.map((m) => m?.slug).filter((s) => typeof s === "string");
  if (slugs.length !== data.models.length || slugs.length < MIN_MODELS) return null;
  return data;
}

function readCatalog() {
  if (!existsSync(CATALOG)) return null;
  try { return parseCatalog(readFileSync(CATALOG, "utf-8")); } catch { return null; }
}

function visible(data) {
  return data.models.filter((m) => m.visibility !== "hide");
}

// 先写临时文件再改名：下载失败或内容不对时，旧清单原封不动
async function fetchCatalog(expectSha) {
  let res;
  try {
    res = await fetch(CATALOG_URL, {
      headers: { "Accept-Encoding": "gzip", "User-Agent": "zhiyan-models-skill" },
      signal: AbortSignal.timeout(180_000),
    });
  } catch (e) {
    throw new Error(e.name === "TimeoutError" ? "超时（3 分钟）" : e.message);
  }
  if (!res.ok) throw new Error(`HTTP ${res.status}`);
  const buf = Buffer.from(await res.arrayBuffer());
  const data = parseCatalog(buf.toString("utf-8"));
  if (!data) throw new Error("清单不完整或格式不对（可能是网络中断）");
  if (expectSha && createHash("sha256").update(buf).digest("hex") !== expectSha) {
    throw new Error("清单和版本文件对不上（服务器可能正在更新）");
  }
  const tmp = `${CATALOG}.tmp-${process.pid}`;
  writeFileSync(tmp, buf);
  renameSync(tmp, CATALOG);
  return data;
}

async function downloadCatalog() {
  process.stdout.write(`正在下载模型清单 ${CATALOG_URL} …（约 700 KB，一般几秒到半分钟）\n`);
  try {
    return await fetchCatalog();
  } catch (e) {
    fail(`下载模型清单失败：${e.message}。没有改动任何文件，请检查网络，或确认 Codex 已允许联网后重试。`);
  }
}

// ---- 新版检查：服务器上另放一个很小的版本文件（清单的 sha256 + 模型列表），不用每次下载 700 KB 的清单 ----

async function remoteVersion() {
  try {
    const res = await fetch(VERSION_URL, {
      headers: { "User-Agent": "zhiyan-models-skill" },
      signal: AbortSignal.timeout(15_000),
    });
    if (!res.ok) return null;
    const v = await res.json();
    return typeof v?.sha256 === "string" && Array.isArray(v.models) ? v : null;
  } catch {
    return null;
  }
}

function localHash() {
  try { return createHash("sha256").update(readFileSync(CATALOG)).digest("hex"); } catch { return null; }
}

// null 表示没连上服务器；fresh 表示本机清单和服务器上的一模一样
async function checkUpdate(local) {
  const remote = await remoteVersion();
  if (!remote) return null;
  if (remote.sha256 === localHash()) return { fresh: true, remote };
  const old = new Set(visible(local).map((m) => m.slug));
  return {
    fresh: false,
    remote,
    added: remote.models.filter((s) => !old.has(s)),
    removed: [...old].filter((s) => !remote.models.includes(s)),
  };
}

function updateLines(u) {
  if (!u) return ["（没能连上服务器检查有没有新模型，可能是网络不通或 Codex 没允许联网，不影响现有模型的使用）"];
  if (u.fresh) return [`✔ 模型清单是最新的（服务器版本 ${u.remote.updated ?? "未知"}）`];
  const lines = [`⚠ 服务器上有新版模型清单（${u.remote.updated ?? "日期未知"} 更新），本机的还是旧版`];
  if (u.added.length) lines.push(`  新增：${u.added.join("、")}`);
  if (u.removed.length) lines.push(`  已下线（选了会报错）：${u.removed.join("、")}`);
  if (!u.added.length && !u.removed.length) lines.push("  模型没有增减，只是说明等信息有调整");
  if (scheduleInstalled()) lines.push(`  已开启自动同步，${SYNC_MINUTES} 分钟内会自动下载；想马上更新就跟 Codex 说「更新模型清单」。`);
  else lines.push("  跟 Codex 说「更新模型清单」即可，更新完按提示重启。");
  return lines;
}

// ---- 后台服务：只在启动时读配置，比配置旧就要重启 ----

function daemonInfo() {
  let status = null;
  try {
    const out = execSync("codex app-server daemon version", { encoding: "utf-8", timeout: 15_000, stdio: ["ignore", "pipe", "ignore"] });
    status = JSON.parse(out.trim().split(/\r?\n/).pop()).status ?? null;
  } catch {}
  let started = null;
  try {
    const pidFile = join(CODEX_HOME, "app-server-daemon", "daemon.pid");
    const pid = JSON.parse(readFileSync(pidFile, "utf-8"));
    // macOS 记 startSeconds；Windows 只有 processStartTime（FILETIME，1601 年起的 100ns 数）；
    // Linux 两者都不好换算，退回用 pid 文件的修改时间（后台服务启动时写入）
    const ft = String(pid?.processStartTime ?? "");
    started = pid?.processIdentity?.startSeconds
      ?? (/^\d{15,}$/.test(ft) ? Number(BigInt(ft) / 10_000_000n) - 11_644_473_600 : null)
      ?? statSync(pidFile).mtimeMs / 1000;
  } catch {}
  return { status, started };
}

function staleDaemon() {
  const d = daemonInfo();
  if (d.status !== "running" || !d.started) return false;
  const changed = Math.max(...[CONFIG, CATALOG].filter(existsSync).map((p) => statSync(p).mtimeMs / 1000));
  return changed > d.started;
}

// ---- 自动同步：只在没人用 Codex 时重启后台服务 ----

// 正在运行的 Codex 客户端（终端版、桌面版、codex exec 等），不含后台服务和它的辅助进程；null 表示查不到
function codexClients() {
  let out;
  try {
    out = IS_WIN
      ? execFileSync("powershell.exe", ["-NoProfile", "-NonInteractive", "-Command",
          "Get-CimInstance Win32_Process -Filter \"Name='codex.exe' OR Name='node.exe'\" | ForEach-Object { \"$($_.ProcessId)`t$($_.CommandLine)\" }"],
          { encoding: "utf-8", timeout: 30_000, stdio: ["ignore", "pipe", "ignore"], windowsHide: true })
      : execFileSync("ps", ["-A", "-o", "pid=", "-o", "args="], { encoding: "utf-8", timeout: 15_000, stdio: ["ignore", "pipe", "ignore"] });
  } catch {
    return null;
  }
  const base = (t) => (t ?? "").replace(/^"|"$/g, "").split(/[\\/]/).pop().toLowerCase();
  return out.split(/\r?\n/).flatMap((line) => {
    const m = line.trim().match(/^(\d+)\s+(.*)$/);
    if (!m || Number(m[1]) === process.pid || /\bapp-server\b|zhiyan_models\.mjs/.test(m[2])) return [];
    const t = m[2].match(/"[^"]*"|\S+/g) ?? [];
    const exe = base(t[0]);
    const client = exe === "codex" || exe === "codex.exe"
      || ((exe === "node" || exe === "node.exe") && ["codex", "codex.js"].includes(base(t[1])));
    return client ? [Number(m[1])] : [];
  });
}

function wsFrame(text) {
  const payload = Buffer.from(text), mask = randomBytes(4), n = payload.length;
  let head;
  if (n < 126) head = Buffer.from([0x81, 0x80 | n]);
  else if (n < 65536) head = Buffer.from([0x81, 0x80 | 126, n >> 8, n & 255]);
  else { head = Buffer.alloc(10); head[0] = 0x81; head[1] = 0x80 | 127; head.writeBigUInt64BE(BigInt(n), 2); }
  for (let i = 0; i < n; i++) payload[i] ^= mask[i % 4];
  return Buffer.concat([head, mask, payload]);
}

// 后台服务里已加载的会话数。关掉窗口后没跑完的任务还会在后台服务里继续跑，
// 会话空闲 30 分钟后才卸载，所以这里是 0 才能放心重启；null 表示没问到
function loadedThreads() {
  return new Promise((resolve) => {
    let p;
    try {
      p = spawn("codex", ["app-server", "proxy"], { stdio: ["pipe", "pipe", "ignore"], shell: IS_WIN, windowsHide: true });
    } catch {
      return resolve(null);
    }
    let buf = Buffer.alloc(0), upgraded = false, parts = [], done = false;
    const finish = (v) => {
      if (done) return;
      done = true;
      clearTimeout(timer);
      try { p.kill(); } catch {}
      resolve(v);
    };
    const timer = setTimeout(() => finish(null), 20_000);
    const send = (o) => p.stdin.write(wsFrame(JSON.stringify(o)));
    p.on("error", () => finish(null));
    p.on("exit", () => finish(null));
    p.stdin.on("error", () => finish(null));
    p.stdout.on("data", (d) => {
      buf = Buffer.concat([buf, d]);
      if (!upgraded) {
        const end = buf.indexOf("\r\n\r\n");
        if (end < 0) return;
        if (!/^HTTP\/1\.1 101/.test(buf.subarray(0, end).toString())) return finish(null);
        upgraded = true;
        buf = buf.subarray(end + 4);
        send({ id: 1, method: "initialize", params: { clientInfo: { name: "zhiyan-models-sync", version: "1" } } });
      }
      while (buf.length >= 2) {
        const fin = buf[0] & 0x80, op = buf[0] & 0x0f, masked = buf[1] & 0x80;
        let len = buf[1] & 0x7f, off = 2;
        if (len === 126) { if (buf.length < 4) return; len = buf.readUInt16BE(2); off = 4; }
        else if (len === 127) { if (buf.length < 10) return; len = Number(buf.readBigUInt64BE(2)); off = 10; }
        const key = masked ? buf.subarray(off, off + 4) : null;
        if (masked) off += 4;
        if (buf.length < off + len) return;
        const data = Buffer.from(buf.subarray(off, off + len));
        buf = buf.subarray(off + len);
        if (key) for (let i = 0; i < data.length; i++) data[i] ^= key[i % 4];
        if (op === 8) return finish(null);
        if (op !== 0 && op !== 1) continue;
        parts.push(data);
        if (!fin) continue;
        let m;
        try { m = JSON.parse(Buffer.concat(parts).toString("utf-8")); } catch { m = null; }
        parts = [];
        if (m?.id === 1) {
          if (m.error) return finish(null);
          send({ method: "initialized" });
          send({ id: 2, method: "thread/loaded/list", params: {} });
        } else if (m?.id === 2) {
          finish(Array.isArray(m.result?.data) ? m.result.data.length : null);
        }
      }
    });
    p.stdin.write(`GET / HTTP/1.1\r\nHost: localhost\r\nUpgrade: websocket\r\nConnection: Upgrade\r\n` +
      `Sec-WebSocket-Key: ${randomBytes(16).toString("base64")}\r\nSec-WebSocket-Version: 13\r\n\r\n`);
  });
}

function stamp() {
  const d = new Date();
  const p = (n) => String(n).padStart(2, "0");
  return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())} ${p(d.getHours())}:${p(d.getMinutes())}:${p(d.getSeconds())}`;
}

function logSync(msg) {
  try {
    appendFileSync(SYNC_LOG, `${stamp()} ${msg}\n`, "utf-8");
    if (statSync(SYNC_LOG).size > 64 * 1024) {
      writeFileSync(SYNC_LOG, readFileSync(SYNC_LOG, "utf-8").split("\n").slice(-300).join("\n"), "utf-8");
    }
  } catch {}
}

function lastSync() {
  try { return readFileSync(SYNC_LOG, "utf-8").trimEnd().split("\n").pop() || null; } catch { return null; }
}

async function sync() {
  if (!existsSync(CONFIG)) return logSync("没有 config.toml，跳过");
  const cfg = readConfig();
  if (topValue(cfg.info, "model_catalog_json") !== CATALOG_SETTING) {
    const msg = "config.toml 里没有使用本站清单（可能已 uninstall），跳过";
    console.log(msg);
    return logSync(msg);
  }
  const notes = [];
  const remote = await remoteVersion();
  if (!remote) notes.push("没连上服务器，保留现有清单");
  else if (remote.sha256 === localHash()) notes.push("清单是最新的");
  else {
    const before = readCatalog();
    try {
      const data = await fetchCatalog(remote.sha256);
      const old = new Set(before ? visible(before).map((m) => m.slug) : []);
      const now = visible(data).map((m) => m.slug);
      const added = now.filter((s) => !old.has(s));
      const removed = [...old].filter((s) => !now.includes(s));
      notes.push(`已更新清单（${now.length} 个模型）` + (added.length ? `，新增 ${added.join("、")}` : "") +
        (removed.length ? `，下线 ${removed.join("、")}` : ""));
    } catch (e) {
      notes.push(`下载失败（${e.message}），保留现有清单`);
    }
  }
  if (staleDaemon()) {
    const clients = codexClients();
    const threads = clients?.length === 0 ? await loadedThreads() : null;
    if (clients === null) notes.push("后台服务要重启，但查不到进程列表，先不动");
    else if (clients.length) notes.push(`后台服务要重启，但 Codex 正在使用（进程 ${clients.join(",")}），等关掉后再重启`);
    else if (threads === null) notes.push("后台服务要重启，但没问到它有没有在跑的任务，先不动");
    else if (threads > 0) notes.push(`后台服务要重启，但还有 ${threads} 个会话没卸载（任务可能还在跑），稍后再试`);
    else {
      try {
        execSync("codex app-server daemon restart", { timeout: 120_000, stdio: "ignore", windowsHide: true });
        notes.push(staleDaemon() ? "重启了后台服务，但它好像还在用旧配置" : "已重启后台服务，新清单生效");
      } catch (e) {
        notes.push(`重启后台服务失败（${e.message.split("\n")[0]}）`);
      }
    }
  }
  const msg = notes.join("；");
  console.log(msg);
  logSync(msg);
}

// ---- 定时任务：macOS 用 launchd，Windows 用任务计划程序，Linux 用 crontab ----

function run(cmd, args, input) {
  return execFileSync(cmd, args, { encoding: "utf-8", timeout: 60_000, input, stdio: [input === undefined ? "ignore" : "pipe", "pipe", "pipe"], windowsHide: true });
}

function readCrontab() {
  try { return run("crontab", ["-l"]); } catch { return ""; }
}

function legacyPlists() {
  try { return readdirSync(dirname(PLIST)).filter((n) => n.endsWith(LEGACY_PLIST_SUFFIX)); } catch { return []; }
}

function removeLegacySchedules() {
  for (const name of legacyPlists()) {
    try { run("launchctl", ["bootout", `gui/${process.getuid()}/${name.slice(0, -".plist".length)}`]); } catch {}
    unlinkSync(join(dirname(PLIST), name));
  }
}

function scheduleInstalled() {
  try {
    if (process.platform === "darwin") {
      // 旧任务还在时也算开着：它跑的是同一个脚本，下次 install 或 update 时换成新名字
      if (legacyPlists().length) return true;
      return existsSync(PLIST) && (run("launchctl", ["print", `gui/${process.getuid()}/${LAUNCHD_LABEL}`]), true);
    }
    if (IS_WIN) return (run("schtasks", ["/Query", "/TN", TASK_NAME]), true);
    return readCrontab().includes(CRON_MARK);
  } catch {
    return false;
  }
}

function xml(s) {
  return s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

// process.execPath 是解析过链接的真实路径（如 Homebrew 的 Cellar/node/<版本>/），升级 node 后会失效；
// PATH 里的 node 指向同一个程序时优先用它
function stableNode() {
  if (!IS_WIN) {
    try {
      const p = execSync("command -v node", { encoding: "utf-8", shell: "/bin/sh", stdio: ["ignore", "pipe", "ignore"] }).trim();
      if (p.startsWith("/") && realpathSync(p) === realpathSync(process.execPath)) return p;
    } catch {}
  }
  return process.execPath;
}

// 抛异常表示没装上，调用方提示即可，不影响清单和配置
function installSchedule() {
  const node = stableNode();
  if (process.platform === "darwin") {
    let codexDir = null;
    try { codexDir = dirname(execSync("command -v codex", { encoding: "utf-8", shell: "/bin/sh" }).trim()); } catch {}
    // launchd 不读 shell 配置，要把 node 和 codex 所在目录写进 PATH（npm 装的 codex 靠 env node 启动）
    const env = {
      PATH: [...new Set([dirname(node), codexDir, "/opt/homebrew/bin", "/usr/local/bin", "/usr/bin", "/bin", "/usr/sbin", "/sbin"].filter(Boolean))].join(":"),
    };
    for (const k of ["CODEX_HOME", "ZHIYAN_CATALOG_URL", "ZHIYAN_VERSION_URL"]) if (process.env[k]) env[k] = process.env[k];
    const plist = `<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
  <key>Label</key><string>${LAUNCHD_LABEL}</string>
  <key>ProgramArguments</key><array>${[node, SCRIPT, "sync"].map((a) => `<string>${xml(a)}</string>`).join("")}</array>
  <key>EnvironmentVariables</key><dict>${Object.entries(env).map(([k, v]) => `<key>${k}</key><string>${xml(v)}</string>`).join("")}</dict>
  <key>StartInterval</key><integer>${SYNC_MINUTES * 60}</integer>
  <key>RunAtLoad</key><true/>
  <key>ProcessType</key><string>Background</string>
  <key>AbandonProcessGroup</key><true/>
  <key>StandardOutPath</key><string>/dev/null</string>
  <key>StandardErrorPath</key><string>${xml(SYNC_LOG)}.err</string>
</dict>
</plist>
`;
    mkdirSync(dirname(PLIST), { recursive: true });
    writeFileSync(PLIST, plist, "utf-8");
    const domain = `gui/${process.getuid()}`;
    try { run("launchctl", ["bootout", `${domain}/${LAUNCHD_LABEL}`]); } catch {}
    run("launchctl", ["bootstrap", domain, PLIST]);
    removeLegacySchedules(); // 新任务起来后再删，失败时旧任务还能继续同步
  } else if (IS_WIN) {
    // conhost --headless：每次运行不弹黑窗口；允许用电池运行，错过的时间点开机后补跑
    const q = (s) => s.replace(/'/g, "''");
    const ps = [
      `$a = New-ScheduledTaskAction -Execute 'conhost.exe' -Argument '--headless "${q(node)}" "${q(SCRIPT)}" sync'`,
      `$t = New-ScheduledTaskTrigger -Once -At (Get-Date) -RepetitionInterval (New-TimeSpan -Minutes ${SYNC_MINUTES})`,
      "$s = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -StartWhenAvailable -MultipleInstances IgnoreNew -ExecutionTimeLimit (New-TimeSpan -Minutes 10)",
      `Register-ScheduledTask -TaskName '${TASK_NAME}' -Action $a -Trigger $t -Settings $s -Force | Out-Null`,
    ].join("; ");
    run("powershell.exe", ["-NoProfile", "-NonInteractive", "-EncodedCommand", Buffer.from(ps, "utf16le").toString("base64")]);
  } else {
    const sh = (s) => `'${s.replace(/'/g, "'\\''")}'`;
    const env = ["CODEX_HOME", "ZHIYAN_CATALOG_URL", "ZHIYAN_VERSION_URL"].filter((k) => process.env[k]).map((k) => `${k}=${sh(process.env[k])} `).join("");
    const line = `*/${SYNC_MINUTES} * * * * ${env}PATH=${sh(`${dirname(node)}:${process.env.PATH ?? "/usr/bin:/bin"}`)} ${sh(node)} ${sh(SCRIPT)} sync >/dev/null 2>&1 ${CRON_MARK}`;
    const rest = readCrontab().split("\n").filter((l) => l && !l.includes(CRON_MARK));
    run("crontab", ["-"], [...rest, line].join("\n") + "\n");
  }
}

function removeSchedule() {
  if (process.platform === "darwin") {
    try { run("launchctl", ["bootout", `gui/${process.getuid()}/${LAUNCHD_LABEL}`]); } catch {}
    if (existsSync(PLIST)) unlinkSync(PLIST);
    removeLegacySchedules();
  } else if (IS_WIN) {
    try { run("schtasks", ["/Delete", "/TN", TASK_NAME, "/F"]); } catch {}
  } else {
    const cron = readCrontab();
    const kept = cron.split("\n").filter((l) => l && !l.includes(CRON_MARK));
    if (cron.includes(CRON_MARK)) run("crontab", ["-"], kept.length ? kept.join("\n") + "\n" : "");
  }
}

// ---- 命令 ----

function warnings(cfg, data) {
  const w = [];
  const model = topValue(cfg.info, "model");
  if (model && data && !data.models.some((m) => m.slug === model)) {
    w.push(`默认模型 model = "${model}" 不在清单里，启动可能报错。建议改成 gpt-6.1-sol 或清单里的其他模型。`);
  }
  if (tableValue(cfg.info, "tools", "web_search") !== undefined) {
    w.push("[tools] 段里还有旧写法的 web_search 设置，如果用 Claude 时报 400 含 web_search，请删掉那一行。");
  }
  return w;
}

// Codex 的后台服务只在启动时读配置，光重开 codex 不会生效，必须重启它；
// 不在脚本里自动重启：脚本本身就跑在这个后台服务里，中途重启会打断当前会话
function nextSteps() {
  return [
    "下一步（必须做，否则看不到新模型）：",
    "  1. 在所有正在运行的 Codex 里输入 /quit 退出（桌面版、VS Code 里的 Codex 插件也要关）；",
    "  2. 在终端执行 codex app-server daemon restart 重启 Codex 后台服务（提示命令不存在说明你的版本没有后台服务，跳过这一步）；",
    "     Windows 要在普通权限的终端里执行，不要用「以管理员身份运行」的 PowerShell，否则会报 non-elevated terminal 错误、重启不成功；",
    "  3. 运行 codex，输入 /model，按 ↓ 往下翻，能看到 Claude、Gemini、DeepSeek 等就成功了。",
    "     还是只有 GPT 的话，用 codex --no-daemon 启动再看 /model：这时能看到，就说明是后台服务没重启成功。",
  ].join("\n");
}

async function install(force, isUpdate) {
  const cfg = readConfig();
  checkProvider(cfg, force);
  const before = readCatalog();
  // update 时先看版本文件，清单没变就不用重新下载
  const same = isUpdate && before ? (await checkUpdate(before))?.fresh : false;
  const data = same ? before : await downloadCatalog();
  const backup = writeConfig(cfg, editConfig(cfg, "install"));
  const after = readConfig();

  const models = visible(data);
  if (same) console.log(`✔ 模型清单已经是最新的，不用重新下载（${models.length} 个可选模型）`);
  else console.log(`✔ 模型清单已保存：${CATALOG}（${models.length} 个可选模型）`);
  if (before && !same) {
    const old = new Set(visible(before).map((m) => m.slug));
    const now = new Set(models.map((m) => m.slug));
    const added = [...now].filter((s) => !old.has(s));
    const removed = [...old].filter((s) => !now.has(s));
    if (added.length) console.log(`  新增：${added.join("、")}`);
    if (removed.length) console.log(`  下线：${removed.join("、")}`);
    if (!added.length && !removed.length && isUpdate) console.log("  模型列表和上次相同，没有变化。");
  }
  console.log(backup ? `✔ 已修改 ${CONFIG}（原文件备份为 ${backup}）` : `✔ ${CONFIG} 里的设置已经正确，无需改动`);
  try {
    installSchedule();
    console.log(`✔ 已开启自动同步：每 ${SYNC_MINUTES} 分钟检查一次，本站增减模型时自动下载新清单，并在你不用 Codex 时自动重启后台服务，以后不用再手动更新`);
  } catch (e) {
    console.log(`⚠ 自动同步没开启成功（${String(e.message).split("\n")[0]}）。不影响使用，只是以后本站增减模型时要手动说「更新模型清单」；也可以稍后再运行一次 install。`);
  }
  for (const w of warnings(after, data)) console.log(`⚠ ${w}`);
  console.log("");
  if (same && !backup && !staleDaemon()) console.log("什么都没变，不需要重启 Codex。");
  else console.log(nextSteps());
}

async function check() {
  const data = readCatalog();
  if (!data) fail("本地还没有模型清单（或文件损坏），先运行 install。");
  const u = await checkUpdate(data);
  for (const l of updateLines(u)) console.log(l);
  if (!u) process.exit(2);
}

async function status() {
  const cfg = readConfig();
  const { provider, base, ok } = checkProvider(cfg, true);
  const data = readCatalog();
  const problems = [];
  console.log(`配置文件：${CONFIG}`);
  console.log(`${ok ? "✔" : "✘"} 接入：model_provider = ${provider ?? "未设置"}，base_url = ${base ?? "未设置"}`);
  if (!ok) problems.push("Codex 还没有接入 Hopkit，先按使用指南接入。");

  for (const [key, want] of Object.entries(MANAGED)) {
    const top = topValue(cfg.info, key);
    const wrong = cfg.info.find((l) => !l.cont && l.key === key && misplaced(l));
    if (top === want) console.log(`✔ ${key} = "${top}"（位置正确）`);
    else if (top !== undefined) {
      console.log(`✘ ${key} = "${top}"，应为 "${want}"`);
      problems.push(`${key} 的值不对。`);
    } else if (wrong) {
      console.log(`✘ ${key} 写在了 [${wrong.table}] 段下面，不会生效`);
      problems.push(`${key} 位置不对，要放在第一个 [...] 段落之前。`);
    } else {
      console.log(`✘ 缺少 ${key}`);
      problems.push(`缺少 ${key}。`);
    }
  }

  if (data) {
    console.log(`✔ 模型清单：${CATALOG}（${Math.round(statSync(CATALOG).size / 1024)} KB，${visible(data).length} 个可选模型）`);
    for (const l of updateLines(await checkUpdate(data))) console.log(l);
  } else {
    console.log(`✘ 模型清单：${existsSync(CATALOG) ? "文件损坏或不完整" : "文件不存在"}（${CATALOG}）`);
    problems.push("模型清单缺失或损坏，需要重新下载。");
  }
  for (const w of warnings(cfg, data)) console.log(`⚠ ${w}`);

  const d = daemonInfo();
  if (d.status) console.log(`后台服务：${d.status}`);
  const auto = scheduleInstalled();
  if (auto) {
    const last = lastSync();
    console.log(`✔ 自动同步：已开启，每 ${SYNC_MINUTES} 分钟检查一次${last ? `（最近一次 ${last}）` : "（还没运行过）"}`);
  } else {
    console.log("✘ 自动同步：没有开启");
    problems.push("自动同步没有开启，本站增减模型时不会自动更新，运行 install 可以开启。");
  }
  if (staleDaemon()) {
    console.log("⚠ 后台服务是在修改配置之前启动的，还在用旧配置");
    problems.push("后台服务需要重启：退出所有 Codex 后在终端执行 codex app-server daemon restart。" +
      (auto ? "不想手动操作的话，关掉 Codex 一小时左右，自动同步会替你重启。" : ""));
  }

  console.log("");
  if (problems.length) {
    console.log("需要处理：");
    for (const p of problems) console.log(`  - ${p}`);
    if (problems.some((p) => !p.startsWith("后台服务"))) console.log("运行 install 命令可以自动修复配置和清单。");
  } else {
    console.log("配置都正确。如果 /model 里还是只有 GPT，说明 Codex 和它的后台服务没有重启：");
    console.log(nextSteps().split("\n").slice(1).join("\n"));
  }
}

// 版本文件里的 health：服务器每半小时算一次，note 是「产地 · 价格档 · 速度 · 近 24 小时成功率」
// （不算余额不足、内容审核这类用户自己的原因；调用少的速度看服务器自己的探测）
function healthText(h) {
  if (!h || typeof h.note !== "string") return null;
  const status = typeof h.status === "string" ? h.status : h.note;
  if (!status.startsWith("成功率") && !status.includes("近 24 小时成功率")) return h.note;
  return `${h.note}（${h.req} 次调用${h.fail ? `，失败 ${h.fail} 次` : ""}）`;
}

async function list() {
  const data = readCatalog();
  if (!data) fail("本地还没有模型清单，先运行 install。");
  const u = await checkUpdate(data);
  const health = u?.remote?.health && typeof u.remote.health === "object" ? u.remote.health : null;
  for (const m of visible(data)) {
    const desc = (health && healthText(health[m.slug])) || m.description;
    console.log(`${m.slug.padEnd(20)} ${m.display_name ?? ""}${desc ? `  — ${desc}` : ""}`);
  }
  console.log("");
  if (health) {
    console.log(`说明依次是：国外 / 国产；价格（按本站输出单价，每百万 tokens 10 元以内便宜、40 元以内中等，再贵是较贵）；` +
      `速度；成功率（服务器 ${u.remote.health_at ?? ""} 算的近 24 小时数据，不含余额不足、内容审核这类用户自己的原因）。`);
    console.log("「最近用的人少」是调用不够 50 次、算不准成功率，不代表不好用；这时速度按服务器自己的测试。/model 里的说明每天更新一次。");
  }
  for (const l of updateLines(u)) console.log(l);
}

function uninstall() {
  const cfg = readConfig();
  const backup = writeConfig(cfg, editConfig(cfg, "uninstall"));
  console.log(backup
    ? `✔ 已从 ${CONFIG} 删除 model_catalog_json 和 web_search 两行（原文件备份为 ${backup}）`
    : "配置里本来就没有这两行，无需改动。");
  try {
    removeSchedule();
    console.log("✔ 已关闭自动同步");
  } catch (e) {
    console.log(`⚠ 关闭自动同步失败（${String(e.message).split("\n")[0]}），它发现配置里没有本站清单时什么都不会做，不影响使用。`);
  }
  console.log("退出所有 Codex，在终端执行 codex app-server daemon restart，再运行 codex，/model 就恢复为只有官方 GPT 模型。下载的清单文件留着不影响使用。");
}

// ---- 图片、视频、语音的价格 ----

const MEDIA_KINDS = ["图像", "视频", "音频", "音乐"];
const SPEECH_PER_MINUTE = 250; // 中文一分钟约 250 字
// Seedance 按 token 计费：宽 × 高 × 帧率 / 1024，换算成每秒好比较
const SEEDANCE_TOKENS = { "480_720p": [["480p", 10044], ["720p", 21600]], "1080p": [["1080p", 48600]], "4k": [["4K", 194400]] };

const yuan = (n) => `¥${Number(n.toFixed(n < 0.01 ? 5 : n < 1 ? 3 : 2))}`;

// 取出 tier("名字", 公式) 里的名字和公式（公式里可能还有括号）
function billingTiers(expr) {
  const tiers = [];
  const re = /tier\("([^"]+)",\s*/g;
  for (let m; (m = re.exec(expr));) {
    let depth = 1;
    let i = re.lastIndex;
    for (; i < expr.length && depth > 0; i++) {
      if (expr[i] === "(") depth++;
      if (expr[i] === ")") depth--;
    }
    tiers.push({ name: m[1], formula: expr.slice(re.lastIndex, i - 1) });
  }
  return tiers;
}

function coef(formula, name) {
  const m = formula.match(new RegExp(`${name} \\* ([\\d.]+)`));
  return m ? Number(m[1]) : null;
}

function mediaPrice(m) {
  const name = m.model_name;
  if (m.quota_type === 1 || !m.billing_expr) {
    if (!m.model_price) return "免费";
    const unit = m.tags === "图像" ? "张" : name === "voice-clone" ? "个" : "次";
    return `每${unit} ${yuan(m.model_price)}`;
  }
  const tiers = billingTiers(m.billing_expr);
  const parts = [];
  for (const { name: tier, formula } of tiers) {
    const perChar = coef(formula, "p");
    const seconds = coef(formula, 'u\\("seconds"\\)');
    const clips = coef(formula, 'u\\("clips"\\)');
    const tokens = coef(formula, 'u\\("tokens"\\)');
    if (perChar !== null) {
      const c = perChar / 1e6;
      parts.push(`每字 ${yuan(c)}，一分钟约 ${yuan(c * SPEECH_PER_MINUTE)}`);
    } else if (seconds !== null) {
      const fee = formula.match(/\+ ([\d.]+)\s*$/);
      parts.push(`${tier}：每秒 ${yuan(seconds)}${fee ? ` + 每个任务 ${yuan(Number(fee[1]))}` : ""}`);
    } else if (clips !== null) {
      parts.push(`每首 ${yuan(clips)}（一次出 2 首）`);
    } else if (tokens !== null) {
      if (!tier.endsWith("_no_video_input")) continue; // 带参考视频的另算，这里只比生成
      const key = tier.replace("_no_video_input", "");
      for (const [label, count] of SEEDANCE_TOKENS[key] ?? []) parts.push(`${label} 每秒约 ${yuan((tokens * count) / 1e6)}`);
    }
  }
  return parts.join("；") || "按用量计费，见价格页";
}

async function prices() {
  const origin = SITE;
  let rows;
  try {
    const res = await fetch(`${origin}/api/pricing`, { signal: AbortSignal.timeout(30_000) });
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    rows = (await res.json()).data;
    if (!Array.isArray(rows)) throw new Error("返回内容不对");
  } catch (e) {
    fail(`读不到价格（${e.message}）。检查网络、确认 Codex 允许联网后重试，或直接看 https://hopkit.ai/pricing`);
  }
  const kindOf = (m) => (m.model_name.startsWith("voice-clone") ? "音频" : m.tags);
  for (const kind of MEDIA_KINDS) {
    const list = rows.filter((m) => kindOf(m) === kind).sort((a, b) => a.model_name.localeCompare(b.model_name));
    if (!list.length) continue;
    console.log(`\n${kind}`);
    for (const m of list) console.log(`  ${m.model_name.padEnd(34)} ${mediaPrice(m)}`);
  }
  console.log(`\n这些是 ${origin} 现在的标准价，实际以控制台「使用日志」的扣费为准。它们不是对话模型，不能在 /model 里选，由对应的技能调用。`);
}

const [cmd, ...rest] = process.argv.slice(2);
const force = rest.includes("--force");
// sync 由定时任务调用、status 用来排查、uninstall 用来恢复、prices 只读公开价格，都不检查
if (["install", "update", "check", "list"].includes(cmd)) await gateOrExit();
switch (cmd) {
  case "install": await install(force, false); break;
  case "update": await install(force, true); break;
  case "sync": await sync(); break;
  case "check": await check(); break;
  case "status": await status(); break;
  case "list": await list(); break;
  case "prices": await prices(); break;
  case "uninstall": uninstall(); break;
  default:
    console.log("用法：node zhiyan_models.mjs <install|update|sync|check|status|list|prices|uninstall>");
    console.log("  install    下载模型清单、修改 config.toml、开启自动同步（重复运行是安全的）");
    console.log("  update     下载最新的模型清单，列出新增和下线的模型（已是最新就不下载）");
    console.log("  sync       自动同步做的事：有新清单就下载，没人用 Codex 时重启后台服务（定时任务调用）");
    console.log("  check      只检查服务器上有没有新模型，不改任何文件");
    console.log("  status     检查配置，排查 /model 里只有 GPT 的原因");
    console.log("  list       列出清单里的模型");
    console.log("  prices     查图片、视频、语音、音乐模型的价格");
    console.log("  uninstall  恢复成只有 GPT（删掉两行配置，关闭自动同步）");
    process.exit(cmd ? 1 : 0);
}
