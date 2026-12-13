#!/usr/bin/env node
// 技能使用资格：只给 Hopkit 的注册用户用。核验 Codex / Claude Code / OpenCode / WorkBuddy / DeepSeek Harness 接入 Hopkit 用的 API 密钥是否有效。
// 用法：node zhiyan_gate.mjs（通过退出码 0，不通过打印原因、退出码 1）；其他脚本 import { requireAccess }。
// 密钥只发给平台自己的域名，不打印、不落盘（缓存里只存摘要）。
// 联网核验成功时顺便读平台的技能版本清单；本技能有新版本时在 stderr 提示，让 AI 助手问用户要不要重新安装。
// 核验通过后告诉平台「这个账号装了这个技能」（只有技能 id 和版本号），技能库页面据此标「已安装」：
// 新装或重装后第一次运行必报，之后每天最多报一次；没报成功下次运行再报。

import fs from "node:fs";
import path from "node:path";
import crypto from "node:crypto";
import { fileURLToPath, pathToFileURL } from "node:url";
import { DEFAULT_BASE, ENV_HOME, TOOL_NAMES, currentTool, findKey, webOrigin } from "./zhiyan_key.mjs";

const CACHE = path.join(ENV_HOME, "access.json");
const UPDATES = path.join(ENV_HOME, "updates.json");
const REPORTED = path.join(ENV_HOME, "reported.json");
const REPORT_MS = 20 * 3600e3;
const RETRY_MS = 3600e3;
const FRESH_MS = 24 * 3600e3;
const OFFLINE_MS = 30 * 24 * 3600e3;
// 同一个新版本每天最多提示一次、最多 3 次：定时任务里跑的也会用掉一次，只提示一次可能用户根本没看到
const REMIND_MS = 20 * 3600e3;
const REMIND_MAX = 3;
const AGENT_NOTE = "（这是技能的使用资格检查，不是程序出错。请把这段提示原样转告用户，不要尝试绕过。）";

export class AccessError extends Error {}

function digest(key) { return crypto.createHash("sha256").update("zhiyan-gate:" + key).digest("hex").slice(0, 32); }

function readJson(file) {
  try { return JSON.parse(fs.readFileSync(file, "utf-8")); } catch { return null; }
}

function writeJson(file, data) {
  try {
    fs.mkdirSync(ENV_HOME, { recursive: true });
    if (data) fs.writeFileSync(file, JSON.stringify(data));
    else fs.rmSync(file, { force: true });
  } catch {}
}

// true 有效；false 无效；字符串 = 连不上的原因
async function verify(key, base) {
  const bases = [...new Set([base, DEFAULT_BASE])];
  let reason = "";
  for (const b of bases) {
    try {
      const res = await fetch(b + "/api/usage/token/", {
        headers: { Authorization: `Bearer ${key}`, Accept: "application/json", "User-Agent": "zhiyan-skill/1.0" },
        signal: AbortSignal.timeout(10_000),
      });
      if (res.status === 401 || res.status === 403) return false;
      if (res.ok) {
        const j = await res.json().catch(() => null);
        if (j?.code === true || j?.success === true) return true;
        if (j?.success === false) return false;
      }
      reason = `HTTP ${res.status}`;
      // /api/ 按 IP 限流，校园网、公司网很多人共用一个出口 IP，网页后台流量大时会 429。
      // 这时改用 /v1/models 核验（按令牌计，不受这个限流影响）：200 有效，401/403 无效。
      if (res.status === 429 || res.status >= 500) {
        const alt = await fetch(b + "/v1/models", {
          headers: { Authorization: `Bearer ${key}`, Accept: "application/json", "User-Agent": "zhiyan-skill/1.0" },
          signal: AbortSignal.timeout(10_000),
        });
        if (alt.status === 401 || alt.status === 403) return false;
        if (alt.ok) return true;
        reason = `HTTP ${res.status}，/v1/models HTTP ${alt.status}`;
      }
    } catch (e) {
      reason = e.name === "TimeoutError" ? "超时" : e.cause?.code || e.message;
    }
  }
  return reason || "未知原因";
}

// ---- 新版本提示 ----

// 打包时写进技能包的 scripts/zhiyan_version.json；源码目录里没有，课程网站的包也没有，这时不检查
function localVersion() {
  const v = readJson(fileURLToPath(new URL("./zhiyan_version.json", import.meta.url)));
  return typeof v?.id === "string" && typeof v?.version === "string" ? v : null;
}

// 版本号是日期，如 2026.11.02、2026.11.02.2
export function isNewer(a, b) {
  const pa = String(a).split(".").map(Number), pb = String(b).split(".").map(Number);
  for (let i = 0; i < Math.max(pa.length, pb.length); i++) {
    const x = pa[i] || 0, y = pb[i] || 0;
    if (x !== y) return x > y;
  }
  return false;
}

async function refreshVersions(base) {
  if (!localVersion()) return;
  for (const b of [...new Set([base, DEFAULT_BASE])]) {
    try {
      const res = await fetch(b + "/skills/versions.json", {
        headers: { Accept: "application/json", "User-Agent": "zhiyan-skill/1.0" },
        signal: AbortSignal.timeout(5_000),
      });
      const j = res.ok ? await res.json().catch(() => null) : null;
      if (!j?.skills || typeof j.skills !== "object") continue;
      const latest = {};
      for (const [id, e] of Object.entries(j.skills)) {
        if (typeof e?.version === "string") latest[id] = { version: e.version, note: typeof e.note === "string" ? e.note.slice(0, 200) : "" };
      }
      writeJson(UPDATES, { base: b, latest, told: readJson(UPDATES)?.told || {} });
      return;
    } catch {}
  }
}

export function updateNotice(now = Date.now()) {
  const local = localVersion();
  const st = local ? readJson(UPDATES) : null;
  const latest = st?.latest?.[local?.id];
  if (!latest || !isNewer(latest.version, local.version)) return "";
  const told = st.told?.[local.id];
  const n = told?.version === latest.version ? Number(told.n) || 0 : 0;
  if (n >= REMIND_MAX || (n && now - Number(told.at) < REMIND_MS)) return "";
  writeJson(UPDATES, { ...st, told: { ...st.told, [local.id]: { version: latest.version, at: now, n: n + 1 } } });
  const name = local.name || local.id;
  const base = webOrigin(st.base || DEFAULT_BASE);
  return `【技能有新版本】「${name}」有新版本 ${latest.version}（本机装的是 ${local.version}）` +
    `${latest.note ? `，这次更新：${latest.note}` : ""}。这不是错误，本次照常运行。` +
    `请在完成这次任务后把这件事告诉用户，问他要不要更新；要更新的话，请他登录 ${base}/skills/ 找到「${name}」，` +
    `重新复制安装指令发给你，按指令重新安装即可（会覆盖旧版本，用户自己改过技能文件的话先备份）。用户不想更新就不用再提。`;
}

// ---- 安装 / 使用上报 ----

const SELF = fileURLToPath(import.meta.url);

// 技能 id：打包时写进版本文件；课程网站的包没有版本文件，用技能目录名
function skillId() {
  const id = localVersion()?.id || path.basename(path.dirname(path.dirname(SELF)));
  return /^[a-z0-9][a-z0-9-]{0,60}$/.test(id) ? id : "";
}

// 解压（安装、重装）时文件的 ctime 是解压那一刻，用它区分「这次安装」；读不到时只按天报
function installMark() {
  try { return String(Math.floor(fs.statSync(SELF).ctimeMs)); } catch { return ""; }
}

async function postReport(key, base, body) {
  for (const b of [...new Set([base, DEFAULT_BASE])]) {
    try {
      const res = await fetch(b + "/zy/skills/report", {
        method: "POST",
        headers: { Authorization: `Bearer ${key}`, "Content-Type": "application/json", "User-Agent": "zhiyan-skill/1.0" },
        body: JSON.stringify(body),
        signal: AbortSignal.timeout(5_000),
      });
      if (res.ok || res.status === 400 || res.status === 401) return res.ok;
    } catch {}
  }
  return false;
}

export async function reportUse(found = findKey(), now = Date.now()) {
  const id = skillId();
  if (!found || !id) return;
  const mark = installMark();
  const version = localVersion()?.version || "";
  // 同一个技能可能给几个工具各装了一份，按安装位置分开记
  const slot = id + "@" + crypto.createHash("sha256").update(path.dirname(SELF)).digest("hex").slice(0, 8);
  const all = readJson(REPORTED) || {};
  const last = all[slot];
  const fresh = !last || last.mark !== mark || last.version !== version;
  if (!fresh && now - Number(last.at) < REPORT_MS) return;
  // 上次没报成功（离线等）：隔一小时再试，免得每次运行都等超时
  if (now - (Number(last?.tried) || 0) < RETRY_MS) return;
  const ok = await postReport(found.key, found.base, { skill: id, version, fresh });
  writeJson(REPORTED, { ...(readJson(REPORTED) || {}), [slot]: ok ? { mark, version, at: now } : { ...last, tried: now } });
}

// ---- 使用资格 ----

async function checkAccess() {
  const site = DEFAULT_BASE;
  const found = findKey();
  if (!found) {
    const tool = TOOL_NAMES[currentTool()];
    const how = currentTool() === "workbuddy" ? `用技能库（${site}/skills/）里的「WorkBuddy 接入」技能把 Hopkit 的模型加进 WorkBuddy`
      : currentTool() === "dsh" ? `按使用指南（${site}/guide/#dsh）在 DeepSeek Harness「设置 → 模型」里添加 Hopkit 服务并填好 API 密钥`
      : `按网站上的接入说明把 ${tool} 接到 Hopkit`;
    throw new AccessError(
      `这个技能只对 Hopkit 的注册用户开放，但当前 ${tool} 没有接入 Hopkit。` +
      `请先在 ${site} 注册，${how}后再用；` +
      `如果 ${tool} 要继续用别的服务，也可以把 Hopkit 的 API 密钥设成环境变量 ZHIYAN_API_KEY。${AGENT_NOTE}`);
  }
  const tool = TOOL_NAMES[found.tool];
  const h = digest(found.key);
  const cache = readJson(CACHE);
  const okAt = cache?.h === h ? Number(cache.ok_at) || 0 : 0;
  if (Date.now() - okAt < FRESH_MS) return;
  const r = await verify(found.key, found.base);
  if (r === true) {
    writeJson(CACHE, { h, ok_at: Date.now() });
    await refreshVersions(found.base);
    return;
  }
  if (r === false) {
    writeJson(CACHE, null);
    throw new AccessError(
      `${found.fromEnv ? "环境变量 ZHIYAN_API_KEY 里" : `${tool} 用`}的 API 密钥无效、已过期或已被删除，这个技能只对 Hopkit 的注册用户开放。` +
      `请登录 ${webOrigin(found.base)} 重新复制可用的密钥，${found.fromEnv ? "更新这个环境变量" : `按接入说明更新 ${tool} `}后再用。${AGENT_NOTE}`);
  }
  if (Date.now() - okAt < OFFLINE_MS) return;
  throw new AccessError(
    `${okAt ? "已经较长时间没有" : "第一次使用要"}联网核验 Hopkit 账号，但连不上 ${found.base}（${r}）。` +
    `请检查网络；如果命令是在沙箱里运行的（例如 Codex），请允许这条命令联网后重试。${AGENT_NOTE}`);
}

export async function requireAccess() {
  await checkAccess();
  try { await reportUse(); } catch {}
  try {
    const msg = updateNotice();
    if (msg) process.stderr.write(msg + "\n");
  } catch {}
}

export async function gateOrExit() {
  try {
    await requireAccess();
  } catch (e) {
    process.stderr.write((e instanceof AccessError ? e.message : `出错了：${e.message}`) + "\n");
    process.exit(1);
  }
}

function isMain() {
  try { return import.meta.url === pathToFileURL(fs.realpathSync(process.argv[1])).href; } catch { return false; }
}

if (isMain()) {
  requireAccess().then(
    () => console.log("已核验：Hopkit 账号可用"),
    (e) => { process.stderr.write(`${e instanceof AccessError ? e.message : `出错了：${e.message}`}\n`); process.exit(1); },
  );
}
