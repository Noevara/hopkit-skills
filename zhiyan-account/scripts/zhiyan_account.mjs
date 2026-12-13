#!/usr/bin/env node
// Hopkit 账户：在 Codex / Claude Code / OpenCode 里查余额、看花费、扫码充值。
// 装好就能用：用 Codex / Claude Code / OpenCode 接入本站的 API 密钥（无限配额）自动换一个账户访问令牌，查余额、按天/按模型统计、充值记录、生成付款码。
// 密钥设了额度上限时换不了，只能查这个密钥的用量；也可以手动绑定一个自己创建的访问令牌（bind）。
// 用法：node zhiyan_account.mjs <balance|usage|analyze|recent|topup|topup-status|topups|open|bind|unbind|status> [参数]

import { chmodSync, existsSync, readFileSync, renameSync, unlinkSync, writeFileSync } from "node:fs";
import { homedir, platform } from "node:os";
import { createHash } from "node:crypto";
import { join, resolve as resolvePath } from "node:path";
import { fileURLToPath } from "node:url";
import { spawn, spawnSync } from "node:child_process";
import qrcode from "./qrcode.mjs";
import { requireAccess } from "./zhiyan_gate.mjs";
import { CLAUDE_HOME, CODEX_HOME, DEFAULT_BASE, DSH_HOME, OPENCODE_HOME, TOOL_NAMES, WORKBUDDY_HOME, codexConfig, currentTool, dshProviders, findKey, opencodeConfig, relayOrigin, webOrigin, workbuddyModels } from "./zhiyan_key.mjs";

const SELF = fileURLToPath(import.meta.url);
const FOUND = findKey();
const TOOL = TOOL_NAMES[FOUND?.tool || currentTool()];
const CODEX_ACCOUNT = join(CODEX_HOME, "zhiyan-account.json");
const OWN_HOME = { claude: CLAUDE_HOME, opencode: OPENCODE_HOME, workbuddy: WORKBUDDY_HOME, dsh: DSH_HOME }[currentTool()];
const ACCOUNT = OWN_HOME && !existsSync(CODEX_ACCOUNT) ? join(OWN_HOME, "zhiyan-account.json") : CODEX_ACCOUNT;
const UA = "zhiyan-account-skill";
const MAX_TOPUP = 2000;
const DAY = 86400;
const METHODS = { wxpay: "微信支付", alipay: "支付宝" };
const METHOD_ALIAS = {
  wxpay: "wxpay", wx: "wxpay", wechat: "wxpay", weixin: "wxpay", 微信: "wxpay", 微信支付: "wxpay",
  alipay: "alipay", ali: "alipay", zfb: "alipay", 支付宝: "alipay",
};
// 访问令牌需要的权限（控制台「安全与访问 → 访问令牌」里的勾选项）
const SCOPES = [
  { label: "个人资料 · 查看", use: "查余额", path: "/api/user/self" },
  { label: "用量 · 查看", use: "统计花费", path: `/api/log/self/stat?type=2&start_timestamp=${now() - 60}&end_timestamp=${now()}` },
  { label: "钱包 · 查看", use: "查充值记录", path: "/api/user/topup/info" },
  { label: "钱包 · 编辑", use: "充值", path: "/api/user/amount", method: "POST", body: { amount: 10 } },
];

class ApiError extends Error {
  constructor(msg, status, code) { super(msg); this.status = status; this.code = code; }
}

function fail(msg) {
  process.stderr.write(`错误：${msg}\n`);
  process.exit(1);
}

function now() { return Math.floor(Date.now() / 1000); }

// ---- 本机配置：接入本站的地址和密钥、绑定的访问令牌 ----

function apiBase() {
  if (process.env.ZHIYAN_API_BASE) return process.env.ZHIYAN_API_BASE.replace(/\/+$/, "");
  return FOUND?.base || DEFAULT_BASE;
}

// API 密钥只在 Codex / Claude Code / OpenCode 接的是本站时才读，读到也只发给本站，从不打印
function apiKey() {
  return FOUND?.key || null;
}

function readAccount() {
  try {
    const a = JSON.parse(readFileSync(ACCOUNT, "utf-8"));
    return typeof a?.token === "string" && a.token ? a : null;
  } catch { return null; }
}

function saveAccount(a) {
  writeFileSync(`${ACCOUNT}.tmp`, JSON.stringify(a, null, 2), { encoding: "utf-8", mode: 0o600 });
  renameSync(`${ACCOUNT}.tmp`, ACCOUNT);
  try { chmodSync(ACCOUNT, 0o600); } catch {}
}

// 手动绑定的令牌优先；否则用接入本站的 API 密钥自动换一个（30 天有效，快到期或失效时自动重换）
let autoReason = "";
const keyFp = (key) => createHash("sha256").update(key).digest("hex").slice(0, 16);

async function account() {
  const a = readAccount();
  if (a && !a.auto) return a;
  const key = apiKey();
  if (!key) { autoReason = "NO_KEY"; return null; }
  const base = apiBase();
  if (a?.auto && a.key_fp === keyFp(key) && a.base === base && a.expires_at > now() + DAY) return a;
  return exchange(key, base, a?.orders);
}

async function exchange(key, base, orders = []) {
  try {
    const d = (await request("/zy/account/token", { auth: key, method: "POST", base })).data;
    const a = { auto: true, base, token: d.token, username: d.username, user_id: d.user_id, expires_at: d.expires_at, key_fp: keyFp(key), bound_at: now(), orders };
    saveAccount(a);
    return a;
  } catch (e) {
    autoReason = e.code === "LIMITED_KEY" ? "LIMITED_KEY" : e.message;
    return null;
  }
}

function noAccountHint() {
  if (autoReason === "LIMITED_KEY") return `${TOOL} 用的 API 密钥设置了额度上限，为保护账户信息，不能用它查看余额和充值。`;
  if (autoReason === "NO_KEY") return `没有找到 ${TOOL} 接入本站用的 API 密钥。`;
  return autoReason ? `没能自动连接账户（${autoReason}）。` : "";
}

async function needAccount(what) {
  const a = await account();
  if (a) return a;
  console.log(`${noAccountHint()}${what}需要连接账户。`);
  console.log("可以换成「无限配额」的 API 密钥，或者手动绑定一个访问令牌（一次性设置，约 1 分钟）；也可以运行 open wallet 在网页上操作。");
  console.log("");
  console.log(bindGuide());
  process.exit(3);
}

function bindGuide() {
  return [
    "手动绑定方法（只在 API 密钥设了额度上限、或不想用密钥连接账户时需要）：",
    `  1. 浏览器打开 ${webOrigin(apiBase())}/security ，在「访问令牌」处点「创建访问令牌」；`,
    "  2. 名称随便填（如 skills），过期时间按需选，权限只勾这 4 项：",
    ...SCOPES.map((s) => `       ${s.label}（${s.use}）`),
    "     其他（API 密钥、账户安全）不要勾；点创建，按提示输入登录密码，复制以 nap_ 开头的令牌；",
    `  3. 另开一个终端窗口（不要贴到 ${TOOL} 对话里），运行：`,
    `       node "${SELF}" bind`,
    "     粘贴令牌后回车（输入时不显示，正常）。",
  ].join("\n");
}

// ---- 请求 ----

async function request(path, { auth, method = "GET", body, base = apiBase() } = {}) {
  let res;
  try {
    res = await fetch(base + path, {
      method,
      headers: {
        "User-Agent": UA,
        Accept: "application/json",
        ...(auth ? { Authorization: `Bearer ${auth}` } : {}),
        ...(body ? { "Content-Type": "application/json" } : {}),
      },
      body: body ? JSON.stringify(body) : undefined,
      signal: AbortSignal.timeout(30_000),
    });
  } catch (e) {
    throw new ApiError(`连不上 ${base}（${e.name === "TimeoutError" ? "超时" : e.cause?.code ?? e.message}）。请检查网络，或确认 ${TOOL} 已允许联网后重试。`, 0);
  }
  if (res.status === 429) {
    const wait = Math.ceil((Number(res.headers.get("retry-after")) || 1200) / 60);
    throw new ApiError(`操作太频繁，被服务器暂时限制了，请 ${wait} 分钟后再试（或打开网页操作：open wallet）`, 429, "RATE_LIMITED");
  }
  let j = null;
  try { j = await res.json(); } catch {}
  // 充值相关接口的格式是 {message: "success"|"error", data}，出错时错误信息在 data 里
  const ok = res.ok && (j?.success === true || j?.code === true || j?.message === "success");
  if (ok) return j;
  if (j?.message === "error" && typeof j.data === "string") throw new ApiError(j.data, res.status);
  const code = typeof j?.code === "string" ? j.code : undefined;
  if (code === "ACCESS_TOKEN_SCOPE_DENIED") throw new ApiError("访问令牌没有这项权限", res.status, code);
  // new-api 的 401 有 AUTH_UNAUTHORIZED、ACCESS_TOKEN_EXPIRED 等多种 code，统一成 UNAUTHORIZED 方便上层重换/提示
  if (res.status === 401 || code === "AUTH_UNAUTHORIZED" || /invalid (access )?token/i.test(j?.message ?? "")) {
    const msg = code === "INVALID_KEY" && j?.message ? j.message
      : auth?.startsWith("nap_") ? "访问令牌无效、已过期或已被删除" : "API 密钥无效或已被删除";
    throw new ApiError(msg, res.status, "UNAUTHORIZED");
  }
  throw new ApiError(j?.message || `HTTP ${res.status}`, res.status, code);
}

async function accountApi(a, path, opts = {}) {
  try {
    return await request(path, { ...opts, auth: a.token, base: a.base });
  } catch (e) {
    // 自动换的令牌被删了或过期：重换一次再试
    if (e.code === "UNAUTHORIZED" && a.auto) {
      const key = apiKey();
      const b = key ? await exchange(key, a.base, a.orders) : null;
      if (b) {
        Object.assign(a, b);
        try { return await request(path, { ...opts, auth: a.token, base: a.base }); } catch (e2) { fail(e2.message); }
      }
      fail(`${noAccountHint() || "账户连接已失效"}请重新运行一次，或手动绑定：\n\n${bindGuide()}`);
    }
    if (e.code === "UNAUTHORIZED") fail(`${e.message}。请按下面的方法重新绑定：\n\n${bindGuide()}`);
    if (e.code === "ACCESS_TOKEN_SCOPE_DENIED") {
      fail(`${e.message}（${path.split("?")[0]}）。请在 ${webOrigin(a.base)}/security 删掉这个令牌，按下面的权限重新创建并绑定：\n\n${bindGuide()}`);
    }
    fail(e.message);
  }
}

// ---- 金额显示：按站点设置把内部额度换成 ¥ ----

let siteCache;
async function site(base = apiBase()) {
  if (siteCache) return siteCache;
  try {
    const d = (await request("/api/status", { base })).data ?? {};
    siteCache = {
      qpu: d.quota_per_unit || 500000,
      type: d.quota_display_type || "CUSTOM",
      symbol: d.custom_currency_symbol || "¥",
      rate: d.custom_currency_exchange_rate || 1,
      usd: d.usd_exchange_rate || 1,
    };
  } catch {
    siteCache = { qpu: 500000, type: "CUSTOM", symbol: "¥", rate: 1, usd: 1 };
  }
  return siteCache;
}

function fmtNum(v) {
  const a = Math.abs(v);
  const digits = a === 0 ? 2 : a < 0.01 ? 4 : a < 1 ? 3 : 2;
  return v.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: digits });
}

function money(quota, s) {
  const units = quota / s.qpu;
  if (s.type === "TOKENS") return `${Math.round(quota).toLocaleString("en-US")} 额度`;
  if (s.type === "USD") return `$${fmtNum(units)}`;
  if (s.type === "CNY") return `¥${fmtNum(units * s.usd)}`;
  return `${s.symbol}${fmtNum(units * s.rate)}`;
}

function tokens(n) {
  if (!n) return "0";
  if (n >= 1e6) return `${(n / 1e6).toFixed(2)}M`;
  if (n >= 1e3) return `${(n / 1e3).toFixed(1)}K`;
  return String(n);
}

const pad2 = (n) => String(n).padStart(2, "0");
function day(ts) {
  const d = new Date(ts * 1000);
  return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`;
}
function time(ts) {
  const d = new Date(ts * 1000);
  return `${day(ts)} ${pad2(d.getHours())}:${pad2(d.getMinutes())}`;
}
function startOfDay(ts) {
  const d = new Date(ts * 1000);
  d.setHours(0, 0, 0, 0);
  return Math.floor(d.getTime() / 1000);
}

// 中文按 2 个字符宽对齐
function width(s) { return [...String(s)].reduce((w, c) => w + (c.charCodeAt(0) > 0x2e80 ? 2 : 1), 0); }
function padEnd(s, n) { return s + " ".repeat(Math.max(0, n - width(s))); }
function padStart(s, n) { return " ".repeat(Math.max(0, n - width(s))) + s; }

function table(head, rows, right = []) {
  const all = [head, ...rows].map((r) => r.map(String));
  const w = head.map((_, i) => Math.max(...all.map((r) => width(r[i]))));
  const line = (r) => "  " + r.map((c, i) => (right.includes(i) ? padStart(c, w[i]) : padEnd(c, w[i]))).join("  ").trimEnd();
  return [line(all[0]), ...all.slice(1).map(line)].join("\n");
}

// ---- 浏览器 ----

function openUrl(url) {
  if (process.env.ZHIYAN_NO_BROWSER) return false;
  try {
    const os = platform();
    if (os === "darwin") return spawnSync("open", [url], { timeout: 15_000, stdio: "ignore" }).status === 0;
    if (os === "win32") return spawnSync("rundll32", ["url.dll,FileProtocolHandler", url], { timeout: 15_000, stdio: "ignore" }).status === 0;
    const p = spawn("xdg-open", [url], { detached: true, stdio: "ignore" });
    p.on("error", () => {});
    p.unref();
    return true;
  } catch { return false; }
}

function showLink(url, opened, what) {
  if (opened) console.log(`✔ 已在浏览器打开${what}：${url}`);
  else {
    console.log(`⚠ 没能自动打开浏览器（可能是 ${TOOL} 没给权限），请复制这个链接到浏览器打开${what}：`);
    console.log(`  ${url}`);
  }
}

// ---- 参数 ----

function flag(args, name) {
  const i = args.indexOf(name);
  if (i < 0) return undefined;
  const v = args[i + 1];
  return v && !v.startsWith("--") ? v : true;
}

function parseDate(s, name) {
  const m = String(s).match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (!m) fail(`${name} 的日期格式要写成 2026-10-01 这样`);
  return Math.floor(new Date(+m[1], +m[2] - 1, +m[3]).getTime() / 1000);
}

// 统计时段：默认近 7 天（含今天）
function period(args) {
  const t = now();
  if (flag(args, "--today")) return { start: startOfDay(t), end: t, label: "今天" };
  if (flag(args, "--yesterday")) return { start: startOfDay(t) - DAY, end: startOfDay(t) - 1, label: "昨天" };
  if (flag(args, "--month")) {
    const d = new Date(); d.setDate(1); d.setHours(0, 0, 0, 0);
    return { start: Math.floor(d.getTime() / 1000), end: t, label: "本月" };
  }
  const from = flag(args, "--from"), to = flag(args, "--to");
  if (from) {
    const start = parseDate(from, "--from");
    const end = to ? parseDate(to, "--to") + DAY - 1 : t;
    if (end < start) fail("--to 不能早于 --from");
    return { start, end: Math.min(end, t), label: `${day(start)} 至 ${day(Math.min(end, t))}` };
  }
  const n = Number(flag(args, "--days") ?? 7);
  if (!Number.isInteger(n) || n < 1 || n > 366) fail("--days 要是 1 到 366 之间的整数");
  return { start: startOfDay(t) - (n - 1) * DAY, end: t, label: n === 1 ? "今天" : `近 ${n} 天` };
}

// ---- 命令 ----

async function keyInfo() {
  const key = apiKey();
  if (!key) return null;
  try {
    return (await request("/api/usage/token/", { auth: key })).data;
  } catch (e) {
    return { error: e.message };
  }
}

function keyLines(k, s) {
  if (!k) return [];
  if (k.error) return [`⚠ ${TOOL} 使用的 API 密钥查询失败：${k.error}`];
  const lines = [`${TOOL} 使用的 API 密钥「${k.name}」：已用 ${money(k.total_used, s)}`];
  if (k.unlimited_quota) lines.push("  这个密钥没有单独限额，花的是账户余额");
  else lines.push(`  密钥剩余额度 ${money(Math.max(0, k.total_available), s)}（另受账户余额限制）`);
  if (k.expires_at > 0) lines.push(`  密钥到期时间 ${time(k.expires_at)}${k.expires_at < now() ? "（已过期）" : ""}`);
  return lines;
}

async function balance() {
  const a = await account();
  const s = await site(a?.base);
  const k = await keyInfo();
  if (a) {
    const u = (await accountApi(a, "/api/user/self")).data;
    const t = now();
    const stat = async (start) => (await accountApi(a, `/api/log/self/stat?type=2&start_timestamp=${start}&end_timestamp=${t}`)).data?.quota ?? 0;
    const [today, week] = await Promise.all([stat(startOfDay(t)), stat(startOfDay(t) - 6 * DAY)]);
    console.log(`账户 ${u.display_name || u.username}（分组 ${u.group}）`);
    console.log(`  当前余额：${money(u.quota, s)}`);
    console.log(`  今天已用：${money(today, s)}　近 7 天：${money(week, s)}　累计：${money(u.used_quota, s)}（共 ${u.request_count} 次请求）`);
    if (u.quota <= 0) console.log(`⚠ 余额已用完，${TOOL} 会报额度不足，需要充值。`);
    else if (week > 0 && u.quota < week / 7 * 3) console.log(`⚠ 按近 7 天的用量，余额大约还够 ${Math.max(1, Math.floor(u.quota / (week / 7)))} 天，可以考虑充值。`);
    for (const l of keyLines(k, s)) console.log(l);
    return;
  }
  if (!k) {
    console.log(`还没有绑定账户，也没有找到 ${TOOL} 接入本站用的 API 密钥。`);
    console.log(`可以在网页上查看余额：${webOrigin(apiBase())}/wallet （运行 open wallet 直接打开）`);
    console.log("");
    console.log(bindGuide());
    return;
  }
  for (const l of keyLines(k, s)) console.log(l);
  console.log("");
  console.log(`（${noAccountHint()}只能看到这个密钥的用量。想查账户余额、按天统计、扫码充值，可以改用「无限配额」的密钥，或者跟 ${TOOL} 说「绑定账户」。）`);
}

async function usageByKey(args, s) {
  const key = apiKey();
  if (!key) await needAccount("统计花费");
  const k = await keyInfo();
  let logs;
  try {
    logs = (await request("/api/log/token", { auth: key })).data ?? [];
  } catch (e) { fail(e.message); }
  for (const l of keyLines(k, s)) console.log(l);
  if (!logs.length) { console.log("这个密钥还没有调用记录。"); return; }
  logs.sort((x, y) => x.created_at - y.created_at);
  console.log("");
  console.log(`这个密钥最近 ${logs.length} 次调用（${time(logs[0].created_at)} 至 ${time(logs.at(-1).created_at)}）：`);
  printModels(groupLogs(logs), s);
  console.log("");
  console.log(`（${noAccountHint()}只能看到这个密钥最近 100 次调用。想按任意时间段统计整个账户，可以改用「无限配额」的密钥，或者「绑定账户」。）`);
}

function groupLogs(logs) {
  const m = new Map();
  for (const l of logs) {
    const r = m.get(l.model_name) ?? { model: l.model_name, count: 0, quota: 0, tokens: 0 };
    r.count++; r.quota += l.quota || 0; r.tokens += (l.prompt_tokens || 0) + (l.completion_tokens || 0);
    m.set(l.model_name, r);
  }
  return [...m.values()];
}

function printModels(rows, s) {
  rows.sort((x, y) => y.quota - x.quota);
  const total = rows.reduce((t, r) => t + r.quota, 0);
  console.log(table(
    ["模型", "调用次数", "Tokens", "花费", "占比"],
    rows.map((r) => [r.model, r.count, tokens(r.tokens), money(r.quota, s), total ? `${Math.round(r.quota / total * 100)}%` : "-"]),
    [1, 2, 3, 4],
  ));
  console.log(`  合计 ${rows.reduce((t, r) => t + r.count, 0)} 次，${money(total, s)}`);
}

// /api/data/self 是按小时、按模型的汇总，单次最多查 1 个月，长时段分段查
async function hourly(a, start, end) {
  const rows = [];
  for (let from = start; from <= end; from += 28 * DAY) {
    const to = Math.min(end, from + 28 * DAY - 1);
    rows.push(...((await accountApi(a, `/api/data/self?start_timestamp=${from}&end_timestamp=${to}`)).data ?? []));
  }
  return rows;
}

async function usage(args) {
  const a = await account();
  const s = await site(a?.base);
  if (!a) return usageByKey(args, s);
  const p = period(args);
  const total = (await accountApi(a, `/api/log/self/stat?type=2&start_timestamp=${p.start}&end_timestamp=${p.end}`)).data?.quota ?? 0;
  console.log(`${p.label}${p.label.includes("至") ? " " : `（${day(p.start) === day(p.end) ? day(p.start) : `${day(p.start)} 至 ${day(p.end)}`}）`}共花费 ${money(total, s)}`);

  const rows = await hourly(a, p.start, p.end);
  // 总额来自调用日志，日志被清理过时可能是 0，但按小时的明细还在
  if (!total && !rows.some((r) => r.quota)) return;
  // 超过 31 天按天列太长，改成按月
  const byMonth = p.end - p.start > 31 * DAY;
  const models = new Map(), days = new Map();
  for (const r of rows) {
    const m = models.get(r.model_name) ?? { model: r.model_name, count: 0, quota: 0, tokens: 0 };
    m.count += r.count || 0; m.quota += r.quota || 0; m.tokens += r.token_used || 0;
    models.set(r.model_name, m);
    const d = byMonth ? day(r.created_at).slice(0, 7) : day(r.created_at);
    const x = days.get(d) ?? { count: 0, quota: 0 };
    x.count += r.count || 0; x.quota += r.quota || 0;
    days.set(d, x);
  }
  if (!models.size) {
    console.log("（按模型的明细每隔几分钟汇总一次，刚产生的花费还没汇总进来，稍后再查。）");
    return;
  }
  console.log("");
  console.log("按模型：");
  printModels([...models.values()], s);
  if (days.size > 1) {
    console.log("");
    console.log(byMonth ? "按月：" : "按天：");
    const list = [...days.entries()].sort((x, y) => x[0].localeCompare(y[0]));
    const max = Math.max(...list.map(([, v]) => v.quota));
    console.log(table(
      [byMonth ? "月份" : "日期", "调用次数", "花费", ""],
      list.map(([d, v]) => [d, v.count, money(v.quota, s), "█".repeat(Math.max(v.quota ? 1 : 0, Math.round(v.quota / max * 20)))]),
      [1, 2],
    ));
  }
  const detailed = [...models.values()].reduce((t, r) => t + r.quota, 0);
  const gap = Math.max(total * 0.01, s.qpu * 0.001);
  if (total - detailed > gap) {
    console.log("");
    console.log("（明细每隔几分钟汇总一次，最近几分钟的花费已计入总额，还没计入明细，所以明细合计和总额略有出入。）");
  } else if (detailed - total > gap) {
    console.log("");
    console.log("（部分调用日志已被清理，总额只统计了还在的日志；按模型的明细是完整的，以明细合计为准。）");
  }
}

async function recent(args) {
  const n = Number(args.find((x) => /^\d+$/.test(x)) ?? 20);
  if (n < 1 || n > 100) fail("条数要在 1 到 100 之间");
  const a = await account();
  const s = await site(a?.base);
  let logs;
  if (a) {
    logs = (await accountApi(a, `/api/log/self?p=1&page_size=${n}&type=2`)).data?.items ?? [];
  } else {
    const key = apiKey();
    if (!key) await needAccount("查看调用记录");
    try {
      logs = (await request("/api/log/token", { auth: key })).data ?? [];
    } catch (e) { fail(e.message); }
    logs = logs.sort((x, y) => y.created_at - x.created_at).slice(0, n);
  }
  if (!logs.length) { console.log("还没有调用记录。"); return; }
  console.log(a ? `账户最近 ${logs.length} 次调用：` : `这个 API 密钥最近 ${logs.length} 次调用：`);
  console.log(table(
    ["时间", "模型", "输入", "输出", "耗时", "花费", ...(a ? ["密钥"] : [])],
    logs.map((l) => [
      time(l.created_at), l.model_name, tokens(l.prompt_tokens), tokens(l.completion_tokens),
      `${l.use_time ?? 0}s`, money(l.quota || 0, s), ...(a ? [l.token_name || "-"] : []),
    ]),
    [2, 3, 4, 5],
  ));
}

// ---- 用量分析 ----

const MAX_DETAIL = 15000; // 逐条明细最多读这么多条；new-api 默认每 IP 180 秒 180 次请求，150 页刚好在限额内
const WEEKDAYS = ["周日", "周一", "周二", "周三", "周四", "周五", "周六"];
const EFFORTS = ["minimal", "low", "medium", "high", "xhigh", "未设置"];
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

function weekStart(ts) {
  const d = new Date(ts * 1000);
  d.setHours(0, 0, 0, 0);
  d.setDate(d.getDate() - (d.getDay() + 6) % 7);
  return Math.floor(d.getTime() / 1000);
}

const DIMS = {
  model: { label: "模型", key: (r) => r.model || "-" },
  day: { label: "日期", key: (r) => day(r.t), time: true },
  week: { label: "周（周一起）", key: (r) => day(weekStart(r.t)), time: true },
  month: { label: "月份", key: (r) => day(r.t).slice(0, 7), time: true },
  hour: { label: "时段", key: (r) => `${pad2(new Date(r.t * 1000).getHours())}点`, time: true },
  weekday: { label: "星期", key: (r) => WEEKDAYS[new Date(r.t * 1000).getDay()], order: (k) => (WEEKDAYS.indexOf(k) + 6) % 7 },
  key: { label: "密钥", key: (r) => r.key || "-", detail: true },
  effort: { label: "思考强度", key: (r) => r.effort || "未设置", order: (k) => EFFORTS.indexOf(k), detail: true },
};
const DIM_ALIAS = {
  models: "model", 模型: "model", date: "day", days: "day", 天: "day", 日: "day", 日期: "day", 每天: "day",
  weeks: "week", 周: "week", 每周: "week", months: "month", 月: "month", 每月: "month", 月份: "month",
  hours: "hour", 小时: "hour", 时段: "hour", 几点: "hour", weekdays: "weekday", 星期: "weekday", 星期几: "weekday",
  keys: "key", token: "key", 密钥: "key", 令牌: "key", reasoning: "effort", 思考强度: "effort", 强度: "effort",
};

function parseDims(v) {
  if (v === undefined || v === true) return null;
  const dims = String(v).split(/[,，+]/).map((x) => x.trim()).filter(Boolean).map((x) => DIM_ALIAS[x.toLowerCase()] ?? DIM_ALIAS[x] ?? x.toLowerCase());
  const bad = dims.filter((d) => !DIMS[d]);
  if (bad.length) fail(`不认识的维度 ${bad.join("、")}，可选：${Object.keys(DIMS).join("、")}`);
  if (dims.length > 2) fail("--by 最多同时按两个维度统计，例如 --by model,day");
  return dims;
}

function parseOther(s) {
  if (!s) return {};
  try { return JSON.parse(s) || {}; } catch { return {}; }
}

function logRecord(l) {
  const o = parseOther(l.other);
  const p = l.prompt_tokens || 0, c = o.cache_tokens || 0;
  // Claude 的 prompt_tokens 不含缓存读取和缓存写入，其他模型的 prompt_tokens 已含缓存读取
  const separate = /^claude/i.test(l.model_name || "") || c > p;
  const inTok = separate ? p + c + (o.cache_creation_tokens || 0) : p;
  return {
    t: l.created_at, model: l.model_name, key: l.token_name, n: 1, ok: true, quota: l.quota || 0,
    in: inTok, cache: Math.min(inTok, c), out: l.completion_tokens || 0,
    use: l.use_time || 0, frt: o.frt || 0, effort: o.reasoning_effort || "", long: o.matched_tier === "long_context",
  };
}

function errorRecord(l) {
  const o = parseOther(l.other);
  return { t: l.created_at, model: l.model_name, key: l.token_name, n: 0, fails: 1, ok: false, quota: 0, in: 0, cache: 0, out: 0, use: l.use_time || 0, effort: "", status: o.status_code || 0, msg: (l.content || "").replace(/\s+/g, " ").trim() };
}

// 分页读明细：第一页走 accountApi（令牌失效会自动重换），其余并发读；被限流就等一会儿再试
async function fetchLogs(a, p, type, label) {
  const path = (pg) => `/api/log/self?p=${pg}&page_size=100&type=${type}&start_timestamp=${p.start}&end_timestamp=${p.end}`;
  const first = (await accountApi(a, path(1))).data ?? {};
  const total = first.total ?? 0;
  const items = [...(first.items ?? [])];
  const pages = Math.ceil(total / 100);
  if (total > MAX_DETAIL) return { total, items: null };
  let next = 2, done = 1;
  const worker = async () => {
    while (next <= pages) {
      const pg = next++;
      for (let attempt = 0; ; attempt++) {
        try {
          items.push(...(((await request(path(pg), { auth: a.token, base: a.base })).data?.items) ?? []));
          break;
        } catch (e) {
          if (e.code !== "RATE_LIMITED" || attempt >= 6) fail(e.message);
          process.stderr.write("请求太频繁，服务器暂时限流，30 秒后继续…\n");
          await sleep(30_000);
        }
      }
      if (++done % 20 === 0) process.stderr.write(`正在读取${label}：${Math.min(done * 100, total)}/${total} 条…\n`);
    }
  };
  await Promise.all(Array.from({ length: Math.min(4, Math.max(0, pages - 1)) }, worker));
  return { total, items };
}

function aggregate(recs, dims) {
  const m = new Map();
  for (const r of recs) {
    const keys = dims.map((d) => DIMS[d].key(r));
    const id = keys.join("\u0000");
    const g = m.get(id) ?? { keys, n: 0, fails: 0, quota: 0, in: 0, cache: 0, out: 0, tokens: 0, use: 0, statuses: new Map() };
    g.n += r.n; g.quota += r.quota; g.in += r.in || 0; g.cache += r.cache || 0; g.out += r.out || 0;
    g.tokens += r.tokens ?? (r.in || 0) + (r.out || 0);
    if (r.ok) g.use += (r.use || 0) * r.n;
    if (!r.ok) {
      g.fails += r.fails;
      const k = r.status ? `HTTP ${r.status}` : "其他错误";
      g.statuses.set(k, (g.statuses.get(k) ?? 0) + 1);
    }
    m.set(id, g);
  }
  const rows = [...m.values()];
  const cmp = (d, x, y, gx, gy) => {
    const D = DIMS[d];
    if (D.order) return D.order(x) - D.order(y);
    if (D.time) return x.localeCompare(y);
    return gy.quota - gx.quota;
  };
  rows.sort((gx, gy) => {
    for (let i = 0; i < dims.length; i++) {
      if (gx.keys[i] === gy.keys[i]) continue;
      // 两个维度时，第一个维度按花费排序要用该分组的总花费
      if (i === 0 && dims.length === 2 && !DIMS[dims[0]].order && !DIMS[dims[0]].time) {
        const tx = rows.filter((r) => r.keys[0] === gx.keys[0]).reduce((s, r) => s + r.quota, 0);
        const ty = rows.filter((r) => r.keys[0] === gy.keys[0]).reduce((s, r) => s + r.quota, 0);
        if (tx !== ty) return ty - tx;
        return gx.keys[0].localeCompare(gy.keys[0]);
      }
      return cmp(dims[i], gx.keys[i], gy.keys[i], gx, gy);
    }
    return 0;
  });
  return rows;
}

const pct = (x, y) => (y ? `${Math.round(x / y * 100)}%` : "-");

function statTable(rows, dims, s, detail) {
  const total = rows.reduce((t, r) => t + r.quota, 0);
  const head = [...dims.map((d) => DIMS[d].label), "调用", ...(detail ? ["失败", "输入", "缓存", "输出"] : ["Tokens"]), "花费", "占比", "平均每次", ...(detail ? ["平均耗时"] : [])];
  const body = rows.map((r) => [
    ...r.keys, r.n.toLocaleString("en-US"),
    ...(detail ? [r.fails || "-", tokens(r.in), r.in ? pct(r.cache, r.in) : "-", tokens(r.out)] : [tokens(r.tokens)]),
    money(r.quota, s), pct(r.quota, total), r.n ? money(r.quota / r.n, s) : "-",
    ...(detail ? [r.n ? `${(r.use / r.n).toFixed(1)}s` : "-"] : []),
  ]);
  return table(head, body, head.map((_, i) => i).filter((i) => i >= dims.length));
}

// 时间趋势的粒度：跨度长就粗一些，免得一屏放不下
function timeDim(p) {
  const span = p.end - p.start;
  return span <= 62 * DAY ? "day" : span <= 200 * DAY ? "week" : "month";
}

function findings(ctx) {
  const { recs, s, detail, base, total } = ctx;
  const out = [];
  const ok = recs.filter((r) => r.ok);
  const calls = ok.reduce((t, r) => t + r.n, 0);
  if (!calls || !total) return out;
  const models = aggregate(recs, ["model"]);

  // 1. 贵模型：花费占比远高于调用占比
  for (const m of models) {
    const share = m.quota / total, callShare = m.n / calls;
    const others = models.filter((x) => x !== m);
    const oq = others.reduce((t, x) => t + x.quota, 0), on = others.reduce((t, x) => t + x.n, 0);
    const ratio = on && oq ? (m.quota / m.n) / (oq / on) : 0;
    if (share >= 0.4 && callShare <= 0.5 && ratio >= 3 && m.n >= 5) {
      out.push(`${m.keys[0]} 调用次数占 ${pct(m.n, calls)}，花费却占 ${pct(m.quota, total)}，平均每次 ${money(m.quota / m.n, s)}，是其他模型的 ${ratio.toFixed(1)} 倍。改代码、跑命令这类日常活可以换成便宜的模型，把它留给真正需要的任务（单价见 ${webOrigin(base)}/pricing）`);
    }
  }
  if (!detail) return out;

  // 2. 长上下文阶梯价
  const long = ok.filter((r) => r.long);
  const longQ = long.reduce((t, r) => t + r.quota, 0);
  if (long.length && longQ / total >= 0.05) {
    out.push(`有 ${long.length} 次调用的上下文超过了长上下文阈值，按更高的阶梯单价计费，共花了 ${money(longQ, s)}（占 ${pct(longQ, total)}）。对话太长时可以输入 /compact 压缩，或者开一个新会话`);
  }

  // 3. 思考强度
  const hi = ok.filter((r) => r.effort === "high" || r.effort === "xhigh");
  const hiQ = hi.reduce((t, r) => t + r.quota, 0);
  if (hiQ / total >= 0.3 && hi.length >= 5) {
    out.push(`思考强度 high / xhigh 的调用花费占 ${pct(hiQ, total)}（${money(hiQ, s)}）。日常任务用 medium 一般就够，难题再调高`);
  }

  // 4. 缓存命中率
  const inTok = ok.reduce((t, r) => t + r.in, 0), cache = ok.reduce((t, r) => t + r.cache, 0);
  if (inTok >= 1e6 && cache / inTok < 0.5) {
    out.push(`输入的缓存命中率只有 ${pct(cache, inTok)}。命中缓存的部分单价低很多；在同一个会话里连续干活命中率高，频繁新开会话或来回切换模型会让缓存失效`);
  }

  // 5. 失败率
  const fails = recs.filter((r) => !r.ok).length;
  for (const m of models) {
    if (m.fails >= 5 && m.fails / (m.n + m.fails) >= 0.1) {
      const top = [...m.statuses.entries()].sort((x, y) => y[1] - x[1])[0];
      out.push(`${m.keys[0]} 失败了 ${m.fails} 次，失败率 ${pct(m.fails, m.n + m.fails)}（主要是 ${top[0]}，${top[1]} 次）。总出错的话可以先换个模型，失败的调用不扣费`);
    }
  }
  if (!out.some((x) => x.includes("失败了")) && fails >= 10 && fails / (calls + fails) >= 0.05) {
    out.push(`共失败 ${fails} 次，失败率 ${pct(fails, calls + fails)}，失败的调用不扣费。可以用 --csv 导出明细看看报错原因`);
  }
  return out;
}

function topHours(recs) {
  const h = aggregate(recs.filter((r) => r.ok), ["hour"]).sort((x, y) => y.quota - x.quota).slice(0, 3);
  const w = aggregate(recs.filter((r) => r.ok), ["weekday"]).sort((x, y) => y.quota - x.quota).slice(0, 2);
  return { h, w };
}

async function analyze(args) {
  const dims = parseDims(flag(args, "--by"));
  const modelF = flag(args, "--model"), keyF = flag(args, "--key");
  const a = await account();
  const s = await site(a?.base);
  const base = a?.base ?? apiBase();
  const p = flag(args, "--days") || flag(args, "--today") || flag(args, "--yesterday") || flag(args, "--month") || flag(args, "--from")
    ? period(args) : period(["--days", "30"]);

  let recs, detail = true, note = "", heading;
  if (a) {
    const { total, items } = await fetchLogs(a, p, 2, "调用记录");
    if (items) {
      recs = items.map(logRecord);
      const errs = await fetchLogs(a, p, 5, "失败记录");
      if (errs.items) recs.push(...errs.items.map(errorRecord));
    } else {
      // 调用太多：改用按小时、按模型的汇总，只能看模型和时间维度
      detail = false;
      recs = (await hourly(a, p.start, p.end)).map((r) => ({ t: r.created_at, model: r.model_name, n: r.count || 0, ok: true, quota: r.quota || 0, tokens: r.token_used || 0 }));
      note = `这段时间共 ${total.toLocaleString("en-US")} 次调用，超过 ${MAX_DETAIL.toLocaleString("en-US")} 次，改用按小时汇总的数据：能看模型和时间维度；密钥、思考强度、缓存命中、失败、最贵的调用这些需要逐条明细，请缩短时段（例如 --days 30）再分析。`;
    }
    heading = `${p.label}（${day(p.start)} 至 ${day(p.end)}）用量分析`;
  } else {
    const key = apiKey();
    if (!key) await needAccount("分析用量");
    let logs;
    try { logs = (await request("/api/log/token", { auth: key })).data ?? []; } catch (e) { fail(e.message); }
    recs = logs.filter((l) => l.created_at >= p.start && l.created_at <= p.end && (l.type === 2 || l.type === 5)).map((l) => (l.type === 5 ? errorRecord(l) : logRecord(l)));
    heading = `这个 API 密钥${p.label}（${day(p.start)} 至 ${day(p.end)}）用量分析`;
    note = `${noAccountHint()}只能分析 ${TOOL} 用的这个密钥，账户里其他密钥的用量看不到。想分析整个账户，可以改用「无限配额」的密钥，或者「绑定账户」。`;
  }
  if (!detail && dims?.some((d) => DIMS[d].detail)) fail(`${note}\n按${dims.filter((d) => DIMS[d].detail).map((d) => DIMS[d].label).join("、")}统计需要逐条明细，请缩短时段再试。`);
  if (modelF && modelF !== true) recs = recs.filter((r) => (r.model || "").toLowerCase().includes(String(modelF).toLowerCase()));
  if (keyF && keyF !== true) recs = recs.filter((r) => (r.key || "") === keyF || (r.key || "").toLowerCase().includes(String(keyF).toLowerCase()));
  const filt = [modelF && modelF !== true ? `模型含「${modelF}」` : "", keyF && keyF !== true ? `密钥「${keyF}」` : ""].filter(Boolean).join("，");
  if (filt) heading += `（只看${filt}）`;

  const ok = recs.filter((r) => r.ok && r.n);
  console.log(heading);
  if (note) console.log(`（${note}）`);
  if (!ok.length && !recs.some((r) => !r.ok)) { console.log("这段时间没有调用记录。"); return; }

  const total = ok.reduce((t, r) => t + r.quota, 0);
  const calls = ok.reduce((t, r) => t + r.n, 0);
  const fails = recs.filter((r) => !r.ok).length;
  const first = Math.min(...recs.map((r) => r.t));
  const from = Math.max(p.start, startOfDay(first));
  const days = Math.max(1, Math.ceil((p.end - from) / DAY));
  const inTok = ok.reduce((t, r) => t + (r.in || 0), 0), cache = ok.reduce((t, r) => t + (r.cache || 0), 0), outTok = ok.reduce((t, r) => t + (r.out || 0), 0);
  let balanceQ = null;
  if (a && p.end >= now() - 3600) {
    try { balanceQ = (await accountApi(a, "/api/user/self")).data?.quota ?? null; } catch {}
  }

  const summary = { heading, p, s, base, total, calls, fails, days, inTok, cache, outTok, balanceQ, detail, first, recs, a };
  console.log("");
  console.log("概览");
  console.log(`  花费 ${money(total, s)}　调用 ${calls.toLocaleString("en-US")} 次${detail ? `（失败 ${fails} 次，${pct(fails, calls + fails)}）` : ""}　平均每次 ${calls ? money(total / calls, s) : "-"}`);
  if (detail) console.log(`  输入 ${tokens(inTok)} tokens（缓存命中 ${pct(cache, inTok)}）　输出 ${tokens(outTok)} tokens`);
  else console.log(`  Tokens ${tokens(ok.reduce((t, r) => t + (r.tokens || 0), 0))}`);
  {
    const daily = total / days;
    let line = `  日均 ${money(daily, s)}（按 ${days} 天算${from > p.start + DAY ? `，最早一条记录在 ${day(first)}` : ""}）`;
    if (balanceQ !== null && daily > 0) line += `，按这个速度当前余额 ${money(balanceQ, s)} 还够约 ${Math.max(0, Math.floor(balanceQ / daily))} 天`;
    console.log(line);
  }

  if (dims) {
    console.log("");
    console.log(`按${dims.map((d) => DIMS[d].label).join(" × ")}：`);
    console.log(statTable(aggregate(recs, dims), dims, s, detail));
  } else {
    console.log("");
    console.log("按模型：");
    console.log(statTable(aggregate(recs, ["model"]), ["model"], s, detail));
    const td = timeDim({ start: from, end: p.end });
    const trend = aggregate(ok, [td]);
    if (trend.length > 1) {
      console.log("");
      console.log(`按${{ day: "天", week: "周", month: "月" }[td]}：`);
      const max = Math.max(...trend.map((r) => r.quota));
      console.log(table([DIMS[td].label, "调用", "花费", ""], trend.map((r) => [r.keys[0], r.n, money(r.quota, s), "█".repeat(Math.max(r.quota ? 1 : 0, Math.round(r.quota / max * 20)))]), [1, 2]));
    }
    const { h, w } = topHours(recs);
    if (h.length) {
      console.log("");
      console.log(`几点用得最多（按花费）：${h.map((x) => `${x.keys[0]}（${money(x.quota, s)}）`).join("、")}${days >= 7 && w.length ? `；${w.map((x) => x.keys[0]).join("、")}最多` : ""}`);
    }
    if (detail) {
      const top = ok.filter((r) => r.quota > 0).sort((x, y) => y.quota - x.quota).slice(0, 5);
      if (top.length) {
        console.log("");
        console.log("最贵的几次调用：");
        console.log(table(["时间", "模型", "输入", "输出", "耗时", "花费"], top.map((r) => [time(r.t), r.model + (r.long ? "（长上下文）" : ""), tokens(r.in), tokens(r.out), `${r.use}s`, money(r.quota, s)]), [2, 3, 4, 5]));
      }
    }
  }

  const f = findings({ recs, s, detail, base, total });
  console.log("");
  console.log("发现：");
  if (f.length) for (const x of f) console.log(`  · ${x}`);
  else console.log("  · 用法挺合理，没发现明显可以省钱的地方。");

  const outArg = flag(args, "--out");
  const stamp = `${day(from)}_${day(p.end)}`;
  if (flag(args, "--csv")) {
    if (!detail) console.log("\n⚠ 调用太多，没有读逐条明细，不能导出 CSV，请缩短时段再试。");
    else {
      const file = resolveOut(outArg, /\.csv$/i, `zhiyan-调用明细-${stamp}.csv`);
      writeOut(file, csvText(recs, s));
      console.log(`\n✔ 已导出逐条明细（${recs.length} 行）：${file}\n  用 Excel 或 WPS 直接打开即可。`);
    }
  }
  if (flag(args, "--report")) {
    const file = resolveOut(outArg, /\.html?$/i, `zhiyan-用量报告-${stamp}.html`);
    writeOut(file, reportHtml({ ...summary, findings: f, from }));
    console.log(`\n✔ 已生成报告：${file}`);
    showLink(file, openUrl(file), "报告");
  }
}

// --out 可以是文件（按扩展名分给报告或 CSV）或文件夹；PowerShell 不展开 ~，这里自己展开
function resolveOut(out, ext, name) {
  if (!out || out === true) return resolvePath(process.cwd(), name);
  const p = resolvePath(process.cwd(), String(out).replace(/^~(?=$|[\\/])/, homedir()));
  if (ext.test(p)) return p;
  if (/\.(csv|html?)$/i.test(p)) return resolvePath(process.cwd(), name);
  return join(p, name);
}

function writeOut(file, text) {
  try { writeFileSync(file, text, "utf-8"); } catch (e) { fail(`文件写不进去（${e.code ?? e.message}）：${file}。可以用 --out 指定别的位置，例如 --out ~/Desktop。`); }
}

function moneyNum(quota, s) {
  const units = quota / s.qpu;
  if (s.type === "TOKENS") return quota;
  if (s.type === "USD") return units;
  if (s.type === "CNY") return units * s.usd;
  return units * s.rate;
}

function moneyUnit(s) {
  return s.type === "TOKENS" ? "额度" : s.type === "USD" ? "$" : s.type === "CNY" ? "¥" : s.symbol;
}

function csvText(recs, s) {
  const q = (v) => { const x = String(v ?? ""); return /[",\r\n]/.test(x) ? `"${x.replace(/"/g, '""')}"` : x; };
  const head = ["时间", "结果", "模型", "密钥", "思考强度", "输入tokens", "其中缓存tokens", "输出tokens", `花费(${moneyUnit(s)})`, "耗时(秒)", "首字(毫秒)", "长上下文", "报错"];
  const rows = [...recs].sort((x, y) => x.t - y.t).map((r) => [
    time(r.t) + `:${pad2(new Date(r.t * 1000).getSeconds())}`, r.ok ? "成功" : "失败", r.model, r.key, r.effort,
    r.in, r.cache, r.out, +moneyNum(r.quota, s).toFixed(6), r.use, r.frt || "", r.long ? "是" : "", r.ok ? "" : `${r.status ? `HTTP ${r.status} ` : ""}${r.msg ?? ""}`.slice(0, 300),
  ]);
  return "﻿" + [head, ...rows].map((r) => r.map(q).join(",")).join("\r\n") + "\r\n";
}

// ---- HTML 报告（单文件，图表是内联 SVG，离线可看） ----

const COLORS = ["#4f6bed", "#f08a24", "#2bb673", "#e5484d", "#8e5cd9", "#14a3b8"];
// 前 6 个模型各有颜色，其余模型和「其他」统一灰色，两张图颜色对得上
const color = (i) => COLORS[i] ?? "#b8bcc2";
const esc = (v) => String(v ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[c]);

function svgStacked(buckets, series, s) {
  const W = 900, H = 260, L = 70, B = 40, T = 10;
  const totals = buckets.map((b) => series.reduce((t, x) => t + (b.v[x] || 0), 0));
  const max = Math.max(...totals, 1);
  const bw = (W - L - 10) / buckets.length;
  let g = "";
  for (let i = 0; i <= 4; i++) {
    const y = T + (H - T - B) * (1 - i / 4);
    g += `<line x1="${L}" x2="${W - 10}" y1="${y}" y2="${y}" stroke="#eee"/><text x="${L - 6}" y="${y + 4}" text-anchor="end" font-size="11" fill="#888">${esc(money(max * i / 4, s))}</text>`;
  }
  const every = Math.ceil(buckets.length / 15);
  buckets.forEach((b, i) => {
    let y = H - B;
    series.forEach((x, j) => {
      const h = (b.v[x] || 0) / max * (H - T - B);
      if (h > 0) { y -= h; g += `<rect x="${L + i * bw + bw * 0.12}" y="${y}" width="${bw * 0.76}" height="${h}" fill="${color(j)}"><title>${esc(b.label)} ${esc(x)}：${esc(money(b.v[x], s))}</title></rect>`; }
    });
    if (i % every === 0) g += `<text x="${L + i * bw + bw / 2}" y="${H - B + 16}" text-anchor="middle" font-size="11" fill="#666">${esc(b.label.length > 7 ? b.label.slice(5) : b.label)}</text>`;
  });
  const legend = series.map((x, j) => `<span class="lg"><i style="background:${color(j)}"></i>${esc(x)}</span>`).join("");
  return `<svg viewBox="0 0 ${W} ${H}" class="chart">${g}</svg><div class="legend">${legend}</div>`;
}

function svgHBars(rows, s) {
  const W = 900, rowH = 28, L = 210;
  const max = Math.max(...rows.map((r) => r.quota), 1);
  const total = rows.reduce((t, r) => t + r.quota, 0);
  let g = "";
  rows.forEach((r, i) => {
    const y = i * rowH + 4, w = r.quota / max * (W - L - 170);
    g += `<text x="${L - 8}" y="${y + 15}" text-anchor="end" font-size="12" fill="#333">${esc(r.keys[0])}</text><rect x="${L}" y="${y}" width="${Math.max(w, 1)}" height="18" rx="3" fill="${color(i)}"/><text x="${L + w + 6}" y="${y + 14}" font-size="12" fill="#555">${esc(money(r.quota, s))}　${pct(r.quota, total)}</text>`;
  });
  return `<svg viewBox="0 0 ${W} ${rows.length * rowH + 8}" class="chart">${g}</svg>`;
}

function svgHeat(recs, s) {
  const m = Array.from({ length: 7 }, () => Array(24).fill(0));
  for (const r of recs) if (r.ok) { const d = new Date(r.t * 1000); m[(d.getDay() + 6) % 7][d.getHours()] += r.quota; }
  const max = Math.max(...m.flat(), 1);
  const W = 900, L = 50, cw = (W - L - 10) / 24, ch = 26;
  let g = "";
  const names = ["周一", "周二", "周三", "周四", "周五", "周六", "周日"];
  m.forEach((row, i) => {
    g += `<text x="${L - 8}" y="${i * ch + 18}" text-anchor="end" font-size="12" fill="#555">${names[i]}</text>`;
    row.forEach((v, h) => {
      const a = v ? 0.12 + 0.88 * Math.sqrt(v / max) : 0;
      g += `<rect x="${L + h * cw + 1}" y="${i * ch + 2}" width="${cw - 2}" height="${ch - 4}" rx="3" fill="${v ? `rgba(79,107,237,${a.toFixed(3)})` : "#f3f4f6"}"><title>${names[i]} ${h}点：${esc(money(v, s))}</title></rect>`;
    });
  });
  for (let h = 0; h < 24; h += 2) g += `<text x="${L + h * cw + cw / 2}" y="${7 * ch + 14}" text-anchor="middle" font-size="11" fill="#888">${h}</text>`;
  return `<svg viewBox="0 0 ${W} ${7 * ch + 22}" class="chart">${g}</svg>`;
}

function htmlTable(rows, dims, s, detail) {
  const total = rows.reduce((t, r) => t + r.quota, 0);
  const head = [...dims.map((d) => DIMS[d].label), "调用", ...(detail ? ["失败", "输入", "缓存命中", "输出"] : ["Tokens"]), "花费", "占比", "平均每次", ...(detail ? ["平均耗时"] : [])];
  const body = rows.map((r) => [
    ...r.keys, r.n.toLocaleString("en-US"),
    ...(detail ? [r.fails || "-", tokens(r.in), r.in ? pct(r.cache, r.in) : "-", tokens(r.out)] : [tokens(r.tokens)]),
    money(r.quota, s), pct(r.quota, total), r.n ? money(r.quota / r.n, s) : "-", ...(detail ? [r.n ? `${(r.use / r.n).toFixed(1)}s` : "-"] : []),
  ]);
  return `<table><thead><tr>${head.map((h, i) => `<th${i >= dims.length ? ' class="r"' : ""}>${esc(h)}</th>`).join("")}</tr></thead><tbody>${body.map((r) => `<tr>${r.map((c, i) => `<td${i >= dims.length ? ' class="r"' : ""}>${esc(c)}</td>`).join("")}</tr>`).join("")}</tbody></table>`;
}

function reportHtml(x) {
  const { heading, s, total, calls, fails, days, inTok, cache, outTok, balanceQ, detail, recs, from, p, a } = x;
  const ok = recs.filter((r) => r.ok && r.n);
  const models = aggregate(recs, ["model"]);
  const td = timeDim({ start: from, end: p.end });
  const topModels = aggregate(ok, ["model"]).slice(0, 6).map((r) => r.keys[0]);
  const series = [...topModels, ...(models.length > topModels.length ? ["其他"] : [])];
  const bmap = new Map();
  for (const r of ok) {
    const k = DIMS[td].key(r), mk = topModels.includes(r.model) ? r.model : "其他";
    const b = bmap.get(k) ?? { label: k, v: {} };
    b.v[mk] = (b.v[mk] || 0) + r.quota;
    bmap.set(k, b);
  }
  const buckets = [...bmap.values()].sort((m, n) => m.label.localeCompare(n.label));
  const daily = total / days;
  const card = (t, v, sub = "") => `<div class="card"><div class="ct">${esc(t)}</div><div class="cv">${esc(v)}</div><div class="cs">${esc(sub)}</div></div>`;
  const sec = (t, body) => `<section><h2>${esc(t)}</h2>${body}</section>`;
  const top = detail ? ok.filter((r) => r.quota > 0).sort((m, n) => n.quota - m.quota).slice(0, 10) : [];
  const parts = [
    `<div class="cards">${[
      card("花费", money(total, s), `平均每次 ${calls ? money(total / calls, s) : "-"}`),
      card("调用次数", calls.toLocaleString("en-US"), detail ? `失败 ${fails} 次（${pct(fails, calls + fails)}）` : ""),
      detail ? card("输入 / 输出 tokens", `${tokens(inTok)} / ${tokens(outTok)}`, `输入缓存命中 ${pct(cache, inTok)}`) : card("Tokens", tokens(ok.reduce((t, r) => t + (r.tokens || 0), 0))),
      card("日均花费", money(daily, s), balanceQ !== null && daily > 0 ? `余额 ${money(balanceQ, s)}，约够 ${Math.floor(balanceQ / daily)} 天` : `按 ${days} 天算`),
    ].join("")}</div>`,
    sec("发现", `<ul class="find">${(x.findings.length ? x.findings : ["用法挺合理，没发现明显可以省钱的地方。"]).map((f) => `<li>${esc(f)}</li>`).join("")}</ul>`),
    buckets.length > 1 ? sec(`花费趋势（按${{ day: "天", week: "周", month: "月" }[td]}）`, svgStacked(buckets, series, s)) : "",
    sec("各模型花费", svgHBars(aggregate(ok, ["model"]).slice(0, 12), s) + htmlTable(models, ["model"], s, detail)),
    sec("什么时候用得多（颜色越深花费越多）", svgHeat(recs, s)),
    detail && cache + inTok > 0 ? sec("Token 构成", (() => {
      const parts2 = [["输入（没命中缓存）", inTok - cache, "#f08a24"], ["输入（命中缓存，单价低）", cache, "#2bb673"], ["输出", outTok, "#4f6bed"]];
      const sum = parts2.reduce((t, q) => t + q[1], 0) || 1;
      return `<div class="bar">${parts2.map((q) => `<span style="width:${(q[1] / sum * 100).toFixed(2)}%;background:${q[2]}" title="${esc(q[0])}"></span>`).join("")}</div><div class="legend">${parts2.map((q) => `<span class="lg"><i style="background:${q[2]}"></i>${esc(q[0])} ${tokens(q[1])}（${pct(q[1], sum)}）</span>`).join("")}</div>`;
    })()) : "",
    detail && a ? sec("按密钥", htmlTable(aggregate(recs, ["key"]), ["key"], s, true)) : "",
    detail && ok.some((r) => r.effort) ? sec("按思考强度", htmlTable(aggregate(recs, ["effort"]), ["effort"], s, true)) : "",
    sec(`按${{ day: "天", week: "周", month: "月" }[td]}`, htmlTable(aggregate(recs, [td]), [td], s, detail)),
    top.length ? sec("最贵的 10 次调用", `<table><thead><tr><th>时间</th><th>模型</th><th class="r">输入</th><th class="r">其中缓存</th><th class="r">输出</th><th class="r">耗时</th><th class="r">花费</th></tr></thead><tbody>${top.map((r) => `<tr><td>${esc(time(r.t))}</td><td>${esc(r.model)}${r.long ? "（长上下文）" : ""}</td><td class="r">${tokens(r.in)}</td><td class="r">${tokens(r.cache)}</td><td class="r">${tokens(r.out)}</td><td class="r">${r.use}s</td><td class="r">${esc(money(r.quota, s))}</td></tr>`).join("")}</tbody></table>`) : "",
  ];
  return `<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>${esc(heading)}</title>
<style>
body{font-family:-apple-system,BlinkMacSystemFont,"PingFang SC","Microsoft YaHei",sans-serif;background:#f6f7f9;color:#222;margin:0}
main{max-width:960px;margin:0 auto;padding:28px 20px 60px}
h1{font-size:22px;margin:0 0 4px}.sub{color:#888;font-size:13px;margin-bottom:20px}
.cards{display:grid;grid-template-columns:repeat(auto-fit,minmax(200px,1fr));gap:12px;margin-bottom:16px}
.card{background:#fff;border-radius:10px;padding:14px 16px;box-shadow:0 1px 2px rgba(0,0,0,.06)}
.ct{color:#888;font-size:13px}.cv{font-size:24px;font-weight:600;margin:4px 0}.cs{color:#666;font-size:12px}
section{background:#fff;border-radius:10px;padding:16px 18px;margin-bottom:16px;box-shadow:0 1px 2px rgba(0,0,0,.06)}
h2{font-size:16px;margin:0 0 12px}.chart{width:100%;height:auto;display:block}
.legend{display:flex;flex-wrap:wrap;gap:6px 16px;font-size:12px;color:#555;margin-top:8px}.lg i{display:inline-block;width:10px;height:10px;border-radius:2px;margin-right:5px;vertical-align:-1px}
table{width:100%;border-collapse:collapse;font-size:13px;margin-top:10px}th,td{padding:6px 8px;border-bottom:1px solid #eee;text-align:left;white-space:nowrap}th{color:#666;font-weight:500;background:#fafafa}.r{text-align:right}
.find{margin:0;padding-left:20px;line-height:1.7}.find li{margin-bottom:6px}
.bar{display:flex;height:22px;border-radius:6px;overflow:hidden}.bar span{display:block}
.foot{color:#999;font-size:12px;text-align:center}
section{overflow-x:auto}
</style></head><body><main>
<h1>${esc(heading)}</h1><div class="sub">Hopkit · 生成于 ${esc(time(now()))}${x.p && from > p.start + DAY ? ` · 最早一条记录在 ${esc(day(x.first))}` : ""}</div>
${parts.join("\n")}
<div class="foot">报告只保存在你的电脑上，不含 API 密钥。数据来自 ${esc(x.base)} 的使用日志。</div>
</main></body></html>`;
}

const PAGES = { wallet: ["/wallet", "充值页面"], usage: ["/usage-logs", "使用日志"], keys: ["/keys", "API 密钥管理"], security: ["/security", "安全与访问（访问令牌）"], dashboard: ["/dashboard", "数据看板"] };

function openPage(args) {
  const name = args[0] ?? "wallet";
  const page = PAGES[name];
  if (!page) fail(`不认识的页面 ${name}，可选：${Object.keys(PAGES).join("、")}`);
  const url = webOrigin(apiBase()) + page[0];
  showLink(url, openUrl(url), page[1]);
  if (name === "wallet") console.log("在页面上选金额和支付方式，点付款后扫码即可。没登录的话先登录。");
}

// ---- 充值 ----

async function topup(args) {
  const a = await needAccount(`在 ${TOOL} 里直接充值`);
  const s = await site(a.base);
  const amountArg = args.find((x) => /^\d+(\.\d+)?$/.test(x));
  const methodArg = args.find((x) => !x.startsWith("--") && x !== amountArg);
  const info = (await accountApi(a, "/api/user/topup/info")).data ?? {};
  const methods = (info.pay_methods ?? []).map((m) => m.type).filter((t) => METHODS[t]);
  const options = info.amount_options ?? [];
  const min = info.min_topup || 1;

  if (!info.enable_online_topup || !methods.length) fail(`本站暂时没有开放在线充值，请联系管理员，或打开 ${webOrigin(a.base)}/wallet 看看。`);
  if (!amountArg) {
    console.log(`请说明充值金额（元）。常用金额：${options.join("、")}；也可以是 ${min}～${MAX_TOPUP} 之间的整数。`);
    console.log(`支付方式：${methods.map((m) => `${METHODS[m]}（${m}）`).join("、")}`);
    process.exit(2);
  }
  const amount = Number(amountArg);
  if (!Number.isInteger(amount) || amount < min || amount > MAX_TOPUP) fail(`充值金额要是 ${min}～${MAX_TOPUP} 之间的整数（常用：${options.join("、")}）`);
  const method = methodArg ? METHOD_ALIAS[methodArg.toLowerCase()] : undefined;
  if (methodArg && !method) fail(`不认识的支付方式 ${methodArg}，可选：${methods.map((m) => `${m}（${METHODS[m]}）`).join("、")}`);
  if (!method) {
    console.log(`请说明用哪种方式付款：${methods.map((m) => `${METHODS[m]}（${m}）`).join("、")}`);
    process.exit(2);
  }
  if (!methods.includes(method)) fail(`本站目前不支持${METHODS[method]}，可选：${methods.map((m) => METHODS[m]).join("、")}`);

  const pay = (await accountApi(a, "/api/user/amount", { method: "POST", body: { amount } })).data;
  const quote = `充值 ${money(amount * s.qpu, s)}，应付 ¥${pay}，用${METHODS[method]}付款`;
  if (!flag(args, "--confirm")) {
    console.log(`待确认：${quote}`);
    console.log("请向用户确认金额和支付方式无误后，加上 --confirm 再运行一次，才会生成付款码。");
    return;
  }

  const r = await accountApi(a, "/api/user/pay", { method: "POST", body: { amount, payment_method: method } });
  if (!r?.url || !r?.data) fail("服务器没有返回付款信息，请稍后重试，或打开网页充值（open wallet）。");
  // 和网页上点「付款」一样把订单参数提交给支付网关，它会跳转到 /pay/{订单号} 付款码页面
  let res;
  try {
    res = await fetch(r.url, {
      method: "POST",
      redirect: "manual",
      headers: { "Content-Type": "application/x-www-form-urlencoded", "User-Agent": UA },
      body: new URLSearchParams(Object.fromEntries(Object.entries(r.data).map(([k, v]) => [k, String(v)]))),
      signal: AbortSignal.timeout(30_000),
    });
  } catch (e) {
    fail(`连不上支付网关（${e.cause?.code ?? e.message}），请稍后重试，或打开网页充值（open wallet）。`);
  }
  const loc = res.headers.get("location");
  if (res.status < 300 || res.status >= 400 || !loc) {
    const text = (await res.text().catch(() => "")).replace(/<[^>]+>/g, " ").replace(/\s+/g, " ").trim().slice(0, 200);
    fail(`支付网关没有生成订单（HTTP ${res.status}${text ? `：${text}` : ""}），请稍后重试，或打开网页充值（open wallet）。`);
  }
  const payUrl = new URL(loc, r.url).href;
  const order = {
    trade_no: r.data.out_trade_no, pay_url: payUrl, amount, money: pay, method, created_at: now(),
  };
  a.orders = [order, ...(a.orders ?? []).filter((o) => o.trade_no !== order.trade_no)].slice(0, 10);
  saveAccount(a);

  console.log(`✔ 已生成订单：${quote}`);
  console.log(`  订单号 ${order.trade_no}`);
  const code = method === "wxpay" ? await wxCodeUrl(payUrl) : null;
  showLink(payUrl, openUrl(payUrl), method === "wxpay" ? "微信付款码" : "支付宝付款页");
  if (code) {
    const rows = qrRows(code);
    console.log(`下面是微信付款码，用手机微信「扫一扫」扫码付款（2 小时内有效）。请把 <<<QR 和 QR>>> 之间的 ${rows.length} 行原样放进回复的 \`\`\`text 代码块里，一个字符都不要改，不要增删行，也不要加别的内容：`);
    console.log("<<<QR");
    console.log(rows.join("\n"));
    console.log("QR>>>");
    console.log("扫不出来的话，用浏览器里打开的付款页扫码，内容是一样的。");
  } else {
    console.log(method === "wxpay"
      ? "请用手机微信「扫一扫」扫描网页上的二维码付款（二维码 2 小时内有效）。"
      : "请在打开的支付宝页面上扫码或登录付款（2 小时内有效）。");
  }
  console.log(`付完后跟 ${TOOL} 说「付好了」，会帮你确认是否到账；网页也会自动显示支付结果。`);
}

// 微信付款链接（就是付款页二维码里的内容），拿不到时只用浏览器付款页
async function wxCodeUrl(payUrl) {
  try {
    const res = await fetch(`${payUrl.replace(/\/+$/, "")}/qr`, { headers: { "User-Agent": UA }, signal: AbortSignal.timeout(15_000) });
    const j = res.ok ? await res.json() : null;
    return j?.status === "pending" && typeof j.code_url === "string" && j.code_url.length <= 200 ? j.code_url : null;
  } catch { return null; }
}

// 用半块字符画二维码，一个字符是上下两个模块。字符画的是亮模块，在深色背景的终端里和手机屏幕上的二维码一样；
// 浅色背景下颜色反过来，微信也能扫。四周留 2 个模块的白边
function qrRows(text) {
  const qr = qrcode(0, "M");
  qr.addData(text, "Byte");
  qr.make();
  const n = qr.getModuleCount(), B = 2;
  const light = (r, c) => r < n + B && !(r >= 0 && c >= 0 && r < n && c < n && qr.isDark(r, c));
  const rows = [];
  for (let r = -B; r < n + B; r += 2) {
    let s = "";
    for (let c = -B; c < n + B; c++) {
      const a = light(r, c), b = light(r + 1, c);
      s += a && b ? "█" : a ? "▀" : b ? "▄" : " ";
    }
    rows.push(s);
  }
  return rows;
}

async function gatewayStatus(o) {
  try {
    const res = await fetch(`${o.pay_url.replace(/\/+$/, "")}/status`, { headers: { "User-Agent": UA }, signal: AbortSignal.timeout(15_000) });
    return res.ok ? (await res.json())?.status : null;
  } catch { return null; }
}

async function findTopup(a, tradeNo) {
  for (let p = 1; p <= 3; p++) {
    const d = (await accountApi(a, `/api/user/topup/self?p=${p}&page_size=20`)).data;
    const hit = d?.items?.find((x) => x.trade_no === tradeNo);
    if (hit || !d?.items?.length || p * 20 >= d.total) return hit ?? null;
  }
  return null;
}

async function topupStatus(args) {
  const a = await needAccount("查充值状态");
  const s = await site(a.base);
  const tradeNo = args.find((x) => !x.startsWith("--") && !/^\d+$/.test(x));
  const waitArg = flag(args, "--wait");
  const wait = waitArg === undefined ? 0 : Math.min(600, waitArg === true ? 90 : Number(waitArg) || 90);
  const o = tradeNo ? (a.orders ?? []).find((x) => x.trade_no === tradeNo) ?? { trade_no: tradeNo } : a.orders?.[0];
  if (!o) {
    const items = (await accountApi(a, "/api/user/topup/self?p=1&page_size=10")).data?.items ?? [];
    if (!items.length) { console.log("还没有充值记录。"); return; }
    return printTopups(items, s);
  }

  const deadline = Date.now() + wait * 1000;
  let rec, gw;
  for (;;) {
    rec = await findTopup(a, o.trade_no);
    if (rec?.status === "success") break;
    gw = o.pay_url ? await gatewayStatus(o) : null;
    if (gw === "expired" || gw === "closed" || rec?.status === "expired" || rec?.status === "failed" || Date.now() >= deadline) break;
    await new Promise((r) => setTimeout(r, 3000));
  }

  console.log(`订单 ${o.trade_no}${o.amount ? `（${money(o.amount * s.qpu, s)}，${METHODS[o.method] ?? ""}）` : ""}`);
  if (rec?.status === "success") {
    const u = (await accountApi(a, "/api/user/self")).data;
    console.log(`✔ 已到账（${time(rec.complete_time)}），当前余额 ${money(u.quota, s)}`);
  } else if (gw === "paid") {
    console.log("✔ 已付款，正在入账，一般几秒到一分钟。稍后再查一次（topup-status）。");
  } else if (gw === "expired" || gw === "closed" || rec?.status === "expired") {
    console.log("✘ 订单已过期或关闭，没有扣款。需要的话重新充值即可。");
  } else if (!rec) {
    console.log("⚠ 账户里没找到这个订单，可能付款页还没打开过。");
  } else {
    console.log(`… 还没付款（或付款结果还没传回来）。${wait ? `已等待 ${wait} 秒。` : ""}`);
    if (o.pay_url) console.log(`  付款页：${o.pay_url}`);
    console.log("  如果已经付了钱超过 5 分钟还没到账，请截图付款记录联系管理员，并附上订单号。");
  }
}

function printTopups(items, s) {
  const st = { success: "✔ 已到账", pending: "待支付", expired: "已过期", failed: "失败" };
  console.log("最近的充值记录：");
  console.log(table(
    ["时间", "充值", "实付", "方式", "状态", "订单号"],
    items.map((x) => [time(x.create_time), money(x.amount * s.qpu, s), `¥${fmtNum(x.money)}`, METHODS[x.payment_method] ?? x.payment_method, st[x.status] ?? x.status, x.trade_no]),
    [1, 2],
  ));
}

async function topups() {
  const a = await needAccount("查充值记录");
  const s = await site(a.base);
  const items = (await accountApi(a, "/api/user/topup/self?p=1&page_size=10")).data?.items ?? [];
  if (!items.length) { console.log("还没有充值记录。"); return; }
  printTopups(items, s);
}

// ---- 绑定 ----

async function readHidden(prompt) {
  const stdin = process.stdin;
  process.stdout.write(prompt);
  stdin.setRawMode(true);
  stdin.resume();
  stdin.setEncoding("utf-8");
  return new Promise((resolve) => {
    let s = "";
    const done = (v) => { stdin.setRawMode(false); stdin.pause(); stdin.removeListener("data", on); process.stdout.write("\n"); resolve(v); };
    const on = (chunk) => {
      for (const c of chunk) {
        if (c === "\r" || c === "\n") return done(s);
        if (c === "\u0003") { process.stdout.write("\n"); process.exit(130); }
        if (c === "\u007f" || c === "\b") s = s.slice(0, -1);
        else if (c >= " ") s += c;
      }
    };
    stdin.on("data", on);
  });
}

async function bind(args) {
  let token = args.find((x) => !x.startsWith("--"));
  const fromArg = Boolean(token);
  if (!token) {
    if (!process.stdin.isTTY) {
      fail(`bind 要在你自己的终端窗口里运行（需要粘贴令牌），不能在 ${TOOL} 对话里执行。\n\n${bindGuide()}`);
    }
    console.log(`在 ${webOrigin(apiBase())}/security 的「访问令牌」处创建令牌（权限勾选：${SCOPES.map((s) => s.label).join("、")}），复制后粘贴到这里。`);
    token = (await readHidden("访问令牌（输入时不显示）：")).trim();
  }
  token = token.replace(/^Bearer\s+/i, "").trim();
  if (!token) fail("没有输入令牌。");
  if (token.startsWith("sk-")) fail("这是 API 密钥（sk- 开头），不是访问令牌。访问令牌在「安全与访问 → 访问令牌」里创建，以 nap_ 开头。");
  if (!token.startsWith("nap_")) fail("访问令牌应以 nap_ 开头，请检查是否复制完整。");

  const base = apiBase();
  let u;
  try {
    u = (await request("/api/user/self", { auth: token, base })).data;
  } catch (e) {
    if (e.code === "ACCESS_TOKEN_SCOPE_DENIED") fail(`这个令牌没有勾选「个人资料 · 查看」，请重新创建。\n\n${bindGuide()}`);
    fail(`令牌验证失败：${e.message}`);
  }
  const missing = [];
  for (const sc of SCOPES.slice(1)) {
    try {
      await request(sc.path, { auth: token, base, method: sc.method, body: sc.body });
    } catch (e) {
      if (e.code === "ACCESS_TOKEN_SCOPE_DENIED") missing.push(sc);
      else fail(`令牌验证失败：${e.message}`);
    }
  }
  saveAccount({ base, token, username: u.username, user_id: u.id, bound_at: now(), orders: readAccount()?.orders ?? [] });
  // 手动绑定后不再自动换令牌；解除绑定（unbind）后恢复自动
  console.log(`✔ 已绑定账户 ${u.display_name || u.username}（${base}）`);
  console.log(`  令牌保存在 ${ACCOUNT}，只有你自己的系统账户能读。`);
  if (missing.length) {
    console.log(`⚠ 令牌缺少权限：${missing.map((m) => `${m.label}（${m.use}）`).join("、")}，这些功能用不了。需要的话在 ${webOrigin(base)}/security 重新创建令牌再绑定一次。`);
  }
  if (fromArg) console.log("提示：令牌写在了命令里，如果是在 ${TOOL} 对话里贴的，它会出现在聊天记录中。介意的话在网页上删掉这个令牌，重新创建后在自己的终端里运行 bind 粘贴。");
  console.log(`回到 ${TOOL} 说「查余额」试试。`);
}

function unbind() {
  const a = readAccount();
  if (!a && !existsSync(ACCOUNT)) { console.log("本来就没有绑定账户。"); return; }
  unlinkSync(ACCOUNT);
  console.log(`✔ 已删除本机保存的令牌（${ACCOUNT}）。`);
  if (a?.auto) {
    console.log("这是用 API 密钥自动换的令牌，下次查余额时会自动重新换一个。");
    console.log(`不想让 ${TOOL} 查看账户信息的话，在 ${webOrigin(a.base)}/security 的「访问令牌」里删掉名为「Codex 技能·…」的令牌即可（再用时还会自动创建）。`);
  } else {
    console.log(`令牌本身仍然有效，如果不再使用，请到 ${webOrigin(a?.base ?? apiBase())}/security 的「访问令牌」里删掉它。之后会改用 API 密钥自动连接账户。`);
  }
}

async function status() {
  const cx = codexConfig();
  const cxOk = Boolean(relayOrigin(cx.base_url));
  const cl = process.env.ANTHROPIC_BASE_URL;
  if (cx.provider || currentTool() === "codex") {
    console.log(`${cxOk ? "✔" : "✘"} Codex 接入：model_provider = ${cx.provider ?? "未设置"}，base_url = ${cx.base_url ?? "未设置"}`);
  }
  if (cl || currentTool() === "claude") {
    console.log(`${relayOrigin(cl) ? "✔" : "✘"} Claude Code 接入：ANTHROPIC_BASE_URL = ${cl ?? "未设置"}`);
  }
  const oc = Object.entries(opencodeConfig().provider || {}).map(([id, p]) => [id, p?.options?.baseURL]).filter(([, u]) => u);
  if (oc.length || currentTool() === "opencode") {
    const ok = oc.filter(([, u]) => relayOrigin(u));
    console.log(`${ok.length ? "✔" : "✘"} OpenCode 接入：${(ok.length ? ok : oc).map(([id, u]) => `${id} baseURL = ${u}`).join("；") || "opencode.json 里没有接本站的 provider"}`);
  }
  const wb = workbuddyModels().filter((m) => m?.url);
  if (wb.length || currentTool() === "workbuddy") {
    const ok = wb.filter((m) => relayOrigin(m.url));
    console.log(`${ok.length ? "✔" : "✘"} WorkBuddy 接入：${ok.length ? `models.json 里有 ${ok.length} 个接本站的模型（${relayOrigin(ok[0].url)}）` : "models.json 里没有接本站的模型"}`);
  }
  const ds = dshProviders();
  if (ds.length || currentTool() === "dsh") {
    const ok = ds.filter((p) => relayOrigin(p.baseURL));
    console.log(`${ok.length ? "✔" : "✘"} DeepSeek Harness 接入：${ok.length ? `有 ${ok.length} 个接本站的模型服务（${ok.map((p) => p.id).join("、")}，${relayOrigin(ok[0].baseURL)}）` : "「设置 → 模型」里没有接本站的模型服务"}`);
  }
  if (!FOUND) console.log(currentTool() === "workbuddy"
    ? `  WorkBuddy 还没接入 Hopkit，到技能库安装「WorkBuddy 接入 Hopkit」技能：${DEFAULT_BASE}/skills/`
    : currentTool() === "dsh"
      ? `  DeepSeek Harness 还没接入 Hopkit（或服务的 API 密钥没填），按使用指南在「设置 → 模型」里添加服务：${DEFAULT_BASE}/guide/#dsh`
      : `  ${TOOL} 还没接入 Hopkit，按使用指南接入：${DEFAULT_BASE}/guide/`);
  const k = await keyInfo();
  if (k?.error) console.log(`✘ API 密钥：${k.error}`);
  else if (k) console.log(`✔ API 密钥：找到了（${TOOL}，名称「${k.name}」${k.unlimited_quota ? "，不限额" : ""}）`);

  const a = await account();
  if (!a) {
    console.log(`· 账户连接：未连接。${noAccountHint()}只能查这个 API 密钥的用量；换成无限配额的密钥或手动绑定后可查余额、按天统计、扫码充值`);
    return;
  }
  try {
    const u = (await accountApi(a, "/api/user/self")).data;
    console.log(a.auto
      ? `✔ 账户连接：${u.display_name || u.username}（${a.base}，用 API 密钥自动连接，令牌 ${day(a.expires_at)} 到期前自动续）`
      : `✔ 账户连接：${u.display_name || u.username}（${a.base}，手动绑定于 ${time(a.bound_at)}）`);
  } catch (e) {
    console.log(`✘ 账户连接：${e.message}`);
    return;
  }
  const missing = [];
  for (const sc of SCOPES.slice(1)) {
    try { await request(sc.path, { auth: a.token, base: a.base, method: sc.method, body: sc.body }); } catch (e) { if (e.code === "ACCESS_TOKEN_SCOPE_DENIED") missing.push(sc); }
  }
  console.log(missing.length ? `⚠ 令牌缺少权限：${missing.map((m) => `${m.label}（${m.use}）`).join("、")}` : "✔ 令牌权限齐全");
}

const [cmd, ...rest] = process.argv.slice(2);
// 核验密钥（每天最多联网一次）、上报「已安装」、有新版本时在 stderr 提示；本脚本自己会报密钥的问题，这里出错不拦
const ONLINE = ["balance", "usage", "analyze", "recent", "topup", "topup-status", "topups", "bind", "status"];
if (ONLINE.includes(cmd)) await requireAccess().catch(() => {});
try {
  switch (cmd) {
    case "balance": await balance(); break;
    case "usage": await usage(rest); break;
    case "analyze": await analyze(rest); break;
    case "recent": await recent(rest); break;
    case "topup": await topup(rest); break;
    case "topup-status": await topupStatus(rest); break;
    case "topups": await topups(); break;
    case "open": openPage(rest); break;
    case "bind": await bind(rest); break;
    case "unbind": unbind(); break;
    case "status": await status(); break;
    default:
      console.log("用法：node zhiyan_account.mjs <命令>");
      console.log("  balance                         查余额（未绑定时只显示 API 密钥的用量）");
      console.log("  usage [--days N|--today|--yesterday|--month|--from 日期 --to 日期]");
      console.log("                                  统计花费，按模型、按天汇总（默认近 7 天）");
      console.log("  analyze [时段] [--by 维度[,维度]] [--model 模型] [--key 密钥名] [--report] [--csv] [--out 文件夹或文件]");
      console.log("                                  多维度用量分析（默认近 30 天）；维度：model day week month hour weekday key effort");
      console.log("  recent [条数]                   最近的调用明细（默认 20 条，最多 100）");
      console.log("  topup <金额> <wxpay|alipay>     生成付款码，先给出报价，加 --confirm 才真正下单");
      console.log("  topup-status [订单号] [--wait 秒] 查充值是否到账（默认查最近一笔）");
      console.log("  topups                          最近的充值记录");
      console.log("  open [wallet|usage|keys|security|dashboard]  在浏览器打开控制台页面");
      console.log("  bind                            手动绑定访问令牌（一般不需要，密钥有额度上限时才用）");
      console.log("  unbind                          删除本机保存的令牌");
      console.log("  status                          检查接入、密钥和账户连接状态");
      process.exit(cmd ? 1 : 0);
  }
} catch (e) {
  fail(e.message);
}
