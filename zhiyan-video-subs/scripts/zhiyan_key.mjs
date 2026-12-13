// 技能找 API 密钥和环境目录：Codex、Claude Code、OpenCode、WorkBuddy 都认，先用当前所在工具的。
// 密钥只认接到本站地址上的那一把（官方或别家服务的密钥不会发给本站），不打印、不落盘。

import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import crypto from "node:crypto";

export const DEFAULT_BASE = new URL("https://hopkit.ai/v1").origin;
// 本站接入地址的摘要（清单和算法见 skills/build.py），只认这些地址才发送密钥
const RELAY_HOST_HASHES = new Set(["8de64b9334afcb25", "1eaba668ecb1eefb", "99ca21d7655aadae", "5fe3484d0494d82a", "49bd01165e73e582", "9e4a519c5aec2311"]);
const hostHash = (host) => crypto.createHash("sha256").update("zhiyan-relay:" + host).digest("hex").slice(0, 16);
const isRelayHost = (host) => RELAY_HOST_HASHES.has(hostHash(host));
// 其中只转接口、不放网页的入口，给用户看的网页链接换成默认地址
const API_ONLY_HASHES = new Set(["9e4a519c5aec2311"]);

export const CODEX_HOME = process.env.CODEX_HOME || path.join(os.homedir(), ".codex");
export const CLAUDE_HOME = process.env.CLAUDE_CONFIG_DIR || path.join(os.homedir(), ".claude");
// OpenCode 的目录按 XDG 规则，Windows 上也是 ~/.config、~/.local/share
export const OPENCODE_HOME = path.join(process.env.XDG_CONFIG_HOME || path.join(os.homedir(), ".config"), "opencode");
const OPENCODE_DATA = path.join(process.env.XDG_DATA_HOME || path.join(os.homedir(), ".local", "share"), "opencode");
// WorkBuddy 的自定义模型（目录查找顺序和 WorkBuddy 自己一致）
export const WORKBUDDY_HOME = process.env.WORKBUDDY_CONFIG_DIR?.trim() || process.env.CODEBUDDY_CONFIG_DIR?.trim() || path.join(os.homedir(), ".workbuddy");
// 从 Claude Code 的终端里打开 OpenCode 时两个变量都有，OpenCode 优先；WorkBuddy 不开沙箱时带 CODEBUDDY=1，沙箱里只有后几个
const IN_WORKBUDDY = ["CODEBUDDY", "CODEBUDDY_HOST", "CODEBUDDY_SESSION_ID", "WORKBUDDY_CONFIG_DIR"].some((k) => process.env[k]);
const CURRENT = process.env.OPENCODE ? "opencode" : process.env.CLAUDECODE ? "claude" : IN_WORKBUDDY ? "workbuddy" : "codex";
export const TOOL_NAMES = { codex: "Codex", claude: "Claude Code", opencode: "OpenCode", workbuddy: "WorkBuddy" };
const TOOLS = ["codex", "claude", "opencode", "workbuddy"];
const HOMES = { codex: CODEX_HOME, claude: CLAUDE_HOME, opencode: OPENCODE_HOME, workbuddy: WORKBUDDY_HOME };

// 已经有环境目录就接着用（装了几个工具的共用一份）；都没有时放在当前工具的目录下
export const ENV_HOME = (() => {
  if (process.env.ZHIYAN_ENV_HOME) return process.env.ZHIYAN_ENV_HOME;
  const env = (t) => path.join(HOMES[t], "zhiyan-env");
  const have = TOOLS.find((t) => fs.existsSync(env(t)));
  if (have) return env(have);
  if (CURRENT === "codex" && !fs.existsSync(CODEX_HOME)) {
    const other = TOOLS.slice(1).find((t) => fs.existsSync(HOMES[t]));
    if (other) return env(other);
  }
  return env(CURRENT);
})();

export function relayOrigin(url) {
  try {
    const u = new URL(url);
    return isRelayHost(u.hostname) ? u.origin : null;
  } catch { return null; }
}

export function webOrigin(base) {
  try {
    const u = new URL(base);
    return API_ONLY_HASHES.has(hostHash(u.hostname)) ? DEFAULT_BASE : u.origin;
  } catch { return DEFAULT_BASE; }
}

function isKey(k) { return typeof k === "string" && /^sk-\S{8,}$/.test(k.trim()); }

export function codexConfig() {
  let text;
  try { text = fs.readFileSync(path.join(CODEX_HOME, "config.toml"), "utf-8"); } catch { return {}; }
  let table = null, provider, model;
  const tables = {};
  for (const raw of text.split(/\r?\n/)) {
    const t = raw.trim();
    const h = t.match(/^\[\s*([^\[\]]+?)\s*\]\s*(#.*)?$/);
    if (h) { table = h[1].replace(/"/g, ""); continue; }
    const kv = t.match(/^([A-Za-z0-9_-]+)\s*=\s*["']([^"']*)["']/);
    if (!kv) continue;
    if (table === null && kv[1] === "model_provider") provider = kv[2];
    if (table === null && kv[1] === "model") model = kv[2];
    const m = table?.match(/^model_providers\.(.+)$/);
    if (m) (tables[m[1]] ??= {})[kv[1]] = kv[2];
  }
  return { model, provider, ...(provider ? tables[provider] : {}) };
}

function codexKey() {
  const cfg = codexConfig();
  const base = relayOrigin(cfg.base_url);
  if (!base) return null;
  const c = [];
  if (cfg.env_key) c.push(process.env[cfg.env_key]);
  try { c.push(JSON.parse(fs.readFileSync(path.join(CODEX_HOME, "auth.json"), "utf-8"))?.OPENAI_API_KEY); } catch {}
  c.push(process.env.OPENAI_API_KEY);
  const key = c.find(isKey);
  return key ? { key: key.trim(), base, tool: "codex", model: cfg.model } : null;
}

function claudeSettings() {
  try { return JSON.parse(fs.readFileSync(path.join(CLAUDE_HOME, "settings.json"), "utf-8")) || {}; } catch { return {}; }
}

// Claude Code 在会话里把 settings.json 的 env 导出成环境变量；定时任务等不在会话里时再读 settings.json
function claudeKey() {
  const s = claudeSettings();
  for (const src of [process.env, s.env || {}]) {
    const base = relayOrigin(src.ANTHROPIC_BASE_URL);
    const key = base && [src.ANTHROPIC_AUTH_TOKEN, src.ANTHROPIC_API_KEY].find(isKey);
    if (key) return { key: key.trim(), base, tool: "claude", model: src.ANTHROPIC_MODEL || s.model };
  }
  return null;
}

// opencode.json 允许注释和末尾逗号（jsonc）；跳过字符串里的 //，例如网址
function parseJsonc(text) {
  let out = "", i = 0;
  while (i < text.length) {
    const ch = text[i];
    if (ch === '"') {
      const m = text.slice(i).match(/^"(?:[^"\\]|\\.)*"/s);
      const s = m ? m[0] : text.slice(i);
      out += s; i += s.length;
    } else if (text.startsWith("//", i)) {
      while (i < text.length && text[i] !== "\n") i++;
    } else if (text.startsWith("/*", i)) {
      const e = text.indexOf("*/", i + 2);
      i = e < 0 ? text.length : e + 2;
    } else { out += ch; i++; }
  }
  return JSON.parse(out.replace(/,(\s*[}\]])/g, "$1"));
}

function readOpencode(text) {
  try {
    text = text.replace(/\{env:([^}]+)\}/g, (_, v) => JSON.stringify(process.env[v.trim()] || "").slice(1, -1));
    const j = parseJsonc(text);
    return j && typeof j === "object" ? j : null;
  } catch { return null; }
}

function merge(a, b) {
  const isObj = (v) => v && typeof v === "object" && !Array.isArray(v);
  if (!isObj(a) || !isObj(b)) return b;
  const r = { ...a };
  for (const [k, v] of Object.entries(b)) r[k] = k in a ? merge(a[k], v) : v;
  return r;
}

// 和 OpenCode 一样从低到高合并：全局配置、OPENCODE_CONFIG、当前目录往上的项目配置、OPENCODE_CONFIG_DIR、OPENCODE_CONFIG_CONTENT
export function opencodeConfig() {
  const files = ["config.json", "opencode.json", "opencode.jsonc"].map((f) => path.join(OPENCODE_HOME, f));
  if (process.env.OPENCODE_CONFIG) files.push(process.env.OPENCODE_CONFIG);
  const dirs = [];
  for (let d = process.cwd(); ; d = path.dirname(d)) {
    dirs.unshift(d);
    if (path.dirname(d) === d) break;
  }
  for (const d of dirs) for (const sub of ["", ".opencode"]) for (const f of ["opencode.json", "opencode.jsonc"]) files.push(path.join(d, sub, f));
  if (process.env.OPENCODE_CONFIG_DIR) for (const f of ["opencode.json", "opencode.jsonc"]) files.push(path.join(process.env.OPENCODE_CONFIG_DIR, f));
  let cfg = {};
  for (const f of [...new Set(files)]) {
    let text;
    try { text = fs.readFileSync(f, "utf-8"); } catch { continue; }
    const j = readOpencode(text);
    if (j) cfg = merge(cfg, j);
  }
  if (process.env.OPENCODE_CONFIG_CONTENT) cfg = merge(cfg, readOpencode(process.env.OPENCODE_CONFIG_CONTENT) || {});
  return cfg;
}

function opencodeAuth() {
  try { return JSON.parse(process.env.OPENCODE_AUTH_CONTENT || fs.readFileSync(path.join(OPENCODE_DATA, "auth.json"), "utf-8")) || {}; } catch { return {}; }
}

// 用接到本站的 provider：默认模型所在的优先；密钥写在 options.apiKey，或用 opencode auth login 存在 auth.json
function opencodeKey() {
  const cfg = opencodeConfig();
  const providers = cfg.provider && typeof cfg.provider === "object" ? cfg.provider : {};
  const [mp, ...rest] = typeof cfg.model === "string" ? cfg.model.split("/") : [];
  const ids = Object.keys(providers).sort((a, b) => (b === mp) - (a === mp));
  let auth;
  for (const id of ids) {
    const base = relayOrigin(providers[id]?.options?.baseURL);
    if (!base) continue;
    auth ??= opencodeAuth();
    const a = auth[id];
    const key = [providers[id].options.apiKey, a?.type === "api" ? a.key : null].find(isKey);
    if (key) return { key: key.trim(), base, tool: "opencode", model: id === mp ? rest.join("/") : undefined };
  }
  return null;
}

// WorkBuddy 的 models.json 里的全部自定义模型
export function workbuddyModels() {
  let j;
  try { j = JSON.parse(fs.readFileSync(path.join(WORKBUDDY_HOME, "models.json"), "utf-8").replace(/^\uFEFF/, "")); } catch { return []; }
  return Array.isArray(j) ? j : Array.isArray(j?.models) ? j.models : [];
}

// 只用接到本站地址的条目
function workbuddyKey() {
  for (const m of workbuddyModels()) {
    const base = relayOrigin(m?.url);
    if (base && isKey(m.apiKey)) return { key: m.apiKey.trim(), base, tool: "workbuddy", model: m.id };
  }
  return null;
}

export function findKey() {
  const all = { codex: codexKey, claude: claudeKey, opencode: opencodeKey, workbuddy: workbuddyKey };
  const order = [CURRENT, ...TOOLS.filter((t) => t !== CURRENT)].map((t) => all[t]);
  if (isKey(process.env.ZHIYAN_API_KEY)) {
    let tool = null;
    for (const f of order) if ((tool = f())) break;
    return { key: process.env.ZHIYAN_API_KEY.trim(), base: relayOrigin(process.env.ZHIYAN_BASE_URL) || tool?.base || DEFAULT_BASE,
      tool: tool?.tool || CURRENT, model: tool?.model, fromEnv: true };
  }
  for (const f of order) {
    const r = f();
    if (r) return r;
  }
  return null;
}

export function currentTool() { return CURRENT; }
