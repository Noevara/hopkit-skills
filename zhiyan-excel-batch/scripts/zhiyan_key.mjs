// 技能找 API 密钥和环境目录：Codex、Claude Code、OpenCode、WorkBuddy、DeepSeek Harness 都认，先用当前所在工具的。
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
export const DSH_HOME = process.env.DSH_HOME?.trim() || path.join(os.homedir(), ".dsh");
// 从 Claude Code 的终端里打开 OpenCode 时两个变量都有，OpenCode 优先；WorkBuddy 不开沙箱时带 CODEBUDDY=1，沙箱里只有后几个。
// DeepSeek Harness 给每条命令带 DSH_SESSION_ID / DSH_SHELL，它可能是从别的工具的终端里启动的，所以最先看
const IN_WORKBUDDY = ["CODEBUDDY", "CODEBUDDY_HOST", "CODEBUDDY_SESSION_ID", "WORKBUDDY_CONFIG_DIR"].some((k) => process.env[k]);
const IN_DSH = Boolean(process.env.DSH_SESSION_ID || process.env.DSH_SHELL);
const CURRENT = IN_DSH ? "dsh" : process.env.OPENCODE ? "opencode" : process.env.CLAUDECODE ? "claude" : IN_WORKBUDDY ? "workbuddy" : "codex";
export const TOOL_NAMES = { codex: "Codex", claude: "Claude Code", opencode: "OpenCode", workbuddy: "WorkBuddy", dsh: "DeepSeek Harness" };
const TOOLS = ["codex", "claude", "opencode", "workbuddy", "dsh"];
const HOMES = { codex: CODEX_HOME, claude: CLAUDE_HOME, opencode: OPENCODE_HOME, workbuddy: WORKBUDDY_HOME, dsh: DSH_HOME };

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

// DeepSeek Harness 的配置和凭据文件是 YAML。只解析用得到的子集：块状和 {} [] 写法的映射、列表，引号字符串，| > 多行文本；
// !!js 表达式不求值，当作没写
function yamlScalar(s) {
  s = s.trim();
  if (!s || s === "~" || s === "null" || s.startsWith("!")) return null;
  if (s.startsWith('"')) { try { return JSON.parse(s); } catch { return s.slice(1, -1); } }
  if (s.startsWith("'")) return s.slice(1, -1).replace(/''/g, "'");
  if (s === "true" || s === "false") return s === "true";
  return /^-?\d+(\.\d+)?$/.test(s) ? Number(s) : s;
}

// 引号外的字符逐个交给 fn；fn 返回 true 就停，返回停下的位置
function scanOutsideQuotes(s, fn) {
  let q = null;
  for (let i = 0; i < s.length; i++) {
    const c = s[i];
    if (q) {
      if (q === '"' && c === "\\") i++;
      else if (c === q) { if (q === "'" && s[i + 1] === "'") i++; else q = null; }
    } else if (c === '"' || c === "'") q = c;
    else if (fn(c, i)) return i;
  }
  return -1;
}

const stripComment = (l) => { const i = scanOutsideQuotes(l, (c, j) => c === "#" && (j === 0 || /\s/.test(l[j - 1]))); return i < 0 ? l : l.slice(0, i); };
const bracketDepth = (s) => { let d = 0; scanOutsideQuotes(s, (c) => { d += "{[".includes(c) - "}]".includes(c); }); return d; };

function yamlFlow(s) {
  let i = 0;
  const ws = () => { while (i < s.length && /\s/.test(s[i])) i++; };
  const value = (key) => {
    ws();
    if (s[i] === "{" || s[i] === "[") {
      const map = s[i++] === "{", out = map ? {} : [];
      for (ws(); i < s.length && s[i] !== (map ? "}" : "]"); ws()) {
        if (s[i] === ",") { i++; continue; }
        if (!map) { out.push(value()); continue; }
        const k = value(true);
        ws();
        if (s[i] === ":") { i++; out[k] = value(); } else out[k] = null;
      }
      i++;
      return out;
    }
    const rest = s.slice(i);
    const end = scanOutsideQuotes(rest, (c, j) => ",]}".includes(c) || (key && c === ":" && /[\s,\]}]/.test(rest[j + 1] ?? " ")));
    const tok = end < 0 ? rest : rest.slice(0, end);
    i += tok.length;
    return yamlScalar(tok);
  };
  return value();
}

export function yamlParse(text) {
  const raw = text.replace(/^\uFEFF/, "").split(/\r?\n/);
  const lines = [];
  raw.forEach((r, n) => {
    const t = stripComment(r).replace(/\s+$/, "");
    if (t.trim() && !/^(---|\.\.\.)(\s|$)/.test(t) && !t.startsWith("%")) lines.push({ ind: t.length - t.trimStart().length, text: t.trim(), n });
  });
  let i = 0;
  const KEY = /^("(?:[^"\\]|\\.)*"|'(?:[^']|'')*'|[^\s"'{[\-#][^]*?|-[^\s][^]*?)\s*:(?:\s+([^]*))?$/;
  const isItem = (t) => /^-(\s|$)/.test(t);
  const inline = (v, ind) => {
    const tag = v.match(/^!\S*\s*/);
    if (tag) { if (v.length > tag[0].length) inline(v.slice(tag[0].length), ind); else while (i < lines.length && lines[i].ind > ind) i++; return null; }
    if (/^[|>][-+]?\d*$/.test(v)) {
      // 多行文本：原样取后面缩进更深的行（包括其中的空行和 # 开头的行）
      const from = lines[i - 1].n + 1;
      while (i < lines.length && lines[i].ind > ind) i++;
      const to = i < lines.length ? lines[i].n : raw.length;
      const body = raw.slice(from, to);
      while (body.length && !body[body.length - 1].trim()) body.pop();
      const cut = Math.min(...body.filter((l) => l.trim()).map((l) => l.length - l.trimStart().length));
      const rows = body.map((l) => l.slice(cut));
      const out = v[0] === ">" ? rows.join("\n").split(/\n(?=\n)|\n(?!\n)/).map((r) => r || "\n").join(" ").replace(/ ?\n ?/g, "\n") : rows.join("\n");
      return v.includes("-") ? out : out + "\n";
    }
    if (v[0] === "{" || v[0] === "[") {
      while (bracketDepth(v) > 0 && i < lines.length) v += " " + lines[i++].text;
      return yamlFlow(v);
    }
    return yamlScalar(v);
  };
  const node = (ind) => {
    if (i >= lines.length || lines[i].ind < ind) return null;
    ind = lines[i].ind;
    if (isItem(lines[i].text)) {
      const out = [];
      while (i < lines.length && lines[i].ind === ind && isItem(lines[i].text)) {
        const rest = lines[i].text.slice(1).trimStart();
        if (!rest) { i++; out.push(node(ind + 1)); }
        else if (KEY.test(rest)) {
          // 「- key: v」：把这一行当成更深一层映射的第一行
          lines[i] = { ...lines[i], ind: ind + lines[i].text.length - rest.length, text: rest };
          out.push(node(lines[i].ind));
        } else { i++; out.push(inline(rest, ind)); }
      }
      return out;
    }
    const out = {};
    while (i < lines.length && lines[i].ind === ind && !isItem(lines[i].text)) {
      const m = lines[i++].text.match(KEY);
      if (!m) continue;
      const k = String(yamlScalar(m[1]));
      if (m[2]) out[k] = inline(m[2], ind);
      else if (i < lines.length && (lines[i].ind > ind || (lines[i].ind === ind && isItem(lines[i].text)))) out[k] = node(lines[i].ind);
      else out[k] = null;
    }
    return out;
  };
  if (lines.length && /^[{[]/.test(lines[0].text)) return inline(lines[i++].text, -1);
  return node(0);
}

function readYaml(file) {
  try { return yamlParse(fs.readFileSync(file, "utf-8")); } catch { return null; }
}

// 和 DeepSeek Harness 一样按顺序叠：先 profile 目录里的 cordis.patch.yml，再 $DSH_HOME/cordis.patch.yml。
// 在它里面运行时只看当前 profile；不在时先看桌面版（desktop），再看其他 profile
function dshLayers() {
  const home = readYaml(path.join(DSH_HOME, "cordis.patch.yml"));
  let names = [];
  if (process.env.DSH_PROFILE) names = [process.env.DSH_PROFILE];
  else {
    try { names = fs.readdirSync(path.join(DSH_HOME, "profiles")).sort((a, b) => (b === "desktop") - (a === "desktop")); } catch {}
    if (!names.length) names = ["desktop"];
  }
  return names.map((n) => {
    const cfg = { providers: {}, defaults: {} };
    for (const layer of [readYaml(path.join(DSH_HOME, "profiles", n, "cordis.patch.yml")), home]) {
      for (const e of Array.isArray(layer) ? layer : []) {
        if (!e || typeof e !== "object" || e.disabled) continue;
        const c = e.config && typeof e.config === "object" ? e.config : {};
        if (e.id === "llm-pi-ai" && c.providers && typeof c.providers === "object") cfg.providers = merge(cfg.providers, c.providers);
        if (e.id === "agent-default-model") cfg.defaults = merge(cfg.defaults, c);
      }
    }
    return cfg;
  });
}

function dotenv(file) {
  const out = {};
  let text;
  try { text = fs.readFileSync(file, "utf-8"); } catch { return out; }
  for (const l of text.split(/\r?\n/)) {
    const m = l.match(/^\s*(?:export\s+)?([A-Za-z_][A-Za-z0-9_]*)\s*=\s*(.*?)\s*$/);
    if (m) out[m[1]] = m[2].replace(/^(['"])(.*)\1$/, "$2");
  }
  return out;
}

// 设置页存密钥时用的变量名：provider id 转大写、非字母数字换成 _，再加 _API_KEY
export const dshKeyRef = (id) => `${String(id).toUpperCase().replace(/[^A-Z0-9]+/g, "_")}_API_KEY`;

// DeepSeek Harness 里接到本站地址的自定义模型服务（llm-pi-ai 的 providers）
export function dshProviders() {
  const out = [];
  for (const cfg of dshLayers()) {
    for (const [id, p] of Object.entries(cfg.providers)) {
      if (p && typeof p === "object" && p.baseURL) out.push({ id, ...p, isDefault: cfg.defaults.provider === id, defaultModel: cfg.defaults.provider === id ? cfg.defaults.model : undefined });
    }
  }
  return out;
}

// 密钥和 DeepSeek Harness 自己的查找顺序一致：凭据文件 refs、启动时的环境变量、$DSH_HOME/.env。默认模型所在的服务优先
function dshKey() {
  const list = dshProviders().filter((p) => relayOrigin(p.baseURL)).sort((a, b) => b.isDefault - a.isDefault);
  if (!list.length) return null;
  const refs = readYaml(path.join(DSH_HOME, ".credentials.yaml"))?.refs || {};
  let env;
  for (const p of list) {
    const ref = typeof p.apiKeyEnv === "string" && p.apiKeyEnv ? p.apiKeyEnv : dshKeyRef(p.id);
    env ??= dotenv(path.join(DSH_HOME, ".env"));
    const key = [refs[ref], process.env[ref], env[ref]].find(isKey);
    if (key) return { key: key.trim(), base: relayOrigin(p.baseURL), tool: "dsh", model: p.defaultModel };
  }
  return null;
}

export function findKey() {
  const all = { codex: codexKey, claude: claudeKey, opencode: opencodeKey, workbuddy: workbuddyKey, dsh: dshKey };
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
