#!/usr/bin/env node
// 把 Hopkit 的对话模型加进 WorkBuddy：维护 WorkBuddy 配置目录下 models.json 里名称以「Hopkit · 」开头的条目。
// 用法：node workbuddy_models.mjs <status|add|sync|remove|uninstall> [模型 id 或系列名 …] [--key sk-…] [--replace] [--dry-run]
// 本技能的条目按 id + 名称前缀认（WorkBuddy 按 id 区分条目）；用户自己加的条目不改，同 id 冲突时要 --replace 才换。

import { chmodSync, copyFileSync, existsSync, mkdirSync, readFileSync, readdirSync, renameSync, unlinkSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import { gateOrExit } from "./zhiyan_gate.mjs";
import { CLAUDE_HOME, CODEX_HOME, DEFAULT_BASE, OPENCODE_HOME, TOOL_NAMES, WORKBUDDY_HOME, findKey, webOrigin } from "./zhiyan_key.mjs";

const PREFIX = "Hopkit · ";
const MODELS = join(WORKBUDDY_HOME, "models.json");
const IS_WIN = process.platform === "win32";
const DENIED = new Set(["EACCES", "EPERM", "EBUSY"]);

// ---- 模型清单：以平台的模型清单为准，连不上时用下面这份（2026-11 逐个实测过工具调用和思考档位；Claude Haiku 5.5、Fable 5.2 于 11-15 补测） ----

const ALL = ["low", "medium", "high", "xhigh", "max"];
const FAMILY = {
  gpt: { images: true, ctx: 272000 }, claude: { images: true, ctx: 200000 }, gemini: { images: true, ctx: 1000000 },
};
const BUILTIN = [
  ["gpt-6.1-sol", "GPT-6.1-Sol"], ["gpt-6-astra", "GPT-6-Astra"], ["gpt-6-sol", "GPT-6-Sol"], ["gpt-5.6-sol", "GPT-5.6-Sol"],
  ["gpt-6.1-terra", "GPT 6.1 Terra"], ["gpt-5.6-terra", "GPT-5.6-Terra"], ["gpt-5.5", "GPT-5.5"],
  ["claude-haiku-5-5", "Claude Haiku 5.5"], ["claude-haiku-4-5-20251001", "Claude Haiku 4.5"], ["claude-opus-5-5", "Claude Opus 5.5"], ["claude-opus-5", "Claude Opus 5"],
  ["claude-sonnet-5-5", "Claude Sonnet 5.5"], ["claude-sonnet-5", "Claude Sonnet 5"], ["claude-fable-5-2", "Claude Fable 5.2"], ["claude-fable-5", "Claude Fable 5"],
  ["claude-opus-4-8", "Claude Opus 4.8"], ["claude-opus-4-7", "Claude Opus 4.7"], ["claude-opus-4-6", "Claude Opus 4.6"],
  ["claude-sonnet-4-6", "Claude Sonnet 4.6"],
  ["gemini-3.1-pro-preview", "Gemini 3.1 Pro Preview"], ["gemini-4-argon", "Gemini 4 Argon"], ["gemini-3.5-flash-lite", "Gemini 3.5 Flash Lite"],
  ["gemini-3.8-flash", "Gemini 3.8 Flash"], ["gemini-3.7-flash", "Gemini 3.7 Flash"],
  ["kimi-k3.1-pro", "Kimi K3.1 Pro"], ["kimi-k2.7-code", "Kimi K2.7 Code"], ["kimi-k2.6", "Kimi K2.6"], ["kimi-k3", "Kimi K3"],
  ["deepseek-v4-pro", "DeepSeek V4 Pro"], ["deepseek-v4.1-flash", "DeepSeek V4.1 Flash"], ["deepseek-v4-flash", "DeepSeek V4 Flash"],
  ["glm-5.3-flashx", "GLM 5.3 Flashx"], ["glm-5.3-flash", "GLM 5.3 Flash"], ["glm-5.3", "GLM 5.3"], ["glm-5.2", "GLM 5.2"],
  ["qwen3.8-max", "Qwen 3.8 Max"], ["qwen3.6-plus", "Qwen 3.6 Plus"], ["qwen3.7-plus", "Qwen 3.7 Plus"], ["qwen3.6-flash", "Qwen 3.6 Flash"],
  ["MiniMax-M3.1-Flash", "MiniMax M3.1 Flash"], ["MiniMax-M3", "MiniMax M3"], ["MiniMax-M2.7", "MiniMax M2.7"], ["MiniMax-M2.5", "MiniMax M2.5"],
  ["grok-4.7", "Grok 4.7"], ["grok-4-fast-reasoning", "Grok 4 Fast Reasoning"], ["grok-4-1-fast-reasoning", "Grok 4.1 Fast Reasoning"],
  ["grok-4-fast-non-reasoning", "Grok 4 Fast Non Reasoning"], ["grok-4-1-fast-non-reasoning", "Grok 4.1 Fast Non Reasoning"], ["grok-3-mini", "Grok 3 Mini"],
  ["mimo-v2.6-pro-ultraspeed", "MiMo V2.6 Pro Ultraspeed"], ["mimo-v2.6-pro", "MiMo V2.6 Pro"], ["mimo-v2.6-flash", "MiMo V2.6 Flash"],
];
const TESTED = new Set(BUILTIN.map(([id]) => id));
// 实测不支持全部五档的（传了不支持的档位接口报 400）
const EFFORTS = {
  "kimi-k2.6": ["low", "medium", "high", "xhigh"],
  "kimi-k3": ["low", "high", "xhigh", "max"],
  "glm-5.3-flashx": ["low", "high", "xhigh", "max"],
  "glm-5.3-flash": ["low", "high", "max"],
  "glm-5.3": ["low", "high", "max"],
  "mimo-v2.6-pro-ultraspeed": ["low", "medium", "high", "max"],
  "mimo-v2.6-pro": ["low", "medium", "high", "max"],
  "mimo-v2.6-flash": ["low", "medium", "high", "max"],
};
for (const id of ["qwen3.6-plus", "qwen3.7-plus", "qwen3.6-flash", "grok-4.7", "grok-4-fast-reasoning", "grok-4-1-fast-reasoning", "grok-3-mini"]) {
  EFFORTS[id] = ["low", "medium", "high", "xhigh"];
}
const NO_REASONING = new Set(["grok-4-fast-non-reasoning", "grok-4-1-fast-non-reasoning"]);

const family = (id) => (String(id).toLowerCase().match(/^[a-z]+/) || [""])[0];

function def(id, name, images, ctx) {
  // 清单里新出现、还没实测过的模型只给所有模型都支持的 low、high 两档
  const efforts = NO_REASONING.has(id) ? [] : EFFORTS[id] || (TESTED.has(id) ? ALL : ["low", "high"]);
  return { id, name, images, ctx, efforts };
}

async function loadCatalog(base) {
  const url = process.env.ZHIYAN_CATALOG_URL || `${base}/guide/codex/zhiyan-models.json`;
  try {
    let j;
    if (url.startsWith("file:")) j = JSON.parse(readFileSync(fileURLToPath(url), "utf-8"));
    else {
      const r = await fetch(url, { headers: { Accept: "application/json", "User-Agent": "zhiyan-skill/1.0" }, signal: AbortSignal.timeout(10_000) });
      if (!r.ok) throw new Error(`HTTP ${r.status}`);
      j = await r.json();
    }
    const list = (Array.isArray(j?.models) ? j.models : []).filter((m) => typeof m?.slug === "string" && m.visibility !== "hide");
    if (list.length < 5) throw new Error("清单内容不对");
    return {
      online: true,
      defs: list.map((m) => def(m.slug, m.display_name || m.slug,
        Array.isArray(m.input_modalities) ? m.input_modalities.includes("image") : !!FAMILY[family(m.slug)]?.images,
        Number(m.context_window) || FAMILY[family(m.slug)]?.ctx || 128000)),
    };
  } catch (e) {
    return {
      online: false, reason: e.name === "TimeoutError" ? "超时" : e.cause?.code || e.message,
      defs: BUILTIN.map(([id, name]) => def(id, name, !!FAMILY[family(id)]?.images, FAMILY[family(id)]?.ctx || 128000)),
    };
  }
}

// ---- 参数 ----

const argv = process.argv.slice(2);
const cmd = argv[0] || "status";
const dryRun = argv.includes("--dry-run");
const replace = argv.includes("--replace");
let keyArg = null;
const targets = [];
for (let i = 1; i < argv.length; i++) {
  if (argv[i] === "--key") { keyArg = (argv[++i] || "").trim(); continue; }
  if (argv[i].startsWith("--")) continue;
  targets.push(...argv[i].split(/[,，、\s]+/).filter(Boolean));
}

function fail(msg, code = 1) { process.stderr.write(`错误：${msg}\n`); process.exit(code); }
const mask = (k) => (k && k.length > 10 ? `${k.slice(0, 5)}…${k.slice(-4)}` : "（无）");
function stamp() {
  const d = new Date(), p = (n) => String(n).padStart(2, "0");
  return `${d.getFullYear()}${p(d.getMonth() + 1)}${p(d.getDate())}-${p(d.getHours())}${p(d.getMinutes())}${p(d.getSeconds())}`;
}

// 模型 id（不分大小写，也接受带前缀的名称）或系列名（claude、deepseek 等）
function pick(defs, words) {
  if (!words.length) return defs;
  const out = [];
  for (const w of words) {
    const x = w.toLowerCase().startsWith(PREFIX.toLowerCase()) ? w.slice(PREFIX.length) : w;
    const hit = defs.filter((d) => d.id.toLowerCase() === x.toLowerCase() || d.name.toLowerCase() === x.toLowerCase());
    const fam = hit.length ? hit : defs.filter((d) => family(d.id) === x.toLowerCase());
    if (!fam.length) {
      const fams = [...new Set(defs.map((d) => family(d.id)))];
      fail(`「${w}」不在 Hopkit 的模型清单里。可以写模型 id（例如 ${defs[0].id}），或系列名：${fams.join("、")}`);
    }
    for (const d of fam) if (!out.includes(d)) out.push(d);
  }
  return out;
}

// ---- models.json ----

function load() {
  if (!existsSync(WORKBUDDY_HOME)) {
    fail(`没找到 WorkBuddy 的配置目录 ${WORKBUDDY_HOME}。请先安装并打开一次 WorkBuddy。（确定已经装了的话，可能是 AI 助手的沙箱读不到用户目录，请在允许读取的权限下重新运行）`);
  }
  let raw;
  try { raw = readFileSync(MODELS, "utf-8"); } catch (e) {
    if (e.code === "ENOENT") return { list: [], raw: null, wrap: null };
    if (DENIED.has(e.code)) fail(`读取 ${MODELS} 被拒绝（${e.code}），多半是 AI 助手的沙箱 / 权限限制，不是文件有问题。请在允许读写用户目录的权限下重新运行。没有做任何修改。`, 3);
    fail(`读取 ${MODELS} 失败（${e.code || e.message}），没有做任何修改。`);
  }
  let list;
  try { list = JSON.parse(raw.replace(/^\uFEFF/, "").trim() || "[]"); } catch (e) {
    fail(`${MODELS} 不是合法的 JSON（${e.message}）。为免弄坏配置，没有做任何修改；请在 WorkBuddy 的模型设置里重新保存一次，或用同目录下的 models.json.bak-… 备份恢复。`);
  }
  // WorkBuddy 认两种写法：直接是数组，或 { "models": [...] }
  let wrap = null;
  if (!Array.isArray(list)) {
    if (list && typeof list === "object" && Array.isArray(list.models)) { wrap = list; list = list.models; }
    else fail(`${MODELS} 的格式和预期不一样（应该是模型数组），没有做任何修改。`);
  }
  const ids = list.map((m) => m?.id).filter((x) => typeof x === "string");
  const dup = [...new Set(ids.filter((x, i) => ids.indexOf(x) !== i))];
  if (dup.length) console.log(`⚠ models.json 里有重复的 id：${dup.join("、")}。WorkBuddy 按 id 区分模型，建议在 WorkBuddy 里删掉多余的。`);
  return { list, raw, wrap };
}

function save(list, raw, wrap) {
  if (dryRun) { console.log("（--dry-run：只是预演，没有写入文件）"); return null; }
  const text = JSON.stringify(wrap ? { ...wrap, models: list } : list, null, 2) + "\n";
  mkdirSync(WORKBUDDY_HOME, { recursive: true });
  let backup = null;
  if (raw !== null) {
    backup = `${MODELS}.bak-${stamp()}`;
    for (let n = 2; existsSync(backup); n++) backup = `${MODELS}.bak-${stamp()}-${n}`;
    copyFileSync(MODELS, backup);
  }
  // 文件里有 API Key：和 WorkBuddy 自己写的一样只给本人读写
  const tmp = `${MODELS}.tmp-${process.pid}`;
  writeFileSync(tmp, text, { encoding: "utf-8", mode: 0o600 });
  JSON.parse(readFileSync(tmp, "utf-8"));
  renameSync(tmp, MODELS);
  if (!IS_WIN) try { chmodSync(MODELS, 0o600); if (backup) chmodSync(backup, 0o600); } catch {}
  try {
    const olds = readdirSync(WORKBUDDY_HOME).filter((f) => f.startsWith("models.json.bak-")).sort();
    for (const f of olds.slice(0, -5)) unlinkSync(join(WORKBUDDY_HOME, f));
  } catch {}
  return backup;
}

const isMine = (m) => typeof m?.name === "string" && m.name.startsWith(PREFIX);
const ownIdx = (list, id) => list.findIndex((m) => m?.id === id && isMine(m));
const byId = (list, id) => list.findIndex((m) => m?.id === id);

function entry(d, key, base) {
  const e = {
    id: d.id,
    name: PREFIX + d.name,
    vendor: "Custom",
    url: `${base}/v1/chat/completions`,
    apiKey: key,
    maxInputTokens: d.ctx,
    supportsToolCall: true,
    supportsImages: d.images,
    supportsReasoning: d.efforts.length > 0,
    useCustomProtocol: false,
  };
  if (e.supportsReasoning) e.reasoning = { supportedEfforts: d.efforts, defaultEffort: d.efforts.includes("medium") ? "medium" : "high" };
  return e;
}

// 和期望值不一样的字段（apiKey 只看有没有，内容另外比）
function diff(cur, want) {
  const out = [];
  for (const k of ["name", "vendor", "url", "maxInputTokens", "supportsToolCall", "supportsImages", "supportsReasoning", "useCustomProtocol"]) {
    if (cur[k] !== want[k]) out.push(k);
  }
  const effs = (e) => JSON.stringify([...(Array.isArray(e?.supportedEfforts) ? e.supportedEfforts : [])].sort());
  if (effs(cur.reasoning) !== effs(want.reasoning) || cur.reasoning?.defaultEffort !== want.reasoning?.defaultEffort) out.push("reasoning");
  if (!cur.apiKey) out.push("apiKey");
  return out;
}

// ---- Key ----

// 沙箱拦着读不到配置时，「没找到 Key」不可信
function blockedFiles() {
  const files = [join(CODEX_HOME, "config.toml"), join(CODEX_HOME, "auth.json"), join(CLAUDE_HOME, "settings.json"),
    join(OPENCODE_HOME, "opencode.json"), MODELS];
  return files.filter((f) => { try { readFileSync(f); return false; } catch (e) { return DENIED.has(e.code); } });
}

function keyFrom(found) {
  if (keyArg) return "命令行 --key";
  if (found.fromEnv) return "环境变量 ZHIYAN_API_KEY";
  if (found.tool === "workbuddy") return "WorkBuddy 里已接本站的模型";
  return `${TOOL_NAMES[found.tool]} 的接入配置`;
}

function noKey() {
  const blocked = blockedFiles();
  if (blocked.length) {
    console.log("⚠ 有配置文件读取被拒绝（多半是 AI 助手的沙箱 / 权限限制），这时找不到 Key 不代表用户没有：");
    for (const f of blocked) console.log(`  · ${f}`);
    console.log("请在允许读取用户目录的权限下重新运行同一条命令，不要据此让用户去复制 Key。");
    process.exit(3);
  }
  console.log(`没找到 Hopkit 的 API Key：本机的 Codex、Claude Code、OpenCode、WorkBuddy 都没有接入 Hopkit。没有做任何修改。`);
  console.log(`请用户登录 ${DEFAULT_BASE}/keys 复制一个 Key（以 sk- 开头），然后加上 --key <Key> 再运行一次。`);
  process.exit(2);
}

// 返回 { key, base, from }；add / sync 在这里核验账号（Key 无效、连不上时退出）
async function useKey() {
  if (keyArg !== null) {
    if (!/^sk-\S{8,}$/.test(keyArg)) fail(`--key 的格式不对：Hopkit 的 Key 以 sk- 开头。请到 ${DEFAULT_BASE}/keys 复制完整的 Key。`);
    process.env.ZHIYAN_API_KEY = keyArg;
  }
  const found = findKey();
  if (!found) noKey();
  await gateOrExit();
  return { key: found.key, base: found.base, from: keyFrom(found) };
}

// ---- 命令 ----

function restartTip(names) {
  console.log("");
  console.log("👉 接下来这样用：");
  console.log(`  1. 在 WorkBuddy 选模型的地方，找名字以「${PREFIX.trim()}」开头的${names.length ? `（例如「${names[0]}」）` : ""}，选中即可（WorkBuddy 几秒内会自动读到，一般不用重启）`);
  console.log(`  2. 列表里还没出现的话，完全退出 WorkBuddy 再打开：${IS_WIN ? "右下角托盘图标上右键「退出」（只关窗口不够）" : "按 ⌘Q 或菜单栏「WorkBuddy → 退出」（只关窗口不够）"}`);
  console.log("  3. 发一句话试试；报 401 说明 Key 失效了，换了 Key 后说「WorkBuddy 换了 Key 更新一下」");
  console.log(`  不同模型价格差别很大，先在 ${webOrigin(DEFAULT_BASE)}/pricing 看一眼单价再选。`);
}

async function status() {
  const { list } = load();
  const found = keyArg ? null : findKey();
  console.log(`配置文件：${MODELS}${existsSync(MODELS) ? "" : "（还没有，添加时会新建）"}`);
  if (found) console.log(`Key：${mask(found.key)}（来自 ${keyFrom(found)}，接口地址 ${found.base}）`);
  else {
    const blocked = blockedFiles();
    console.log(blocked.length
      ? `Key：有配置文件读取被拒绝（沙箱 / 权限限制），请允许读取用户目录后重新运行：${blocked.join("、")}`
      : `Key：本机没有接入 Hopkit 的工具，添加时要用户提供 Key（${DEFAULT_BASE}/keys 复制，加 --key）`);
  }
  const cat = await loadCatalog(found?.base || DEFAULT_BASE);
  if (!cat.online) console.log(`（没连上服务器取最新模型清单：${cat.reason}，下面按技能自带的清单）`);
  const mine = list.filter(isMine);
  const groups = {};
  let have = 0, stale = 0, clash = 0;
  for (const d of cat.defs) {
    const cur = mine.find((m) => m.id === d.id);
    let mark = "·";
    if (cur) {
      have++;
      const ch = diff(cur, entry(d, "x", found?.base || new URL(cur.url || DEFAULT_BASE).origin)).filter((k) => k !== "url");
      if (ch.length || (found && cur.apiKey !== found.key)) { mark = "~"; stale++; } else mark = "✔";
    } else if (byId(list, d.id) >= 0) { mark = "!"; clash++; }
    (groups[family(d.id)] ??= []).push(`${mark}${d.id}`);
  }
  console.log("");
  console.log(`Hopkit 可用于对话的模型 ${cat.defs.length} 个，已加进 WorkBuddy ${have} 个（✔ 已添加，· 未添加，~ 已添加但和当前配置或 Key 不一致，! 已有同 id 的其他条目）：`);
  for (const [f, xs] of Object.entries(groups)) console.log(`  ${f.padEnd(9)} ${xs.join("  ")}`);
  if (stale) console.log(`有 ${stale} 个和当前配置不一致，可以用 sync 更新。`);
  if (clash) console.log(`有 ${clash} 个 id 和用户自己加的条目重复，add 会跳过；要换成 Hopkit 的配置需要用户同意后加 --replace。`);
  const extra = mine.filter((m) => !cat.defs.some((d) => d.id === m.id));
  if (extra.length) {
    console.log(`名称带「${PREFIX.trim()}」但${cat.online ? "已经下线" : "不在清单里"}的：${extra.map((m) => m.id).join("、")}${cat.online ? "（sync 会删掉）" : ""}`);
  }
  const others = list.filter((m) => !isMine(m));
  if (others.length) console.log(`其他条目 ${others.length} 个（不是本技能加的，不会改动）：${others.map((m) => m?.name || m?.id).join("、")}`);
}

async function add(update) {
  const { list, raw, wrap } = load();
  const { key, base, from } = await useKey();
  console.log(`Key：${mask(key)}（来自 ${from}，已核验），接口地址 ${base}`);
  const cat = await loadCatalog(base);
  if (!cat.online) console.log(`（没连上服务器取最新模型清单：${cat.reason}，先按技能自带的清单）`);
  const defs = pick(cat.defs, targets);
  let added = 0, updated = 0, kept = 0, replaced = 0, skipped = 0, removed = 0;
  for (const d of defs) {
    const want = entry(d, key, base);
    const i = ownIdx(list, d.id), j = byId(list, d.id);
    if (i < 0 && j >= 0) {
      const other = list[j];
      if (!replace) { skipped++; console.log(`  ! 跳过 ${d.id}：已有同 id 的「${other?.name || d.id}」（不是本技能加的）`); continue; }
      list[j] = { ...other, ...want };
      replaced++;
      console.log(`  ~ 替换「${other?.name || d.id}」为「${want.name}」`);
      continue;
    }
    if (i < 0) { list.push(want); added++; console.log(`  + 新增「${want.name}」`); continue; }
    if (!update) { kept++; continue; }
    const ch = diff(list[i], want);
    if (list[i].apiKey !== key && !ch.includes("apiKey")) ch.push("apiKey");
    if (!ch.length) { kept++; continue; }
    list[i] = { ...list[i], ...want };   // 保留 WorkBuddy 自己加的其他字段
    updated++;
    console.log(`  ~ 更新「${want.name}」（${ch.join("、")}）`);
  }
  // 服务器清单里已经下线的：只在不带模型参数的 sync、并且拿到了最新清单时删
  if (update && cat.online && !targets.length) {
    for (let i = list.length - 1; i >= 0; i--) {
      const m = list[i];
      if (!isMine(m) || cat.defs.some((d) => d.id === m.id)) continue;
      console.log(`  - 删除已下线的「${m.name}」`);
      list.splice(i, 1);
      removed++;
    }
  }
  if (kept) console.log(`  = ${kept} 个已有且不用改`);
  if (skipped) console.log(`  有 ${skipped} 个 id 和用户自己加的条目重复，跳过了；要换成 Hopkit 的配置，先问用户，同意后加 --replace 再运行。`);
  if (!added && !updated && !replaced && !removed) { console.log("没有需要改动的。"); return; }
  const b = save(list, raw, wrap);
  console.log(`${dryRun ? "预演" : "完成"}：新增 ${added} 个，更新 ${updated} 个${replaced ? `，替换 ${replaced} 个` : ""}${removed ? `，删除已下线 ${removed} 个` : ""}。${b ? `原文件备份为 ${b}` : ""}`);
  if (!dryRun) restartTip(list.filter(isMine).map((m) => m.name));
}

function remove(all) {
  const { list, raw, wrap } = load();
  let ids;
  if (all) ids = list.filter(isMine).map((m) => m.id);
  else {
    if (!targets.length) fail("要删除哪些？写模型 id 或系列名，例如 remove grok mimo；全部删除用 uninstall");
    const mineDefs = list.filter(isMine).map((m) => ({ id: m.id, name: m.name.slice(PREFIX.length) }));
    ids = [];
    for (const t of targets) {
      const x = t.toLowerCase().startsWith(PREFIX.toLowerCase()) ? t.slice(PREFIX.length) : t;
      const hit = mineDefs.filter((d) => d.id.toLowerCase() === x.toLowerCase() || d.name.toLowerCase() === x.toLowerCase() || family(d.id) === x.toLowerCase());
      if (hit.length) ids.push(...hit.map((d) => d.id));
      else {
        const other = list.find((m) => m?.id?.toLowerCase() === x.toLowerCase());
        console.log(other ? `  · ${t}：有这个 id 的「${other.name || other.id}」，但不是本技能加的，没有删（要删请在 WorkBuddy 的模型设置里操作）` : `  · ${t}：本来就没有`);
      }
    }
  }
  const keep = [], gone = [];
  for (const m of list) (isMine(m) && ids.includes(m.id) ? gone : keep).push(m);
  if (!gone.length) { console.log("没有需要删除的。"); return; }
  for (const g of gone) console.log(`  - 删除「${g.name}」`);
  const b = save(keep, raw, wrap);
  console.log(`${dryRun ? "预演" : "完成"}：删除 ${gone.length} 个，其他 ${keep.length} 个条目保留。${b ? `原文件备份为 ${b}` : ""}`);
  if (!dryRun) console.log(`WorkBuddy 正在用被删的模型时，请在选模型的地方换一个；列表没变的话完全退出 WorkBuddy 再打开。`);
}

switch (cmd) {
  case "status": await status(); break;
  case "add": await add(false); break;
  case "sync": await add(true); break;
  case "remove": remove(false); break;
  case "uninstall": remove(true); break;
  default: fail(`未知命令 ${cmd}。可用：status / add / sync / remove / uninstall`);
}
