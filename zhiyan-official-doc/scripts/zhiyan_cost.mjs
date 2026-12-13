#!/usr/bin/env node
// 技能的费用把关：Codex / Claude Code / OpenCode 要读很多文件之前粗估模型费用，超过 ¥10 或超过余额先请用户确认；做完报实际花费。
// 用法：node zhiyan_cost.mjs estimate <文件或文件夹...> [--model 模型名]   粗估费用，顺便记下当前用量
//       node zhiyan_cost.mjs spent                                          从上次 estimate 到现在花了多少
// 密钥只发给平台自己的域名，不打印、不落盘（快照里只存摘要和金额）。

import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import zlib from "node:zlib";
import crypto from "node:crypto";
import { DEFAULT_BASE, ENV_HOME, TOOL_NAMES, currentTool, findKey } from "./zhiyan_key.mjs";

const LIMIT = 10;
const SNAP = path.join(ENV_HOME, "cost.json");
const UA = "zhiyan-skill/1.0";

const TEXT_EXT = new Set([".txt", ".md", ".markdown", ".csv", ".tsv", ".json", ".jsonl", ".tex", ".bib", ".ris", ".nbib",
  ".enw", ".srt", ".vtt", ".log", ".yaml", ".yml", ".xml", ".html", ".htm", ".py", ".r", ".m", ".js", ".ts", ".sql", ".rtf"]);
const IMG_EXT = new Set([".png", ".jpg", ".jpeg", ".gif", ".webp", ".bmp", ".tif", ".tiff"]);
const OOXML = { ".docx": /^word\/(document|footnotes|endnotes)\.xml$/, ".pptx": /^ppt\/(slides\/slide\d+|notesSlides\/notesSlide\d+)\.xml$/,
  ".xlsx": /^xl\/(sharedStrings|worksheets\/sheet\d+)\.xml$/ };
const PDF_PAGE_TOKENS = 800;
const IMG_TOKENS = 1000;
const MAX_FILES = 5000;

async function getJson(url, key) {
  try {
    const res = await fetch(url, {
      headers: { Accept: "application/json", "User-Agent": UA, ...(key ? { Authorization: `Bearer ${key}` } : {}) },
      signal: AbortSignal.timeout(10_000),
    });
    return res.ok ? await res.json() : null;
  } catch { return null; }
}

async function account(found) {
  if (!found) return null;
  const d = (await getJson(found.base + "/zy/account/balance", found.key))?.data;
  return d && typeof d.balance === "number" ? d : null;
}

// ¥ / 百万 token：p 输入、c 输出、cr 读缓存。取标准档（上下文 27 万以内）
async function modelPrice(base, model) {
  const j = await getJson(base + "/api/pricing");
  const m = j?.data?.find((x) => x.model_name === model);
  if (!m) return null;
  const g = j.group_ratio?.default ?? 1;
  const expr = m.billing_expr || "";
  const coef = (v) => { const r = expr.match(new RegExp(`\\b${v}\\s*\\*\\s*([\\d.]+)`)); return r ? Number(r[1]) : null; };
  if (coef("p") != null) {
    const p = coef("p"), c = coef("c") ?? p * 4;
    return { p: p * g, c: c * g, cr: (coef("cr") ?? p / 10) * g };
  }
  if (m.quota_type === 0 && m.model_ratio) {
    const p = m.model_ratio * 2;
    return { p: p * g, c: p * (m.completion_ratio || 1) * g, cr: p / 10 * g };
  }
  return null;
}

// ---- 数文件里的 token：中文按 1 字 1 token，其余按 4 个字符 1 token ----

function textTokens(s) {
  const cjk = (s.match(/[　-鿿가-힯＀-￯]/g) || []).length;
  return Math.ceil(cjk + (s.length - cjk) / 4);
}

function zipTexts(buf, want) {
  const out = [];
  let eocd = -1;
  for (let i = buf.length - 22; i >= Math.max(0, buf.length - 66000); i--) {
    if (buf.readUInt32LE(i) === 0x06054b50) { eocd = i; break; }
  }
  if (eocd < 0) return null;
  let p = buf.readUInt32LE(eocd + 16);
  const n = buf.readUInt16LE(eocd + 10);
  for (let k = 0; k < n && p + 46 <= buf.length; k++) {
    if (buf.readUInt32LE(p) !== 0x02014b50) break;
    const method = buf.readUInt16LE(p + 10), csize = buf.readUInt32LE(p + 20);
    const nlen = buf.readUInt16LE(p + 28), xlen = buf.readUInt16LE(p + 30), clen = buf.readUInt16LE(p + 32);
    const local = buf.readUInt32LE(p + 42);
    const name = buf.toString("utf-8", p + 46, p + 46 + nlen);
    p += 46 + nlen + xlen + clen;
    if (!want.test(name)) continue;
    const start = local + 30 + buf.readUInt16LE(local + 26) + buf.readUInt16LE(local + 28);
    const data = buf.subarray(start, start + csize);
    try { out.push((method === 8 ? zlib.inflateRawSync(data) : data).toString("utf-8")); } catch {}
  }
  return out;
}

function fileTokens(f, size) {
  const ext = path.extname(f).toLowerCase();
  if (TEXT_EXT.has(ext)) {
    if (size > 50e6) return { kind: "其他", tokens: Math.ceil(size / 3) };
    let s = fs.readFileSync(f, "utf-8");
    if (ext === ".html" || ext === ".htm" || ext === ".xml") s = s.replace(/<[^>]+>/g, " ");
    return { kind: "文字", tokens: textTokens(s) };
  }
  if (ext === ".pdf") {
    const s = fs.readFileSync(f).toString("latin1");
    let pages = (s.match(/\/Type\s*\/Page(?![a-zA-Z])/g) || []).length;
    if (!pages) { const c = s.match(/\/Count\s+(\d+)/g); pages = c ? Math.max(...c.map((x) => Number(x.split(/\s+/)[1]))) : 0; }
    if (!pages) pages = Math.max(1, Math.round(size / 60e3));
    return { kind: "PDF", tokens: pages * PDF_PAGE_TOKENS, pages };
  }
  if (OOXML[ext]) {
    const parts = zipTexts(fs.readFileSync(f), OOXML[ext]);
    if (parts) return { kind: { ".docx": "Word", ".pptx": "PPT", ".xlsx": "Excel" }[ext], tokens: textTokens(parts.join(" ").replace(/<[^>]+>/g, " ").replace(/\s+/g, " ")) };
  }
  if (IMG_EXT.has(ext)) return { kind: "图片", tokens: IMG_TOKENS };
  if ([".doc", ".ppt", ".xls", ".wps", ".odt", ".epub"].includes(ext)) return { kind: "其他", tokens: Math.ceil(size / 6) };
  return null;
}

function walk(p, acc) {
  let st;
  try { st = fs.statSync(p); } catch { acc.missing.push(p); return; }
  if (st.isDirectory()) {
    for (const e of fs.readdirSync(p).sort()) {
      if (e.startsWith(".") || e === "node_modules" || e === "__pycache__") continue;
      if (acc.files.length >= MAX_FILES) { acc.truncated = true; return; }
      walk(path.join(p, e), acc);
    }
  } else if (st.isFile()) acc.files.push([p, st.size]);
}

function yuan(x) { return x < 10 ? `¥${x.toFixed(2)}` : `¥${x.toFixed(1)}`; }
function wan(n) { return n >= 1e4 ? `${(n / 1e4).toFixed(1)} 万` : String(n); }

function digest(key) { return crypto.createHash("sha256").update("zhiyan-cost:" + key).digest("hex").slice(0, 32); }

async function estimate(args) {
  let model;
  const targets = [];
  for (let i = 0; i < args.length; i++) {
    if (args[i] === "--model") model = args[++i];
    else targets.push(args[i]);
  }
  if (!targets.length) { console.error("用法：node zhiyan_cost.mjs estimate <文件或文件夹...> [--model 模型名]"); process.exit(2); }
  const found = findKey();
  model ||= found?.model;
  const base = found?.base || DEFAULT_BASE;
  const tool = TOOL_NAMES[found?.tool || currentTool()];

  const acc = { files: [], missing: [] };
  for (const t of targets) walk(path.resolve(t.replace(/^~(?=$|[\\/])/, os.homedir())), acc);
  const kinds = {};
  let tokens = 0, pages = 0, skipped = 0;
  for (const [f, size] of acc.files) {
    let r = null;
    try { r = fileTokens(f, size); } catch {}
    if (!r) { skipped++; continue; }
    tokens += r.tokens;
    pages += r.pages || 0;
    kinds[r.kind] = (kinds[r.kind] || 0) + 1;
  }
  const [price, info] = await Promise.all([model ? modelPrice(base, model) : null, account(found)]);

  const desc = Object.entries(kinds).map(([k, n]) => `${k} ${n} 个` + (k === "PDF" ? `（共 ${pages} 页）` : "")).join("，");
  console.log(`文件 ${acc.files.length - skipped} 个${desc ? `（${desc}）` : ""}，内容约 ${wan(tokens)} tokens` +
    (skipped ? `；另有 ${skipped} 个文件类型认不出，没算进去` : "") + (acc.truncated ? `；文件太多，只数了前 ${MAX_FILES} 个` : ""));
  for (const m of acc.missing) console.log(`  找不到：${m}`);

  let hi = null;
  if (price) {
    // 系数按 Codex 实际会话校准（2026-10 文献表、质性编码；Claude Code 沿用）：文件内容大多按缓存价被反复带上，新读入和输出占少数
    const lo = tokens / 1e6 * (0.4 * price.p + 6 * price.cr + 0.03 * price.c);
    hi = tokens / 1e6 * (1.2 * price.p + 25 * price.cr + 0.1 * price.c);
    console.log(`预估 ${tool} 处理这些文件的费用：约 ${yuan(lo)}～${yuan(hi)}（模型 ${model}，按平台标价；这是预估，实际随对话轮数和输出长短变化，以 Hopkit 实际扣费为准）`);
  } else {
    console.log(model ? `查不到模型 ${model} 的价格，没法估算费用。` : `不知道 ${tool} 用的是哪个模型，没法估算费用（可以加 --model 模型名）。`);
  }
  const where = info?.scope === "key" ? "这个密钥剩余额度" : "账户余额";
  if (info) console.log(`${where}约 ${yuan(info.balance)}`);
  if (found && info) {
    try {
      fs.mkdirSync(path.dirname(SNAP), { recursive: true });
      fs.writeFileSync(SNAP, JSON.stringify({ h: digest(found.key), key_used: info.key_used, at: Date.now() }));
    } catch {}
  }

  if (hi == null) {
    console.log(`结论：估不出来。文件很多时（例如上百个、几千页），先告诉用户这次会花一些模型费用、问清范围再开始。`);
  } else if (info && info.balance < hi) {
    console.log(`结论：${where}可能不够。先把预估费用范围告诉用户（讲明是预估、实际以扣费为准）、建议先充值，用户同意后再开始；也可以先做一部分。`);
  } else if (hi > LIMIT) {
    console.log(`结论：预计最高超过 ¥${LIMIT}。先把预估费用范围告诉用户（讲明是预估、实际以扣费为准），用户同意后再开始；也可以建议先挑一部分做，或换便宜的模型。`);
  } else {
    console.log(`结论：预计不超过 ¥${LIMIT}，直接开始，不用问用户，顺带告诉用户预估范围（实际以扣费为准）。做完运行 spent 报实际花费。`);
  }
}

async function spent() {
  const found = findKey();
  let snap = null;
  try { snap = JSON.parse(fs.readFileSync(SNAP, "utf-8")); } catch {}
  const info = await account(found);
  if (!found || !info || !snap || snap.h !== digest(found.key)) {
    console.log("查不到这次的实际花费（没有先运行 estimate，或者连不上模型服务）。请以 Hopkit 控制台的使用日志为准。");
    return;
  }
  const d = Math.max(0, info.key_used - snap.key_used);
  const mins = Math.round((Date.now() - snap.at) / 60e3);
  console.log(`从 ${mins} 分钟前估算到现在，这个密钥花了 ${yuan(d)}（含这段时间 ${TOOL_NAMES[found.tool]} 的全部对话；同一个密钥在别的电脑、程序上用的也算在里面；平台记账有几秒延迟）。` +
    `${info.scope === "key" ? "这个密钥剩余额度" : "账户余额"}约 ${yuan(info.balance)}。`);
}

const [cmd, ...rest] = process.argv.slice(2);
if (cmd === "estimate") await estimate(rest);
else if (cmd === "spent") await spent();
else {
  console.log("用法：node zhiyan_cost.mjs estimate <文件或文件夹...> [--model 模型名]   粗估费用");
  console.log("      node zhiyan_cost.mjs spent                                          报实际花费");
  process.exit(cmd ? 2 : 0);
}
