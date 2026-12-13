#!/usr/bin/env node

import { readFileSync, writeFileSync, existsSync } from "node:fs";
import { resolve, basename, extname } from "node:path";
import { findKey } from "./zhiyan_key.mjs";
import { requireAccess } from "./zhiyan_gate.mjs";

let BASE_URL = process.env.ZHIYAN_BASE_URL;
const TIMEOUT_MS = 300_000;

const MODELS = {
  "nano-banana-2":     { price: "¥0.4/张", desc: "通用图像，性价比首选；约 40 秒" },
  "nano-banana-pro":   { price: "¥0.5/张", desc: "细节更丰富，适合精细插图" },
  "seedream-5.0":      { price: "¥0.4/张", desc: "字节跳动豆包 Seedream 5.0，2K 高清，中文提示词友好；约 30 秒", size: "2048x2048" },
  "gpt-image-2-count": { price: "¥0.2/张", desc: "写实风格，封面图；约 2 分钟" },
};

function resolveKey() {
  const found = findKey();
  if (!found) fail("未找到 Hopkit 的 API 密钥。请按网站上的接入说明把 Codex、Claude Code 或 OpenCode 接到 Hopkit，或设置环境变量 ZHIYAN_API_KEY。");
  BASE_URL ??= found.base + "/v1";
  return found.key;
}

function fail(msg) {
  process.stderr.write(`错误：${msg}\n`);
  process.exit(1);
}

function parseArgs(argv) {
  const flags = {};
  let i = 0;
  while (i < argv.length) {
    const a = argv[i];
    if (a.startsWith("--")) {
      const key = a.slice(2);
      const next = argv[i + 1];
      if (next !== undefined && !next.startsWith("--")) { flags[key] = next; i += 2; }
      else { flags[key] = true; i += 1; }
    } else { flags._rest = (flags._rest ?? []).concat(a); i++; }
  }
  return flags;
}

function require_(args, names) {
  for (const n of names) { if (!args[n]) fail(`缺少必要参数 --${n}`); }
}

class ApiError extends Error {
  constructor(message, retryable = false) {
    super(message);
    this.retryable = retryable;
  }
}

async function post(path, payload, key) {
  const url = `${BASE_URL}${path}`;
  let res;
  try {
    res = await fetch(url, {
      method: "POST",
      headers: { "Content-Type": "application/json", "Authorization": `Bearer ${key}` },
      body: JSON.stringify(payload),
      signal: AbortSignal.timeout(TIMEOUT_MS),
    });
  } catch (e) {
    if (e.name === "TimeoutError")
      throw new ApiError(`请求超时（已等待 ${TIMEOUT_MS / 1000} 秒）。`, true);
    throw new ApiError(`无法连接到服务器：${e.message}`, true);
  }
  if (res.status === 401) throw new ApiError("密钥无效或已过期（401）。请到 Hopkit 控制台检查密钥状态。");
  if (res.status === 429) throw new ApiError("请求过于频繁（429）。请等待一分钟后重试。");
  if (res.status === 503) throw new ApiError("暂时无法连接该模型（503）。请运行 models 命令确认模型名是否正确。");
  if (res.status === 504) throw new ApiError("服务响应超时（504）。", true);
  if (!res.ok) {
    let body = "";
    try { body = await res.text(); } catch {}
    throw new ApiError(`请求失败（${res.status}）：${body.slice(0, 200)}`);
  }
  return res.json();
}

async function postWithRetry(path, payload, key) {
  try {
    return await post(path, payload, key);
  } catch (e) {
    // gpt-image-2-count 偶发 504 / 超时，重试一次
    if (!e.retryable) throw e;
    process.stderr.write("请求超时，自动重试一次…\n");
    return await post(path, payload, key);
  }
}

function saveImage(b64, outputPath, model, size) {
  const buf = Buffer.from(b64, "base64");
  const path = outputPath ?? defaultOutputPath(model, size, imageExt(buf));
  writeFileSync(path, buf);
  return path;
}

// 上游偶尔请求 1 张给 2 张、按张扣费：多给的也存下来（文件名加 -2、-3），不丢
function saveAll(data, outputPath, model, size) {
  const items = (data?.data ?? []).filter((x) => x && x.b64_json).slice(0, 4);
  if (!items.length) fail(`API 返回格式异常：${JSON.stringify(data).slice(0, 200)}`);
  const first = saveImage(items[0].b64_json, outputPath, model, size);
  process.stdout.write(`图片已保存到：${resolve(first)}\n`);
  const ext = extname(first);
  const stem = first.slice(0, first.length - ext.length);
  items.slice(1).forEach((x, i) => {
    let k = i + 2;
    while (existsSync(`${stem}-${k}${ext}`)) k += 1;
    const f = saveImage(x.b64_json, `${stem}-${k}${ext}`, model, size);
    process.stdout.write(`模型这次多给了一张（按张扣费），也存下了：${resolve(f)}\n`);
  });
}

function imageExt(buf) {
  if (buf[0] === 0xff && buf[1] === 0xd8) return "jpg";
  if (buf.subarray(0, 4).toString("latin1") === "RIFF" && buf.subarray(8, 12).toString("latin1") === "WEBP") return "webp";
  return "png";
}

function defaultOutputPath(model, size, ext) {
  const ts = new Date().toISOString().replace(/[:.]/g, "-").slice(0, 19);
  const short = model.split("-")[0];
  return `${short}-${size}-${ts}.${ext}`;
}

const COMMANDS = {
  generate: {
    desc: "文字生成图片",
    usage: "--prompt <描述> [--model <模型>] [--size <尺寸>] [--output <路径>]",
    run: async (args, key) => {
      require_(args, ["prompt"]);
      const model = args.model ?? "nano-banana-2";
      if (!MODELS[model]) fail(`未知模型 "${model}"。运行 models 命令查看可用列表。`);

      const size = args.size ?? MODELS[model].size ?? "1024x1024";
      process.stderr.write(`正在生成图片（模型：${model}，尺寸：${size}）…\n`);

      const data = await postWithRetry("/images/generations", {
        model,
        prompt: args.prompt,
        n: 1,
        size,
        response_format: "b64_json",
      }, key);

      saveAll(data, args.output, model, size);
    },
  },

  edit: {
    desc: "基于已有图片修改（仅支持 gpt-image-2-count）",
    usage: "--image <图片路径> --prompt <修改描述> [--output <路径>]",
    run: async (args, key) => {
      require_(args, ["image", "prompt"]);
      if (!existsSync(args.image)) fail(`找不到图片文件：${args.image}`);
      const model = "gpt-image-2-count";
      process.stderr.write(`正在编辑图片…\n`);

      const imgB64 = readFileSync(args.image).toString("base64");
      const ext = extname(args.image).toLowerCase().replace(".", "") || "png";
      const mimeMap = { jpg: "image/jpeg", jpeg: "image/jpeg", png: "image/png", webp: "image/webp" };
      const mime = mimeMap[ext] ?? "image/png";

      const data = await postWithRetry("/images/edits", {
        model,
        prompt: args.prompt,
        image: `data:${mime};base64,${imgB64}`,
        n: 1,
        response_format: "b64_json",
      }, key);

      saveAll(data, args.output, model, "edit");
    },
  },

  models: {
    desc: "列出可用的图片模型及价格",
    usage: "",
    run: async () => {
      console.log("\n可用图片模型：\n");
      for (const [name, info] of Object.entries(MODELS)) {
        console.log(`  ${name}`);
        console.log(`    价格：${info.price}  ${info.desc}`);
      }
      console.log("\n生成超过 1 分钟属正常，请耐心等待。\n");
    },
  },
};

function printHelp() {
  console.log(`
Hopkit · 图片生成工具

用法：
  node zhiyan_imagegen.mjs <命令> [选项]

命令：`);
  for (const [cmd, { desc, usage }] of Object.entries(COMMANDS)) {
    console.log(`  ${cmd.padEnd(10)} ${desc}`);
    if (usage) console.log(`             ${usage}`);
  }
  console.log(`
密钥读取顺序：ZHIYAN_API_KEY 环境变量 → 接入 Hopkit 的 Codex / Claude Code / OpenCode 配置
  `);
}

async function main() {
  const argv = process.argv.slice(2);
  if (!argv.length || argv[0] === "--help" || argv[0] === "-h") { printHelp(); return; }

  const cmdName = argv[0];
  const cmd = COMMANDS[cmdName];
  if (!cmd) fail(`未知命令 "${cmdName}"。运行不带参数查看帮助。`);

  const args = parseArgs(argv.slice(1));
  const key = resolveKey();
  // 核验密钥（每天最多联网一次）、告诉技能库「已安装」、有新版本时在 stderr 提示；失败不影响出图
  await requireAccess().catch(() => {});
  await cmd.run(args, key);
}

main().catch(e => { process.stderr.write(`错误：${e.message}\n`); process.exit(1); });
