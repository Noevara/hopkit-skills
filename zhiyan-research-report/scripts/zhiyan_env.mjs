#!/usr/bin/env node
// 技能公共环境：自动准备独立 Python 环境（uv + 国内镜像），再运行技能脚本。
// 用法：
//   node zhiyan_env.mjs run --req <requirements.txt> [--env <名称>] <script.py> [脚本参数...]
//   node zhiyan_env.mjs setup --req <requirements.txt> [--env <名称>]
// --env：依赖很大或版本特殊的技能用单独的 Python 环境（venv-<名称>），不影响其他技能
//   node zhiyan_env.mjs doctor
//   node zhiyan_env.mjs fonts [--json]
//   node zhiyan_env.mjs where

import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import crypto from "node:crypto";
import zlib from "node:zlib";
import { spawnSync } from "node:child_process";
import { requireAccess, AccessError } from "./zhiyan_gate.mjs";
import { ENV_HOME, findKey } from "./zhiyan_key.mjs";

const ENV_VERSION = "1.1.0";
const PYTHON_VERSION = "3.12";
const IS_WIN = process.platform === "win32";
// Windows ARM（骁龙笔记本、Surface Pro X）上不少依赖（hyperscan、uharfbuzz、biopython 等）没有 ARM 版安装包，
// 改装 x64 版 Python，由系统自动转译运行
const PY_ARCH = IS_WIN && process.arch === "arm64" ? "x86_64" : null;
const PYTHON_REQUEST = PY_ARCH ? `cpython-${PYTHON_VERSION}-windows-x86_64-none` : PYTHON_VERSION;

const BIN_DIR = path.join(ENV_HOME, "bin");
const UV_LOCAL = path.join(BIN_DIR, IS_WIN ? "uv.exe" : "uv");
let VENV_DIR, VENV_PY, STATE_FILE;
function useEnv(name) {
  if (name && !/^[a-z0-9][a-z0-9-]{0,40}$/.test(name)) throw new EnvError(`环境名称不合法：${name}`);
  VENV_DIR = path.join(ENV_HOME, name ? `venv-${name}` : "venv");
  VENV_PY = IS_WIN ? path.join(VENV_DIR, "Scripts", "python.exe") : path.join(VENV_DIR, "bin", "python");
  STATE_FILE = path.join(ENV_HOME, name ? `state-${name}.json` : "state.json");
}

const PYPI_MIRRORS = process.env.ZHIYAN_PYPI_INDEX
  ? [process.env.ZHIYAN_PYPI_INDEX]
  : [
      "https://mirrors.aliyun.com/pypi/simple/",
      "https://pypi.tuna.tsinghua.edu.cn/simple/",
      "https://pypi.org/simple/",
    ];
const PYTHON_MIRRORS = process.env.ZHIYAN_PYTHON_MIRROR
  ? [process.env.ZHIYAN_PYTHON_MIRROR]
  : ["https://registry.npmmirror.com/-/binary/python-build-standalone", null];

const NETWORK_HINT =
  "请检查网络连接；如果是在 Codex 里运行，请确认 ~/.codex/config.toml 中已设置 " +
  "sandbox_mode = \"workspace-write\"，并在 [sandbox_workspace_write] 下设置 network_access = true；" +
  "Claude Code、OpenCode、WorkBuddy、DeepSeek Harness 开了沙箱的，请允许这条命令联网、写入环境目录 " + ENV_HOME + "。";

class EnvError extends Error {}
useEnv(null);

function log(msg) {
  process.stderr.write(`[技能环境] ${msg}\n`);
}

function readState() {
  try {
    return JSON.parse(fs.readFileSync(STATE_FILE, "utf8"));
  } catch {
    return { installed: [] };
  }
}

function writeState(state) {
  fs.mkdirSync(ENV_HOME, { recursive: true });
  fs.writeFileSync(STATE_FILE, JSON.stringify(state, null, 2));
}

function readRequirements(file) {
  if (!file) return [];
  if (!fs.existsSync(file)) throw new EnvError(`找不到依赖清单：${file}`);
  return fs
    .readFileSync(file, "utf8")
    .split(/\r?\n/)
    .map((l) => l.replace(/#.*/, "").trim().toLowerCase())
    .filter(Boolean);
}

// ---------- uv ----------

// Codex 的 Windows 沙箱不让 Node 建管道：带管道的 spawnSync 一律 EPERM，所以这里不读子进程输出
function which(cmd) {
  const exts = IS_WIN ? ["", ...(process.env.PATHEXT || ".EXE").split(";").filter(Boolean)] : [""];
  for (const dir of (process.env.PATH || "").split(path.delimiter).filter(Boolean)) {
    for (const ext of exts) {
      const p = path.join(dir, cmd + ext);
      try {
        if (fs.statSync(p).isFile()) return p;
      } catch {}
    }
  }
  return null;
}

function runs(p, args) {
  return spawnSync(p, args, { stdio: "ignore" }).status === 0;
}

function uvWorks(p) {
  if (!p || !fs.existsSync(p)) return false;
  return runs(p, ["--version"]);
}

function uvWheelTag() {
  const a = process.arch;
  if (process.platform === "darwin") return a === "arm64" ? ["macosx", "arm64"] : ["macosx", "x86_64"];
  if (process.platform === "win32") return a === "arm64" ? ["win_arm64"] : a === "ia32" ? ["win32"] : ["win_amd64"];
  if (process.platform === "linux") {
    const arch = a === "arm64" ? "aarch64" : a === "x64" ? "x86_64" : null;
    if (arch) return ["manylinux", arch];
  }
  throw new EnvError(`暂不支持当前系统：${process.platform}/${process.arch}`);
}

function versionKey(v) {
  return v.split(".").map((n) => n.padStart(6, "0")).join(".");
}

async function fetchWithTimeout(url, ms) {
  return fetch(url, { signal: AbortSignal.timeout(ms), headers: { "User-Agent": `zhiyan-env/${ENV_VERSION}` } });
}

async function findUvWheel(indexUrl) {
  const pageUrl = new URL("uv/", indexUrl).href;
  const res = await fetchWithTimeout(pageUrl, 60_000);
  if (!res.ok) throw new Error(`HTTP ${res.status}`);
  const html = await res.text();
  const tags = uvWheelTag();
  const wheels = [];
  for (const m of html.matchAll(/href="([^"]+)"[^>]*>\s*(uv-(\d+(?:\.\d+)+)-py3-none-[^<\s]+\.whl)\s*</g)) {
    const [, href, name, version] = m;
    if (!tags.every((t) => name.includes(t))) continue;
    if (name.includes("musllinux") && !name.includes("manylinux")) continue;
    wheels.push({ url: new URL(href, pageUrl).href, name, version });
  }
  if (!wheels.length) throw new Error("镜像里没有找到适合本机的 uv 安装包");
  wheels.sort((x, y) => (versionKey(y.version) > versionKey(x.version) ? 1 : -1));
  return wheels[0];
}

function extractFromZip(buf, wanted) {
  let eocd = -1;
  for (let i = buf.length - 22; i >= Math.max(0, buf.length - 66_000); i--) {
    if (buf.readUInt32LE(i) === 0x06054b50) {
      eocd = i;
      break;
    }
  }
  if (eocd < 0) throw new Error("安装包损坏（不是有效的 zip）");
  const count = buf.readUInt16LE(eocd + 10);
  let p = buf.readUInt32LE(eocd + 16);
  for (let n = 0; n < count; n++) {
    if (buf.readUInt32LE(p) !== 0x02014b50) break;
    const method = buf.readUInt16LE(p + 10);
    const compSize = buf.readUInt32LE(p + 20);
    const nameLen = buf.readUInt16LE(p + 28);
    const extraLen = buf.readUInt16LE(p + 30);
    const commentLen = buf.readUInt16LE(p + 32);
    const localOff = buf.readUInt32LE(p + 42);
    const name = buf.toString("utf8", p + 46, p + 46 + nameLen);
    p += 46 + nameLen + extraLen + commentLen;
    if (!wanted(name)) continue;
    const lNameLen = buf.readUInt16LE(localOff + 26);
    const lExtraLen = buf.readUInt16LE(localOff + 28);
    const start = localOff + 30 + lNameLen + lExtraLen;
    const data = buf.subarray(start, start + compSize);
    if (method === 0) return data;
    if (method === 8) return zlib.inflateRawSync(data);
    throw new Error(`不支持的压缩方式 ${method}`);
  }
  throw new Error("安装包里没有找到 uv 程序");
}

async function downloadUv() {
  const exe = IS_WIN ? "uv.exe" : "uv";
  let lastErr;
  for (const mirror of PYPI_MIRRORS) {
    try {
      log(`正在从 ${new URL(mirror).host} 下载 uv（Python 包管理工具，首次需要，约 20 MB）…`);
      const wheel = await findUvWheel(mirror);
      const res = await fetchWithTimeout(wheel.url, 600_000);
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      const buf = Buffer.from(await res.arrayBuffer());
      const sha = wheel.url.match(/#sha256=([0-9a-f]{64})/)?.[1];
      if (sha && crypto.createHash("sha256").update(buf).digest("hex") !== sha) {
        throw new Error("下载的文件校验失败");
      }
      const bin = extractFromZip(buf, (n) => /\.data\/scripts\/uv(\.exe)?$/.test(n) && n.endsWith(`/${exe}`));
      fs.mkdirSync(BIN_DIR, { recursive: true });
      fs.writeFileSync(UV_LOCAL, bin, { mode: 0o755 });
      if (!uvWorks(UV_LOCAL)) throw new Error("uv 下载后无法运行");
      log(`uv ${wheel.version} 已就绪`);
      return UV_LOCAL;
    } catch (e) {
      lastErr = e;
      log(`从 ${new URL(mirror).host} 下载失败：${e.message}，尝试下一个镜像`);
    }
  }
  throw new EnvError(`下载 uv 失败（${lastErr?.message}）。${NETWORK_HINT}`);
}

async function ensureUv() {
  if (uvWorks(UV_LOCAL)) return UV_LOCAL;
  const sys = which("uv");
  if (uvWorks(sys)) return sys;
  return downloadUv();
}

// ---------- Python 与依赖 ----------

function uvEnv(extra = {}) {
  return {
    ...process.env,
    UV_PYTHON_INSTALL_DIR: path.join(ENV_HOME, "python"),
    UV_CACHE_DIR: path.join(ENV_HOME, "cache"),
    UV_NO_CONFIG: "1",
    UV_PYTHON_PREFERENCE: "only-managed",
    VIRTUAL_ENV: "",
    ...extra,
  };
}

function runUv(uv, args, extraEnv) {
  const r = spawnSync(uv, args, { env: uvEnv(extraEnv), stdio: ["ignore", 2, 2] });
  return r.status === 0;
}

function ensureVenv(uv, rebuild) {
  if (!rebuild && fs.existsSync(VENV_PY)) return;
  if (rebuild) log("这台电脑是 Windows ARM，原来的 Python 环境是 ARM 版，部分依赖装不上，改为 x64 版重新准备…");
  log(`正在准备独立的 Python ${PYTHON_VERSION} 环境（首次需要，约 30 MB，不影响电脑上已有的 Python）…`);
  for (const mirror of PYTHON_MIRRORS) {
    const extra = mirror ? { UV_PYTHON_INSTALL_MIRROR: mirror } : {};
    if (runUv(uv, ["venv", "--python", PYTHON_REQUEST, "--clear", VENV_DIR], extra)) {
      log("Python 环境已就绪");
      return;
    }
    if (mirror) log("国内镜像下载 Python 失败，改用官方源重试…");
  }
  throw new EnvError(`准备 Python 环境失败。${NETWORK_HINT}`);
}

function installPackages(uv, reqFile) {
  for (const index of PYPI_MIRRORS) {
    log(`正在从 ${new URL(index).host} 安装依赖包…`);
    const ok = runUv(uv, [
      "pip", "install", "--python", VENV_PY, "--index-url", index, "--compile-bytecode", "-r", reqFile,
    ]);
    if (ok) return;
    log("安装失败，尝试下一个镜像…");
  }
  throw new EnvError(`安装依赖包失败。${NETWORK_HINT}`);
}

async function ensureEnv(reqFile) {
  const reqs = readRequirements(reqFile);
  const state = readState();
  const missing = reqs.filter((r) => !state.installed.includes(r));
  const rebuild = Boolean(PY_ARCH) && fs.existsSync(VENV_PY) && state.pythonArch !== PY_ARCH;
  if (fs.existsSync(VENV_PY) && !rebuild && missing.length === 0) return VENV_PY;

  fs.mkdirSync(ENV_HOME, { recursive: true });
  const uv = await ensureUv();
  const fresh = rebuild || !fs.existsSync(VENV_PY);
  ensureVenv(uv, rebuild);
  if (fresh) writeState({ envVersion: ENV_VERSION, python: PYTHON_VERSION, pythonArch: PY_ARCH, installed: [] });
  if (reqFile && reqs.length) installPackages(uv, reqFile);
  const installed = fresh ? reqs : [...new Set([...state.installed, ...reqs])];
  writeState({ envVersion: ENV_VERSION, python: PYTHON_VERSION, pythonArch: PY_ARCH, installed, updatedAt: new Date().toISOString() });
  log("环境准备完成");
  return VENV_PY;
}

// ---------- 中文字体 ----------

function findCjkFonts() {
  const found = [];
  const check = (name, p) => {
    if (fs.existsSync(p)) found.push({ name, path: p });
  };
  const home = os.homedir();
  if (process.platform === "darwin") {
    check("苹方 PingFang SC", "/System/Library/Fonts/PingFang.ttc");
    check("华文黑体 STHeiti", "/System/Library/Fonts/STHeiti Medium.ttc");
    check("华文宋体 Songti SC", "/System/Library/Fonts/Supplemental/Songti.ttc");
    for (const dir of ["/Library/Fonts", path.join(home, "Library/Fonts")]) {
      for (const f of safeList(dir)) {
        if (/SourceHan|NotoSans.*CJK|NotoSerif.*CJK|SimSun|SimHei|msyh/i.test(f)) found.push({ name: f, path: path.join(dir, f) });
      }
    }
  } else if (IS_WIN) {
    const dir = path.join(process.env.WINDIR || "C:\\Windows", "Fonts");
    check("微软雅黑", path.join(dir, "msyh.ttc"));
    check("宋体", path.join(dir, "simsun.ttc"));
    check("黑体", path.join(dir, "simhei.ttf"));
    check("等线", path.join(dir, "Deng.ttf"));
    const userDir = path.join(process.env.LOCALAPPDATA || "", "Microsoft", "Windows", "Fonts");
    for (const f of safeList(userDir)) {
      if (/SourceHan|NotoSans.*CJK|NotoSerif.*CJK/i.test(f)) found.push({ name: f, path: path.join(userDir, f) });
    }
  } else {
    const r = spawnSync("fc-list", [":lang=zh", "family", "file"], { encoding: "utf8" });
    if (r.status === 0) {
      for (const line of r.stdout.split("\n").filter(Boolean).slice(0, 20)) {
        const [file, family] = line.split(":").map((s) => s.trim());
        found.push({ name: family || path.basename(file), path: file });
      }
    }
  }
  return found;
}

function safeList(dir) {
  try {
    return fs.readdirSync(dir);
  } catch {
    return [];
  }
}

// ---------- 命令 ----------

function parseArgs(argv) {
  const opts = {};
  const rest = [];
  let i = 0;
  for (; i < argv.length; i++) {
    const a = argv[i];
    if (a === "--") {
      i++;
      break;
    }
    if (a === "--req") opts.req = argv[++i];
    else if (a === "--env") opts.env = argv[++i];
    else if (a === "--json") opts.json = true;
    else if (a.startsWith("--") && rest.length === 0) opts[a.slice(2)] = true;
    else break;
  }
  return { opts, rest: argv.slice(i) };
}

async function cmdRun(opts, rest) {
  if (!rest.length) throw new EnvError("用法：run --req <requirements.txt> <脚本.py> [参数...]");
  const py = await ensureEnv(opts.req);
  const env = { ...process.env, ZHIYAN_ENV_HOME: ENV_HOME, PYTHONDONTWRITEBYTECODE: "1", PYTHONIOENCODING: "utf-8", PYTHONUTF8: "1", VIRTUAL_ENV: "" };
  // Python 脚本自己只认 ZHIYAN_API_KEY 和 Codex 的配置；Claude Code、OpenCode、WorkBuddy、DeepSeek Harness 接入的密钥从这里转给它们
  const found = findKey();
  if (found && found.tool !== "codex" && !found.fromEnv) {
    env.ZHIYAN_API_KEY = found.key;
    env.ZHIYAN_BASE_URL ||= found.base + "/v1";
  }
  const r = spawnSync(py, rest, { stdio: "inherit", env });
  if (r.error) throw new EnvError(`无法启动 Python：${r.error.message}`);
  process.exit(r.status ?? 1);
}

async function cmdDoctor() {
  const lines = [];
  const ok = (b) => (b ? "✔" : "✘");
  const nodeMajor = Number(process.versions.node.split(".")[0]);
  lines.push(`${ok(nodeMajor >= 18)} Node ${process.versions.node}${nodeMajor >= 18 ? "" : "（需要 18 以上）"}`);
  lines.push(`  系统：${process.platform}/${process.arch}${PY_ARCH ? "（使用 x64 版 Python，由系统自动转译）" : ""}`);
  lines.push(`  环境目录：${ENV_HOME}`);
  const uv = uvWorks(UV_LOCAL) ? UV_LOCAL : uvWorks(which("uv")) ? which("uv") : null;
  lines.push(`${ok(uv)} uv：${uv || "未安装（首次运行技能时会自动下载）"}`);
  const hasPy = fs.existsSync(VENV_PY);
  const pyOk = hasPy && runs(VENV_PY, ["--version"]);
  const pyVer = pyOk ? (spawnSync(VENV_PY, ["--version"], { encoding: "utf8" }).stdout || "").trim() : "";
  const pyText = !hasPy ? "未创建（首次运行技能时会自动创建）" : `${pyOk ? pyVer || `Python ${PYTHON_VERSION}` : "无法运行"}（${VENV_PY}）`;
  lines.push(`${ok(pyOk)} Python 环境：${pyText}`);
  const state = readState();
  lines.push(`  已安装依赖：${state.installed.length ? state.installed.join(", ") : "无"}`);
  const fonts = findCjkFonts();
  lines.push(`${ok(fonts.length)} 中文字体：${fonts.length ? fonts.map((f) => f.name).slice(0, 5).join("、") : "未找到，请安装思源黑体（Source Han Sans）或 Noto Sans CJK"}`);
  for (const mirror of PYPI_MIRRORS.slice(0, 1).concat(PYTHON_MIRRORS.filter(Boolean))) {
    let reach = false;
    try {
      reach = (await fetchWithTimeout(mirror.endsWith("/") ? mirror : mirror + "/", 15_000)).ok;
    } catch {}
    lines.push(`${ok(reach)} 网络：${new URL(mirror).host}${reach ? " 可访问" : " 无法访问"}`);
  }
  console.log(lines.join("\n"));
}

async function main() {
  const [cmd, ...argv] = process.argv.slice(2);
  const { opts, rest } = parseArgs(argv);
  if (opts.env) useEnv(opts.env);
  switch (cmd) {
    case "run":
      await requireAccess();
      return cmdRun(opts, rest);
    case "setup":
      await requireAccess();
      await ensureEnv(opts.req);
      console.log(VENV_PY);
      return;
    case "doctor":
      return cmdDoctor();
    case "fonts": {
      const fonts = findCjkFonts();
      if (opts.json) console.log(JSON.stringify(fonts, null, 2));
      else console.log(fonts.length ? fonts.map((f) => `${f.name}\t${f.path}`).join("\n") : "未找到中文字体");
      return;
    }
    case "where":
      console.log(VENV_PY);
      return;
    default:
      console.log("用法：node zhiyan_env.mjs <run|setup|doctor|fonts|where> ...");
      process.exit(cmd ? 1 : 0);
  }
}

main().catch((e) => {
  if (e instanceof AccessError) process.stderr.write(e.message + "\n");
  else if (["EPERM", "EACCES", "EROFS"].includes(e.code) && String(e.path || "").startsWith(ENV_HOME))
    log(`没有权限写入环境目录 ${ENV_HOME}。开了沙箱的（DeepSeek Harness、Claude Code 等），请允许这条命令写入这个目录后重试；只有第一次准备环境时需要。`);
  else log(e instanceof EnvError ? e.message : `出错了：${e.stack || e.message}`);
  process.exit(1);
});
