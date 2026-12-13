#!/usr/bin/env node
// 用本机的 Chrome 或 Edge（不弹窗口）把 HTML 截成 PNG。自媒体技能共用，源文件在 _shared/zy_render.mjs。
// 用法：node zy_render.mjs doctor              找浏览器
//       node zy_render.mjs render job.json     出图
// job.json：{"pages":[{"html":"绝对路径.html","width":540,"height":720,"scale":2}]}
// 页面可以定义 window.__zyReady（Promise），返回 {shots:[{file,x,y,w,h}], warn:[...], height}；
// 没有就按 width×height 截一张，文件名同 html 换成 .png。结果以 JSON 打印到标准输出。
// 页面带 "pdf":"输出路径" 时改为打印成 PDF（纸张和页边距用页面 CSS 的 @page），可选 "pdfOptions"（Page.printToPDF 的参数）
// 和 "timeout"（毫秒，长文档用）。
// 只打开本机文件，不联网。

import { spawn, spawnSync } from "node:child_process";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { pathToFileURL } from "node:url";

const PAGE_TIMEOUT = 60_000;

function candidates() {
  const e = process.env, c = [];
  if (e.ZHIYAN_BROWSER) c.push(e.ZHIYAN_BROWSER);
  if (process.platform === "darwin") {
    for (const root of ["/Applications", path.join(os.homedir(), "Applications")]) {
      c.push(`${root}/Google Chrome.app/Contents/MacOS/Google Chrome`,
        `${root}/Microsoft Edge.app/Contents/MacOS/Microsoft Edge`,
        `${root}/Chromium.app/Contents/MacOS/Chromium`);
    }
  } else if (process.platform === "win32") {
    for (const root of [e.PROGRAMFILES, e["PROGRAMFILES(X86)"], e.LOCALAPPDATA].filter(Boolean)) {
      c.push(path.join(root, "Google", "Chrome", "Application", "chrome.exe"),
        path.join(root, "Microsoft", "Edge", "Application", "msedge.exe"));
    }
  } else {
    for (const n of ["google-chrome", "google-chrome-stable", "chromium", "chromium-browser", "microsoft-edge", "microsoft-edge-stable"]) {
      const r = spawnSync("which", [n], { encoding: "utf8" });
      if (r.status === 0 && r.stdout.trim()) c.push(r.stdout.trim());
    }
  }
  return c;
}

function findBrowser() {
  return candidates().find((p) => { try { return fs.statSync(p).isFile(); } catch { return false; } }) || null;
}

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

function withTimeout(p, ms, msg) {
  let t;
  return Promise.race([p, new Promise((_, rej) => { t = setTimeout(() => rej(new Error(msg)), ms); })]).finally(() => clearTimeout(t));
}

class Browser {
  constructor(bin) {
    this.ud = fs.mkdtempSync(path.join(os.tmpdir(), "zy-render-"));
    this.p = spawn(bin, ["--headless=new", "--remote-debugging-pipe", "--no-first-run", "--no-default-browser-check",
      "--disable-gpu", "--disable-extensions", "--hide-scrollbars", "--mute-audio", "--force-color-profile=srgb",
      // macOS 上 HOME 下没有登录钥匙串时 Chrome 会弹窗问钥匙串，用假钥匙串跳过
      ...(process.platform === "darwin" ? ["--use-mock-keychain"] : []),
      `--user-data-dir=${this.ud}`, "about:blank"], { stdio: ["ignore", "ignore", "pipe", "pipe", "pipe"] });
    this.id = 0;
    this.pend = new Map();
    this.waiters = [];
    this.buf = Buffer.alloc(0);
    this.log = "";
    this.dead = null;
    this.p.on("error", (e) => { this.dead = e; this.failAll(e); });
    this.p.on("exit", (code) => { this.dead ??= new Error(`浏览器退出了（代码 ${code}）`); this.failAll(this.dead); });
    this.p.stderr.on("data", (d) => { this.log = (this.log + d).slice(-1500); });
    this.p.stdio[4].on("data", (d) => {
      this.buf = Buffer.concat([this.buf, d]);
      let i;
      while ((i = this.buf.indexOf(0)) >= 0) {
        const m = JSON.parse(this.buf.subarray(0, i).toString("utf8"));
        this.buf = this.buf.subarray(i + 1);
        this.onMsg(m);
      }
    });
    this.p.stdio[3].on("error", () => {});
  }

  failAll(e) {
    for (const { rej } of this.pend.values()) rej(e);
    this.pend.clear();
  }

  onMsg(m) {
    if (m.id && this.pend.has(m.id)) {
      const { res, rej } = this.pend.get(m.id);
      this.pend.delete(m.id);
      if (m.error) rej(new Error(m.error.message)); else res(m.result);
      return;
    }
    const w = this.waiters.find((x) => x.method === m.method && x.sid === m.sessionId);
    if (w) { this.waiters.splice(this.waiters.indexOf(w), 1); w.res(m.params); }
  }

  send(method, params = {}, sessionId) {
    if (this.dead) return Promise.reject(this.dead);
    return new Promise((res, rej) => {
      const id = ++this.id;
      this.pend.set(id, { res, rej });
      this.p.stdio[3].write(JSON.stringify({ id, method, params, sessionId }) + "\0");
    });
  }

  wait(method, sid) {
    return new Promise((res) => this.waiters.push({ method, sid, res }));
  }

  async close() {
    if (!this.dead) { try { await withTimeout(this.send("Browser.close"), 3000, "close"); } catch {} }
    try { this.p.kill(); } catch {}
    await sleep(300);
    for (let i = 0; i < 5; i++) {
      try { fs.rmSync(this.ud, { recursive: true, force: true }); break; } catch { await sleep(500); }
    }
  }
}

async function printPage(b, pg) {
  const { targetId } = await b.send("Target.createTarget", { url: "about:blank" });
  const { sessionId: s } = await b.send("Target.attachToTarget", { targetId, flatten: true });
  try {
    await b.send("Page.enable", {}, s);
    const loaded = b.wait("Page.loadEventFired", s);
    await b.send("Page.navigate", { url: pathToFileURL(pg.html).href }, s);
    await loaded;
    const ev = await b.send("Runtime.evaluate", {
      expression: "(async () => { await document.fonts.ready; return window.__zyReady ? await window.__zyReady : null; })()",
      awaitPromise: true, returnByValue: true,
    }, s);
    if (ev.exceptionDetails) {
      throw new Error("页面脚本出错：" + (ev.exceptionDetails.exception?.description || ev.exceptionDetails.text));
    }
    const r = ev.result.value || {};
    const pdf = await b.send("Page.printToPDF", {
      printBackground: true, preferCSSPageSize: true, generateDocumentOutline: true, ...(pg.pdfOptions || {}),
    }, s);
    fs.writeFileSync(pg.pdf, Buffer.from(pdf.data, "base64"));
    return { html: pg.html, files: [pg.pdf], warn: r.warn || [] };
  } finally {
    try { await b.send("Target.closeTarget", { targetId }); } catch {}
  }
}

async function renderPage(b, pg) {
  const scale = pg.scale || 2;
  const { targetId } = await b.send("Target.createTarget", { url: "about:blank" });
  const { sessionId: s } = await b.send("Target.attachToTarget", { targetId, flatten: true });
  try {
    await b.send("Page.enable", {}, s);
    await b.send("Emulation.setDeviceMetricsOverride", { width: pg.width, height: pg.height, deviceScaleFactor: scale, mobile: false }, s);
    const loaded = b.wait("Page.loadEventFired", s);
    await b.send("Page.navigate", { url: pathToFileURL(pg.html).href }, s);
    await loaded;
    const ev = await b.send("Runtime.evaluate", {
      expression: "(async () => { await document.fonts.ready; return window.__zyReady ? await window.__zyReady : null; })()",
      awaitPromise: true, returnByValue: true,
    }, s);
    if (ev.exceptionDetails) {
      throw new Error("页面脚本出错：" + (ev.exceptionDetails.exception?.description || ev.exceptionDetails.text));
    }
    const r = ev.result.value || {};
    if (r.height && r.height > pg.height) {
      await b.send("Emulation.setDeviceMetricsOverride", { width: pg.width, height: Math.ceil(r.height), deviceScaleFactor: scale, mobile: false }, s);
    }
    const shots = r.shots?.length ? r.shots : [{ file: pg.html.replace(/\.html?$/i, ".png"), x: 0, y: 0, w: pg.width, h: pg.height }];
    const files = [];
    for (const sh of shots) {
      const out = path.isAbsolute(sh.file) ? sh.file : path.join(path.dirname(pg.html), sh.file);
      const cap = await b.send("Page.captureScreenshot", {
        format: "png", clip: { x: sh.x, y: sh.y, width: sh.w, height: sh.h, scale: 1 }, captureBeyondViewport: true,
      }, s);
      fs.writeFileSync(out, Buffer.from(cap.data, "base64"));
      files.push(out);
    }
    return { html: pg.html, files, warn: r.warn || [] };
  } finally {
    try { await b.send("Target.closeTarget", { targetId }); } catch {}
  }
}

// Codex 的沙箱里浏览器起不来（macOS 的沙箱不让 Chrome 注册成应用，一启动就退出）。
// Windows 的沙箱不设 CODEX_SANDBOX，启动浏览器直接报 EPERM，按同一回事处理。
const SANDBOX_MSG = "出图要打开本机浏览器，Codex 沙箱里打不开。请对同一条命令申请在沙箱外运行（提权），本人同意后重跑即可；"
  + "不要改用其他办法出图，也不要安装别的软件。";
const inSandbox = () => Boolean(process.env.CODEX_SANDBOX) && !process.env.ZHIYAN_RENDER_IN_SANDBOX;
const denied = (e) => ["EPERM", "EACCES"].includes(e?.code);

async function render(jobFile) {
  const job = JSON.parse(fs.readFileSync(jobFile, "utf-8"));
  const bin = findBrowser();
  if (!bin) {
    throw new Error("没找到 Chrome 或 Edge。Windows 自带 Edge；Mac 请安装 Chrome 或 Edge；也可以用环境变量 ZHIYAN_BROWSER 指定浏览器程序的路径。");
  }
  if (inSandbox() && process.platform === "darwin") throw new Error(SANDBOX_MSG);
  let b;
  try {
    b = new Browser(bin);
  } catch (e) {
    if (denied(e) || inSandbox()) throw new Error(SANDBOX_MSG);
    throw e;
  }
  const pages = [];
  try {
    await withTimeout(b.send("Browser.getVersion"), 30_000, "浏览器 30 秒没启动起来");
    for (const pg of job.pages) {
      try {
        const ms = pg.timeout || PAGE_TIMEOUT;
        pages.push(await withTimeout(pg.pdf ? printPage(b, pg) : renderPage(b, pg), ms, `${pg.pdf ? "生成 PDF" : "出图"}超过 ${ms / 1000} 秒`));
      } catch (e) {
        pages.push({ html: pg.html, files: [], warn: [], error: e.message });
        if (b.dead) break;
      }
    }
  } catch (e) {
    if (inSandbox() || denied(e) || denied(b.dead)) throw new Error(SANDBOX_MSG);
    const tail = b.log.trim().split("\n").slice(-3).join(" | ");
    throw new Error(`${e.message}（浏览器：${bin}）${tail ? "；浏览器输出：" + tail : ""}`);
  } finally {
    await b.close();
  }
  return { browser: bin, pages };
}

const [cmd, arg] = process.argv.slice(2);
try {
  if (cmd === "doctor") {
    console.log(JSON.stringify({ browser: findBrowser() }));
  } else if (cmd === "render" && arg) {
    console.log(JSON.stringify(await render(arg)));
  } else {
    console.error("用法：node zy_render.mjs doctor | render job.json");
    process.exit(2);
  }
} catch (e) {
  console.error(`错误：${e.message}`);
  process.exit(1);
}
