const https = require("https");
const http = require("http");
const fs = require("fs");
const path = require("path");
const os = require("os");
const { execFile, spawn } = require("child_process");
const docExtractor = require("./doc-extractor.js");

const PORT = Number(process.env.PORT) || 8443;
const ROOT_DIR = path.resolve(__dirname, "..");
const CERTS_DIR = path.join(__dirname, "certs");

const MIME_TYPES = {
  ".html": "text/html; charset=utf-8",
  ".js": "application/javascript; charset=utf-8",
  ".json": "application/json; charset=utf-8",
  ".css": "text/css; charset=utf-8",
  ".png": "image/png",
  ".jpg": "image/jpeg",
  ".svg": "image/svg+xml",
  ".txt": "text/plain; charset=utf-8",
  ".csv": "text/csv; charset=utf-8",
  ".xml": "application/xml; charset=utf-8"
};

function loadTlsOptions() {
  const pfxPath = path.join(CERTS_DIR, "localhost.pfx");
  const keyPath = path.join(CERTS_DIR, "localhost.key");
  const crtPath = path.join(CERTS_DIR, "localhost.crt");

  if (fs.existsSync(pfxPath)) {
    return {
      pfx: fs.readFileSync(pfxPath),
      passphrase: process.env.CERT_PASSWORD || "pcdt-offline"
    };
  }

  if (!fs.existsSync(keyPath) || !fs.existsSync(crtPath)) {
    try {
      const { ensureLocalhostCert } = require("./setup-win.js");
      ensureLocalhostCert(CERTS_DIR);
    } catch (_e) {}
  }

  if (fs.existsSync(keyPath) && fs.existsSync(crtPath)) {
    return {
      key: fs.readFileSync(keyPath),
      cert: fs.readFileSync(crtPath)
    };
  }

  console.error("[LỖI] Chưa tìm thấy chứng chỉ SSL trong thư mục:", CERTS_DIR);
  console.error("Hãy chạy PowerShell: .\\offline-server\\certs\\create-cert.ps1");
  process.exit(1);
}

function parseAllowedOllamaBase(rawHeader) {
  const fallback = "http://127.0.0.1:11434";
  const candidate = (rawHeader || fallback).trim();
  try {
    const u = new URL(candidate);
    const host = u.hostname.toLowerCase();
    const isPrivate =
      host === "localhost" ||
      host === "127.0.0.1" ||
      host.startsWith("192.168.") ||
      host.startsWith("10.") ||
      /^172\.(1[6-9]|2\d|3[0-1])\./.test(host);
    if (!isPrivate || (u.protocol !== "http:" && u.protocol !== "https:")) return fallback;
    return `${u.protocol}//${u.host}`;
  } catch (_e) {
    return fallback;
  }
}

function proxyToOllama(req, res, targetPath) {
  const base = parseAllowedOllamaBase(req.headers["x-ollama-url"]);
  const targetUrl = new URL(targetPath, base);
  const transport = targetUrl.protocol === "https:" ? https : http;

  const chunks = [];
  req.on("data", (c) => chunks.push(c));
  req.on("end", () => {
    const bodyBuf = Buffer.concat(chunks);
    const proxyReq = transport.request(
      {
        hostname: targetUrl.hostname,
        port: targetUrl.port || (targetUrl.protocol === "https:" ? 443 : 80),
        path: targetUrl.pathname + targetUrl.search,
        method: req.method,
        headers: {
          "Content-Type": "application/json",
          "Content-Length": bodyBuf.length
        },
        timeout: 180000
      },
      (proxyRes) => {
        res.writeHead(proxyRes.statusCode || 200, {
          "Content-Type": proxyRes.headers["content-type"] || "application/json; charset=utf-8",
          "Cache-Control": "no-store"
        });
        proxyRes.pipe(res);
      }
    );

    proxyReq.on("error", (err) => {
      res.writeHead(502, { "Content-Type": "application/json; charset=utf-8" });
      res.end(
        JSON.stringify({
          error: `Không kết nối được Ollama tại ${base} (${err.message}). Hãy kiểm tra Ollama đang chạy.`
        })
      );
    });

    if (bodyBuf.length > 0) proxyReq.write(bodyBuf);
    proxyReq.end();
  });
}

const ALLOWED_CONFIG_CSV_FILES = {
  units: path.join(ROOT_DIR, "config", "danh-muc-don-vi.csv"),
  doctypes: path.join(ROOT_DIR, "config", "danh-muc-loai-van-ban.csv"),
  hierarchy: path.join(ROOT_DIR, "config", "phan-cap-co-quan.csv"),
  signers: path.join(ROOT_DIR, "config", "danh-ba-nguoi-ky.csv")
};

const ALLOWED_CONFIG_TEXT_FILES = {
  rules: path.join(ROOT_DIR, "config", "quy-dinh-noi-bo.txt"),
  duties: path.join(ROOT_DIR, "config", "chuc-nang-nhiem-vu.txt"),
  prompts: path.join(ROOT_DIR, "config", "mau-prompt.json"),
  history: path.join(ROOT_DIR, "config", "lich-su-soan-thao.json")
};

function isLoopbackRequest(req) {
  const remote = req.socket && req.socket.remoteAddress ? req.socket.remoteAddress : "";
  return remote === "127.0.0.1" || remote === "::1" || remote === "::ffff:127.0.0.1";
}

function readJsonBody(req, maxBytes = 5 * 1024 * 1024) {
  return new Promise((resolve, reject) => {
    const chunks = [];
    let totalLen = 0;
    let aborted = false;
    req.on("data", (c) => {
      if (aborted) return;
      totalLen += c.length;
      if (totalLen > maxBytes) {
        aborted = true;
        reject(new Error(`Dữ liệu gửi lên vượt quá giới hạn cho phép (${Math.round(maxBytes / 1024 / 1024)} MB).`));
        return;
      }
      chunks.push(c);
    });
    req.on("end", () => {
      if (aborted) return;
      try {
        resolve(JSON.parse(Buffer.concat(chunks).toString("utf8") || "{}"));
      } catch (e) {
        reject(new Error("JSON không hợp lệ: " + e.message));
      }
    });
    req.on("error", reject);
  });
}

function validateSafeGatewayUrl(rawUrl) {
  const u = new URL(String(rawUrl || "").trim());
  if (u.protocol !== "https:" && u.protocol !== "http:") {
    throw new Error("Chỉ hỗ trợ giao thức http:// hoặc https://.");
  }
  const host = u.hostname.toLowerCase();
  // Chặn tuyệt đối dải link-local / cloud metadata 169.254.x.x hoặc cổng của chính offline-server
  if (host.startsWith("169.254.") || host === "0.0.0.0") {
    throw new Error("Địa chỉ máy chủ đích không được phép.");
  }
  const portNum = Number(u.port || (u.protocol === "https:" ? 443 : 80));
  if ((host === "localhost" || host === "127.0.0.1" || host === "::1") && portNum === PORT) {
    throw new Error("Không được trỏ Gateway URL vòng lặp về chính offline-server.");
  }
  return u;
}

async function handleDocsExtract(req, res) {
  if (!isLoopbackRequest(req)) {
    res.writeHead(403, { "Content-Type": "application/json; charset=utf-8" });
    return res.end(JSON.stringify({ error: "Chỉ cho phép gọi từ máy cục bộ (localhost)." }));
  }
  try {
    const body = await readJsonBody(req, 45 * 1024 * 1024);
    const files = Array.isArray(body.files) ? body.files : [];
    const results = [];
    for (const f of files) {
      const extracted = await docExtractor.extractSingleFile({
        name: f.name,
        base64: f.base64,
        forceOcr: Boolean(f.forceOcr),
        maxOcrPages: Number(f.maxOcrPages) || 35,
        includePageImages: Boolean(f.includePageImages)
      });
      results.push(extracted);
    }
    res.writeHead(200, { "Content-Type": "application/json; charset=utf-8", "Cache-Control": "no-store" });
    res.end(JSON.stringify({ ok: true, files: results }));
  } catch (err) {
    res.writeHead(500, { "Content-Type": "application/json; charset=utf-8" });
    res.end(JSON.stringify({ error: err.message }));
  }
}

async function handleRenderPdfPages(req, res) {
  if (!isLoopbackRequest(req)) {
    res.writeHead(403, { "Content-Type": "application/json; charset=utf-8" });
    return res.end(JSON.stringify({ error: "Chỉ cho phép gọi từ máy cục bộ (localhost)." }));
  }
  try {
    const body = await readJsonBody(req, 45 * 1024 * 1024);
    const buf = Buffer.from(String(body.base64 || ""), "base64");
    const out = await docExtractor.renderAndWinRtOcrFile(buf, ".pdf", {
      startPage: Number(body.startPage) || 1,
      maxPages: Number(body.maxPages) || 5,
      includeImages: true,
      renderWidth: Number(body.renderWidth) || 1400
    });
    res.writeHead(200, { "Content-Type": "application/json; charset=utf-8", "Cache-Control": "no-store" });
    res.end(JSON.stringify({ ok: true, ...out }));
  } catch (err) {
    res.writeHead(500, { "Content-Type": "application/json; charset=utf-8" });
    res.end(JSON.stringify({ error: err.message }));
  }
}

async function handleDocsOcr(req, res) {
  if (!isLoopbackRequest(req)) {
    res.writeHead(403, { "Content-Type": "application/json; charset=utf-8" });
    return res.end(JSON.stringify({ error: "Chỉ cho phép gọi từ máy cục bộ (localhost)." }));
  }
  try {
    const body = await readJsonBody(req, 45 * 1024 * 1024);
    const pages = Array.isArray(body.pages) ? body.pages : [];
    const tess = await docExtractor.runTesseractViOcrOnPages(pages);
    res.writeHead(200, { "Content-Type": "application/json; charset=utf-8", "Cache-Control": "no-store" });
    res.end(JSON.stringify({ ok: true, ...tess }));
  } catch (err) {
    res.writeHead(500, { "Content-Type": "application/json; charset=utf-8" });
    res.end(JSON.stringify({ error: err.message }));
  }
}

async function handleAiModelsList(req, res) {
  if (!isLoopbackRequest(req)) {
    res.writeHead(403, { "Content-Type": "application/json; charset=utf-8" });
    return res.end(JSON.stringify({ error: "Chỉ cho phép gọi từ localhost." }));
  }
  try {
    const body = await readJsonBody(req, 256 * 1024);
    const provider = String(body.provider || "openai_compat").toLowerCase();
    const apiKey = String(body.apiKey || "").trim();

    let targetUrl;
    const headers = { Accept: "application/json" };
    if (provider === "gemini") {
      targetUrl = new URL(`https://generativelanguage.googleapis.com/v1beta/models?key=${encodeURIComponent(apiKey)}`);
    } else if (provider === "ollama") {
      const base = parseAllowedOllamaBase(body.gatewayUrl || "http://127.0.0.1:11434");
      targetUrl = new URL("/api/tags", base);
    } else {
      const rawBase = String(body.gatewayUrl || "https://api.openai.com/v1").replace(/\/+$/, "");
      targetUrl = validateSafeGatewayUrl(`${rawBase}/models`);
      if (apiKey) headers["Authorization"] = `Bearer ${apiKey}`;
    }

    const transport = targetUrl.protocol === "https:" ? https : http;
    const upReq = transport.request(
      {
        hostname: targetUrl.hostname,
        port: targetUrl.port || (targetUrl.protocol === "https:" ? 443 : 80),
        path: targetUrl.pathname + targetUrl.search,
        method: "GET",
        headers,
        timeout: 20000
      },
      (upRes) => {
        const chunks = [];
        upRes.on("data", (c) => chunks.push(c));
        upRes.on("end", () => {
          const rawTxt = Buffer.concat(chunks).toString("utf8");
          if ((upRes.statusCode || 500) >= 400) {
            res.writeHead(upRes.statusCode || 502, { "Content-Type": "application/json; charset=utf-8" });
            return res.end(JSON.stringify({ error: `Máy chủ AI trả lỗi HTTP ${upRes.statusCode}: ${rawTxt.slice(0, 300)}` }));
          }
          try {
            const j = JSON.parse(rawTxt || "{}");
            let models = [];
            if (Array.isArray(j.data)) models = j.data.map((m) => m.id).filter(Boolean);
            else if (Array.isArray(j.models)) models = j.models.map((m) => (m.name || "").replace(/^models\//, "")).filter(Boolean);
            res.writeHead(200, { "Content-Type": "application/json; charset=utf-8", "Cache-Control": "no-store" });
            res.end(JSON.stringify({ ok: true, models }));
          } catch (e) {
            res.writeHead(502, { "Content-Type": "application/json; charset=utf-8" });
            res.end(JSON.stringify({ error: "Phản hồi danh sách model không đúng JSON." }));
          }
        });
      }
    );
    upReq.on("error", (err) => {
      res.writeHead(502, { "Content-Type": "application/json; charset=utf-8" });
      res.end(JSON.stringify({ error: "Không kết nối được máy chủ AI: " + err.message }));
    });
    upReq.end();
  } catch (err) {
    res.writeHead(400, { "Content-Type": "application/json; charset=utf-8" });
    res.end(JSON.stringify({ error: err.message }));
  }
}

async function handleAiChatProxy(req, res) {
  if (!isLoopbackRequest(req)) {
    res.writeHead(403, { "Content-Type": "application/json; charset=utf-8" });
    return res.end(JSON.stringify({ error: "Chỉ cho phép gọi từ localhost." }));
  }
  try {
    const body = await readJsonBody(req, 15 * 1024 * 1024);
    const provider = String(body.provider || "gemini").toLowerCase();
    const apiKey = String(body.apiKey || "").trim();
    const model = String(body.model || "gemini-2.5-flash").trim();
    const stream = Boolean(body.stream);
    const messages = Array.isArray(body.messages) ? body.messages : [];
    const temperature = Number.isFinite(Number(body.temperature)) ? Number(body.temperature) : 0.2;

    let targetUrl;
    let payloadObj;
    const headers = { "Content-Type": "application/json" };

    if (provider === "gemini") {
      if (!apiKey) throw new Error("Chưa nhập Google Gemini API Key trong Cài đặt Hệ thống.");
      const cleanModel = model.replace(/^models\//, "") || "gemini-2.5-flash";
      const action = stream ? "streamGenerateContent?alt=sse&" : "generateContent?";
      targetUrl = new URL(`https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(cleanModel)}:${action}key=${encodeURIComponent(apiKey)}`);

      const sysMsg = messages.find((m) => m.role === "system");
      const chatMsgs = messages.filter((m) => m.role !== "system");
      const contents = chatMsgs.map((m) => {
        const parts = [];
        if (typeof m.content === "string") {
          parts.push({ text: m.content });
        } else if (Array.isArray(m.parts)) {
          parts.push(...m.parts);
        }
        return { role: m.role === "assistant" ? "model" : "user", parts };
      });
      payloadObj = {
        ...(sysMsg && sysMsg.content ? { systemInstruction: { parts: [{ text: String(sysMsg.content) }] } } : {}),
        contents: contents.length > 0 ? contents : [{ role: "user", parts: [{ text: "" }] }],
        generationConfig: {
          temperature,
          ...(body.jsonMode ? { responseMimeType: "application/json" } : {})
        }
      };
    } else if (provider === "ollama") {
      const base = parseAllowedOllamaBase(body.gatewayUrl || "http://127.0.0.1:11434");
      targetUrl = new URL("/api/chat", base);
      payloadObj = {
        model: model || "qwen3:4b",
        stream,
        ...(body.jsonMode ? { format: "json" } : {}),
        options: { temperature, num_ctx: Number(body.numCtx) || 16384 },
        messages: messages.map((m) => ({
          role: m.role,
          content: typeof m.content === "string" ? m.content : "",
          ...(Array.isArray(m.images) && m.images.length ? { images: m.images } : {})
        }))
      };
    } else {
      // Chuẩn OpenAI-compatible (OpenAI, DeepSeek, OpenRouter, vLLM, LM Studio...)
      const rawBase = String(body.gatewayUrl || "https://api.openai.com/v1").replace(/\/+$/, "");
      targetUrl = validateSafeGatewayUrl(`${rawBase}/chat/completions`);
      if (apiKey) headers["Authorization"] = `Bearer ${apiKey}`;
      payloadObj = {
        model: model || "gpt-4o-mini",
        stream,
        temperature,
        messages: messages.map((m) => ({ role: m.role, content: m.content }))
      };
    }

    const reqBuf = Buffer.from(JSON.stringify(payloadObj), "utf8");
    headers["Content-Length"] = reqBuf.length;

    const transport = targetUrl.protocol === "https:" ? https : http;
    const upReq = transport.request(
      {
        hostname: targetUrl.hostname,
        port: targetUrl.port || (targetUrl.protocol === "https:" ? 443 : 80),
        path: targetUrl.pathname + targetUrl.search,
        method: "POST",
        headers,
        timeout: 240000
      },
      (upRes) => {
        res.writeHead(upRes.statusCode || 200, {
          "Content-Type": upRes.headers["content-type"] || (stream ? "text/event-stream; charset=utf-8" : "application/json; charset=utf-8"),
          "Cache-Control": "no-store",
          Connection: "keep-alive"
        });
        upRes.pipe(res);
      }
    );

    req.on("close", () => {
      try { upReq.destroy(); } catch (_e) {}
    });

    upReq.on("error", (err) => {
      if (!res.headersSent) {
        res.writeHead(502, { "Content-Type": "application/json; charset=utf-8" });
      }
      res.end(JSON.stringify({ error: `Lỗi kết nối máy chủ AI (${targetUrl.hostname}): ${err.message}` }));
    });

    upReq.write(reqBuf);
    upReq.end();
  } catch (err) {
    res.writeHead(400, { "Content-Type": "application/json; charset=utf-8" });
    res.end(JSON.stringify({ error: err.message }));
  }
}

function handleGetOrgDb(req, res) {
  const dbPath = path.join(ROOT_DIR, "config", "org-database.json");
  try {
    if (!fs.existsSync(dbPath)) {
      res.writeHead(200, { "Content-Type": "application/json; charset=utf-8" });
      res.end(JSON.stringify({ ok: true, exists: false, db: null }));
      return;
    }
    const raw = fs.readFileSync(dbPath, "utf8");
    const db = JSON.parse(raw);
    res.writeHead(200, { "Content-Type": "application/json; charset=utf-8" });
    res.end(JSON.stringify({ ok: true, exists: true, db }));
  } catch (err) {
    res.writeHead(500, { "Content-Type": "application/json; charset=utf-8" });
    res.end(JSON.stringify({ error: "Lỗi đọc CSDL org-database.json: " + err.message }));
  }
}

function handleSaveOrgDb(req, res) {
  if (!isLoopbackRequest(req)) {
    res.writeHead(403, { "Content-Type": "application/json; charset=utf-8" });
    res.end(JSON.stringify({ error: "Chỉ cho phép ghi CSDL từ localhost." }));
    return;
  }
  readJsonBody(req, 6 * 1024 * 1024)
    .then((payload) => {
      const db = payload && payload.db ? payload.db : payload;
      if (!db || !Array.isArray(db.units)) {
        res.writeHead(400, { "Content-Type": "application/json; charset=utf-8" });
        res.end(JSON.stringify({ error: "Cấu trúc CSDL không hợp lệ (thiếu mảng units)." }));
        return;
      }
      const dbPath = path.join(ROOT_DIR, "config", "org-database.json");
      fs.mkdirSync(path.dirname(dbPath), { recursive: true });
      fs.writeFileSync(dbPath, JSON.stringify(db, null, 2), "utf8");
      res.writeHead(200, { "Content-Type": "application/json; charset=utf-8" });
      res.end(JSON.stringify({ ok: true, savedToDisk: true, unitsCount: db.units.length }));
    })
    .catch((err) => {
      res.writeHead(400, { "Content-Type": "application/json; charset=utf-8" });
      res.end(JSON.stringify({ error: err.message }));
    });
}

function handleSaveConfigText(req, res) {
  if (!isLoopbackRequest(req)) {
    res.writeHead(403, { "Content-Type": "application/json; charset=utf-8" });
    res.end(JSON.stringify({ error: "Chỉ cho phép ghi file cấu hình từ localhost." }));
    return;
  }

  readJsonBody(req, 6 * 1024 * 1024)
    .then((payload) => {
      const targetPath = ALLOWED_CONFIG_TEXT_FILES[payload.kind];
      if (!targetPath || typeof payload.content !== "string") {
        res.writeHead(400, { "Content-Type": "application/json; charset=utf-8" });
        res.end(JSON.stringify({ error: "Tham số kind (rules|duties|prompts|history) hoặc content không hợp lệ." }));
        return;
      }
      fs.mkdirSync(path.dirname(targetPath), { recursive: true });
      fs.writeFileSync(targetPath, payload.content, "utf8");
      res.writeHead(200, {
        "Content-Type": "application/json; charset=utf-8",
        "Cache-Control": "no-store"
      });
      res.end(JSON.stringify({ ok: true, file: path.basename(targetPath), bytes: Buffer.byteLength(payload.content, "utf8") }));
    })
    .catch((err) => {
      res.writeHead(500, { "Content-Type": "application/json; charset=utf-8" });
      res.end(JSON.stringify({ error: err.message }));
    });
}

function handleSaveConfigCsv(req, res) {
  const remote = req.socket && req.socket.remoteAddress ? req.socket.remoteAddress : "";
  const isLoopback = remote === "127.0.0.1" || remote === "::1" || remote === "::ffff:127.0.0.1";
  if (!isLoopback) {
    res.writeHead(403, { "Content-Type": "application/json; charset=utf-8" });
    res.end(JSON.stringify({ error: "Chỉ cho phép ghi file cấu hình từ localhost." }));
    return;
  }

  const chunks = [];
  let totalLen = 0;
  req.on("data", (c) => {
    totalLen += c.length;
    if (totalLen <= 2 * 1024 * 1024) chunks.push(c);
  });
  req.on("end", () => {
    try {
      const payload = JSON.parse(Buffer.concat(chunks).toString("utf8") || "{}");
      const kind = payload.kind;
      const targetPath = ALLOWED_CONFIG_CSV_FILES[kind];
      if (!targetPath || typeof payload.content !== "string" || !payload.content.trim()) {
        res.writeHead(400, { "Content-Type": "application/json; charset=utf-8" });
        res.end(JSON.stringify({ error: "Tham số kind (units|doctypes) hoặc content không hợp lệ." }));
        return;
      }
      fs.mkdirSync(path.dirname(targetPath), { recursive: true });
      const cleanBody = payload.content.replace(/^\uFEFF/, "");
      fs.writeFileSync(targetPath, "\uFEFF" + cleanBody, "utf8");
      res.writeHead(200, {
        "Content-Type": "application/json; charset=utf-8",
        "Cache-Control": "no-store"
      });
      res.end(JSON.stringify({ ok: true, file: path.basename(targetPath), bytes: Buffer.byteLength(cleanBody, "utf8") }));
    } catch (err) {
      res.writeHead(500, { "Content-Type": "application/json; charset=utf-8" });
      res.end(JSON.stringify({ error: err.message }));
    }
  });
}

function runExecFileText(cmd, args, timeoutMs = 6000) {
  return new Promise((resolve) => {
    try {
      execFile(cmd, args, { timeout: timeoutMs, windowsHide: true }, (err, stdout, stderr) => {
        resolve({ ok: !err, stdout: String(stdout || ""), stderr: String(stderr || "") });
      });
    } catch (_e) {
      resolve({ ok: false, stdout: "", stderr: "" });
    }
  });
}

function fetchLocalOllamaTags() {
  return new Promise((resolve) => {
    const req = http.get("http://127.0.0.1:11434/api/tags", { timeout: 2500 }, (r) => {
      let body = "";
      r.on("data", (c) => (body += c));
      r.on("end", () => {
        try {
          const parsed = JSON.parse(body || "{}");
          const models = Array.isArray(parsed.models) ? parsed.models.map((m) => String(m.name || "").trim()).filter(Boolean) : [];
          resolve({ running: true, models });
        } catch (_e) {
          resolve({ running: false, models: [] });
        }
      });
    });
    req.on("error", () => resolve({ running: false, models: [] }));
    req.on("timeout", () => {
      req.destroy();
      resolve({ running: false, models: [] });
    });
  });
}

async function handleScanHardware(req, res) {
  if (!isLoopbackRequest(req)) {
    res.writeHead(403, { "Content-Type": "application/json; charset=utf-8" });
    return res.end(JSON.stringify({ error: "Chỉ cho phép quét phần cứng từ máy cục bộ." }));
  }
  try {
    const cpus = os.cpus() || [];
    const totalRamGb = Math.round((os.totalmem() / (1024 ** 3)) * 10) / 10;
    const freeRamGb = Math.round((os.freemem() / (1024 ** 3)) * 10) / 10;

    let gpus = [];
    let diskFreeGb = null;
    if (process.platform === "win32") {
      const nv = await runExecFileText("nvidia-smi", ["--query-gpu=name,memory.total", "--format=csv,noheader,nounits"], 3500);
      if (nv.ok && nv.stdout.trim()) {
        gpus = nv.stdout.trim().split(/\r?\n/).map((line) => {
          const [name, mb] = line.split(",").map((s) => s.trim());
          return { name: name || "NVIDIA GPU", vramGb: mb ? Math.round((Number(mb) / 1024) * 10) / 10 : 0, vendor: "nvidia" };
        });
      }
      const psScript =
        "$g = Get-CimInstance Win32_VideoController | Select-Object Name,AdapterRAM; " +
        "$d = Get-PSDrive -Name C,D -ErrorAction SilentlyContinue | Select-Object Name,Free; " +
        "@{ gpus = @($g); drives = @($d) } | ConvertTo-Json -Compress";
      const ps = await runExecFileText("powershell.exe", ["-NoProfile", "-Command", psScript], 5000);
      if (ps.ok && ps.stdout.trim()) {
        try {
          const info = JSON.parse(ps.stdout.trim());
          if (gpus.length === 0 && info.gpus) {
            const list = Array.isArray(info.gpus) ? info.gpus : [info.gpus];
            gpus = list.filter((x) => x && x.Name).map((x) => ({
              name: String(x.Name),
              vramGb: x.AdapterRAM ? Math.round((Number(x.AdapterRAM) / (1024 ** 3)) * 10) / 10 : 0,
              vendor: /nvidia/i.test(x.Name) ? "nvidia" : /amd|radeon/i.test(x.Name) ? "amd" : "integrated"
            }));
          }
          if (info.drives) {
            const drvs = Array.isArray(info.drives) ? info.drives : [info.drives];
            const best = drvs.find((d) => String(d.Name).toUpperCase() === "C") || drvs[0];
            if (best && best.Free) diskFreeGb = Math.round((Number(best.Free) / (1024 ** 3)) * 10) / 10;
          }
        } catch (_e) {}
      }
    }

    const verRes = await runExecFileText("ollama", ["--version"], 3000);
    const tagsRes = await fetchLocalOllamaTags();
    const ollamaInstalled = verRes.ok || tagsRes.running;
    const maxVramGb = gpus.reduce((mx, g) => Math.max(mx, Number(g.vramGb) || 0), 0);

    let tier = "light";
    let tierLabel = "Máy nhẹ / CPU phổ thông";
    if (maxVramGb >= 10 || totalRamGb >= 30) {
      tier = "heavy";
      tierLabel = "Máy mạnh (RAM lớn / GPU VRAM ≥ 10 GB)";
    } else if (maxVramGb >= 4 || totalRamGb >= 14) {
      tier = "medium";
      tierLabel = "Máy tầm trung (RAM ~16 GB / GPU 4–8 GB)";
    }

    const installedSet = new Set(tagsRes.models.map((m) => m.toLowerCase()));
    const isInstalled = (name) => installedSet.has(name.toLowerCase()) || installedSet.has(`${name.toLowerCase()}:latest`);

    const catalog = [
      {
        name: "qwen2.5:1.5b",
        sizeText: "~1.0 GB",
        minTier: "light",
        purpose: "Nhẹ nhất — soạn nhanh & sửa chính tả trên máy RAM 8 GB",
        recommended: tier === "light"
      },
      {
        name: "qwen3:1.7b",
        sizeText: "~1.4 GB",
        minTier: "light",
        purpose: "Thế hệ mới nhỏ gọn, tiếng Việt tốt trên CPU",
        recommended: tier === "light"
      },
      {
        name: "qwen3:4b",
        sizeText: "~2.6 GB",
        minTier: "medium",
        purpose: "Cân bằng nhất cho máy 16 GB RAM — văn phong hành chính mượt",
        recommended: tier === "medium"
      },
      {
        name: "qwen2.5:7b",
        sizeText: "~4.7 GB",
        minTier: "heavy",
        purpose: "Chuyên sâu phân tích & soạn văn bản dài, độ chính xác cao",
        recommended: tier === "heavy"
      },
      {
        name: "qwen3:8b",
        sizeText: "~5.2 GB",
        minTier: "heavy",
        purpose: "Suy luận sâu tiếng Việt rất tốt (RAM ≥ 16–32 GB / GPU ≥ 6 GB)",
        recommended: tier === "heavy"
      },
      {
        name: "qwen2.5vl:3b",
        sizeText: "~3.2 GB",
        minTier: "medium",
        purpose: "Vision OCR cục bộ — đọc ảnh chụp & PDF scan không cần mạng",
        recommended: tier !== "light"
      }
    ].map((m) => ({ ...m, installed: isInstalled(m.name) }));

    res.writeHead(200, { "Content-Type": "application/json; charset=utf-8" });
    res.end(JSON.stringify({
      hardware: {
        cpuModel: cpus[0] ? cpus[0].model.trim() : "CPU",
        cpuCores: cpus.length,
        totalRamGb,
        freeRamGb,
        gpus,
        maxVramGb,
        diskFreeGb,
        tier,
        tierLabel
      },
      ollamaInstalled,
      ollamaRunning: tagsRes.running,
      ollamaVersion: verRes.stdout.trim(),
      installedModels: tagsRes.models,
      recommendations: catalog
    }));
  } catch (err) {
    res.writeHead(500, { "Content-Type": "application/json; charset=utf-8" });
    res.end(JSON.stringify({ error: err.message }));
  }
}

async function handleOllamaInstall(req, res) {
  if (!isLoopbackRequest(req)) {
    res.writeHead(403, { "Content-Type": "application/json; charset=utf-8" });
    return res.end(JSON.stringify({ error: "Forbidden" }));
  }
  try {
    const tmpInstaller = path.join(os.tmpdir(), "OllamaSetup.exe");
    const wg = await runExecFileText("winget", ["--version"], 2500);
    if (wg.ok) {
      const child = spawn("winget", ["install", "-e", "--id", "Ollama.Ollama", "--accept-package-agreements", "--accept-source-agreements"], {
        detached: true,
        stdio: "ignore",
        windowsHide: false
      });
      child.unref();
      res.writeHead(200, { "Content-Type": "application/json; charset=utf-8" });
      return res.end(JSON.stringify({ ok: true, method: "winget", message: "Đã khởi chạy cài đặt Ollama qua winget. Vui lòng chờ hoàn tất rồi bấm Quét lại." }));
    }
    const psCmd = `Invoke-WebRequest -Uri 'https://ollama.com/download/OllamaSetup.exe' -OutFile '${tmpInstaller.replace(/'/g, "''")}'; Start-Process '${tmpInstaller.replace(/'/g, "''")}'`;
    const child = spawn("powershell.exe", ["-NoProfile", "-Command", psCmd], { detached: true, stdio: "ignore" });
    child.unref();
    res.writeHead(200, { "Content-Type": "application/json; charset=utf-8" });
    res.end(JSON.stringify({ ok: true, method: "installer", message: "Đang tải OllamaSetup.exe chính thức và mở trình cài đặt Windows..." }));
  } catch (err) {
    res.writeHead(500, { "Content-Type": "application/json; charset=utf-8" });
    res.end(JSON.stringify({ error: err.message }));
  }
}

async function handleOllamaPull(req, res) {
  if (!isLoopbackRequest(req)) {
    res.writeHead(403, { "Content-Type": "application/json; charset=utf-8" });
    return res.end(JSON.stringify({ error: "Forbidden" }));
  }
  try {
    const body = await readJsonBody(req, 64 * 1024);
    const modelName = String(body.name || "").trim();
    if (!modelName || !/^[a-zA-Z0-9._:/-]+$/.test(modelName)) {
      res.writeHead(400, { "Content-Type": "application/json; charset=utf-8" });
      return res.end(JSON.stringify({ error: "Tên mô hình không hợp lệ." }));
    }

    const payload = JSON.stringify({ name: modelName, stream: true });
    const proxyReq = http.request(
      {
        hostname: "127.0.0.1",
        port: 11434,
        path: "/api/pull",
        method: "POST",
        headers: {
          "Content-Type": "application/json",
          "Content-Length": Buffer.byteLength(payload)
        }
      },
      (proxyRes) => {
        res.writeHead(proxyRes.statusCode || 200, {
          "Content-Type": "application/x-ndjson; charset=utf-8",
          "Cache-Control": "no-cache",
          "Access-Control-Allow-Origin": "*"
        });
        proxyRes.pipe(res);
      }
    );
    proxyReq.on("error", (err) => {
      if (!res.headersSent) {
        res.writeHead(502, { "Content-Type": "application/json; charset=utf-8" });
      }
      res.end(JSON.stringify({ error: "Không kết nối được Ollama tại 127.0.0.1:11434: " + err.message }));
    });
    proxyReq.write(payload);
    proxyReq.end();
  } catch (err) {
    if (!res.headersSent) {
      res.writeHead(500, { "Content-Type": "application/json; charset=utf-8" });
      res.end(JSON.stringify({ error: err.message }));
    }
  }
}

function handleRequest(req, res) {
  const rawUrl = (req.url || "/").split("?")[0];

  if (rawUrl === "/api/ollama/tags" && req.method === "GET") {
    return proxyToOllama(req, res, "/api/tags");
  }
  if (rawUrl === "/api/ollama/chat" && req.method === "POST") {
    return proxyToOllama(req, res, "/api/chat");
  }
  if (rawUrl === "/api/ai/chat" && req.method === "POST") {
    return handleAiChatProxy(req, res);
  }
  if (rawUrl === "/api/ai/models" && req.method === "POST") {
    return handleAiModelsList(req, res);
  }
  if (rawUrl === "/api/ai/scan-hardware" && req.method === "GET") {
    return handleScanHardware(req, res);
  }
  if (rawUrl === "/api/ai/ollama-install" && req.method === "POST") {
    return handleOllamaInstall(req, res);
  }
  if (rawUrl === "/api/ai/ollama-pull" && req.method === "POST") {
    return handleOllamaPull(req, res);
  }
  if (rawUrl === "/api/docs/extract" && req.method === "POST") {
    return handleDocsExtract(req, res);
  }
  if (rawUrl === "/api/docs/render-pdf-pages" && req.method === "POST") {
    return handleRenderPdfPages(req, res);
  }
  if (rawUrl === "/api/docs/ocr" && req.method === "POST") {
    return handleDocsOcr(req, res);
  }
  if (rawUrl === "/api/config/save-csv" && req.method === "POST") {
    return handleSaveConfigCsv(req, res);
  }
  if (rawUrl === "/api/config/save-text" && req.method === "POST") {
    return handleSaveConfigText(req, res);
  }
  if (rawUrl === "/api/org-db" && req.method === "GET") {
    return handleGetOrgDb(req, res);
  }
  if (rawUrl === "/api/org-db" && req.method === "POST") {
    return handleSaveOrgDb(req, res);
  }

  const relPath = rawUrl === "/" ? "taskpane.html" : rawUrl.replace(/^\/+/, "");
  const safePath = path.normalize(relPath).replace(/^(\.\.(\/|\\|$))+/, "");
  const fullPath = path.join(ROOT_DIR, safePath);

  if (!fullPath.startsWith(ROOT_DIR)) {
    res.writeHead(403);
    res.end("Forbidden");
    return;
  }

  fs.stat(fullPath, (err, stats) => {
    if (err || !stats.isFile()) {
      res.writeHead(404, { "Content-Type": "text/plain; charset=utf-8" });
      res.end("Not Found: " + safePath);
      return;
    }

    const ext = path.extname(fullPath).toLowerCase();
    const contentType = MIME_TYPES[ext] || "application/octet-stream";
    const isImage = ext === ".png" || ext === ".jpg" || ext === ".svg" || ext === ".ico";

    const headers = {
      "Content-Type": contentType,
      "Content-Length": stats.size,
      "Access-Control-Allow-Origin": "*"
    };

    if (isImage) {
      // QUAN TRỌNG: Office Desktop (WinINet) cần Cache-Control cho phép lưu đĩa để hiển thị icon Ribbon HTTPS
      headers["Cache-Control"] = "public, max-age=86400";
      headers["Last-Modified"] = stats.mtime.toUTCString();
      headers["ETag"] = `"${stats.size}-${Math.floor(stats.mtimeMs)}"`;
    } else {
      headers["Cache-Control"] = "no-store, no-cache, must-revalidate, proxy-revalidate";
      headers["Pragma"] = "no-cache";
      headers["Expires"] = "0";
    }

    res.writeHead(200, headers);
    if (req.method === "HEAD") {
      res.end();
      return;
    }
    fs.createReadStream(fullPath).pipe(res);
  });
}

const tlsOptions = loadTlsOptions();
const serverV4 = https.createServer(tlsOptions, handleRequest);
serverV4.listen(PORT, "127.0.0.1", () => {
  console.log(`[PCĐT Offline Server] Đang chạy tại https://localhost:${PORT}/taskpane.html (IPv4)`);
});

// Lắng nghe thêm IPv6 (::1) vì Windows ưu tiên phân giải localhost -> ::1 trước khi rơi về 127.0.0.1
const serverV6 = https.createServer(tlsOptions, handleRequest);
serverV6.on("error", () => {});
serverV6.listen(PORT, "::1", () => {
  console.log(`[PCĐT Offline Server] Đang chạy tại https://[::1]:${PORT}/taskpane.html (IPv6)`);
});
