// Local HTTPS host for the CodeSheet task pane + server-side proxy to the
// configured OpenAI-compatible provider. The pane only talks to this origin,
// so no CORS and no mixed content, and the API key never reaches the browser.

import https from "node:https";
import http from "node:http";
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

const ROOT = path.dirname(fileURLToPath(import.meta.url));
const CONFIG_PATH = path.join(ROOT, "config.json");

function readConfig() {
  const raw = JSON.parse(fs.readFileSync(CONFIG_PATH, "utf8"));
  const p = raw.provider || {};
  return {
    port: Number(raw.port || 3000),
    provider: {
      label: String(p.label || "Custom"),
      baseUrl: String(p.baseUrl || raw.baseUrl || "http://localhost:20128/v1"),
      apiKey: String(p.apiKey ?? raw.apiKey ?? ""),
      model: String(p.model || raw.model || "first"),
      models: Array.isArray(p.models) ? p.models.filter((m) => typeof m === "string") : []
    }
  };
}

let cfg = readConfig();
const PORT = cfg.port;
let modelCache = { at: 0, list: [] };
let modelWarming = false;

function saveConfig(next) {
  const out = {
    port: next.port,
    provider: {
      label: next.provider.label,
      baseUrl: next.provider.baseUrl.replace(/\/+$/, ""),
      apiKey: next.provider.apiKey,
      model: next.provider.model,
      models: next.provider.models
    }
  };
  const tmp = `${CONFIG_PATH}.tmp`;
  fs.writeFileSync(tmp, `${JSON.stringify(out, null, 2)}\n`, "utf8");
  fs.renameSync(tmp, CONFIG_PATH);
  cfg = next;
  modelCache = { at: 0, list: [] };
}

const baseUrl = () => cfg.provider.baseUrl.replace(/\/+$/, "");
const pickClient = (url) => (url.protocol === "https:" ? https : http);
const defaultPort = (url) => url.port || (url.protocol === "https:" ? 443 : 80);

const MIME = {
  ".html": "text/html; charset=utf-8",
  ".js": "text/javascript; charset=utf-8",
  ".css": "text/css; charset=utf-8",
  ".json": "application/json; charset=utf-8",
  ".png": "image/png",
  ".svg": "image/svg+xml",
  ".ico": "image/x-icon"
};

function upstreamHeaders(extra = {}) {
  const headers = { ...extra };
  if (!headers.accept) headers.accept = "application/json";
  if (cfg.provider.apiKey) headers.authorization = `Bearer ${cfg.provider.apiKey}`;
  return headers;
}

function proxy(req, res) {
  const suffix = req.url.slice("/api".length); // /chat/completions
  let target;
  try {
    target = new URL(baseUrl() + suffix);
  } catch {
    res.writeHead(400, { "content-type": "application/json" });
    return res.end(JSON.stringify({ error: { message: "base URL provider tidak valid" } }));
  }

  const headers = upstreamHeaders({ ...req.headers });
  headers.host = target.host;
  delete headers.cookie;
  delete headers.origin;
  delete headers.referer;
  delete headers["x-forwarded-for"];

  const upstream = pickClient(target).request(
    {
      protocol: target.protocol,
      hostname: target.hostname,
      port: defaultPort(target),
      path: target.pathname + target.search,
      method: req.method,
      headers
    },
    (up) => {
      res.writeHead(up.statusCode || 502, up.headers);
      up.pipe(res);
    }
  );

  upstream.setTimeout(300000, () => upstream.destroy(new Error("provider timeout")));
  upstream.on("error", (err) => {
    if (res.headersSent) return res.destroy();
    res.writeHead(502, { "content-type": "application/json" });
    res.end(
      JSON.stringify({
        error: { message: `provider tidak terjangkau (${cfg.provider.baseUrl}): ${err.message}` }
      })
    );
  });

  req.pipe(upstream);
}

function assetVersion() {
  let h = 0;
  for (const f of ["taskpane.js", "taskpane.css", "taskpane.html"]) {
    try {
      h = (h * 31 + Math.floor(fs.statSync(path.join(ROOT, f)).mtimeMs)) % 1e9;
    } catch {
      /* file missing: version stays stable */
    }
  }
  return String(h);
}

function mergedModels(ids = []) {
  return [...new Set([cfg.provider.model, ...(cfg.provider.models || []), ...ids])].filter(Boolean);
}

function extractModelIds(raw) {
  const parsed = JSON.parse(raw);
  const list = Array.isArray(parsed) ? parsed : parsed.data || parsed.models || [];
  return list.map((m) => (typeof m === "string" ? m : m && (m.id || m.name))).filter(Boolean);
}

function listModels(res, force) {
  const now = Date.now();
  if (!force && modelCache.list.length && now - modelCache.at < 60000) {
    res.writeHead(200, { "content-type": "application/json", "cache-control": "no-store" });
    return res.end(JSON.stringify({ models: mergedModels(modelCache.list), model: cfg.provider.model }));
  }

  let target;
  try {
    target = new URL(`${baseUrl()}/models`);
  } catch {
    res.writeHead(200, { "content-type": "application/json", "cache-control": "no-store" });
    return res.end(JSON.stringify({ models: mergedModels(), model: cfg.provider.model, error: "bad base URL" }));
  }

  const up = pickClient(target).request(
    {
      protocol: target.protocol,
      hostname: target.hostname,
      port: defaultPort(target),
      path: target.pathname + target.search,
      method: "GET",
      headers: upstreamHeaders(),
      timeout: 25000
    },
    (r) => {
      let raw = "";
      r.setEncoding("utf8");
      r.on("data", (c) => (raw += c));
      r.on("end", () => {
        let ids = [];
        try {
          ids = extractModelIds(raw);
        } catch {
          ids = [];
        }
        if (ids.length) modelCache = { at: Date.now(), list: ids };
        const merged = mergedModels(ids);
        res.writeHead(200, { "content-type": "application/json", "cache-control": "no-store" });
        res.end(
          JSON.stringify({
            models: merged,
            model: cfg.provider.model,
            status: r.statusCode,
            error: ids.length ? undefined : `provider /models: HTTP ${r.statusCode}`
          })
        );
      });
    }
  );
  up.on("timeout", () => up.destroy(new Error("model list timeout")));
  up.on("error", (err) => {
    res.writeHead(200, { "content-type": "application/json", "cache-control": "no-store" });
    if (!modelCache.list.length) modelCache = { at: 0, list: [] };
    res.end(
      JSON.stringify({
        models: mergedModels(),
        model: cfg.provider.model,
        error: err.message
      })
    );
    warmModelCache();
  });
  up.end();
}

// Provider besar (ribuan model) sering lewat 25 detik di panggilan pertama.
// Isi cache di latar dengan timeout panjang supaya permintaan berikutnya instan.
function warmModelCache() {
  if (modelWarming) return;
  let target;
  try {
    target = new URL(`${baseUrl()}/models`);
  } catch {
    return;
  }
  modelWarming = true;
  const up = pickClient(target).request(
    {
      protocol: target.protocol,
      hostname: target.hostname,
      port: defaultPort(target),
      path: target.pathname + target.search,
      method: "GET",
      headers: upstreamHeaders(),
      timeout: 90000
    },
    (r) => {
      let raw = "";
      r.setEncoding("utf8");
      r.on("data", (c) => (raw += c));
      r.on("end", () => {
        modelWarming = false;
        let ids = [];
        try {
          ids = extractModelIds(raw);
        } catch {
          ids = [];
        }
        if (ids.length) modelCache = { at: Date.now(), list: ids };
        console.log(`[CodeSheet] model cache ${ids.length ? ids.length + " model" : "kosong"}`);
      });
    }
  );
  up.on("timeout", () => up.destroy(new Error("model warm timeout")));
  up.on("error", () => {
    modelWarming = false;
  });
  up.end();
}

function providerView() {
  const key = cfg.provider.apiKey;
  return {
    label: cfg.provider.label,
    baseUrl: baseUrl(),
    model: cfg.provider.model,
    models: cfg.provider.models,
    hasKey: Boolean(key),
    maskedKey: key ? `${key.slice(0, 4)}…${key.slice(-4)}` : ""
  };
}

function readJson(req, limit = 65536) {
  return new Promise((resolve, reject) => {
    let raw = "";
    req.setEncoding("utf8");
    req.on("data", (chunk) => {
      raw += chunk;
      if (raw.length > limit) {
        reject(new Error("body too large"));
        req.destroy();
      }
    });
    req.on("end", () => {
      if (!raw) return resolve({});
      try {
        resolve(JSON.parse(raw));
      } catch {
        reject(new Error("body bukan JSON valid"));
      }
    });
    req.on("error", reject);
  });
}

async function saveProvider(req, res) {
  const body = await readJson(req);
  const next = {
    port: cfg.port,
    provider: { ...cfg.provider }
  };

  if (typeof body.baseUrl === "string" && body.baseUrl.trim()) {
    let url;
    try {
      url = new URL(body.baseUrl.trim());
    } catch {
      res.writeHead(400, { "content-type": "application/json" });
      return res.end(JSON.stringify({ error: "base URL tidak valid" }));
    }
    if (url.protocol !== "http:" && url.protocol !== "https:") {
      res.writeHead(400, { "content-type": "application/json" });
      return res.end(JSON.stringify({ error: "base URL harus http atau https" }));
    }
    next.provider.baseUrl = body.baseUrl.trim().replace(/\/+$/, "");
  }

  if (typeof body.label === "string") next.provider.label = body.label.trim().slice(0, 80) || "Custom";
  if (typeof body.model === "string" && body.model.trim()) next.provider.model = body.model.trim().slice(0, 200);
  if (body.clearKey === true) next.provider.apiKey = "";
  if (typeof body.apiKey === "string" && body.apiKey.trim()) next.provider.apiKey = body.apiKey.trim();
  if (Array.isArray(body.models)) {
    next.provider.models = body.models.filter((m) => typeof m === "string" && m.trim()).slice(0, 200);
  }

  saveConfig(next);
  res.writeHead(200, { "content-type": "application/json", "cache-control": "no-store" });
  res.end(JSON.stringify(providerView()));
}

function sendFile(res, filePath) {
  fs.readFile(filePath, (err, buf) => {
    if (err) {
      res.writeHead(404, { "content-type": "text/plain" });
      return res.end("not found");
    }
    res.writeHead(200, {
      "content-type": MIME[path.extname(filePath).toLowerCase()] || "application/octet-stream",
      "cache-control": "no-store"
    });
    res.end(buf);
  });
}

let httpsOptions;
try {
  const devCerts = (await import("office-addin-dev-certs")).default;
  httpsOptions = await devCerts.getHttpsServerOptions();
} catch {
  console.error("[CodeSheet] office-addin-dev-certs missing. Run: npm install");
  process.exit(1);
}

const server = https.createServer(httpsOptions, async (req, res) => {
  const urlPath = decodeURIComponent(req.url.split("?")[0]);
  const query = new URL(req.url, "https://localhost").searchParams;

  if (urlPath === "/api/provider") {
    if (req.method === "GET") {
      res.writeHead(200, { "content-type": "application/json", "cache-control": "no-store" });
      return res.end(JSON.stringify(providerView()));
    }
    if (req.method === "POST") {
      try {
        return await saveProvider(req, res);
      } catch (err) {
        res.writeHead(400, { "content-type": "application/json" });
        return res.end(JSON.stringify({ error: err.message }));
      }
    }
    res.writeHead(405, { "content-type": "application/json" });
    return res.end(JSON.stringify({ error: "method not allowed" }));
  }

  if (urlPath.startsWith("/api/")) return proxy(req, res);

  if (urlPath === "/api-models") return listModels(res, query.has("refresh"));

  if (urlPath === "/app-config") {
    res.writeHead(200, { "content-type": "application/json", "cache-control": "no-store" });
    return res.end(
      JSON.stringify({ model: cfg.provider.model, gateway: baseUrl(), provider: providerView() })
    );
  }

  if (urlPath === "/asset-version") {
    res.writeHead(200, { "content-type": "application/json", "cache-control": "no-store" });
    return res.end(JSON.stringify({ v: assetVersion() }));
  }

  const PUBLIC_ASSETS = new Set([
    "taskpane.html",
    "taskpane.js",
    "taskpane.css",
    "icon-32.png",
    "icon-80.png",
    "manifest.xml"
  ]);
  const rel = (urlPath === "/" ? "taskpane.html" : urlPath).replace(/^\/+/, "");
  const rootPrefix = ROOT.endsWith(path.sep) ? ROOT : `${ROOT}${path.sep}`;
  const filePath = path.resolve(ROOT, rel);
  if (!filePath.startsWith(rootPrefix) || !PUBLIC_ASSETS.has(rel)) {
    res.writeHead(403, { "content-type": "text/plain" }).end("forbidden");
    return;
  }
  sendFile(res, filePath);
});

server.listen(PORT, "127.0.0.1", () => {
  console.log(`[CodeSheet] pane     https://localhost:${PORT}/taskpane.html`);
  console.log(`[CodeSheet] provider ${baseUrl()}  model=${cfg.provider.model}`);
});
