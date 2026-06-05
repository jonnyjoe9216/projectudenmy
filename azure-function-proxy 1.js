const http = require("http");
const { Readable } = require("stream");
const fs = require("fs");
const path = require("path");

function loadDotEnv() {
  const envPath = path.join(__dirname, ".env");
  if (!fs.existsSync(envPath)) return;

  const content = fs.readFileSync(envPath, "utf8");
  content.split(/\r?\n/).forEach((line) => {
    const trimmed = line.trim();
    if (!trimmed || trimmed.startsWith("#")) return;
    const eq = trimmed.indexOf("=");
    if (eq <= 0) return;
    const key = trimmed.slice(0, eq).trim();
    let value = trimmed.slice(eq + 1).trim();
    if ((value.startsWith('"') && value.endsWith('"')) || (value.startsWith("'") && value.endsWith("'"))) {
      value = value.slice(1, -1);
    }
    if (!process.env[key]) {
      process.env[key] = value;
    }
  });
}

loadDotEnv();

const PORT = process.env.PORT || 8787;
const UPSTREAM_URL =
  process.env.PROJECT_ENDPOINT ||
  "https://openai-utility.openai.azure.com/openai/deployments/gpt-5.4/chat/completions";
const DEFAULT_AGENT = "Orchestrator:3";
const DEFAULT_API_VERSION = "2024-08-01-preview";
const DEFAULT_PROJECT_API_VERSION = process.env.AZURE_PROJECT_API_VERSION || "v1";
const ALLOWED_ORIGINS = new Set([
  "http://127.0.0.1:5500",
  "http://localhost:5500",
]);

const AAD_TENANT_ID = process.env.AZURE_TENANT_ID || process.env.TENANT_ID;
const AAD_CLIENT_ID = process.env.AZURE_CLIENT_ID || process.env.CLIENT_ID;
const AAD_CLIENT_SECRET = process.env.AZURE_CLIENT_SECRET || process.env.CLIENT_SECRET;

let aadTokenCache = { token: null, expiresAt: 0 };

function hasServicePrincipalConfig() {
  return Boolean(AAD_TENANT_ID && AAD_CLIENT_ID && AAD_CLIENT_SECRET);
}

async function getAadToken() {
  if (aadTokenCache.token && Date.now() < aadTokenCache.expiresAt - 300000) {
    return aadTokenCache.token;
  }

  const tokenUrl = `https://login.microsoftonline.com/${AAD_TENANT_ID}/oauth2/v2.0/token`;
  const body = new URLSearchParams({
    grant_type: "client_credentials",
    client_id: AAD_CLIENT_ID,
    client_secret: AAD_CLIENT_SECRET,
    scope: "https://ai.azure.com/.default",
  });

  const resp = await fetch(tokenUrl, {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body: body.toString(),
  });

  if (!resp.ok) {
    const details = await resp.text().catch(() => "");
    throw new Error(`AAD token request failed ${resp.status}: ${details || resp.statusText}`);
  }

  const json = await resp.json();
  aadTokenCache = {
    token: json.access_token,
    expiresAt: Date.now() + (json.expires_in || 3600) * 1000,
  };
  return aadTokenCache.token;
}

function setCorsHeaders(req, res) {
  const origin = req.headers.origin;
  if (origin && ALLOWED_ORIGINS.has(origin)) {
    res.setHeader("Access-Control-Allow-Origin", origin);
  }
  res.setHeader("Vary", "Origin");
  res.setHeader("Access-Control-Allow-Methods", "POST, OPTIONS");
  res.setHeader("Access-Control-Allow-Headers", "Content-Type");
}

function readJsonBody(req) {
  return new Promise((resolve, reject) => {
    let raw = "";
    req.on("data", (chunk) => {
      raw += chunk;
      if (raw.length > 1024 * 1024) {
        reject(new Error("Request payload too large"));
      }
    });
    req.on("end", () => {
      if (!raw) {
        resolve({});
        return;
      }
      try {
        resolve(JSON.parse(raw));
      } catch {
        reject(new Error("Invalid JSON payload"));
      }
    });
    req.on("error", reject);
  });
}

const server = http.createServer(async (req, res) => {
  setCorsHeaders(req, res);

  if (req.method === "OPTIONS") {
    res.writeHead(204);
    res.end();
    return;
  }

  if (req.method !== "POST" || req.url !== "/api/functionapp") {
    res.writeHead(404, { "Content-Type": "application/json" });
    res.end(JSON.stringify({ error: "Not found" }));
    return;
  }

  let payload;
  try {
    payload = await readJsonBody(req);
  } catch (err) {
    res.writeHead(400, { "Content-Type": "application/json" });
    res.end(JSON.stringify({ error: err.message }));
    return;
  }

  try {
    const apiKey = process.env.AZURE_AI_API_KEY || process.env.AZURE_OPENAI_API_KEY;
    const targetBase = (payload.projectEndpoint || process.env.AZURE_OPENAI_ENDPOINT || UPSTREAM_URL || "").trim();
    const isProjectEndpoint = targetBase.includes(".services.ai.azure.com/api/projects/");
    const hasAgentEndpoint = /\/agents\/[^/]+\/endpoint\/protocols\/openai\/responses/i.test(targetBase);
    const targetWithAgent = isProjectEndpoint && !hasAgentEndpoint
      ? `${targetBase.replace(/\/$/, "")}/agents/${encodeURIComponent(payload.agent || DEFAULT_AGENT)}/endpoint/protocols/openai/responses`
      : targetBase;
    const needsApiVersion =
      targetWithAgent.includes(".services.ai.azure.com/api/projects/") &&
      !targetWithAgent.includes("api-version=");
    const apiVersionToUse = isProjectEndpoint ? DEFAULT_PROJECT_API_VERSION : DEFAULT_API_VERSION;
    const targetUrl =
      needsApiVersion
        ? `${targetWithAgent}${targetWithAgent.includes("?") ? "&" : "?"}api-version=${apiVersionToUse}`
        : targetWithAgent;

    const outboundPayload = isProjectEndpoint
      ? {
          // Azure AI Projects agent OpenAI protocol expects Responses API schema.
          // Keep backward compatibility with existing frontend payloads (`text`, `action`).
          input:
            payload.input ||
            payload.text ||
            (Array.isArray(payload.messages)
              ? payload.messages
                  .map((m) => `${String(m.role || "user").toUpperCase()}: ${m.content || ""}`)
                  .join("\n\n")
              : ""),
          stream: Boolean(payload.stream),
        }
      : {
          messages: [
            {
              role: "user",
              content: payload.text || JSON.stringify(payload),
            },
          ],
          max_completion_tokens: 800,
        };

    const headers = { "Content-Type": "application/json" };
    if (isProjectEndpoint && hasServicePrincipalConfig()) {
      headers.Authorization = `Bearer ${await getAadToken()}`;
    } else if (apiKey) {
      headers["api-key"] = apiKey;
    }

    const upstream = await fetch(targetUrl, {
      method: "POST",
      headers,
      body: JSON.stringify(outboundPayload),
    });

    if (!upstream.ok) {
      const errText = await upstream.text().catch(() => "");
      res.writeHead(upstream.status, { "Content-Type": "application/json" });
      res.end(JSON.stringify({
        error: `Upstream API error ${upstream.status}`,
        endpoint: targetUrl,
        details: errText || upstream.statusText,
      }));
      return;
    }

    const contentType = upstream.headers.get("content-type") || "application/json";
    res.writeHead(upstream.status, { "Content-Type": contentType });

    if (!upstream.body) {
      res.end();
      return;
    }

    Readable.fromWeb(upstream.body).pipe(res);
  } catch (err) {
    res.writeHead(502, { "Content-Type": "application/json" });
    res.end(JSON.stringify({ error: `Proxy request failed: ${err.message}` }));
  }
});

server.listen(PORT, () => {
  console.log(`Azure project proxy running at http://127.0.0.1:${PORT}/api/functionapp`);
  console.log(`Upstream endpoint: ${UPSTREAM_URL}`);
  console.log(`Default agent: ${DEFAULT_AGENT}`);
  console.log(`Default api-version: ${DEFAULT_API_VERSION}`);
  console.log(`Project api-version: ${DEFAULT_PROJECT_API_VERSION}`);
  console.log(`Service principal auth: ${hasServicePrincipalConfig() ? "enabled" : "disabled"}`);
  console.log("Set AZURE_AI_API_KEY (or AZURE_OPENAI_API_KEY) if your project endpoint requires auth.");
});
