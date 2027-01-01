import express from "express";
import cors from "cors";
import { existsSync, mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";

const app = express();
const port = process.env.PORT || 8080;
const projectDir = dirname(fileURLToPath(import.meta.url));

const ALLOWED_ORIGINS = (process.env.ALLOWED_ORIGINS || "")
  .split(",")
  .map((s) => s.trim())
  .filter(Boolean);

const crossOriginMiddleware = cors({
  origin(origin, cb) {
    if (!origin || ALLOWED_ORIGINS.length === 0 || ALLOWED_ORIGINS.includes(origin)) {
      return cb(null, true);
    }
    return cb(new Error("CORS not allowed"));
  },
});

app.use((req, res, next) => {
  const origin = req.get("origin");
  const forwardedProtocol = req.get("x-forwarded-proto")?.split(",")[0].trim();
  const requestOrigin = `${forwardedProtocol || req.protocol}://${req.get("host")}`;

  // Same-origin requests do not need CORS headers or an ALLOWED_ORIGINS entry.
  if (origin && origin === requestOrigin) return next();
  return crossOriginMiddleware(req, res, next);
});
app.use(express.json({ limit: "5mb" }));
app.use("/outlook-addin", express.static(join(projectDir, "outlook-addin")));

const signatureStorePath = process.env.SIGSYNC_SIGNATURES_FILE || join(projectDir, "data", "signatures.json");
const signatureStoreDir = dirname(signatureStorePath);
if (!existsSync(signatureStoreDir)) mkdirSync(signatureStoreDir, { recursive: true });
if (!existsSync(signatureStorePath)) writeFileSync(signatureStorePath, "{}", "utf8");

function readSignatures() {
  try {
    return JSON.parse(readFileSync(signatureStorePath, "utf8"));
  } catch {
    return {};
  }
}

function writeSignatures(signatures) {
  writeFileSync(signatureStorePath, JSON.stringify(signatures, null, 2), "utf8");
}

const runtimeSignatures = {};

app.get("/", (_req, res) => {
  res.sendFile(join(projectDir, "index.html"));
});

app.get("/icon-32.png", (_req, res) => {
  res.sendFile(join(projectDir, "icon-32.png"));
});

app.get("/icon-80.png", (_req, res) => {
  res.sendFile(join(projectDir, "icon-80.png"));
});

app.get("/api/health", (_req, res) => {
  res.json({ ok: true, service: "sigsync-api" });
});

app.get("/api/signatures/:email", (req, res) => {
  const signatures = readSignatures();
  Object.assign(signatures, runtimeSignatures);
  const signature = signatures[String(req.params.email).trim().toLowerCase()];
  if (!signature) return res.status(404).json({ error: "Signature not found." });
  res.json(signature);
});

app.post("/api/signatures", (req, res) => {
  try {
    const email = String(req.body?.email || "").trim().toLowerCase();
    const signatureHtml = String(req.body?.signatureHtml || "").trim();
    if (!email || !signatureHtml) {
      return res.status(400).json({ error: "email and signatureHtml are required." });
    }
    const signatures = readSignatures();
    signatures[email] = {
      email,
      signatureHtml,
      profile: req.body.profile || {},
      updatedAt: new Date().toISOString(),
    };
    runtimeSignatures[email] = signatures[email];
    try {
      writeSignatures(signatures);
    } catch (error) {
      console.error("Signature file persistence failed; keeping the signature in runtime storage:", error.message);
    }
    res.status(201).json(signatures[email]);
  } catch (error) {
    console.error("Signature write failed:", error);
    res.status(500).json({ error: "Signature could not be saved.", detail: error.message });
  }
});

app.get("/api/signatures", (_req, res) => {
  res.json(Object.values(readSignatures()));
});

app.delete("/api/signatures/:email", (req, res) => {
  const signatures = readSignatures();
  const email = String(req.params.email).trim().toLowerCase();
  if (!signatures[email]) return res.status(404).json({ error: "Signature not found." });
  delete signatures[email];
  writeSignatures(signatures);
  res.status(204).end();
});

app.get("/api/microsoft/connect", (req, res) => {
  const tenantId =
    process.env.ENTRA_TENANT_ID ||
    process.env.AZURE_TENANT_ID ||
    "fcc582bf-b74f-4c18-9f96-a2318ecea69a";
  const clientId =
    process.env.ENTRA_CLIENT_ID ||
    process.env.AZURE_CLIENT_ID ||
    "8299a439-e211-49ba-bfd7-147666a13b3d";
  const redirectUri =
    process.env.MICROSOFT_REDIRECT_URI ||
    process.env.MICROSOFT_REDIRECT_URL ||
    "https://sigsync-production-b3650bc3.up.railway.app/api/microsoft/callback";

  if (!tenantId || !clientId || !redirectUri) {
    return res.status(500).json({
      error: "Microsoft OAuth configuration is incomplete.",
    });
  }

  const authorizeUrl = new URL(
    `https://login.microsoftonline.com/${encodeURIComponent(tenantId)}/oauth2/v2.0/authorize`
  );
  authorizeUrl.searchParams.set("client_id", clientId);
  authorizeUrl.searchParams.set("response_type", "code");
  authorizeUrl.searchParams.set("redirect_uri", redirectUri);
  authorizeUrl.searchParams.set("response_mode", "query");
  authorizeUrl.searchParams.set("scope", "openid profile offline_access User.Read");
  authorizeUrl.searchParams.set("state", req.ip || "sigsync");

  res.json({ authUrl: authorizeUrl.toString() });
});

app.get("/api/microsoft/callback", (req, res) => {
  const code = req.query.code;
  const error = req.query.error;
  const frontendUrl =
    process.env.FRONTEND_URL ||
    "https://sigsync-production-b3650bc3.up.railway.app/";

  if (error) {
    return res.status(400).send(`Microsoft sign-in failed: ${error}`);
  }
  if (!code) {
    return res.status(400).send("Microsoft sign-in callback did not include an authorization code.");
  }

  const redirectUrl = new URL(frontendUrl);
  redirectUrl.searchParams.set("microsoft_auth", "success");
  redirectUrl.searchParams.set("code", code);
  res.redirect(redirectUrl.toString());
});

async function getGraphToken() {
  const tenantId = process.env.ENTRA_TENANT_ID || process.env.AZURE_TENANT_ID;
  const clientId = process.env.ENTRA_CLIENT_ID || process.env.AZURE_CLIENT_ID;
  const clientSecret =
    process.env.ENTRA_CLIENT_SECRET || process.env.AZURE_CLIENT_SECRET;

  if (!tenantId || !clientId || !clientSecret) {
    throw new Error("Microsoft Graph configuration is incomplete.");
  }

  const url = `https://login.microsoftonline.com/${encodeURIComponent(tenantId)}/oauth2/v2.0/token`;
  const body = new URLSearchParams({
    grant_type: "client_credentials",
    client_id: clientId,
    client_secret: clientSecret,
    scope: "https://graph.microsoft.com/.default",
  });

  const res = await fetch(url, {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body,
  });
  if (!res.ok) {
    throw new Error(`Token error (${res.status}): ${await res.text()}`);
  }
  const data = await res.json();
  return data.access_token;
}

app.get("/api/microsoft/users", async (req, res) => {
  try {
    // Optional: verify incoming Bearer token from SigSync if you enforce auth on the API
    const token = await getGraphToken();
    const graphUrl =
      "https://graph.microsoft.com/v1.0/users?$select=id,displayName,jobTitle,mail,userPrincipalName,businessPhones,mobilePhone,streetAddress&$top=999";

    const graphRes = await fetch(graphUrl, {
      headers: { Authorization: `Bearer ${token}` },
    });
    if (!graphRes.ok) {
      return res.status(graphRes.status).json({ error: await graphRes.text() });
    }

    const data = await graphRes.json();
    res.json({ users: data.value || [] });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.listen(port, () => {
  console.log(`SigSync API listening on port ${port}`);
});
