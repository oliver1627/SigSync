import express from "express";
import { createRemoteJWKSet, jwtVerify } from "jose";
import { existsSync, mkdirSync, readFileSync, renameSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";

const dir = dirname(fileURLToPath(import.meta.url));
const env = process.env;
const tenant = env.ENTRA_TENANT_ID || "460ca94e-2a58-4367-9b27-e7d232c8f4b1";
const clientId = env.ENTRA_CLIENT_ID || "67a33ce2-369f-4ce2-8b62-ed86e8847da6";
const host = env.PUBLIC_HOST || "sigsync-production-b3650bc3.up.railway.app";
const store = env.SIGSYNC_SIGNATURES_FILE || join(dir, "data", "signatures.json");
mkdirSync(dirname(store), { recursive: true });

// A corrupt file throws, so it is never silently overwritten with an empty list.
const read = () => (existsSync(store) ? JSON.parse(readFileSync(store, "utf8")) : {});
const write = (data) => {
  writeFileSync(store + ".tmp", JSON.stringify(data, null, 2));
  renameSync(store + ".tmp", store);
};
const norm = (v) => String(v || "").trim().toLowerCase();

export const app = express();
app.locals.key = createRemoteJWKSet(new URL(`https://login.microsoftonline.com/${tenant}/discovery/v2.0/keys`));

async function signedIn(req, res, next) {
  try {
    const token = (req.get("authorization") || "").replace(/^Bearer /, "");
    const { payload } = await jwtVerify(token, app.locals.key, {
      issuer: [`https://login.microsoftonline.com/${tenant}/v2.0`, `https://sts.windows.net/${tenant}/`],
      audience: [clientId, `api://${host}/${clientId}`],
      algorithms: ["RS256"],
    });
    if (!String(payload.scp || "").split(" ").includes("access_as_user")) throw new Error("scope");
    req.user = payload;
    next();
  } catch (error) {
    console.warn("Token rejected:", error.code || error.message, error.claim || "");
    res.status(401).json({ error: "Sign in required.", reason: [error.code || error.message, error.claim].filter(Boolean).join(" ") });
  }
}
const admin = [signedIn, (req, res, next) =>
  req.user.roles?.includes("SigSync.Admin") ? next() : res.status(403).json({ error: "Admins only." })];

app.use(express.json({ limit: "1mb" }));
app.use("/outlook-addin/dist", express.static(join(dir, "outlook-addin", "dist")));
app.get("/outlook-addin/function.html", (_q, res) => res.sendFile(join(dir, "outlook-addin", "function.html")));
for (const f of ["logo.png", "index.html", "auth.js", "icon-32.png", "icon-80.png"])
  app.get("/" + f, (_q, res) => res.sendFile(join(dir, f)));
app.get("/", (_q, res) => res.sendFile(join(dir, "index.html")));
app.get("/msal.js", (_q, res) => res.sendFile(join(dir, "node_modules/@azure/msal-browser/lib/msal-browser.min.js")));
app.get("/.well-known/microsoft-officeaddins-allowed.json", (_q, res) =>
  res.json({ allowed: [`https://${host}/outlook-addin/dist/index.js`] }));
app.get("/api/health", (_q, res) => res.json({ ok: true }));
app.get("/api/config", (_q, res) =>
  res.json({ tenant, clientId, scope: `api://${host}/${clientId}/access_as_user` }));

app.get("/api/signatures/me", signedIn, (req, res) => {
  const all = read();
  const found = [req.user.email, req.user.preferred_username, req.user.upn].map((e) => all[norm(e)]).find(Boolean);
  found ? res.json(found) : res.status(404).json({ error: "Signature not found." });
});
app.get("/api/signatures", admin, (_q, res) => res.json(Object.values(read())));
app.get("/api/signatures/:email", admin, (req, res) => {
  const found = read()[norm(req.params.email)];
  found ? res.json(found) : res.status(404).json({ error: "Signature not found." });
});
app.post("/api/signatures", admin, (req, res) => {
  const email = norm(req.body?.email);
  const signatureHtml = String(req.body?.signatureHtml || "").trim();
  if (!email.includes("@") || !signatureHtml || signatureHtml.length > 30000)
    return res.status(400).json({ error: "Valid email and signatureHtml (max 30000 characters) required." });
  const all = read();
  all[email] = { email, signatureHtml, profile: req.body.profile || {}, updatedAt: new Date().toISOString() };
  write(all);
  res.status(201).json(all[email]);
});
app.delete("/api/signatures/:email", admin, (req, res) => {
  const all = read();
  delete all[norm(req.params.email)];
  write(all);
  res.status(204).end();
});

app.get("/api/microsoft/connect", admin, (_q, res) => res.json({ authUrl: `https://${host}/` }));
app.get("/api/microsoft/users", admin, async (_q, res) => {
  try {
    const t = await fetch(`https://login.microsoftonline.com/${tenant}/oauth2/v2.0/token`, {
      method: "POST",
      body: new URLSearchParams({ grant_type: "client_credentials", client_id: clientId,
        client_secret: env.ENTRA_CLIENT_SECRET || "", scope: "https://graph.microsoft.com/.default" }),
    });
    if (!t.ok) throw new Error("token " + t.status);
    const { access_token } = await t.json();
    const users = [];
    let url = "https://graph.microsoft.com/v1.0/users?$select=id,displayName,department,jobTitle,mail,userPrincipalName,businessPhones,mobilePhone&$top=999";
    while (url) {
      const r = await fetch(url, { headers: { Authorization: `Bearer ${access_token}` } });
      if (!r.ok) throw new Error("graph " + r.status);
      const page = await r.json();
      users.push(...page.value);
      url = page["@odata.nextLink"];
    }
    res.json({ users });
  } catch (error) {
    console.error(error);
    res.status(500).json({ error: "Directory sync failed." });
  }
});

if (process.argv[1] === fileURLToPath(import.meta.url))
  app.listen(env.PORT || 8080, () => console.log("SigSync listening"));
