import express from "express";
import cors from "cors";

const app = express();
const port = process.env.PORT || 8080;

const ALLOWED_ORIGINS = (process.env.ALLOWED_ORIGINS || "")
  .split(",")
  .map((s) => s.trim())
  .filter(Boolean);

app.use(
  cors({
    origin(origin, cb) {
      if (!origin || ALLOWED_ORIGINS.length === 0 || ALLOWED_ORIGINS.includes(origin)) {
        return cb(null, true);
      }
      return cb(new Error("CORS not allowed"));
    },
  })
);

app.get("/api/health", (_req, res) => {
  res.json({ ok: true, service: "sigsync-api" });
});

async function getGraphToken() {
  const { ENTRA_TENANT_ID, ENTRA_CLIENT_ID, ENTRA_CLIENT_SECRET } = process.env;
  const url = `https://login.microsoftonline.com/${ENTRA_TENANT_ID}/oauth2/v2.0/token`;
  const body = new URLSearchParams({
    grant_type: "client_credentials",
    client_id: ENTRA_CLIENT_ID,
    client_secret: ENTRA_CLIENT_SECRET,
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
