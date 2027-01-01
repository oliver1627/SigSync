import assert from "node:assert";
import { generateKeyPair, SignJWT } from "jose";
process.env.SIGSYNC_SIGNATURES_FILE = "/tmp/sig-test.json";
const { app } = await import("./server.js");
const { publicKey, privateKey } = await generateKeyPair("RS256");
app.locals.key = publicKey;
const T = "460ca94e-2a58-4367-9b27-e7d232c8f4b1";
const token = (claims, aud = "67a33ce2-369f-4ce2-8b62-ed86e8847da6") => new SignJWT({ scp: "access_as_user", ...claims })
  .setProtectedHeader({ alg: "RS256" }).setIssuer(`https://login.microsoftonline.com/${T}/v2.0`)
  .setAudience(aud).setExpirationTime("5m").sign(privateKey);
const s = app.listen(0);
const call = async (path, t, body) => (await fetch(`http://localhost:${s.address().port}${path}`, {
  method: body ? "POST" : "GET", body: body && JSON.stringify(body),
  headers: { "content-type": "application/json", ...(t && { authorization: "Bearer " + t }) } })).status;
const boss = await token({ roles: ["SigSync.Admin"] }), user = await token({ preferred_username: "A@x.com" });
const body = { email: "a@x.com", signatureHtml: "<b>A</b>" };
for (const p of ["/api/signatures", "/api/microsoft/users", "/api/signatures/me"]) assert.equal(await call(p), 401);
assert.equal(await call("/api/signatures", user, body), 403);
assert.equal(await call("/api/signatures/a@x.com", user), 403);
assert.equal(await call("/api/signatures", boss, body), 201);
assert.equal(await call("/api/signatures/me", user), 200);
assert.equal(await call("/api/signatures/me", await token({}, "other")), 401);
assert.equal(await call("/data/signatures.json"), 404);
const v1 = await new SignJWT({ scp: "access_as_user", upn: "a@x.com" }).setProtectedHeader({ alg: "RS256" })
  .setIssuer(`https://sts.windows.net/${T}/`).setAudience("api://sigsync-production-b3650bc3.up.railway.app/67a33ce2-369f-4ce2-8b62-ed86e8847da6")
  .setExpirationTime("5m").sign(privateKey);
assert.equal(await call("/api/signatures/me", v1), 200);
console.log("PASS: access control tests");
s.close();
