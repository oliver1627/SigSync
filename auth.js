// Adds the admin's Microsoft token to every /api/ request the portal makes.
(() => {
  const plain = window.fetch.bind(window);
  let ready;
  async function init() {
    const c = await (await plain("/api/config")).json();
    const client = new msal.PublicClientApplication({ auth: { clientId: c.clientId,
      authority: `https://login.microsoftonline.com/${c.tenant}`, redirectUri: location.origin + "/" } });
    await client.initialize();
    const result = await client.handleRedirectPromise();
    return { client, scopes: [c.scope], account: result?.account || client.getAllAccounts()[0] };
  }
  ready = init();
  window.fetch = async (input, options = {}) => {
    const url = new URL(input instanceof Request ? input.url : input, location.href);
    if (url.origin !== location.origin || !url.pathname.startsWith("/api/") ||
        ["/api/health", "/api/config"].includes(url.pathname)) return plain(input, options);
    const { client, scopes, account } = await ready;
    let token;
    try { token = (await client.acquireTokenSilent({ scopes, account })).accessToken; }
    catch { await client.acquireTokenRedirect({ scopes }); return new Promise(() => {}); }
    const headers = new Headers(options.headers);
    headers.set("Authorization", "Bearer " + token);
    const response = await plain(input, { ...options, headers });
    if (response.status === 401) {
      const { reason } = await response.clone().json().catch(() => ({}));
      let box = document.getElementById("authReason");
      if (!box) {
        box = document.body.appendChild(document.createElement("div"));
        box.id = "authReason";
        box.style.cssText = "position:fixed;left:12px;bottom:12px;z-index:9999;max-width:90%;padding:12px;background:#111;color:#fff;font:14px monospace";
      }
      box.textContent = "401 reason: " + (reason || "not reported by server");
    }
    return response;
  };
})();
