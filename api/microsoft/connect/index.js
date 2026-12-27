module.exports = async function connect(context) {
  const headers = context.req.headers || {};
  const host = headers["x-forwarded-host"] || headers.host;
  const protocol = headers["x-forwarded-proto"] || "https";

  if (!host) {
    context.res = {
      status: 400,
      body: { error: "Could not determine the SigSync frontend URL." },
    };
    return;
  }

  const frontendUrl = `${protocol}://${host}/`;
  const authUrl = `/.auth/login/aad?post_login_redirect_uri=${encodeURIComponent(frontendUrl)}`;

  context.res = {
    status: 200,
    headers: {
      "Content-Type": "application/json",
      "Cache-Control": "no-store",
    },
    body: { authUrl },
  };
};
