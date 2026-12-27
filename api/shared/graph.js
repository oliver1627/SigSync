async function getGraphAccessToken() {
  const tenantId = process.env.AZURE_TENANT_ID;
  const clientId = process.env.AZURE_CLIENT_ID;
  const clientSecret = process.env.AZURE_CLIENT_SECRET;

  if (!tenantId || !clientId || !clientSecret) {
    throw new Error("Microsoft Graph environment variables are not configured.");
  }

  const tokenUrl = `https://login.microsoftonline.com/${encodeURIComponent(tenantId)}/oauth2/v2.0/token`;
  const body = new URLSearchParams({
    client_id: clientId,
    client_secret: clientSecret,
    scope: "https://graph.microsoft.com/.default",
    grant_type: "client_credentials",
  });

  const response = await fetch(tokenUrl, {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body,
  });

  if (!response.ok) {
    throw new Error(`Microsoft Graph authentication failed (${response.status}).`);
  }

  const data = await response.json();
  if (!data.access_token) {
    throw new Error("Microsoft Graph did not return an access token.");
  }
  return data.access_token;
}

async function getGraphUsers() {
  const accessToken = await getGraphAccessToken();
  let nextUrl = "https://graph.microsoft.com/v1.0/users?$top=999&$select=id,displayName,mail,userPrincipalName,department,jobTitle,businessPhones,mobilePhone";
  const users = [];

  while (nextUrl) {
    const response = await fetch(nextUrl, {
      headers: { Authorization: `Bearer ${accessToken}` },
    });

    if (!response.ok) {
      throw new Error(`Microsoft Graph user query failed (${response.status}).`);
    }

    const data = await response.json();
    users.push(...(data.value || []));
    nextUrl = data["@odata.nextLink"] || "";
  }

  return users;
}

module.exports = { getGraphUsers };
