const { ConfidentialClientApplication } = require("@azure/msal-node");

let cachedCca = null;

function getCca() {
  if (!cachedCca) {
    cachedCca = new ConfidentialClientApplication({
      auth: {
        clientId: process.env.CLIENT_ID,
        clientSecret: process.env.CLIENT_SECRET,
        authority: `https://login.microsoftonline.com/${process.env.TENANT_ID}`,
      },
    });
  }
  return cachedCca;
}

module.exports = async function (context, req) {
  const url = (req.query.url || "").trim();
  if (!url) {
    context.res = {
      status: 400,
      headers: { "Content-Type": "application/json" },
      body: { error: "Missing 'url' query parameter." },
    };
    return;
  }

  try {
    const tokenResponse = await getCca().acquireTokenByClientCredential({
      scopes: ["https://graph.microsoft.com/.default"],
    });

    const graphUrl =
      `https://graph.microsoft.com/beta/networkAccess/connectivity/` +
      `getWebCategoryByUrl(url='@url')?@url=${encodeURIComponent(url)}`;

    const response = await fetch(graphUrl, {
      headers: { Authorization: `Bearer ${tokenResponse.accessToken}` },
    });

    if (!response.ok) {
      const errBody = await response.text();
      context.res = {
        status: response.status,
        headers: { "Content-Type": "application/json" },
        body: { error: "Graph API error", details: errBody },
      };
      return;
    }

    const data = await response.json();
    context.res = {
      headers: { "Content-Type": "application/json" },
      body: data,
    };
  } catch (err) {
    context.res = {
      status: 500,
      headers: { "Content-Type": "application/json" },
      body: { error: "Internal error", message: err.message },
    };
  }
};
