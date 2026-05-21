const express = require("express");
const session = require("express-session");
const msal = require("@azure/msal-node");
require("dotenv").config();

const app = express();
const graphScopes = ["openid", "profile", "email", "User.Read"];

app.use(
  session({
    secret: process.env.SESSION_SECRET,
    resave: false,
    saveUninitialized: false,
  })
);

const msalClient = new msal.ConfidentialClientApplication({
  auth: {
    clientId: process.env.CLIENT_ID,
    authority: `https://login.microsoftonline.com/${process.env.TENANT_ID}`,
    clientSecret: process.env.CLIENT_SECRET,
  },
});

const authCodeUrlParams = {
  scopes: graphScopes,
  redirectUri: process.env.REDIRECT_URI,
};

app.get("/", (req, res) => {
  if (!req.session.user) {
    return res.send(`
      <h1>Hello World</h1>
      <p>You are not signed in.</p>
      <a href="/login">Sign in with Microsoft Entra ID</a>
    `);
  }

  res.send(`
    <h1>Hello, ${req.session.user.name || "signed-in user"}!</h1>
    <p>You authenticated with Microsoft Entra ID.</p>
    <p><a href="/me">Call Microsoft Graph /me</a></p>
    <pre>${JSON.stringify(req.session.user, null, 2)}</pre>
    <a href="/logout">Sign out</a>
    `);
});

app.get("/login", async (req, res) => {
  try {
    const authUrl = await msalClient.getAuthCodeUrl(authCodeUrlParams);
    res.redirect(authUrl);
  } catch (err) {
    console.error(err);
    res.status(500).send("Failed to start login.");
  }
});

app.get("/auth/callback", async (req, res) => {
  try {
    const tokenRequest = {
      code: req.query.code,
      scopes: graphScopes,
      redirectUri: process.env.REDIRECT_URI,
    };

    const tokenResponse = await msalClient.acquireTokenByCode(tokenRequest);
    req.session.accessToken = tokenResponse.accessToken;
    req.session.user = {
      name: tokenResponse.account?.name,
      username: tokenResponse.account?.username,
      tenantId: tokenResponse.tenantId,
      homeAccountId: tokenResponse.account?.homeAccountId,
      idTokenClaims: tokenResponse.idTokenClaims,
    };

    res.redirect("/");
  } catch (err) {
    console.error(err);
    res.status(500).send("Login callback failed.");
  }
});

app.get("/logout", (req, res) => {
  req.session.destroy(() => {
    const logoutUrl =
      `https://login.microsoftonline.com/${process.env.TENANT_ID}/oauth2/v2.0/logout` +
      `?post_logout_redirect_uri=http://localhost:3000`;

    res.redirect(logoutUrl);
  });
});

app.get("/me", async (req, res) => {
  if (!req.session.accessToken) {
    return res.redirect("/login");
  }

  try {
    const graphResponse = await fetch("https://graph.microsoft.com/v1.0/me", {
      headers: {
        Authorization: `Bearer ${req.session.accessToken}`,
      },
    });

    const graphData = await graphResponse.json();

    if (!graphResponse.ok) {
      return res.status(graphResponse.status).send(`
        <h1>Graph API error</h1>
        <pre>${JSON.stringify(graphData, null, 2)}</pre>
        <a href="/">Home</a>
      `);
    }

    res.send(`
      <h1>Microsoft Graph /me</h1>
      <p>This data came from Microsoft Graph using an access token.</p>
      <pre>${JSON.stringify(graphData, null, 2)}</pre>
      <a href="/">Home</a>
    `);
  } catch (err) {
    console.error(err);
    res.status(500).send("Failed to call Microsoft Graph.");
  }
});

app.listen(3000, () => {
  console.log("App running at http://localhost:3000");
});