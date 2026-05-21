# Hello Entra Auth

A minimal Node.js + Express app that demonstrates Microsoft Entra ID authentication using OpenID Connect and OAuth 2.0 Authorization Code Flow.

The app does two things:

1. Signs in a user with Microsoft Entra ID.
2. Calls Microsoft Graph `/me` using a delegated access token.

---

## Architecture

```text
Browser
  ↓
Express app
  ↓
Microsoft Entra ID
  ↓
Express app callback
  ↓
Microsoft Graph
```

---

## What this project demonstrates

| Concept | Purpose |
|---|---|
| App registration | Defines this app in Microsoft Entra ID |
| Client ID | Public identifier for the app |
| Tenant ID | Identifies the Entra tenant |
| Client secret | Allows the server app to authenticate to Entra |
| Redirect URI | Where Entra sends the user after sign-in |
| Authorization code flow | Secure web app sign-in flow |
| ID token | Proves the user authenticated |
| Access token | Allows the app to call Microsoft Graph |
| Delegated permission | App calls an API on behalf of the signed-in user |
| Session cookie | Keeps the user signed in to the local app |

---

# Initial Microsoft Entra app registration

## 1. Create the app registration

Go to:

```text
Microsoft Entra admin center
→ Applications
→ App registrations
→ New registration
```

Use:

| Setting | Value |
|---|---|
| Name | `hello-entra-auth` |
| Supported account types | Accounts in this organizational directory only |
| Platform | Web |
| Redirect URI | `http://localhost:3000/auth/callback` |

The redirect URI must match the app code exactly.

These are different values:

```text
http://localhost:3000/auth/callback
http://localhost:3000/auth/callback/
http://127.0.0.1:3000/auth/callback
```

For this local test app, `http://localhost` is acceptable.

---

## 2. Save these app registration values

After creating the app, copy:

```text
Application (client) ID
Directory (tenant) ID
```

These are used by the app to identify itself and the tenant it should authenticate against.

---

## 3. Create a client secret

Go to:

```text
App registrations
→ hello-entra-auth
→ Certificates & secrets
→ New client secret
```

Copy the secret value immediately.

The client secret is only shown once.

---

## 4. Add Microsoft Graph permission

Go to:

```text
App registrations
→ hello-entra-auth
→ API permissions
→ Add a permission
→ Microsoft Graph
→ Delegated permissions
→ User.Read
→ Add permissions
```

`User.Read` allows the app to call Microsoft Graph as the signed-in user and read the user’s basic profile.

This is a delegated permission, meaning:

```text
The app acts on behalf of the signed-in user.
```

---

# Local project setup

## Install dependencies

```bash
npm install express express-session @azure/msal-node dotenv
```

## `.env`

Create a `.env` file:

```env
CLIENT_ID=your-client-id
TENANT_ID=your-tenant-id
CLIENT_SECRET=your-client-secret
REDIRECT_URI=http://localhost:3000/auth/callback
SESSION_SECRET=dev-session-secret-change-me
```

Do not commit this file.

Recommended `.gitignore`:

```gitignore
node_modules/
.env
.env.*
npm-debug.log*
```

---

# Code walkthrough

## Imports

```js
const express = require("express");
const session = require("express-session");
const msal = require("@azure/msal-node");
require("dotenv").config();
```

### What this does

| Import | Purpose |
|---|---|
| `express` | Creates the web server and routes |
| `express-session` | Stores signed-in user data between requests |
| `@azure/msal-node` | Handles Microsoft Entra authentication |
| `dotenv` | Loads values from `.env` |

MSAL is the Microsoft Authentication Library. It handles the OAuth/OIDC protocol work so the app does not manually build token requests.

---

## Express app and session middleware

```js
const app = express();

app.use(
  session({
    secret: process.env.SESSION_SECRET,
    resave: false,
    saveUninitialized: false,
  })
);
```

### How this ties into auth

HTTP is stateless. After the user signs in, the app needs a way to remember them.

The session cookie lets the app store user data server-side:

```text
User signs in
↓
App stores user info in session
↓
Browser receives session cookie
↓
Future requests use that session cookie
```

In this demo, the app stores:

```text
User profile info
ID token claims
Graph access token
```

For production, the default in-memory session store should be replaced with something like Redis or a database-backed session store.

---

## MSAL client configuration

```js
const msalClient = new msal.ConfidentialClientApplication({
  auth: {
    clientId: process.env.CLIENT_ID,
    authority: `https://login.microsoftonline.com/${process.env.TENANT_ID}`,
    clientSecret: process.env.CLIENT_SECRET,
  },
});
```

### What this does

This creates a confidential client application.

A confidential client is a server-side app that can safely hold a secret.

| Setting | Meaning |
|---|---|
| `clientId` | The app registration’s Application ID |
| `authority` | The Entra tenant authorization endpoint |
| `clientSecret` | Secret used by the app to authenticate to Entra |

The authority points to your tenant:

```text
https://login.microsoftonline.com/{tenant-id}
```

This tells MSAL which Microsoft Entra tenant to use for sign-in and token issuance.

---

## Requested scopes

```js
const graphScopes = ["openid", "profile", "email", "User.Read"];
```

### What this does

Scopes tell Entra what the app is requesting.

| Scope | Purpose |
|---|---|
| `openid` | Enables OpenID Connect sign-in |
| `profile` | Requests basic profile claims |
| `email` | Requests email claim when available |
| `User.Read` | Requests delegated Microsoft Graph access |

The first three are for authentication.

```text
openid
profile
email
```

`User.Read` is for API authorization.

```text
User.Read → call Microsoft Graph /me
```

---

## Auth code URL parameters

```js
const authCodeUrlParams = {
  scopes: graphScopes,
  redirectUri: process.env.REDIRECT_URI,
};
```

### What this does

These parameters are used when the app sends the user to Microsoft Entra ID to sign in.

They tell Entra:

```text
Which permissions the app wants
Where to send the user after authentication
```

---

# Route walkthrough

## Home route

```js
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
```

### How this ties into auth

This route checks whether the user has a session.

```text
No session → show sign-in link
Session exists → show signed-in page
```

This is local application session logic. It is separate from Microsoft Entra ID itself.

The app uses:

```js
req.session.user
```

to decide whether the user is signed in.

---

## Login route

```js
app.get("/login", async (req, res) => {
  try {
    const authUrl = await msalClient.getAuthCodeUrl(authCodeUrlParams);
    res.redirect(authUrl);
  } catch (err) {
    console.error(err);
    res.status(500).send("Failed to start login.");
  }
});
```

### How this ties into auth

This starts the authentication flow.

When the user clicks sign in:

```text
Browser requests /login
↓
App asks MSAL to create an authorization URL
↓
App redirects browser to Microsoft Entra ID
```

The generated URL sends the user to Entra with values like:

```text
client_id
redirect_uri
response_type=code
scope
state
nonce
```

The important part is:

```text
response_type=code
```

That means the app is using Authorization Code Flow.

---

## Callback route

```js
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
```

### How this ties into auth

This is the most important route.

After the user signs in, Entra redirects back to:

```text
http://localhost:3000/auth/callback
```

with an authorization code:

```text
/auth/callback?code=...
```

The app then exchanges that code for tokens:

```text
Authorization code
+ client ID
+ client secret
+ redirect URI
↓
Microsoft Entra token endpoint
↓
ID token + access token
```

### Tokens received

| Token | Purpose |
|---|---|
| ID token | Proves who the user is |
| Access token | Allows the app to call Microsoft Graph |

The app stores the access token here:

```js
req.session.accessToken = tokenResponse.accessToken;
```

The app stores user identity data here:

```js
req.session.user = {
  name: tokenResponse.account?.name,
  username: tokenResponse.account?.username,
  tenantId: tokenResponse.tenantId,
  homeAccountId: tokenResponse.account?.homeAccountId,
  idTokenClaims: tokenResponse.idTokenClaims,
};
```

---

## Microsoft Graph `/me` route

```js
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
```

### How this ties into auth

This route demonstrates OAuth authorization.

The app calls Microsoft Graph using the access token:

```http
Authorization: Bearer <access_token>
```

The access token proves:

```text
This app has permission to call Microsoft Graph
on behalf of the signed-in user
with the User.Read delegated permission
```

The `/me` endpoint returns profile information for the signed-in user.

This is different from the ID token.

```text
ID token → used by your app to identify the user
Access token → used by APIs to authorize requests
```

---

## Logout route

```js
app.get("/logout", (req, res) => {
  req.session.destroy(() => {
    const logoutUrl =
      `https://login.microsoftonline.com/${process.env.TENANT_ID}/oauth2/v2.0/logout` +
      `?post_logout_redirect_uri=http://localhost:3000`;

    res.redirect(logoutUrl);
  });
});
```

### How this ties into auth

This route does two things:

1. Destroys the local app session.
2. Redirects the user to the Microsoft Entra logout endpoint.

Local session cleanup:

```text
req.session.destroy()
```

Entra sign-out redirect:

```text
https://login.microsoftonline.com/{tenant-id}/oauth2/v2.0/logout
```

This helps clear the Entra browser session for this app flow.

---

# Full authentication flow

```text
1. User opens http://localhost:3000

2. App checks for req.session.user

3. No session exists, so the app shows "Sign in with Microsoft Entra ID"

4. User clicks /login

5. App generates an Entra authorization URL with MSAL

6. Browser redirects to Microsoft Entra ID

7. User signs in

8. Entra redirects back to:
   http://localhost:3000/auth/callback?code=...

9. App exchanges authorization code for tokens

10. Entra returns:
    - ID token
    - access token

11. App stores user info and access token in the session

12. App redirects to /

13. User clicks /me

14. App calls Microsoft Graph:
    GET https://graph.microsoft.com/v1.0/me
    Authorization: Bearer <access_token>

15. Microsoft Graph returns signed-in user profile data
```

---

# ID token vs access token

## ID token

Used by the client application.

Purpose:

```text
Prove the user authenticated
```

Contains claims like:

```text
name
preferred_username
oid
tid
aud
iss
exp
```

Your app reads this token to understand who signed in.

---

## Access token

Used by an API.

Purpose:

```text
Authorize access to a protected resource
```

In this app, the protected resource is:

```text
Microsoft Graph
```

The access token is sent to Graph:

```http
Authorization: Bearer <access_token>
```

Your app should not try to interpret Microsoft Graph access tokens as identity tokens. The API validates them.

---

# Delegated vs application permissions

This demo uses delegated permissions.

```text
User signs in
↓
App receives delegated token
↓
App calls Graph as that user
```

Example:

```text
User.Read
```

Application permissions are different.

```text
No user signs in
↓
App authenticates as itself
↓
App calls API as the application identity
```

Application permissions are commonly used for automation, background services, daemons, and scheduled jobs.

---

# Security notes

This app is intentionally simple.

For production, improve the following:

| Area | Demo | Production |
|---|---|---|
| Redirect URI | `http://localhost` | HTTPS URL |
| Client secret | `.env` | Azure Key Vault or secure secret store |
| Session store | In-memory | Redis/database-backed session store |
| Token handling | Stored in session | Secure storage and refresh handling |
| Permissions | `User.Read` | Least privilege only |
| Error handling | Basic | Structured logging and safe error messages |
| Authorization | Any signed-in user | Add roles/groups/app authorization logic |

---

# Running the app

```bash
npm start
```

Open:

```text
http://localhost:3000
```

Then test:

```text
Sign in
→ View ID token claims
→ Click "Call Microsoft Graph /me"
→ View Graph profile response
```

---

# Key takeaway

This app demonstrates both authentication and authorization:

```text
Authentication:
Microsoft Entra ID signs in the user and returns an ID token.

Authorization:
The app receives an access token and uses it to call Microsoft Graph.
```

For Azure exams:

| Topic | Exam relevance |
|---|---|
| App registrations | Defines app identity and redirect URIs |
| Enterprise applications | Service principal instance in the tenant |
| OAuth scopes | Permissions requested by an app |
| Delegated permissions | App acts as signed-in user |
| Application permissions | App acts as itself |
| Admin consent | Grants tenant-wide app permissions |
| Conditional Access | Can control sign-in to the app |
| Secrets/certs | App credentials that must be protected |
