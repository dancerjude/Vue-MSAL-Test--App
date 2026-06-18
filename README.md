# Vue MSAL Test App

Small Vue 3 + Vite sample that signs in with the App Registration below and fetches basic user profile data from Microsoft Graph.

- Environment-specific values live in `public/app-config.json`
- Graph endpoint: `/me?$select=displayName,givenName,surname,mail,userPrincipalName`

## Quick start

1. Install dependencies:

```bash
npm install
```

2. Update `public/app-config.json` with your Azure App Registration values.
3. In Microsoft Entra, register the redirect URIs listed in that config.
4. Start the app:

```bash
npm run dev
```

5. Open the local URL shown by Vite and sign in.

## Configuration

Update `public/app-config.json` to reuse the same code in another environment:

```json
{
	"clientId": "YOUR-CLIENT-ID-HERE",
	"tenantId": "YOUR-TENANT-ID-HERE",
	"redirectUri": "http://localhost:5173",
	"popupRedirectUri": "http://localhost:5173/auth-callback.html",
	"scopes": ["openid", "profile", "email", "User.Read"]
}
```

If `authority` is omitted, the app derives it from `tenantId`.

Configuration fields:

- `clientId`: Azure App Registration application (client) ID.
- `tenantId`: Microsoft Entra tenant ID for single-tenant apps.
- `authority`: Optional explicit authority. If omitted, the app builds it from `tenantId`.
- `redirectUri`: Main SPA redirect URI.
- `popupRedirectUri`: Dedicated popup callback page used by MSAL popup flows.
- `scopes`: Delegated scopes requested during sign-in.

For quick switching, create additional files such as `public/app-config.test.json` or `public/app-config.prod.json` and open the app with a query string:

```text
http://localhost:5173/?config=test
http://localhost:5173/?config=prod
```

The selected config name is remembered in `localStorage`, so refreshes keep using the last chosen config until you change the query string again.

## Azure setup

In Microsoft Entra ID, create or open an App Registration for this SPA sample and make sure these items are configured:

1. In `Overview`, copy the following values into `public/app-config.json`:

- `Application (client) ID` -> `clientId`
- `Directory (tenant) ID` -> `tenantId`

Do not use the App Registration `Object ID` in this sample.

2. In `Authentication`, add a `Single-page application` platform if it does not already exist.
3. Under that SPA platform, add this redirect URI:

- `http://localhost:5173`

4. Add this second redirect URI for the popup callback page:

- `http://localhost:5173/auth-callback.html`

5. In `API permissions`, add delegated Microsoft Graph permission `User.Read`.
6. Grant consent if your tenant requires admin approval.
7. This sample defaults to single-tenant authority behavior by deriving the authority from `tenantId`.
8. If you want to use another local URL, update `redirectUri` and `popupRedirectUri` in `public/app-config.json` and register those exact URIs in the App Registration.

The popup callback page is a dedicated Vite entry page that only loads the MSAL redirect bridge.

## Auth behavior notes

- This sample uses MSAL popup flows for both sign-in and sign-out.
- `auth-callback.html` is a dedicated popup callback page. It should stay registered as a SPA redirect URI.
- If a sign-in popup is interrupted, the app automatically retries once to recover stale popup state.
- If a sign-out popup is closed before completion, the app keeps the signed-in view and treats logout as cancelled.
- If sign-out completes, the app clears the local profile only after the popup callback confirms completion.
- The sign-in button is disabled while an account is active, so the UI does not offer conflicting sign-in and sign-out actions at the same time.

## Suggested repo layout

For public reuse, keep these files easy to discover:

- `public/app-config.json`: default environment values.
- `public/app-config.<name>.json`: optional alternate environments.
- `src/auth.js`: MSAL setup and popup-flow handling.
- `src/app-config.js`: runtime config loader.
- `auth-callback.html`: popup callback entry page.

## Run locally

```bash
npm install
npm run dev
```

Then open the local Vite URL shown in the terminal and sign in with a Microsoft work or school account.

## Build

```bash
npm run build
```
