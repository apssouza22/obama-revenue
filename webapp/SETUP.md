# GitHub Pages PWA launcher

Use this site for **Chrome → Install app** on Android. The Apps Script `/exec` URL alone cannot be installed as a PWA; this page provides the manifest and icons on the same origin.

The app is **not embedded in an iframe**. Google sign-in fails inside third-party iframes (401 on `github.io`), so this page opens the `/exec` URL in a full browser window. Installed shortcuts (PWA) redirect to the same URL automatically.

## Published URL

After GitHub Pages is enabled:

**https://apssouza22.github.io/obama-revenue/**

Install from that URL (not from `script.google.com`).

## Enable GitHub Pages (one time)

1. Push this repo to GitHub (`apssouza22/obama-revenue`).
2. On GitHub: **Repository → Settings → Pages**.
3. **Build and deployment → Source**: Deploy from a branch.
4. **Branch**: `main`, folder **`/webapp`**, then **Save**.
5. Wait 1–2 minutes; refresh the Pages settings page for the live URL.

## Deploy script updates

1. Copy `app-script.js` into the Apps Script project when you change server-side code.
2. **Deploy → Manage deployments** → edit the web app → **New version** → Deploy.
3. If the exec URL ever changes, update `WEB_APP_URL` in `webapp/index.html` and push again.

## Sharing with others

Web app deployment (Apps Script → **Deploy** → **Manage deployments**):

- **Who has access** must not be **Only myself** if others should open the `/exec` URL.
- With **Execute as: User accessing the web app**, share the spreadsheet (and Drive resources) with them and have them authorize the app on first use.
- With **Execute as: Me**, they only need permission to invoke the web app; the script uses your spreadsheet.

On the GitHub Page they tap **Open app** (full window), not an embedded frame—same as using the `/exec` link directly.

## Install on Android

1. Open **https://apssouza22.github.io/obama-revenue/** in Chrome.
2. Use **Install app** or **Add to Home screen**.
3. Remove any old shortcut that pointed only at `script.google.com`.

## Verify

- Chrome **⋮ → Install app** should be available (manifest + icons on `github.io`).
- **Open app** navigates to `script.google.com` in the same tab; installed PWA shortcuts skip the button and open the app directly.