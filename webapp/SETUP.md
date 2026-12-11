# GitHub Pages PWA launcher

Use this site for **Chrome → Install app** on Android. The Apps Script `/exec` URL alone cannot be installed as a PWA; this page provides the manifest and icons on the same origin.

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

1. Copy `app-script.js` into the Apps Script project (must include `setXFrameOptionsMode(ALLOWALL)` on `doGet` so this site can embed the web app).
2. **Deploy → Manage deployments** → edit the web app → **New version** → Deploy.
3. If the exec URL ever changes, update `WEB_APP_URL` in `webapp/index.html` and push again.

## Install on Android

1. Open **https://apssouza22.github.io/obama-revenue/** in Chrome.
2. Use **Install app** or **Add to Home screen**.
3. Remove any old shortcut that pointed only at `script.google.com`.

## Verify

- Chrome **⋮ → Install app** should be available (manifest + icons on `github.io`).
- The invoice form loads inside the fullscreen frame and `google.script.run` still works from the embedded Apps Script UI.