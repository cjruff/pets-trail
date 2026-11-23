# Pets Merit Badge Trail

Mr. Ruff's interactive Pets merit badge trail for Scouts BSA.
Code: © Corey J Ruff

## How it fits together

| Piece | Where it lives | What it does |
|---|---|---|
| The page (`index.html`, `icons/`, `manifest.webmanifest`) | This GitHub repo, published with GitHub Pages | Everything Scouts see: missions, text, jokes, care log, parent sign-off |
| The back end (`apps-script/Code.gs`) | Google Apps Script, attached to the "Pets Merit Badge Trail" Google Sheet | Saves trails to the Sheet and e-mails submissions |
| The data | The Google Sheet (`Trails` and `Submissions` tabs) | Every Scout's progress and every submitted report |

The page talks to the back end through the Apps Script `/exec` link (`API_URL` near the top of the script in `index.html`).

## Making changes

**Text, missions, pet types, jokes, look and feel** → edit `index.html` in this repo (the pencil icon on GitHub works fine). Commit, and the site updates in a minute or two. Nothing to do in Google.

**Saving or e-mail behavior** (rare) → edit `apps-script/Code.gs` here, then paste it into the Apps Script editor and use
**Deploy → Manage deployments → pencil → Version: New version → Deploy**.
Never use *New deployment* for updates. That creates a new `/exec` link, and the page would need `API_URL` updated to match.

## Handing this off

- Transfer this repo and the Google Sheet (with its script) to the next counselor.
- If the Sheet moves to a new Google account, they redeploy from that account, then update `API_URL` in `index.html` to the new `/exec` link.
- Update `COUNSELOR_EMAIL` in `Code.gs` and the contact info in `index.html`.
