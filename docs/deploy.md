# Deploying — once by hand, then automatic

After this one-time setup, every push to `main` on GitHub updates the live Apps Script web app within about a minute. No more pasting into the editor.

## One-time (laptop, ~10 min)

1. **Enable the Apps Script API** for your Google account: https://script.google.com/home/usersettings → toggle on.
2. **Install Node.js** (https://nodejs.org, LTS; on an older Mac, Node 18 from nodejs.org/download/release/v18.20.4/) if you don't have it. Then in Terminal:
   ```
   sudo npm install -g @google/clasp@2.4.2
   clasp login
   ```
   A browser window asks you to sign in with the Google account that owns the script. When it says "Logged in", a file `~/.clasprc.json` now exists on your laptop.
3. **Collect three values**
   - `SCRIPT_ID` — Apps Script editor → ⚙️ Project Settings → *Script ID*.
   - `DEPLOYMENT_ID` — editor → Deploy → Manage deployments → the live web app → copy *Deployment ID* (starts with `AKfycb…`, same as in your web app URL).
   - `CLASPRC` — the full contents of `~/.clasprc.json`. On Mac: `cat ~/.clasprc.json | pbcopy` copies it.
4. **Add them as repository secrets**: GitHub repo → Settings → Secrets and variables → Actions → *New repository secret* ×3, named exactly as above.
5. Push anything to `main` (or Actions tab → *Deploy to Apps Script* → Run workflow). Green tick = deployed. Type `today` on WhatsApp to confirm.

## What it does
`clasp push` uploads `Code.gs` + `appsscript.json` to the script project, then `clasp deploy --deploymentId …` creates a new version on the **existing** deployment, so the web app URL (and therefore the Meta webhook and the Shortcuts) never changes.

## Notes
- The `CLASPRC` secret is a Google OAuth token for your account's Apps Script access. Keep the repo's Actions secrets private; rotate by running `clasp login` again and updating the secret.
- Script Properties (`SHEET_ID`, `WA_TOKEN`, `WEBHOOK_SECRET`) are not touched by deploys — they live in the project, not in code.
