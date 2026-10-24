# Mospoly MTS Link Connector

Google Apps Script automation for MTS Link meetings and recordings.

**Production Apps Script:** `1GRz6BYEum8kef5m-SX4wM0cFNwPGUWJE9w1KnFzAp7RCXGuJjtvEiekc`

> The working Apps Script source was imported into `src/` in commit `2287584`. New automation modules are being developed in a draft pull request. **Do not deploy to production before a tested pilot and a backup of the current Google Apps Script.** See [rollout checklist](docs/ROLLOUT_AUTOMATION_2026-10-24.md).

## Historical first import of the EXISTING Google Apps Script (already completed)

Prerequisites: [Node.js](https://nodejs.org/), Git, a Google account that can edit the existing script, and the [Apps Script API enabled](https://script.google.com/home/usersettings).

These commands document the **already completed** first import. Do not repeat `clasp clone` into an existing populated project directory:

```bash
git clone https://github.com/VladIsLove16/Mospoly_MtsLinkConnector.git
cd Mospoly_MtsLinkConnector
npm install -g @google/clasp
clasp login
clasp clone 1GRz6BYEum8kef5m-SX4wM0cFNwPGUWJE9w1KnFzAp7RCXGuJjtvEiekc --rootDir src
git status
```

This imported the source on 2026-10-23 as `.js` files alongside `src/appsscript.json`. The following historical commands are not a required deployment step:

```bash
git add src
git commit -m "Import existing working Apps Script"
git push origin main
```

Clasp stores the Google project mapping in `.clasp.json`, and the user OAuth session in `~/.clasprc.json`. **Never add either to the repository.** `.clasp.json` is ignored on purpose. `MTS_TOKEN`, Google credentials, and Yandex OAuth tokens must stay in protected settings.

## Optional manual-only GitHub Actions publishing

To enable it after the source has been imported and validated, set the following GitHub Actions repository secrets at **Settings → Secrets and variables → Actions → New repository secret**:

- `CLASPRC_JSON`: the **entire text** of `~/.clasprc.json` on the machine used with `clasp login`; sensitive OAuth refresh token.
- `CLASP_SCRIPT_ID`: the existing Google Apps Script ID (`1GRz6BYEum8kef5m-SX4wM0cFNwPGUWJE9w1KnFzAp7RCXGuJjtvEiekc`).

The workflow at `.github/workflows/deploy.yml` uses **Actions → Deploy Apps Script → Run workflow**. It checks for an existing `.gs` file (`src/HealthCheck.gs` in the automation branch), configured credentials, and the expected Script ID. It **overwrites** the live Apps Script source when manually dispatched; always review changes first. Changes to script properties are not deployed by this workflow.

**Security:** GitHub Actions secrets are privileged. Use an approved Google account, restrict repo/Actions access, and revoke tokens if compromised. Do not copy the OAuth secret into ChatGPT, commits, screenshots, or issues.

## Development workflow

1. Edit files in `src/` on a branch.
2. Review the changes in a pull request.
3. Merge into `main` after review.
4. Run the **Deploy Apps Script** workflow manually.
5. Verify the Google Sheet menu and a read-only API check before real meeting creation.

For the very first import, **never** run `clasp push`. Cloning/pulling is read-only. The production source stays unchanged until the first explicit manual deployment.
