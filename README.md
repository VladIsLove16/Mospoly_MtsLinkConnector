# Mospoly MTS Link Connector

Google Apps Script automation for MTS Link meetings and recordings.

**Production Apps Script:** `1GRz6BYEum8kef5m-SX4wM0cFNwPGUWJE9w1KnFzAp7RCXGuJjtvEiekc`

> The working Apps Script source was imported into `src/` in commit `2287584`. Production releases now follow the automated TEST → PROD pipeline described below. The [rollout checklist](docs/ROLLOUT_AUTOMATION_2026-10-24.md) is historical.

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

## Automatic GitHub Actions publishing

The production workflow requires the following GitHub Actions secrets in the existing configuration:

- `CLASPRC_JSON`: the **entire text** of `~/.clasprc.json` on the machine used with `clasp login`; sensitive OAuth refresh token.
- `CLASP_SCRIPT_ID`: the existing Google Apps Script ID (`1GRz6BYEum8kef5m-SX4wM0cFNwPGUWJE9w1KnFzAp7RCXGuJjtvEiekc`).

Every push to `main` triggers `.github/workflows/deploy-test.yml`. It runs syntax checks and regression tests, backs up TEST, deploys to the separate TEST Apps Script and reads back the exact revision. Successful main-push TEST runs trigger `.github/workflows/deploy.yml`, which checks the revision is still current, runs the checks again, backs up production, publishes and verifies the commit marker. Pushes to `staging` deploy only TEST. Production remains disabled when `CLASP_DEPLOY_ENABLED` is not `true`. GitHub environment protection rules still apply. Manual check, publish and rollback remain available. Script properties are not deployed.

**Security:** GitHub Actions secrets are privileged. Use an approved Google account, restrict repo/Actions access, and revoke tokens if compromised. Do not copy the OAuth secret into ChatGPT, commits, screenshots, or issues.

## Development workflow

1. Edit files in `src/` on a branch.
2. Review the changes in a pull request.
3. Merge into `main` after review.
4. Check the automatic TEST and production workflows in Actions. Failed tests prevent automatic production deployment; superseded revisions are not published.
5. Verify the Google Sheet menu and a read-only API check before real meeting creation.

For the very first import, **never** run `clasp push`. Cloning/pulling is read-only. This warning applies to the historical first import; the existing production project now uses automated releases from `main`.
