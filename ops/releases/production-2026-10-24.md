# Authorized one-time Apps Script publication

Requested by the repository owner in the conversation on 2026-10-24.
Target script ID: `1GRz6BYEum8kef5m-SX4wM0cFNwPGUWJE9w1KnFzAp7RCXGuJjtvEiekc`.
Source: main after merge of PR #2 (commit `53472307c35a2e278440d3564c57863255965466`).
Workflow: `.github/workflows/publish-one-time-2026-10-24.yml`.

Policy:
- Validate source and tests.
- Clone current Google Apps Script in temporary workspace, fail closed if original baseline differs.
- Save read-only ZIP artifact of the live source before any overwrite.
- Upload only source code through `clasp push --force` to the confirmed script ID.
- Read back to verify new modules exist.
- Do not enable any Script Properties automation flags or scheduled triggers.
- The workflow is triggered by creation/change of this particular tracked file; normal code pushes do not trigger it.
