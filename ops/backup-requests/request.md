# Read-only backup request — 2026-10-24

Request: save a private GitHub Actions artifact containing a snapshot of the existing production Google Apps Script, without modifying it.

Workflow: `.github/workflows/check-clasp.yml`.
Target: `1GRz6BYEum8kef5m-SX4wM0cFNwPGUWJE9w1KnFzAp7RCXGuJjtvEiekc`.

This file contains no credentials. Editing this file triggers another read-only snapshot on `main`.

## Verification after first production publication

2026-10-24: read back live source after successful clasp push, verify all 17 Apps Script modules were published, save post-deploy artifact. This action performs only a clone/read, never push.
