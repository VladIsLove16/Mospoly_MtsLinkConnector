release: MTS_LINK_2026_10_24
approved-base: 53472307c35a2e278440d3564c57863255965466
purpose: explicit user request to update Google Apps Script for legacy permanent meeting link binding
deployment-requested-at: 2026-10-26
deploy-source-head: 1c341f90ef00badddb0e23a0c2f1d8b9ea29ad26
last-confirmed-live-deploy-source: 1b879e16bb6e2b17b34ef4288bffd205ab2b43da
changes: src/BulkOperations.js parser and owner verification; src/README.gs binding guide; tests/meeting-binding.test.cjs
safety: keep the guarded workflow; validate source and regression suite; back up current live source before clasp push; do not enable automation properties
note: historical release marker retained for compatibility with existing gated one-time user-authorized deployment workflow
