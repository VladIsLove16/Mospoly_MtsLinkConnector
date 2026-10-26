release: MTS_LINK_2026_10_24
approved-base: 53472307c35a2e278440d3564c57863255965466
purpose: publish verified correction of legacy MTS Link event number / session ID lookup as explicitly requested
deployment-requested-at: 2026-10-26
deploy-source-head: e4755831171b94e5f4e9dfdac49d292fa2a6d4b7
last-confirmed-live-deploy-source: 1934d686c876750deefc91a21bd1cbb7a2528387
changes: src/BulkOperations.js accept official link variants by API sessionId and verified owner email; src/README.gs; tests/meeting-binding.test.cjs
validation: GitHub Actions Validate Apps Script source 40296713114 passed
safety: guard production Script ID; create pre-deployment read-only backup; validate source syntax; keep automation flags disabled
note: historical release marker required by the established safeguarded publication workflow; user explicitly authorized publication
