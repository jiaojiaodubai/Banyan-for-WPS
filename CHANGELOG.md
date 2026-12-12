# Changelog

## 1.2.1 (2026-12-12)

### Fixes

- Release builds no longer write `Banyan-for-WPS-debug.log` to the user's
  Desktop. Desktop logging is opt-in through the `DESKTOP_DEBUG_LOG` switch
  in `src/utils/log.ts`, which stays `false` in source; console logs remain
  unconditional.
- Keep the production UI pages (`ui/preference.html`, `ui/taskpane.html`) in
  release bundles. The Rolldown upgrade silently dropped them, so an installed
  add-in could not open its settings dialog or the citation pane.
- Refresh warnings no longer point at a "文档条目检查" entry that WPS does not
  have; they report that the refresh used the document's cached item data.

### Tests

- Add `npm run verify:release`: lint/typecheck/build, bundle completeness
  (including the UI entry pages), ribbon/handler/label/image consistency and a
  feature coverage matrix. `--live` runs the WPS E2E suite.
- `npm run test:wps` now runs through `scripts/run-wps-test.mjs`: it refuses a
  pre-existing single-instance WPS, hides the installed end-user add-in while
  the dev page is loaded, launches WPS with an absolute probe document and
  closes only the instance it started. The debug bridge is upgraded to v0.2.0,
  whose `--launch` lifecycle also closes the instance it launched.
