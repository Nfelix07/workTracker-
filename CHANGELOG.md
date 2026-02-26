# Changelog

All notable changes to the workTracker project.

## [Unreleased]

### Added
- `showMeetingError_()` helper in MeetingManagement for consistent error display
- `include()` function for HTML templating (MeetingForm split)
- `PLANT_PREFIXES` in Config.js (derived from PLANTS)
- Assert helpers in TestRunner: `assertEqual`, `assertThrows`, `assertContains`
- Test functions: `testBuildROCCMasterRow_`, `testNormalizePlantKey_`, `testFormatDateForForm`
- `.claspignore` to exclude docs and dev files from clasp push

### Changed
- Consolidated date formatters: removed `formatDateForFormWo` and `formatDateForFormMoc`, use `formatDateForForm` from Utilities
- Placeholder menu items now show toast "Coming soon in Phase 3" instead of alert
- `emailMeetingMinutesClient_` now uses shared `sendEmail()` from EmailTemplates
- Zone detection in `sortCurrentZoneTrackerROCCFirst` uses CONFIG.ZONE_SHEETS
- MeetingForm.html split: CSS → MeetingStyles.html, JS → MeetingScripts.html
- Replaced 58+ silent `catch(e) {}` blocks with `Logger.log('WARN: ...')` in MeetingManagement

### Fixed
- PLANT_PREFIXES moved from MeetingManagement to Config (new plants via Config only)

### Documentation
- JSDoc added for `startMeetingSession`, `cancelMeetingSession`, `processMeetingFormSubmission`
- JSDoc added for `sortROCCItemsToTop`, `runROCCSyncVerificationNow`
