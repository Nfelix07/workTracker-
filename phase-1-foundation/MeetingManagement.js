/**
 * NOTE: This file intentionally exists to overwrite legacy Phase-1 `MeetingManagement.gs`
 * that may still exist in older Apps Script projects.
 *
 * The active Meeting Tracking implementation lives in:
 * - `src/phase-2-enterprise/MeetingManagement.ts`
 *
 * If an old `phase-1-foundation/MeetingManagement` script file remains in the remote
 * project, it can shadow newer global functions like `showMeetingForm()` /
 * `getMeetingFormConfig()` and cause the Meeting UI to load with empty dropdowns.
 *
 * Keeping this file (with no conflicting globals) ensures our `clasp push` updates the
 * remote file content, eliminating those stale implementations.
 */
// Force an emitted .js output file (so clasp can overwrite the remote script file).
const __PHASE1_MEETINGMANAGEMENT_PLACEHOLDER__ = true;
