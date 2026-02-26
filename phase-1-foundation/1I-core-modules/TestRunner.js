// @ts-nocheck
/**
 * Minimal test harness runnable via `clasp run`.
 *
 * Commands (from repo root):
 * - npm run test:unit
 * - npm run test:integration
 */
function test_unit() {
    const started = new Date();
    Logger.log('Running test_unit...');
    assertTrue_(typeof CONFIG === 'object', 'CONFIG should be defined');
    assertTrue_(!!(CONFIG.SYSTEM && CONFIG.SYSTEM.NAME), 'CONFIG.SYSTEM.NAME should be set');
    assertTrue_(typeof createCustomMenu === 'function', 'createCustomMenu() should exist');
    Logger.log('test_unit passed in %sms', new Date() - started);
    return { ok: true };
}
function test_integration() {
    const started = new Date();
    Logger.log('Running test_integration...');
    // Requires Script Properties:
    // - OTHER_SERVICE_WEBAPP_URL
    // - DEV_SHARED_SECRET
    const result = callOtherService_('ping', {
        from: 'asu-process-engineering-tracker',
        at: new Date().toISOString()
    });
    assertTrue_(!!result, 'Result should be returned');
    assertTrue_(!!result.service, 'Result.service should be returned');
    Logger.log('Other service ping ok: %s', JSON.stringify(result));
    Logger.log('test_integration passed in %sms', new Date() - started);
    return { ok: true, other: result };
}
function assertTrue_(condition, message) {
    if (!condition) {
        throw new Error('ASSERT_TRUE_FAILED: ' + (message || ''));
    }
}
function assertEqual(actual, expected, message) {
    const ok = actual === expected;
    if (!ok) {
        throw new Error('ASSERT_EQUAL_FAILED: ' + (message || '') + ' — expected ' + JSON.stringify(expected) + ', got ' + JSON.stringify(actual));
    }
}
function assertThrows(fn, message) {
    try {
        fn();
        throw new Error('ASSERT_THROWS_FAILED: ' + (message || '') + ' — expected function to throw');
    } catch (e) {
        if (e.message && e.message.indexOf('ASSERT_THROWS_FAILED') >= 0) throw e;
        return e;
    }
}
function assertContains(haystack, needle, message) {
    const str = String(haystack || '');
    if (str.indexOf(String(needle || '')) < 0) {
        throw new Error('ASSERT_CONTAINS_FAILED: ' + (message || '') + ' — "' + needle + '" not in "' + str.slice(0, 80) + '"');
    }
}
function testBuildROCCMasterRow_() {
    if (typeof buildROCCMasterRow_ !== 'function') {
        Logger.log('SKIP testBuildROCCMasterRow_: buildROCCMasterRow_ not in scope');
        return { ok: true, skipped: true };
    }
    const data = { sourceActionId: 'TEST-001', plantCode: 'BOZR', systemTag: 'SYS', category: 'Cat', issueDescription: 'Desc', immediateAction: '', correctiveAction: '', priority: 'High', escalatedAt: new Date(), escalatedBy: 'test@test.com' };
    const row = buildROCCMasterRow_(data, new Date());
    assertTrue_(Array.isArray(row), 'Row should be array');
    assertEqual(row[0], 'TEST-001', 'sourceActionId');
    assertEqual(row[1], 'BOZR', 'plantCode');
    return { ok: true };
}
function testNormalizePlantKey_() {
    if (typeof normalizePlantKey_ !== 'function') {
        Logger.log('SKIP testNormalizePlantKey_: normalizePlantKey_ not in scope');
        return { ok: true, skipped: true };
    }
    assertEqual(normalizePlantKey_('Bozrah'), 'bozrah', 'lowercase');
    assertEqual(normalizePlantKey_('  BOZR  '), 'bozr', 'trim');
    return { ok: true };
}
function testFormatDateForForm() {
    if (typeof formatDateForForm !== 'function') {
        Logger.log('SKIP testFormatDateForForm: formatDateForForm not in scope');
        return { ok: true, skipped: true };
    }
    const d = new Date('2025-02-25T12:00:00');
    const s = formatDateForForm(d);
    assertContains(s, '2025', 'year');
    assertContains(s, '02', 'month');
    assertContains(s, '25', 'day');
    assertEqual(formatDateForForm(null), '', 'null returns empty');
    return { ok: true };
}
/**
 * Run all tests (E2E test suite)
 * Run via: ASU Tracker menu > Settings > Run Tests
 * Or: Extensions > Apps Script > select runAllTests > Run
 */
function runAllTests() {
    const results = { passed: 0, failed: 0, skipped: 0, errors: [] };
    const tests = [
        { name: 'test_unit', fn: test_unit },
        { name: 'testBuildROCCMasterRow_', fn: testBuildROCCMasterRow_ },
        { name: 'testNormalizePlantKey_', fn: testNormalizePlantKey_ },
        { name: 'testFormatDateForForm', fn: testFormatDateForForm }
    ];
    for (const t of tests) {
        try {
            const out = t.fn();
            if (out && out.skipped) {
                results.skipped++;
                Logger.log('SKIP: ' + t.name);
            } else {
                results.passed++;
                Logger.log('PASS: ' + t.name);
            }
        } catch (e) {
            results.failed++;
            results.errors.push({ test: t.name, error: String(e && e.message ? e.message : e) });
            Logger.log('FAIL: ' + t.name + ' — ' + (e && e.message ? e.message : e));
        }
    }
    Logger.log('=== E2E Test Summary: ' + results.passed + ' passed, ' + results.failed + ' failed, ' + results.skipped + ' skipped ===');
    // Show result to user when run from menu
    try {
        const msg = results.passed + ' passed, ' + results.failed + ' failed, ' + results.skipped + ' skipped';
        SpreadsheetApp.getActiveSpreadsheet().toast(msg, results.failed > 0 ? 'Tests Failed' : 'Tests Passed', 8);
        if (results.failed > 0 && typeof SpreadsheetApp.getUi === 'function') {
            SpreadsheetApp.getUi().alert('E2E Tests Failed', results.errors.map(e => e.test + ': ' + e.error).join('\n'), SpreadsheetApp.getUi().ButtonSet.OK);
        }
    } catch (_) { }
    if (results.failed > 0) {
        throw new Error('E2E tests failed: ' + results.errors.map(e => e.test + ': ' + e.error).join('; '));
    }
    return results;
}
