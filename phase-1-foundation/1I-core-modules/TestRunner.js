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
