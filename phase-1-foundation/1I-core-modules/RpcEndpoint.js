/**
 * Minimal JSON RPC endpoint for cross-project integration testing.
 *
 * Deploy this script as a Web App and set Script Properties:
 * - DEV_SHARED_SECRET: shared secret used by callers
 *
 * Request (POST JSON):
 *   { "action": "ping", "params": { ... }, "secret": "..." }
 *
 * Response (JSON):
 *   { "ok": true, "action": "ping", "result": { ... } }
 */
function doPost(e) {
    return handleRpcDoPost_(e);
}
/**
 * Optional health endpoint for quick sanity checks.
 */
function doGet() {
    return ContentService
        .createTextOutput(JSON.stringify({
        ok: true,
        service: 'asu-process-engineering-tracker',
        now: new Date().toISOString()
    }))
        .setMimeType(ContentService.MimeType.JSON);
}
function handleRpcDoPost_(e) {
    try {
        const payloadText = e && e.postData && e.postData.contents ? e.postData.contents : '';
        const payload = payloadText ? JSON.parse(payloadText) : {};
        const expectedSecret = PropertiesService.getScriptProperties().getProperty('DEV_SHARED_SECRET');
        if (!expectedSecret) {
            return json_(500, {
                ok: false,
                error: 'DEV_SHARED_SECRET_NOT_SET',
                message: 'Set Script Property DEV_SHARED_SECRET before using the RPC endpoint.'
            });
        }
        if (!payload.secret || payload.secret !== expectedSecret) {
            return json_(401, {
                ok: false,
                error: 'UNAUTHORIZED',
                message: 'Missing/invalid secret.'
            });
        }
        const action = String(payload.action || '');
        const params = payload.params || {};
        switch (action) {
            case 'ping':
                return json_(200, {
                    ok: true,
                    action: action,
                    result: {
                        service: 'asu-process-engineering-tracker',
                        now: new Date().toISOString(),
                        echo: params
                    }
                });
            default:
                return json_(400, {
                    ok: false,
                    error: 'UNKNOWN_ACTION',
                    message: 'Unknown action: ' + action
                });
        }
    }
    catch (err) {
        return json_(500, {
            ok: false,
            error: 'RPC_EXCEPTION',
            message: err && err.message ? err.message : String(err)
        });
    }
}
function json_(statusCode, obj) {
    const out = ContentService.createTextOutput(JSON.stringify(obj));
    out.setMimeType(ContentService.MimeType.JSON);
    // ContentService doesn't support setting HTTP status codes for Web Apps,
    // but we include it in the payload for callers.
    return out;
}
