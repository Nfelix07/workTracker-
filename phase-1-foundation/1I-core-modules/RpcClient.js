/**
 * Client wrapper for calling the other Apps Script project's Web App endpoint.
 *
 * Script Properties expected:
 * - OTHER_SERVICE_WEBAPP_URL: the other project's deployed Web App URL
 * - DEV_SHARED_SECRET: shared secret (must match other project)
 */
function callOtherService_(action, params) {
    const props = PropertiesService.getScriptProperties();
    const url = props.getProperty('OTHER_SERVICE_WEBAPP_URL');
    const secret = props.getProperty('DEV_SHARED_SECRET');
    if (!url)
        throw new Error('Missing Script Property OTHER_SERVICE_WEBAPP_URL');
    if (!secret)
        throw new Error('Missing Script Property DEV_SHARED_SECRET');
    const payload = {
        action: action,
        params: params || {},
        secret: secret
    };
    const resp = UrlFetchApp.fetch(url, {
        method: 'post',
        contentType: 'application/json',
        payload: JSON.stringify(payload),
        muteHttpExceptions: true
    });
    const text = resp.getContentText();
    let json;
    try {
        json = JSON.parse(text);
    }
    catch (e) {
        throw new Error('Other service returned non-JSON response: ' + text);
    }
    if (!json || json.ok !== true) {
        throw new Error('Other service error: ' + JSON.stringify(json));
    }
    return json.result;
}
