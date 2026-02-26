#!/usr/bin/env node
/**
 * Local test runner - mirrors TestRunner.js logic for formatDateForForm,
 * normalizePlantKey_, and buildROCCMasterRow_ (no GAS dependencies).
 * Run: node scripts/run-tests.js
 */
function formatDateForForm(date) {
    if (!date) return '';
    try {
        const d = date instanceof Date ? date : new Date(date);
        if (isNaN(d.getTime())) return '';
        return d.toISOString().split('T')[0];
    } catch (e) {
        return '';
    }
}
function normalizePlantKey_(value) {
    try {
        return String(value || '').trim().toLowerCase();
    } catch (e) {
        return '';
    }
}
function buildROCCMasterRow_(data, now) {
    return [
        data.sourceActionId,
        data.plantCode,
        '', '', '', data.systemTag, data.category, data.issueDescription,
        data.immediateAction || '', data.correctiveAction || '', data.priority,
        '', '', 'Open', data.escalatedAt, data.escalatedBy,
        '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '',
        data.notes || '', now, data.escalatedBy,
        false, '', '', '', data.plantCode || '', data.sourceSheet || 'ZoneTracker',
        'Pending', '', '', false, '', '', ''
    ];
}

let passed = 0, failed = 0;
function assertEqual(actual, expected, msg) {
    if (actual === expected) {
        passed++;
        console.log('  PASS:', msg);
    } else {
        failed++;
        console.error('  FAIL:', msg, '- expected', JSON.stringify(expected), 'got', JSON.stringify(actual));
    }
}
function assertContains(haystack, needle, msg) {
    if (String(haystack || '').indexOf(String(needle || '')) >= 0) {
        passed++;
        console.log('  PASS:', msg);
    } else {
        failed++;
        console.error('  FAIL:', msg);
    }
}
function assertTrue(cond, msg) {
    if (cond) {
        passed++;
        console.log('  PASS:', msg);
    } else {
        failed++;
        console.error('  FAIL:', msg);
    }
}

console.log('Running local tests...\n');

// testFormatDateForForm
console.log('testFormatDateForForm:');
const d = new Date('2025-02-25T12:00:00');
const s = formatDateForForm(d);
assertContains(s, '2025', 'year');
assertContains(s, '02', 'month');
assertContains(s, '25', 'day');
assertEqual(formatDateForForm(null), '', 'null returns empty');

// testNormalizePlantKey_
console.log('\ntestNormalizePlantKey_:');
assertEqual(normalizePlantKey_('Bozrah'), 'bozrah', 'lowercase');
assertEqual(normalizePlantKey_('  BOZR  '), 'bozr', 'trim');

// testBuildROCCMasterRow_
console.log('\ntestBuildROCCMasterRow_:');
const data = {
    sourceActionId: 'TEST-001', plantCode: 'BOZR', systemTag: 'SYS',
    category: 'Cat', issueDescription: 'Desc', immediateAction: '',
    correctiveAction: '', priority: 'High', escalatedAt: new Date(),
    escalatedBy: 'test@test.com'
};
const row = buildROCCMasterRow_(data, new Date());
assertTrue(Array.isArray(row), 'Row should be array');
assertEqual(row[0], 'TEST-001', 'sourceActionId');
assertEqual(row[1], 'BOZR', 'plantCode');

console.log('\n=== Summary:', passed, 'passed,', failed, 'failed ===');
process.exit(failed > 0 ? 1 : 0);
