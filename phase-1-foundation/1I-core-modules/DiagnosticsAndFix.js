/**
 * Diagnostics and Fix for Zone Dashboard Edit Button Issues
 * Run this to diagnose and automatically fix common edit button problems
 */

/**
 * Main diagnostic function - checks all potential issues
 */
function diagnoseZoneDashboardEditIssues() {
  const ui = SpreadsheetApp.getUi();
  const issues = [];
  const fixes = [];

  Logger.log('=== ZONE DASHBOARD EDIT BUTTON DIAGNOSTICS ===');

  // 1. Check if trigger exists
  Logger.log('\n1. Checking for handleZoneDashboardEditClick trigger...');
  const triggers = ScriptApp.getProjectTriggers();
  const editTrigger = triggers.find(t =>
    t.getHandlerFunction() === 'handleZoneDashboardEditClick'
  );

  if (!editTrigger) {
    issues.push('❌ Edit trigger NOT found');
    fixes.push('Installing handleZoneDashboardEditClick trigger');
    Logger.log('   ❌ Trigger NOT found - needs to be created');
  } else {
    Logger.log('   ✅ Trigger exists: ' + editTrigger.getHandlerFunction());
  }

  // 2. Check if FULL_ENTRY feature is enabled
  Logger.log('\n2. Checking FULL_ENTRY feature flag...');
  try {
    const fullEntryEnabled = isFeatureEnabled('FULL_ENTRY');
    if (fullEntryEnabled) {
      Logger.log('   ✅ FULL_ENTRY is enabled');
    } else {
      issues.push('❌ FULL_ENTRY feature is DISABLED');
      fixes.push('Enable FULL_ENTRY in Config.js feature flags');
      Logger.log('   ❌ FULL_ENTRY is DISABLED - edit will not work');
    }
  } catch (e) {
    issues.push('❌ Cannot check feature flags: ' + e.message);
    Logger.log('   ❌ Error checking feature flags: ' + e.message);
  }

  // 3. Check if showFullEntryDialog function exists
  Logger.log('\n3. Checking for showFullEntryDialog function...');
  if (typeof showFullEntryDialog === 'function') {
    Logger.log('   ✅ showFullEntryDialog function exists');
  } else {
    issues.push('❌ showFullEntryDialog function NOT found');
    fixes.push('Verify FullEntry.js is deployed in the project');
    Logger.log('   ❌ showFullEntryDialog function NOT found');
  }

  // 4. Check current sheet for checkboxes
  Logger.log('\n4. Checking active sheet for edit checkboxes...');
  const activeSheet = SpreadsheetApp.getActiveSheet();
  const sheetName = activeSheet.getName();

  if (sheetName.includes('Dashboard')) {
    Logger.log('   Current sheet: ' + sheetName);

    // Check if column A has checkboxes
    try {
      const checkboxRange = activeSheet.getRange('A9:A20');
      const values = checkboxRange.getValues();
      const hasCheckboxes = values.some(row =>
        row[0] === true || row[0] === false || row[0] === 'TRUE' || row[0] === 'FALSE'
      );

      if (hasCheckboxes) {
        Logger.log('   ✅ Edit checkboxes found in column A');
      } else {
        issues.push('⚠️ No checkboxes found in column A (rows 9-20)');
        fixes.push('Run refreshActiveZoneDashboard to rebuild checkboxes');
        Logger.log('   ⚠️ No checkboxes detected - may need refresh');
      }
    } catch (e) {
      Logger.log('   ⚠️ Could not check for checkboxes: ' + e.message);
    }
  } else {
    Logger.log('   ⚠️ Not on a Dashboard sheet - navigate to a Zone Dashboard to check checkboxes');
  }

  // 5. Check sheet protection
  Logger.log('\n5. Checking sheet protection...');
  try {
    const protections = activeSheet.getProtections(SpreadsheetApp.ProtectionType.SHEET);
    if (protections.length > 0) {
      Logger.log('   Sheet has ' + protections.length + ' protection(s)');

      const protection = protections[0];
      const unprotectedRanges = protection.getUnprotectedRanges();

      // Check if column A is unprotected
      const columnAProtected = !unprotectedRanges.some(range => {
        const a1 = range.getA1Notation();
        return a1.includes('A:A') || a1.includes('A9:A');
      });

      if (columnAProtected) {
        issues.push('⚠️ Column A may be protected - edit clicks might be blocked');
        fixes.push('Re-run protection setup or manually unprotect column A');
        Logger.log('   ⚠️ Column A may be protected');
      } else {
        Logger.log('   ✅ Column A appears to be unprotected');
      }
    } else {
      Logger.log('   ℹ️ No sheet protection found');
    }
  } catch (e) {
    Logger.log('   ⚠️ Could not check protection: ' + e.message);
  }

  // Generate report
  Logger.log('\n=== DIAGNOSTIC SUMMARY ===');

  let report = '📊 ZONE DASHBOARD EDIT BUTTON DIAGNOSTICS\n\n';

  if (issues.length === 0) {
    report += '✅ No issues detected!\n\nThe edit button should be working. If you\'re still experiencing problems:\n\n';
    report += '1. Try clicking a checkbox in column A on a Zone Dashboard\n';
    report += '2. Make sure you\'re clicking in rows 9 or below\n';
    report += '3. Check the Execution log for any error messages\n';
  } else {
    report += '⚠️ ISSUES FOUND:\n\n';
    issues.forEach(issue => {
      report += issue + '\n';
    });

    report += '\n🔧 RECOMMENDED FIXES:\n\n';
    fixes.forEach(fix => {
      report += '• ' + fix + '\n';
    });
  }

  report += '\n\nWould you like to attempt automatic fixes?';

  Logger.log('\n' + report);

  // Show dialog with results
  const response = ui.alert(
    'Dashboard Edit Diagnostics',
    report,
    ui.ButtonSet.YES_NO
  );

  // If user wants automatic fixes
  if (response === ui.Button.YES) {
    applyZoneDashboardEditFixes();
  }
}

/**
 * Automatically apply fixes for common issues
 */
function applyZoneDashboardEditFixes() {
  const ui = SpreadsheetApp.getUi();
  const results = [];

  Logger.log('\n=== APPLYING FIXES ===');

  // Fix 1: Ensure trigger is installed
  Logger.log('\n1. Installing/verifying edit trigger...');
  try {
    if (typeof ensureZoneDashboardEditTrigger_ === 'function') {
      ensureZoneDashboardEditTrigger_();
      results.push('✅ Edit trigger installed/verified');
      Logger.log('   ✅ Trigger setup complete');
    } else {
      // Manual trigger creation
      const handler = 'handleZoneDashboardEditClick';
      const triggers = ScriptApp.getProjectTriggers();
      const exists = triggers.some(t => t.getHandlerFunction() === handler);

      if (!exists) {
        ScriptApp.newTrigger(handler)
          .forSpreadsheet(SpreadsheetApp.getActiveSpreadsheet())
          .onEdit()
          .create();
        results.push('✅ Edit trigger created manually');
        Logger.log('   ✅ Trigger created manually');
      } else {
        results.push('✅ Edit trigger already exists');
        Logger.log('   ✅ Trigger already exists');
      }
    }
  } catch (e) {
    results.push('❌ Failed to install trigger: ' + e.message);
    Logger.log('   ❌ Error: ' + e.message);
  }

  // Fix 2: Refresh active dashboard (if on one)
  Logger.log('\n2. Refreshing active dashboard...');
  const activeSheet = SpreadsheetApp.getActiveSheet();
  const sheetName = activeSheet.getName();

  if (sheetName.includes('Dashboard')) {
    try {
      if (typeof refreshActiveZoneDashboard === 'function') {
        refreshActiveZoneDashboard();
        results.push('✅ Dashboard refreshed (checkboxes rebuilt)');
        Logger.log('   ✅ Dashboard refreshed');
      } else {
        results.push('⚠️ Could not refresh dashboard - function not found');
        Logger.log('   ⚠️ refreshActiveZoneDashboard not found');
      }
    } catch (e) {
      results.push('❌ Failed to refresh dashboard: ' + e.message);
      Logger.log('   ❌ Error: ' + e.message);
    }
  } else {
    results.push('ℹ️ Not on a Dashboard - navigate to one and run refresh manually');
    Logger.log('   ℹ️ Not on a dashboard sheet');
  }

  // Fix 3: Show feature flag status
  Logger.log('\n3. Checking feature flags...');
  try {
    const fullEntryEnabled = isFeatureEnabled('FULL_ENTRY');
    if (fullEntryEnabled) {
      results.push('✅ FULL_ENTRY is enabled');
      Logger.log('   ✅ FULL_ENTRY enabled');
    } else {
      results.push('⚠️ FULL_ENTRY is DISABLED - enable in Config.js');
      Logger.log('   ⚠️ FULL_ENTRY disabled');
    }
  } catch (e) {
    results.push('⚠️ Could not check feature flags');
    Logger.log('   ⚠️ Error checking flags: ' + e.message);
  }

  // Show results
  Logger.log('\n=== FIX RESULTS ===');
  const report = '🔧 AUTOMATIC FIXES APPLIED:\n\n' + results.join('\n');
  Logger.log(report);

  ui.alert('Fixes Applied', report + '\n\nTry clicking an edit checkbox now!', ui.ButtonSet.OK);
}

/**
 * Quick test of edit functionality
 */
function testZoneDashboardEdit() {
  const ui = SpreadsheetApp.getUi();

  // Simulate checkbox click
  const sheet = SpreadsheetApp.getActiveSheet();
  const sheetName = sheet.getName();

  if (!sheetName.includes('Dashboard')) {
    ui.alert('Test Failed', 'Please navigate to a Zone Dashboard sheet first.', ui.ButtonSet.OK);
    return;
  }

  Logger.log('=== TESTING EDIT FUNCTIONALITY ===');
  Logger.log('Sheet: ' + sheetName);

  // Check for Action ID in row 9
  const actionIdCell = sheet.getRange('B9');
  const actionId = actionIdCell.getValue();

  if (!actionId) {
    ui.alert('Test Failed', 'No Action ID found in row 9. Make sure the dashboard has data.', ui.ButtonSet.OK);
    return;
  }

  Logger.log('Found Action ID: ' + actionId);

  // Try to call showFullEntryDialog
  try {
    showFullEntryDialog({
      mode: 'edit',
      actionId: actionId,
      row: 9,
      sheetName: sheetName
    });

    Logger.log('✅ Edit dialog opened successfully!');
  } catch (e) {
    Logger.log('❌ Error opening edit dialog: ' + e.message);
    ui.alert('Test Failed', 'Error opening edit dialog:\n\n' + e.message, ui.ButtonSet.OK);
  }
}