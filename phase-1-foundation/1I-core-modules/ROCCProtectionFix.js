/**
 * ROCC Dashboard Protection Diagnostics and Fix
 * Resolves "You do not have permission" errors when pushing to ROCC
 */

/**
 * Main diagnostic function for ROCC protection issues
 */
function diagnoseROCCProtectionIssues() {
  const ui = SpreadsheetApp.getUi();
  const issues = [];
  const warnings = [];

  Logger.log('=== ROCC PROTECTION DIAGNOSTICS ===');

  // 1. Check if ROCC Sheet ID is configured
  Logger.log('\n1. Checking ROCC configuration...');
  let roccSheetId = null;
  let roccSheetName = null;

  try {
    if (typeof CONFIG !== 'undefined' && CONFIG.ROCC && CONFIG.ROCC.SHEET_ID) {
      roccSheetId = CONFIG.ROCC.SHEET_ID;
      roccSheetName = CONFIG.ROCC.SHEET_NAME || 'ROCC_Master';
      Logger.log('   ✅ ROCC Sheet ID configured: ' + roccSheetId);
      Logger.log('   ✅ ROCC Sheet Name: ' + roccSheetName);
    } else {
      issues.push('❌ ROCC configuration missing in CONFIG.ROCC');
      Logger.log('   ❌ ROCC not configured');
    }
  } catch (e) {
    issues.push('❌ Cannot access CONFIG: ' + e.message);
    Logger.log('   ❌ Error: ' + e.message);
  }

  // 2. Check if ROCC sheet is accessible
  Logger.log('\n2. Checking ROCC sheet accessibility...');
  let roccSheet = null;

  if (roccSheetId) {
    try {
      const roccSpreadsheet = SpreadsheetApp.openById(roccSheetId);
      roccSheet = roccSpreadsheet.getSheetByName(roccSheetName);

      if (roccSheet) {
        Logger.log('   ✅ ROCC sheet accessible');
        Logger.log('   Sheet: ' + roccSheet.getName());
        Logger.log('   Last row: ' + roccSheet.getLastRow());
      } else {
        issues.push('❌ ROCC sheet "' + roccSheetName + '" not found in spreadsheet');
        Logger.log('   ❌ Sheet not found');
      }
    } catch (e) {
      issues.push('❌ Cannot access ROCC spreadsheet: ' + e.message);
      Logger.log('   ❌ Error accessing spreadsheet: ' + e.message);
    }
  }

  // 3. Check sheet protection status
  Logger.log('\n3. Checking ROCC sheet protection...');

  if (roccSheet) {
    try {
      const protections = roccSheet.getProtections(SpreadsheetApp.ProtectionType.SHEET);

      if (protections.length === 0) {
        warnings.push('⚠️ ROCC sheet has NO protection (security risk)');
        Logger.log('   ⚠️ Sheet is not protected');
      } else {
        Logger.log('   Found ' + protections.length + ' protection(s)');

        protections.forEach((protection, index) => {
          Logger.log('\n   Protection #' + (index + 1) + ':');

          const description = protection.getDescription();
          const isWarningOnly = protection.isWarningOnly();
          const editors = protection.getEditors();
          const unprotectedRanges = protection.getUnprotectedRanges();

          Logger.log('     Description: ' + description);
          Logger.log('     Warning Only: ' + isWarningOnly);
          Logger.log('     Editors: ' + editors.length);
          Logger.log('     Unprotected Ranges: ' + unprotectedRanges.length);

          // Check if current user/script can edit
          const canEdit = protection.canEdit();
          const canDomainEdit = protection.canDomainEdit();

          Logger.log('     Can Edit: ' + canEdit);
          Logger.log('     Can Domain Edit: ' + canDomainEdit);

          if (!canEdit) {
            issues.push('🔴 ROCC sheet is PROTECTED and script cannot edit');
            Logger.log('     🔴 PROTECTION BLOCKS SCRIPT ACCESS');
          } else {
            Logger.log('     ✅ Script has edit access');
          }

          // Check if protection blocks appendRow operations
          if (unprotectedRanges.length === 0 && !canEdit) {
            issues.push('🔴 No unprotected ranges - appendRow() will fail');
            Logger.log('     🔴 appendRow() will be blocked');
          }
        });
      }
    } catch (e) {
      warnings.push('⚠️ Cannot check protection: ' + e.message);
      Logger.log('   ⚠️ Error checking protection: ' + e.message);
    }
  }

  // 4. Test write access
  Logger.log('\n4. Testing write access to ROCC sheet...');

  if (roccSheet) {
    try {
      // Try to read last row (should always work)
      const lastRow = roccSheet.getLastRow();
      Logger.log('   ✅ Can read sheet (last row: ' + lastRow + ')');

      // Try to append a test row (this is where protection fails)
      // We won't actually do this in diagnostic mode, just note the capability
      warnings.push('ℹ️ Write test skipped (would require actual append)');
      Logger.log('   ℹ️ Actual write test skipped to avoid data changes');
    } catch (e) {
      issues.push('❌ Read access failed: ' + e.message);
      Logger.log('   ❌ Error: ' + e.message);
    }
  }

  // 5. Check for missing sendToROCCMaster_ function
  Logger.log('\n5. Checking for required ROCC functions...');

  if (typeof sendToROCCSystem_ === 'function') {
    Logger.log('   ✅ sendToROCCSystem_ exists');
  } else {
    issues.push('❌ sendToROCCSystem_ function not found');
    Logger.log('   ❌ sendToROCCSystem_ missing');
  }

  if (typeof sendToROCCMaster_ === 'function') {
    Logger.log('   ✅ sendToROCCMaster_ exists');
  } else {
    warnings.push('⚠️ sendToROCCMaster_ function not found (used in sync verification)');
    Logger.log('   ⚠️ sendToROCCMaster_ missing (non-critical)');
  }

  // Generate report
  Logger.log('\n=== DIAGNOSTIC SUMMARY ===');

  let report = '🔍 ROCC PROTECTION DIAGNOSTICS\n\n';

  if (issues.length === 0 && warnings.length === 0) {
    report += '✅ No critical issues detected!\n\n';
    report += 'ROCC sheet appears to be properly configured.\n';
    report += 'If you\'re still experiencing push failures, try:\n\n';
    report += '1. Check the Execution log for detailed errors\n';
    report += '2. Verify your Google account has edit access to ROCC sheet\n';
    report += '3. Try manually opening the ROCC spreadsheet to confirm access\n';
  } else {
    if (issues.length > 0) {
      report += '🔴 CRITICAL ISSUES FOUND:\n\n';
      issues.forEach(issue => {
        report += issue + '\n';
      });
      report += '\n';
    }

    if (warnings.length > 0) {
      report += '⚠️ WARNINGS:\n\n';
      warnings.forEach(warning => {
        report += warning + '\n';
      });
      report += '\n';
    }

    report += '🔧 RECOMMENDED ACTIONS:\n\n';
    report += '• Remove or modify ROCC sheet protection\n';
    report += '• Add your Apps Script service account as an editor\n';
    report += '• Use "Fix ROCC Protection" to automatically adjust settings\n';
  }

  report += '\n\nWould you like to attempt automatic fixes?';

  Logger.log('\n' + report);

  // Show dialog
  const response = ui.alert(
    'ROCC Protection Diagnostics',
    report,
    ui.ButtonSet.YES_NO
  );

  if (response === ui.Button.YES) {
    fixROCCProtectionIssues();
  }
}

/**
 * Automatically fix ROCC protection to allow script access
 */
function fixROCCProtectionIssues() {
  const ui = SpreadsheetApp.getUi();
  const results = [];

  Logger.log('\n=== APPLYING ROCC PROTECTION FIXES ===');

  // Get ROCC sheet
  let roccSheetId = null;
  let roccSheetName = null;
  let roccSpreadsheet = null;

  try {
    roccSheetId = CONFIG.ROCC.SHEET_ID;
    roccSheetName = CONFIG.ROCC.SHEET_NAME || 'ROCC_Master';
  } catch (e) {
    results.push('❌ Cannot access ROCC config: ' + e.message);
    ui.alert('Fix Failed', results.join('\n'), ui.ButtonSet.OK);
    return;
  }

  Logger.log('1. Opening ROCC sheet...');
  let roccSheet = null;

  try {
    roccSpreadsheet = SpreadsheetApp.openById(roccSheetId);
    roccSheet = roccSpreadsheet.getSheetByName(roccSheetName);

    if (!roccSheet) {
      results.push('❌ ROCC sheet not found');
      ui.alert('Fix Failed', results.join('\n'), ui.ButtonSet.OK);
      return;
    }

    results.push('✅ ROCC sheet opened: ' + roccSheet.getName());
    Logger.log('   ✅ Sheet opened');
  } catch (e) {
    results.push('❌ Cannot open ROCC sheet: ' + e.message);
    ui.alert('Fix Failed', results.join('\n'), ui.ButtonSet.OK);
    return;
  }

  // Check current user's access level
  const currentUserEmail = Session.getEffectiveUser().getEmail();
  Logger.log('   Current user: ' + currentUserEmail);

  // Fix protection settings
  Logger.log('\n2. Checking protection permissions...');

  try {
    const protections = roccSheet.getProtections(SpreadsheetApp.ProtectionType.SHEET);

    if (protections.length === 0) {
      results.push('✅ No protection found - sheet is already unprotected');
      Logger.log('   ✅ Sheet not protected');
    } else {
      // Check if we can modify the protection
      let canModifyProtection = false;
      let protectionOwner = '';

      for (const protection of protections) {
        canModifyProtection = protection.canEdit();
        if (!canModifyProtection) {
          // Try to get owner info
          try {
            const editors = protection.getEditors();
            protectionOwner = editors.length > 0 ? editors[0].getEmail() : 'Unknown';
          } catch (e) {
            protectionOwner = 'Unknown';
          }
        }
      }

      if (!canModifyProtection) {
        // User cannot modify protection - provide instructions
        results.push('🔴 You do NOT have permission to modify ROCC protection');
        results.push('');
        results.push('📧 CONTACT THE ROCC OWNER:');
        results.push('');
        results.push('Ask them to add your email as an editor:');
        results.push('  ' + currentUserEmail);
        results.push('');
        results.push('OR ask them to run this fix from their account.');
        results.push('');
        results.push('ROCC Spreadsheet ID: ' + roccSheetId);

        Logger.log('   🔴 Cannot modify protection - need owner access');

        // Offer to send request email
        const sendEmail = ui.alert(
          'Cannot Modify Protection',
          results.join('\n') + '\n\nWould you like to send an access request email to the ROCC owner?',
          ui.ButtonSet.YES_NO
        );

        if (sendEmail === ui.Button.YES) {
          sendROCCAccessRequestEmail(roccSpreadsheet, currentUserEmail);
        }
        return;
      }

      // We can modify protection - proceed with fix
      Logger.log('   ✅ User has permission to modify protection');

      // Remove all existing protections
      protections.forEach(protection => {
        try {
          protection.remove();
        } catch (e) {
          Logger.log('   ⚠️ Could not remove protection: ' + e.message);
        }
      });

      results.push('✅ Removed ' + protections.length + ' existing protection(s)');
      Logger.log('   ✅ Removed protections');

      // Add new protection with script access
      const newProtection = roccSheet.protect();
      newProtection.setDescription('ROCC Master - Protected (Apps Script can edit)');
      newProtection.setWarningOnly(false);

      // Add current user as editor
      if (currentUserEmail) {
        newProtection.addEditor(currentUserEmail);
        results.push('✅ Added ' + currentUserEmail + ' as editor');
        Logger.log('   ✅ Added current user as editor');
      }

      // Set unprotected ranges for manual edits (Status, Notes, etc.)
      const lastRow = Math.max(roccSheet.getLastRow(), 100);
      const unprotectedRanges = [
        roccSheet.getRange('M2:M' + lastRow), // Status column
        roccSheet.getRange('S2:S' + lastRow), // Resolution column
        roccSheet.getRange('AC2:AC' + lastRow), // Operator Notes column
        roccSheet.getRange('AO2:AT' + lastRow)  // Management comments columns
      ];

      newProtection.setUnprotectedRanges(unprotectedRanges);
      results.push('✅ Set unprotected ranges for manual edits');
      Logger.log('   ✅ Set unprotected ranges');

      results.push('✅ New protection applied successfully');
      Logger.log('   ✅ Protection configured');
    }
  } catch (e) {
    results.push('❌ Failed to adjust protection: ' + e.message);
    results.push('');
    results.push('This usually means you need owner access to the ROCC spreadsheet.');
    results.push('Contact the ROCC owner to grant you edit permissions.');
    Logger.log('   ❌ Error: ' + e.message);
  }

  // Show results
  Logger.log('\n=== FIX RESULTS ===');
  const report = '🔧 ROCC PROTECTION FIX RESULTS:\n\n' + results.join('\n');
  Logger.log(report);

  ui.alert(
    'ROCC Protection Fix',
    report + '\n\nTry pushing to ROCC again!',
    ui.ButtonSet.OK
  );
}

/**
 * Send access request email to ROCC spreadsheet owner
 */
function sendROCCAccessRequestEmail(roccSpreadsheet, requesterEmail) {
  const ui = SpreadsheetApp.getUi();

  try {
    const owner = roccSpreadsheet.getOwner();
    const ownerEmail = owner ? owner.getEmail() : null;

    if (!ownerEmail) {
      ui.alert('Cannot Send Email', 'Could not determine the ROCC spreadsheet owner.', ui.ButtonSet.OK);
      return;
    }

    const subject = 'ROCC Dashboard Access Request - ' + requesterEmail;
    const body = `Hello,

${requesterEmail} is requesting edit access to the ROCC Dashboard spreadsheet to enable automated data push from the ASU Engineering Tracker.

REQUESTED ACTION:
1. Open the ROCC_Master sheet
2. Go to Data → Protect sheets and ranges
3. Add ${requesterEmail} as an editor to the sheet protection

OR

Remove the sheet protection entirely and re-add it with ${requesterEmail} included as an editor.

This will allow the Engineering Tracker system to automatically push escalated items to the ROCC Dashboard.

Thank you!

---
This is an automated message from the ASU Engineering Tracker system.`;

    MailApp.sendEmail({
      to: ownerEmail,
      subject: subject,
      body: body
    });

    ui.alert(
      'Email Sent',
      '✅ Access request email sent to:\n' + ownerEmail + '\n\nThey will need to add you as an editor to the ROCC sheet protection.',
      ui.ButtonSet.OK
    );

    Logger.log('Access request email sent to: ' + ownerEmail);
  } catch (e) {
    ui.alert('Email Failed', 'Could not send email: ' + e.message, ui.ButtonSet.OK);
    Logger.log('Email failed: ' + e.message);
  }
}

/**
 * Request ROCC access manually (menu option)
 */
function requestROCCAccess() {
  const ui = SpreadsheetApp.getUi();

  try {
    const roccSheetId = CONFIG.ROCC.SHEET_ID;
    const roccSpreadsheet = SpreadsheetApp.openById(roccSheetId);
    const currentUserEmail = Session.getEffectiveUser().getEmail();

    const confirm = ui.alert(
      'Request ROCC Access',
      'This will send an email to the ROCC spreadsheet owner requesting edit access for:\n\n' +
      currentUserEmail + '\n\n' +
      'Continue?',
      ui.ButtonSet.YES_NO
    );

    if (confirm === ui.Button.YES) {
      sendROCCAccessRequestEmail(roccSpreadsheet, currentUserEmail);
    }
  } catch (e) {
    ui.alert('Error', 'Could not request access: ' + e.message, ui.ButtonSet.OK);
  }
}

/**
 * Quick test of ROCC push functionality
 */
function testROCCPush() {
  const ui = SpreadsheetApp.getUi();

  Logger.log('=== TESTING ROCC PUSH FUNCTIONALITY ===');

  // Check if we're on a Zone Tracker
  const sheet = SpreadsheetApp.getActiveSheet();
  const sheetName = sheet.getName();

  if (!sheetName.includes('Zone Tracker')) {
    ui.alert('Test Failed', 'Please navigate to a Zone Tracker sheet first.', ui.ButtonSet.OK);
    return;
  }

  // Check active selection
  const selection = sheet.getActiveRange();
  if (!selection) {
    ui.alert('Test Failed', 'Please select a row with an action item first.', ui.ButtonSet.OK);
    return;
  }

  const row = selection.getRow();
  if (row < 2) {
    ui.alert('Test Failed', 'Please select a data row (not the header).', ui.ButtonSet.OK);
    return;
  }

  Logger.log('Sheet: ' + sheetName);
  Logger.log('Row: ' + row);

  // Try to call escalateSelectedRowToROCC
  try {
    if (typeof escalateSelectedRowToROCC === 'function') {
      escalateSelectedRowToROCC();
      Logger.log('✅ ROCC escalation function called');
    } else {
      ui.alert('Test Failed', 'escalateSelectedRowToROCC function not found.\n\nMake sure ROCCBridge.js is deployed.', ui.ButtonSet.OK);
      Logger.log('❌ Function not found');
    }
  } catch (e) {
    Logger.log('❌ Error during test: ' + e.message);
    ui.alert('Test Failed', 'Error during ROCC push:\n\n' + e.message, ui.ButtonSet.OK);
  }
}

/**
 * Remove all ROCC protection (use with caution)
 */
function removeAllROCCProtection() {
  const ui = SpreadsheetApp.getUi();

  const response = ui.alert(
    'Remove ROCC Protection?',
    '⚠️ WARNING: This will remove ALL protection from the ROCC_Master sheet.\n\n' +
    'Anyone with access will be able to edit all cells.\n\n' +
    'Are you sure you want to continue?',
    ui.ButtonSet.YES_NO
  );

  if (response !== ui.Button.YES) {
    return;
  }

  Logger.log('=== REMOVING ALL ROCC PROTECTION ===');

  try {
    const roccSheetId = CONFIG.ROCC.SHEET_ID;
    const roccSheetName = CONFIG.ROCC.SHEET_NAME || 'ROCC_Master';

    const roccSpreadsheet = SpreadsheetApp.openById(roccSheetId);
    const roccSheet = roccSpreadsheet.getSheetByName(roccSheetName);

    if (!roccSheet) {
      ui.alert('Error', 'ROCC sheet not found.', ui.ButtonSet.OK);
      return;
    }

    // Remove SHEET-level protections
    const sheetProtections = roccSheet.getProtections(SpreadsheetApp.ProtectionType.SHEET);
    let removedCount = 0;

    sheetProtections.forEach(protection => {
      try {
        protection.remove();
        removedCount++;
      } catch (e) {
        Logger.log('Could not remove sheet protection: ' + e.message);
      }
    });

    Logger.log('✅ Removed ' + removedCount + ' sheet protection(s)');

    // Remove RANGE-level protections
    const rangeProtections = roccSheet.getProtections(SpreadsheetApp.ProtectionType.RANGE);
    let rangeRemovedCount = 0;

    rangeProtections.forEach(protection => {
      try {
        protection.remove();
        rangeRemovedCount++;
      } catch (e) {
        Logger.log('Could not remove range protection: ' + e.message);
      }
    });

    Logger.log('✅ Removed ' + rangeRemovedCount + ' range protection(s)');

    ui.alert(
      'Protection Removed',
      '✅ Removed ' + removedCount + ' sheet protection(s)\n' +
      '✅ Removed ' + rangeRemovedCount + ' range protection(s)\n\n' +
      'The ROCC_Master sheet is now fully editable.\n\n' +
      'Try pushing to ROCC again!',
      ui.ButtonSet.OK
    );
  } catch (e) {
    Logger.log('❌ Error: ' + e.message);
    ui.alert('Error', 'Failed to remove protection:\n\n' + e.message, ui.ButtonSet.OK);
  }
}

/**
 * Deep diagnostic - performs actual write test to find the real issue
 */
function deepDiagnoseROCCWriteIssue() {
  const ui = SpreadsheetApp.getUi();
  const results = [];

  Logger.log('=== DEEP ROCC WRITE DIAGNOSTIC ===');

  try {
    const roccSheetId = CONFIG.ROCC.SHEET_ID;
    const roccSheetName = CONFIG.ROCC.SHEET_NAME || 'ROCC_Master';

    results.push('ROCC Sheet ID: ' + roccSheetId);
    results.push('Target Sheet: ' + roccSheetName);
    results.push('');

    // Step 1: Open spreadsheet
    Logger.log('1. Opening spreadsheet...');
    let roccSpreadsheet;
    try {
      roccSpreadsheet = SpreadsheetApp.openById(roccSheetId);
      results.push('✅ Spreadsheet opened: ' + roccSpreadsheet.getName());
    } catch (e) {
      results.push('❌ Cannot open spreadsheet: ' + e.message);
      ui.alert('Diagnostic Failed', results.join('\n'), ui.ButtonSet.OK);
      return;
    }

    // Step 2: Get sheet
    Logger.log('2. Getting sheet...');
    let roccSheet;
    try {
      roccSheet = roccSpreadsheet.getSheetByName(roccSheetName);
      if (!roccSheet) {
        results.push('❌ Sheet "' + roccSheetName + '" not found');

        // List available sheets
        const sheets = roccSpreadsheet.getSheets();
        results.push('');
        results.push('Available sheets:');
        sheets.forEach(s => results.push('  - ' + s.getName()));

        ui.alert('Diagnostic Failed', results.join('\n'), ui.ButtonSet.OK);
        return;
      }
      results.push('✅ Sheet found: ' + roccSheet.getName());
    } catch (e) {
      results.push('❌ Error getting sheet: ' + e.message);
      ui.alert('Diagnostic Failed', results.join('\n'), ui.ButtonSet.OK);
      return;
    }

    // Step 3: Check current user
    Logger.log('3. Checking current user...');
    const currentUser = Session.getEffectiveUser().getEmail();
    const activeUser = Session.getActiveUser().getEmail();
    results.push('');
    results.push('Effective User: ' + currentUser);
    results.push('Active User: ' + activeUser);

    // Step 4: Check spreadsheet access level
    Logger.log('4. Checking access level...');
    try {
      const editors = roccSpreadsheet.getEditors();
      const viewers = roccSpreadsheet.getViewers();
      const owner = roccSpreadsheet.getOwner();

      results.push('');
      results.push('Spreadsheet Owner: ' + (owner ? owner.getEmail() : 'Unknown'));
      results.push('Editors: ' + editors.length);
      results.push('Viewers: ' + viewers.length);

      const isEditor = editors.some(e => e.getEmail() === currentUser);
      const isOwner = owner && owner.getEmail() === currentUser;

      if (isOwner) {
        results.push('✅ You are the OWNER');
      } else if (isEditor) {
        results.push('✅ You are an EDITOR');
      } else {
        results.push('⚠️ You are NOT an editor (may be viewer only)');
      }
    } catch (e) {
      results.push('⚠️ Cannot check access level: ' + e.message);
    }

    // Step 5: Check ALL protections
    Logger.log('5. Checking protections...');
    results.push('');
    results.push('--- PROTECTION CHECK ---');

    try {
      const sheetProtections = roccSheet.getProtections(SpreadsheetApp.ProtectionType.SHEET);
      const rangeProtections = roccSheet.getProtections(SpreadsheetApp.ProtectionType.RANGE);

      results.push('Sheet-level protections: ' + sheetProtections.length);
      results.push('Range-level protections: ' + rangeProtections.length);

      if (sheetProtections.length > 0) {
        sheetProtections.forEach((p, i) => {
          results.push('');
          results.push('Sheet Protection #' + (i+1) + ':');
          results.push('  Can Edit: ' + p.canEdit());
          results.push('  Warning Only: ' + p.isWarningOnly());
          results.push('  Description: ' + (p.getDescription() || 'None'));
        });
      }

      if (rangeProtections.length > 0) {
        rangeProtections.forEach((p, i) => {
          results.push('');
          results.push('Range Protection #' + (i+1) + ':');
          results.push('  Range: ' + p.getRange().getA1Notation());
          results.push('  Can Edit: ' + p.canEdit());
        });
      }
    } catch (e) {
      results.push('⚠️ Cannot check protections: ' + e.message);
    }

    // Step 6: ACTUAL WRITE TEST
    Logger.log('6. Performing actual write test...');
    results.push('');
    results.push('--- WRITE TEST ---');

    // Test 1: Read existing value
    try {
      const lastRow = roccSheet.getLastRow();
      results.push('Current last row: ' + lastRow);
    } catch (e) {
      results.push('❌ Cannot read last row: ' + e.message);
    }

    // Test 2: Try to write to an existing cell (A1)
    try {
      const testCell = roccSheet.getRange('A1');
      const origValue = testCell.getValue();
      testCell.setValue(origValue); // Write same value
      results.push('✅ Cell write test (A1): PASSED');
    } catch (e) {
      results.push('❌ Cell write test (A1): FAILED - ' + e.message);
    }

    // Test 3: Try appendRow (this is what ROCC push uses)
    try {
      // Create a test row with timestamp to make it unique
      const testActionId = 'TEST-DELETE-ME-' + new Date().getTime();
      const testRow = [testActionId, 'TEST', '', '', '', '', '', 'Test entry - DELETE THIS ROW', '', 'Low'];

      const beforeRow = roccSheet.getLastRow();
      roccSheet.appendRow(testRow);
      const afterRow = roccSheet.getLastRow();

      if (afterRow > beforeRow) {
        results.push('✅ appendRow test: PASSED');
        results.push('   (Test row added at row ' + afterRow + ')');
        results.push('');
        results.push('⚠️ IMPORTANT: Please delete the test row manually!');
        results.push('   Row ' + afterRow + ' contains: ' + testActionId);
      } else {
        results.push('⚠️ appendRow test: No row added (unknown issue)');
      }
    } catch (e) {
      results.push('❌ appendRow test: FAILED');
      results.push('   Error: ' + e.message);
      results.push('');
      results.push('This is the actual error blocking ROCC push!');

      // Analyze the error
      const errorMsg = e.message.toLowerCase();
      if (errorMsg.includes('protected')) {
        results.push('');
        results.push('DIAGNOSIS: Sheet or range protection is blocking writes.');
        results.push('SOLUTION: Remove all protections or add yourself as editor.');
      } else if (errorMsg.includes('permission')) {
        results.push('');
        results.push('DIAGNOSIS: You do not have write permission.');
        results.push('SOLUTION: Ask the owner to grant you edit access.');
      } else if (errorMsg.includes('read-only')) {
        results.push('');
        results.push('DIAGNOSIS: The spreadsheet is in read-only mode.');
        results.push('SOLUTION: Check if file is shared as "view only".');
      }
    }

    // Show results
    Logger.log(results.join('\n'));

    ui.alert('Deep ROCC Diagnostic', results.join('\n'), ui.ButtonSet.OK);

  } catch (e) {
    Logger.log('Diagnostic error: ' + e.message);
    ui.alert('Diagnostic Error', 'Unexpected error: ' + e.message, ui.ButtonSet.OK);
  }
}

/**
 * Quick fix - just remove all protections without re-adding
 */
function removeROCCProtectionOnly() {
  const ui = SpreadsheetApp.getUi();
  const results = [];

  Logger.log('=== REMOVING ROCC PROTECTION (NO RE-ADD) ===');

  try {
    const roccSheetId = CONFIG.ROCC.SHEET_ID;
    const roccSheetName = CONFIG.ROCC.SHEET_NAME || 'ROCC_Master';

    const roccSpreadsheet = SpreadsheetApp.openById(roccSheetId);
    const roccSheet = roccSpreadsheet.getSheetByName(roccSheetName);

    if (!roccSheet) {
      ui.alert('Error', 'ROCC sheet not found.', ui.ButtonSet.OK);
      return;
    }

    results.push('Opening ROCC_Master sheet...');

    // Remove SHEET-level protections
    const sheetProtections = roccSheet.getProtections(SpreadsheetApp.ProtectionType.SHEET);
    let sheetRemoved = 0;
    sheetProtections.forEach(p => {
      try { p.remove(); sheetRemoved++; } catch (e) { }
    });
    results.push('✅ Removed ' + sheetRemoved + ' sheet protection(s)');

    // Remove RANGE-level protections
    const rangeProtections = roccSheet.getProtections(SpreadsheetApp.ProtectionType.RANGE);
    let rangeRemoved = 0;
    rangeProtections.forEach(p => {
      try { p.remove(); rangeRemoved++; } catch (e) { }
    });
    results.push('✅ Removed ' + rangeRemoved + ' range protection(s)');

    // Test write access
    try {
      const testCell = roccSheet.getRange('A1');
      const originalValue = testCell.getValue();
      testCell.setValue(originalValue); // Write same value back
      results.push('✅ Write access confirmed!');
    } catch (e) {
      results.push('⚠️ Write test failed: ' + e.message);
    }

    results.push('');
    results.push('Try pushing to ROCC now!');

    ui.alert('Protection Removed', results.join('\n'), ui.ButtonSet.OK);

  } catch (e) {
    Logger.log('❌ Error: ' + e.message);
    ui.alert('Error', 'Failed: ' + e.message, ui.ButtonSet.OK);
  }
}
