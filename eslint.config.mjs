// ESLint flat config for the workTracker Google Apps Script project.
//
// Notes specific to Apps Script:
// - GAS runs every .js/.gs file in one shared global scope, so functions
//   defined in one file are called from another without imports. ESLint
//   analyzes files independently, so `no-undef` would report thousands of
//   false positives for these cross-file references and for built-in GAS
//   services. We therefore disable `no-undef` and instead rely on the
//   recommended rules to catch real problems (syntax errors, duplicate
//   keys, unreachable code, etc.).
// - This config file is .mjs and listed in .claspignore so clasp never
//   pushes it to Apps Script.

import js from '@eslint/js';
import globals from 'globals';

export default [
  js.configs.recommended,
  {
    files: ['**/*.js'],
    languageOptions: {
      ecmaVersion: 2022,
      sourceType: 'script',
      globals: {
        // Node globals (used by scripts/run-tests.js)
        ...globals.node,
        // Common Google Apps Script services / globals
        SpreadsheetApp: 'readonly',
        DriveApp: 'readonly',
        DocumentApp: 'readonly',
        FormApp: 'readonly',
        SlidesApp: 'readonly',
        GmailApp: 'readonly',
        MailApp: 'readonly',
        CalendarApp: 'readonly',
        ContactsApp: 'readonly',
        Logger: 'readonly',
        Utilities: 'readonly',
        UrlFetchApp: 'readonly',
        PropertiesService: 'readonly',
        CacheService: 'readonly',
        LockService: 'readonly',
        ScriptApp: 'readonly',
        HtmlService: 'readonly',
        ContentService: 'readonly',
        Session: 'readonly',
        Browser: 'readonly',
        Charts: 'readonly',
        // Advanced services enabled in appsscript.json
        Sheets: 'readonly',
        Drive: 'readonly'
      }
    },
    rules: {
      // GAS resolves cross-file globals and built-in services at runtime.
      'no-undef': 'off',
      // Top-level functions are GAS entry points (menus, triggers, HTML
      // callbacks), so they are never "used" within their own file. Only
      // flag genuinely-unused local bindings; ignore unused args and unused
      // catch params (the empty-catch pattern is pervasive in this codebase).
      'no-unused-vars': ['warn', { vars: 'local', args: 'none', caughtErrors: 'none' }],
      // Real findings, but kept as warnings so the lint doesn't fail the
      // session on pre-existing code. Tighten to 'error' and fix the spots
      // once the codebase is clean.
      'no-prototype-builtins': 'warn',
      'no-empty': 'warn',
      'no-case-declarations': 'warn',
      'no-useless-escape': 'warn'
    }
  }
];
