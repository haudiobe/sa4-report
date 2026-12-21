/**
 * Shared VM-sandbox loader for testing pure/near-pure functions in Code.js
 * outside Apps Script.
 *
 * Code.js targets Google Apps Script, so it is loaded into a VM sandbox with
 * minimal stubs for the Apps Script globals (same approach as
 * tests/revision-order.test.js). The functions under test are pure or
 * near-pure JavaScript, so they run unchanged.
 *
 * This module only loads Code.js; it does not modify or wrap any of its
 * functions. Each call returns a fresh sandbox, so tests cannot leak state
 * (e.g. Document/Script Properties) into one another.
 *
 * NOTE: this intentionally does NOT provide a working DocumentApp. Any
 * function that calls DocumentApp.getActiveDocument() (or otherwise touches
 * a real document body) will throw when invoked through this loader. That is
 * by design for this baseline: see tests/README.md for what is and is not
 * covered.
 */

const fs = require('fs');
const path = require('path');
const vm = require('vm');

const CODE_JS_PATH = path.join(__dirname, '..', '..', 'Code.js');

/**
 * In-memory stand-in for PropertiesService.getDocumentProperties() /
 * getScriptProperties(). Starts empty (every getProperty() returns null),
 * matching a freshly-created Doc with no configuration saved yet -- this is
 * what exercises the DEFAULT values baked into Code.js.
 */
function makePropertyStore(initial) {
  const store = Object.assign({}, initial || {});
  return {
    getProperty: (key) => (Object.prototype.hasOwnProperty.call(store, key) ? store[key] : null),
    setProperty: (key, value) => { store[key] = value; },
    deleteProperty: (key) => { delete store[key]; },
    getKeys: () => Object.keys(store),
    // After T-2026.10.29 (additions only): all properties in one read, and several written at once, as Apps Script has them.
    getProperties: () => Object.assign({}, store),
    setProperties: (values, deleteAllOthers) => {
      if (deleteAllOthers) Object.keys(store).forEach((key) => { delete store[key]; });
      Object.keys(values || {}).forEach((key) => { store[key] = String(values[key]); });
    },
    _store: store
  };
}

function loadCode(options) {
  const opts = options || {};
  const docProps = makePropertyStore(opts.documentProperties);
  const scriptProps = makePropertyStore(opts.scriptProperties);

  const sandbox = {
    Logger: { log: () => {} },
    PropertiesService: {
      getDocumentProperties: () => docProps,
      getScriptProperties: () => scriptProps
    },
    DocumentApp: {
      getActiveDocument: () => { throw new Error('DocumentApp.getActiveDocument() is not available in the pure-logic test sandbox'); },
      getUi: () => { throw new Error('DocumentApp.getUi() is not available in the pure-logic test sandbox'); },
      openById: () => { throw new Error('DocumentApp.openById() is not available in the pure-logic test sandbox'); },
      ParagraphHeading: { NORMAL: 'NORMAL', TITLE: 'TITLE', HEADING1: 'H1', HEADING2: 'H2', HEADING3: 'H3' },
      ElementType: { PARAGRAPH: 'PARAGRAPH', TABLE: 'TABLE', LIST_ITEM: 'LIST_ITEM', INLINE_IMAGE: 'IMG' }
    },
    Session: { getScriptTimeZone: () => 'Europe/Berlin' },
    Utilities: {
      formatDate: (date, tz, fmt) => date.toISOString(),
      unzip: () => { throw new Error('Utilities.unzip() is not available in the pure-logic test sandbox'); }
    },
    UrlFetchApp: { fetch: () => { throw new Error('UrlFetchApp.fetch() is not available in the pure-logic test sandbox'); } },
    DriveApp: {},
    SpreadsheetApp: {},
    HtmlService: {},
    ScriptApp: {},
    MimeType: {},
    XmlService: {},
    // PERF-003B / ADDON-004: default fake locks always succeed and no-op
    // release, so any code path that happens to call LockService in a test
    // that isn't specifically exercising lock behavior doesn't crash.
    // Tests that DO exercise lock behavior (tryLock failure, release-on-
    // error, contention, etc.) override sandbox.LockService with their own
    // controllable fake. getScriptLock() (ADDON-004's central scheduler)
    // follows the exact same default-success pattern as getDocumentLock()
    // (PERF-003B's interactive/bound path).
    LockService: {
      getDocumentLock: () => ({ tryLock: () => true, releaseLock: () => {} }),
      getScriptLock: () => ({ tryLock: () => true, releaseLock: () => {} })
    },
    console
  };

  vm.createContext(sandbox);
  // opts.code: another Code.js (e.g. a released one, from git) to run the same tests against.
  vm.runInContext(opts.code || fs.readFileSync(CODE_JS_PATH, 'utf8'), sandbox, { filename: 'Code.js' });

  // Owner decision 2026-12-21: a build of an ad-hoc report needs the meeting's Portal TDoc list page. The fake Portals of
  // the suites about other features serve no such page: for them the build takes the Excel export as before that rule.
  // `requirePortalPage: true` leaves the rule as it is in Code.js; tests/resilient-tdoc-list.test.js sets it and tests the rule.
  if (opts.requirePortalPage !== true && typeof sandbox.tdocListReadEstablishes_ === 'function') sandbox.tdocListReadEstablishes_ = () => false;

  return { sandbox, docProps, scriptProps };
}

module.exports = { loadCode, CODE_JS_PATH };
