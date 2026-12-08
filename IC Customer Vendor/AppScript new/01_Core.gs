// =====================================================================
// 01 · CORE BUILDING BLOCKS
// ---------------------------------------------------------------------
// Small, reusable classes with one job each: value helpers, the active
// environment (PROD/UAT), spreadsheet access, locking, the current user,
// the web-app URL and the IC business rules shared by several services.
// =====================================================================

/** Value helpers shared by the workflow rules and the DMF builders. */
class Values {
  /** True when a cell holds a real value (not empty and not a "-- placeholder --"). */
  static isVal(val) {
    if (val === null || val === undefined) return false;
    var s = String(val).trim();
    if (s === "") return false;
    if (s.indexOf("--") === 0 && s.substring(s.length - 2) === "--") return false;
    return true;
  }

  /** Trimmed string, or "" for null/undefined. */
  static getVal(val) {
    if (val === null || val === undefined) return "";
    return String(val).trim();
  }

  /** True when a "validated by" style cell holds a non-blank value. */
  static isFilled(val) {
    return !!val && String(val).trim() !== "";
  }

  /** Date cell → epoch millis, or "" when the cell is empty. */
  static toEpoch(val) {
    return val ? new Date(val).getTime() : "";
  }

  /** HTML-escapes &, < and > (the toast renders server messages as HTML). */
  static escapeHtml(text) {
    return String(text).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
  }
}

/**
 * The environment of the current execution. Apps Script starts every server call
 * in a fresh runtime, so this state only lives for one request (PROD by default).
 */
class Environment {
  constructor() {
    this.uat = false;
  }

  /** Switches environment; null/undefined keep the current one (same rule as the original setEnvironment_). */
  apply(isUat) {
    if (isUat === undefined || isUat === null) return;
    this.uat = (isUat === true || isUat === 'true' || isUat === 'UAT');
  }

  isUat() {
    return this.uat;
  }

  label() {
    return this.uat ? 'UAT' : 'PROD';
  }

  /** In UAT, free-text company codes are trimmed and upper-cased; PROD values come from picklists and stay as sent. */
  normalizeCompanyCode(code) {
    if (!this.uat) return code;
    return String(code === null || code === undefined ? "" : code).trim().toUpperCase();
  }
}

/** Opens the PROD / UAT / access-log spreadsheets once per execution. */
class SpreadsheetGateway {
  constructor(environment) {
    this.environment = environment;
    this.opened = {};
  }

  open(id) {
    if (!this.opened[id]) this.opened[id] = SpreadsheetApp.openById(id);
    return this.opened[id];
  }

  /** The database of the active environment. */
  active() {
    return this.open(this.environment.isUat() ? APP_CONFIG.spreadsheets.uat : APP_CONFIG.spreadsheets.prod);
  }

  prod() {
    return this.open(APP_CONFIG.spreadsheets.prod);
  }

  accessLog() {
    return this.open(APP_CONFIG.spreadsheets.accessLog);
  }

  /** A tab of the active database (null when it does not exist). */
  sheet(name) {
    return this.active().getSheetByName(name);
  }
}

/** Reads tab contents. */
class SheetData {
  /** True when the tab exists and has at least one row below the header. */
  static hasRows(sheet) {
    return !!sheet && sheet.getLastRow() > 1;
  }

  /** All values including the header row. */
  static values(sheet) {
    return sheet.getDataRange().getValues();
  }

  /** All values without the header row. */
  static body(sheet) {
    var data = sheet.getDataRange().getValues();
    data.shift();
    return data;
  }

  /** One-based sheet column for a zero-based array index. */
  static column(index) {
    return index + 1;
  }
}

/** Serialises writes with the script lock. */
class LockRunner {
  constructor(timeoutMs) {
    this.timeoutMs = timeoutMs;
  }

  /**
   * Waits for the lock, runs the work and always releases the lock.
   * Any error (including a lock timeout) is turned into a result by onError.
   */
  run(work, onError) {
    var lock = LockService.getScriptLock();
    try {
      lock.waitLock(this.timeoutMs);
      return work();
    } catch (e) {
      return onError(e);
    } finally {
      lock.releaseLock();
    }
  }

  /** Raw script lock, for flows that need tryLock/hasLock themselves. */
  scriptLock() {
    return LockService.getScriptLock();
  }
}

/** The signed-in user. */
class SessionUser {
  email() {
    return Session.getActiveUser().getEmail() || APP_CONFIG.fallbackUserEmail;
  }
}

/** Builds the link to the web app used in e-mails (adds env=uat in UAT). */
class AppUrlProvider {
  constructor(environment) {
    this.environment = environment;
  }

  url() {
    var url = ScriptApp.getService().getUrl();
    return this.environment.isUat() ? url + (url.indexOf('?') === -1 ? '?' : '&') + 'env=uat' : url;
  }
}

/** Optimistic concurrency: the client sends the Last Update Date it loaded. */
class OptimisticLock {
  /** True when the stored timestamp no longer matches the client's token. */
  static isConflict(storedValue, clientToken) {
    var currentTs = Values.toEpoch(storedValue);
    return !!(clientToken && currentTs && String(currentTs) !== String(clientToken));
  }
}

/** Department → column lookups (unknown names return null). */
class DepartmentRegistry {
  static get(department) {
    return Object.prototype.hasOwnProperty.call(DEPARTMENTS, department) ? DEPARTMENTS[department] : null;
  }

  static validatedByColumn(department) {
    var dept = DepartmentRegistry.get(department);
    return dept ? dept.validatedByCol : null;
  }

  static assigneeColumn(department) {
    var dept = DepartmentRegistry.get(department);
    return dept && dept.assigneeCol !== null ? dept.assigneeCol : null;
  }
}

/**
 * Chain-of-2 vs Chain-of-4 detection. A relation is Chain of 4 when ONCH is on
 * neither side. Each variant keeps the exact comparison its caller always used.
 */
class ChainRules {
  /** Draft creation and imports: codes are trimmed and upper-cased before comparing. */
  static isChainOf4ByCodes(customerCompany, vendorCompany) {
    return String(customerCompany).trim().toUpperCase() !== LEGAL_ENTITIES.MIDDLEMAN &&
           String(vendorCompany).trim().toUpperCase() !== LEGAL_ENTITIES.MIDDLEMAN;
  }

  /** Stage evaluation: the vendor side must also be known. */
  static isChainOf4ForStage(rec) {
    var vend = rec.vendorData || {};
    var vendorCompany = vend.companyCode || rec.finAccount;
    return (String(rec.companyCode).toUpperCase() !== LEGAL_ENTITIES.MIDDLEMAN &&
            String(vendorCompany).toUpperCase() !== LEGAL_ENTITIES.MIDDLEMAN &&
            String(vendorCompany).trim() !== '');
  }

  /** DMF export. */
  static isChainOf4ForExport(r, v) {
    return (r.companyCode.toUpperCase() !== LEGAL_ENTITIES.MIDDLEMAN &&
            (v.companyCode || r.finAccount || '').toUpperCase() !== LEGAL_ENTITIES.MIDDLEMAN);
  }
}

/** Default Account Code / Invoice Account for a new customer or vendor row. */
class OffsetAccountPolicy {
  /**
   * ONAG whenever ONCH is involved (Chain of 4, or ONCH is the counterpart);
   * otherwise the counterpart legal entity.
   */
  static resolve(isChainOf4, counterpartIsMiddleman, counterpartCode) {
    if (isChainOf4) return LEGAL_ENTITIES.OFFSET_ACCOUNT;
    return counterpartIsMiddleman ? LEGAL_ENTITIES.OFFSET_ACCOUNT : counterpartCode;
  }
}
