// =====================================================================
// 03 · REPOSITORIES (data access)
// ---------------------------------------------------------------------
// All reads and writes of the Google Sheet databases live here. The
// services above never touch SpreadsheetApp directly.
// =====================================================================

/** One request tab (Requests_Customers or Requests_Vendors). */
class RequestTable {
  /** @param {Sheet|null} sheet a missing tab throws on first use, as before */
  constructor(sheet) {
    this.sheet = sheet;
  }

  exists() {
    return !!this.sheet;
  }

  values() {
    return this.sheet.getDataRange().getValues();
  }

  /** True when there is at least one data row (throws when the tab is missing). */
  hasRows() {
    return this.sheet.getLastRow() > 1;
  }

  lastRow() {
    return this.sheet.getLastRow();
  }

  /** Writes one cell; rowIndex is the index in values() (header = 0). */
  setCell(rowIndex, col, value) {
    this.sheet.getRange(rowIndex + 1, SheetData.column(col)).setValue(value);
  }

  /** Writes a whole row; rowIndex is the index in values() (header = 0). */
  writeRow(rowIndex, row) {
    this.sheet.getRange(rowIndex + 1, 1, 1, row.length).setValues([row]);
  }

  uniqueRequestIndex(companyCode, id) {
    const matches = [];
    this.values().forEach((row, index) => {
      if (index > 0 && RequestTable.matches(row, companyCode, id)) matches.push(index);
    });
    if (matches.length !== 1) throw new Error("Could not identify a unique customer and vendor pair. Refresh and reopen the request.");
    return matches[0];
  }

  assignValidators(index, emails, time) {
    this.sheet.getRange(index + 1, COL.SC_ASSIGNEE + 1, 1, emails.length).setValues([emails]);
    this.setCell(index, COL.STAGE, STAGES.PENDING_VALIDATION);
    this.setCell(index, COL.LAST_UPDATE, time);
  }

  append(row) {
    this.sheet.appendRow(row);
  }

  /** Deletes a sheet row (1-based sheet row number). */
  deleteSheetRow(sheetRow) {
    this.sheet.deleteRow(sheetRow);
  }

  /** Range of one sheet row (1-based sheet row number). */
  rowRange(sheetRow, width) {
    return this.sheet.getRange(sheetRow, 1, 1, width);
  }

  /** Index of the first data row matching the predicate, or -1. */
  static findIndex(data, predicate) {
    for (var i = 1; i < data.length; i++) {
      if (predicate(data[i])) return i;
    }
    return -1;
  }

  /** Row identity check. Loose equality is intentional: sheet cells may hold numbers. */
  static matches(row, companyCode, id) {
    return row[COL.COMPANY] == companyCode && row[COL.IC_CODE] == id;
  }

  /** Pads a row read from the sheet to the full 53-column width. */
  static pad(row) {
    while (row.length < APP_CONFIG.requestRowWidth) row.push("");
    return row;
  }
}

/** Gives access to both request tabs of the active environment. */
class RequestRepository {
  constructor(gateway) {
    this.gateway = gateway;
  }

  customers() {
    return new RequestTable(this.gateway.sheet(APP_CONFIG.sheets.customers));
  }

  vendors() {
    return new RequestTable(this.gateway.sheet(APP_CONFIG.sheets.vendors));
  }

  flush() {
    SpreadsheetApp.flush();
  }
}

/** Active IC customers/vendors synced from D365 (Master_Customers / Master_Vendors). */
class MasterDataRepository {
  constructor(gateway) {
    this.gateway = gateway;
  }

  /** "COMPANY_CODE" keys of every row of a master tab (upper-cased, trimmed). */
  activeKeys(sheetName) {
    var sheet = this.gateway.sheet(sheetName);
    if (!sheet || sheet.getLastRow() <= 1) return [];
    return SheetData.body(sheet).map(function(row) {
      return MasterDataRepository.cell(row[0]).toUpperCase() + "_" + MasterDataRepository.cell(row[1]).toUpperCase();
    });
  }

  customers() {
    var sheet = this.gateway.sheet(APP_CONFIG.sheets.masterCustomers);
    if (!sheet || sheet.getLastRow() <= 1) return [];
    var cell = MasterDataRepository.cell;
    return SheetData.body(sheet).map(function(row) {
      return {
        companyCode: cell(row[0]), code: cell(row[1]),
        name: cell(row[2]), costCenter: cell(row[3]),
        salesChannel: cell(row[4]), mgmtCountry: cell(row[5]),
        accountCode: cell(row[6]), creditExcluded: cell(row[7]),
        taxGroup: cell(row[8]), vatCode: cell(row[9]),
        currency: cell(row[11]), siteCode: cell(row[12])
      };
    });
  }

  vendors() {
    var sheet = this.gateway.sheet(APP_CONFIG.sheets.masterVendors);
    if (!sheet || sheet.getLastRow() <= 1) return [];
    var cell = MasterDataRepository.cell;
    return SheetData.body(sheet).map(function(row) {
      return {
        companyCode: cell(row[0]), code: cell(row[1]),
        name: cell(row[2]), currency: cell(row[9]),
        invoiceAccount: cell(row[10]), siteCode: cell(row[13]),
        terms: cell(row[16]), costCenter: cell(row[17])
      };
    });
  }

  /** Raw values of Master_Customers (null when the tab is missing or empty). */
  customerValues() {
    var sheet = this.gateway.sheet(APP_CONFIG.sheets.masterCustomers);
    return SheetData.hasRows(sheet) ? SheetData.values(sheet) : null;
  }

  /** Trimmed text of a cell, "" when the cell is falsy. */
  static cell(value) {
    return value ? value.toString().trim() : "";
  }
}

/** Builds the picklists ("reference data") the client needs. */
class ReferenceDataRepository {
  constructor(gateway, environment) {
    this.gateway = gateway;
    this.environment = environment;
  }

  build() {
    return this.environment.isUat() ? this.buildUat() : this.buildProd();
  }

  buildProd() {
    var ss = this.gateway.active();
    var sheets = APP_CONFIG.sheets;
    var refData = ReferenceDataRepository.prodDefaults();
    var self = this;

    var currList = self.readList(ss, sheets.currencies, function(r) { return r[0] ? String(r[0]).trim().toUpperCase() : null; });
    if (currList && currList.length > 0) refData.currencies = currList.sort();

    var costCenters = self.readList(ss, sheets.costCenters, function(row) {
      return row[0] ? { code: String(row[0]).trim(), mgmtCountry: String(row[1] || 'GL').trim(), salesChannel: String(row[2] || 'HQTR').trim() } : null;
    });
    if (costCenters && costCenters.length > 0) {
      costCenters.sort(function(a, b) { return a.code.localeCompare(b.code); });
      refData.costCenters = costCenters;
    }

    refData.companyNames = self.readCompanyNames(ss);
    refData.finAccounts = ReferenceDataRepository.finAccountsFrom(refData.companyNames);

    var terms = self.readList(ss, sheets.paymentTerms, function(r) {
      return (r[0] !== null && r[0] !== undefined && String(r[0]).trim() !== "") ? String(r[0]).trim() : null;
    });
    if (terms && terms.length > 0) refData.terms = terms.sort(function(a, b) { return a.localeCompare(b, undefined, {numeric: true}); });

    refData.sitesWarehouses = self.readSitesWarehouses(ss);

    var rels = self.readList(ss, sheets.icRelationships, function(r) {
      return (r[0] && r[1]) ? { custCompany: String(r[0]).trim().toUpperCase(), vendCompany: String(r[1]).trim().toUpperCase() } : null;
    });
    if (rels) refData.icRelationships = rels;

    var delModes = self.readList(ss, sheets.deliveryModes, function(r) { return r[0] ? String(r[0]).trim() : null; });
    if (delModes && delModes.length > 0) refData.deliveryModes = delModes.sort();

    var taxList = self.readList(ss, sheets.salesTaxGroups, function(r) {
      return (r[0] && r[1]) ? { companyCode: String(r[0]).trim().toUpperCase(), taxGroup: String(r[1]).trim(), description: String(r[2] || '').trim() } : null;
    });
    if (taxList) refData.salesTaxGroups = taxList;

    var fcList = self.readList(ss, sheets.forecastChannels, function(r) { return r[0] ? String(r[0]).trim() : null; });
    if (fcList && fcList.length > 0) refData.forecastChannels = fcList.sort();

    var pgList = self.readList(ss, sheets.priceGroups, function(r) {
      return (r[0] && r[1]) ? { companyCode: String(r[0]).trim().toUpperCase(), priceGroup: String(r[1]).trim(), type: String(r[2] || 'Customer').trim() } : null;
    });
    if (pgList) refData.priceGroups = pgList;

    return refData;
  }

  /** UAT has no master-data validation: only LE names and sites (UAT tabs first, PROD as fallback). */
  buildUat() {
    var names = [];
    var sites = [];
    try { names = this.readCompanyNames(this.gateway.active()); } catch (e) { }
    try { sites = this.readSitesWarehouses(this.gateway.active()); } catch (e) { }
    if (names.length === 0 || sites.length === 0) {
      try {
        var prodSs = this.gateway.prod();
        if (names.length === 0) names = this.readCompanyNames(prodSs);
        if (sites.length === 0) sites = this.readSitesWarehouses(prodSs);
      } catch (e) { }
    }
    return {
      costCenters: [], currencies: [], terms: [], deliveryModes: [], deliveryTerms: [],
      sitesWarehouses: sites, icRelationships: [], salesTaxGroups: [], forecastChannels: [],
      priceGroups: [], sites: [], finAccounts: [], companyNames: names
    };
  }

  readCompanyNames(ss) {
    return this.readList(ss, APP_CONFIG.sheets.companyCodes, function(r) {
      return r[0] ? { code: String(r[0]).trim().toUpperCase(), name: String(r[1] || '').trim() } : null;
    }) || [];
  }

  readSitesWarehouses(ss) {
    return this.readList(ss, APP_CONFIG.sheets.sitesWarehouses, function(r) {
      if (!r[0]) return null;
      return {
        companyCode: String(r[0]).trim().toUpperCase(),
        siteId: String(r[1] || '').trim().toUpperCase(),
        siteName: String(r[2] || '').trim(),
        warehouseId: String(r[3] || '').trim().toUpperCase(),
        warehouseName: String(r[2] || '').trim(),
        storeCode: String(r[4] || '').trim().toUpperCase()
      };
    }) || [];
  }

  /**
   * Maps every data row of a tab and drops nulls.
   * Returns null when the tab is missing or has no data rows.
   */
  readList(ss, sheetName, mapRow) {
    var sheet = ss.getSheetByName(sheetName);
    if (!SheetData.hasRows(sheet)) return null;
    var out = [];
    SheetData.body(sheet).forEach(function(r) {
      var item = mapRow(r);
      if (item !== null) out.push(item);
    });
    return out;
  }

  /** Account / invoice account picklist: every LE code plus ONAG and ONMX. */
  static finAccountsFrom(companyNames) {
    var allCompanyCodes = companyNames.map(function(c) { return String(c.code).trim().toUpperCase(); });
    if (!allCompanyCodes.includes("ONAG")) allCompanyCodes.push("ONAG");
    if (!allCompanyCodes.includes("ONMX")) allCompanyCodes.push("ONMX");
    return [...new Set(allCompanyCodes)].filter(Boolean).sort();
  }

  /** Hard-coded fallbacks used when a reference tab is empty. */
  static prodDefaults() {
    return {
      costCenters: [],
      currencies: ["EUR", "USD", "GBP", "CHF", "HKD", "AUD", "CAD", "JPY", "CNY", "BRL"].sort(),
      terms: ["30", "60", "90", "DUE_IMMED"].sort(),
      deliveryModes: ["3PL-ROUT", "ROAD", "SEA", "AIR", "RAIL", "EXW"].sort(),
      deliveryTerms: ["DAP", "DDP", "FCA", "FOB", "CIP"].sort(),
      sitesWarehouses: [],
      icRelationships: [],
      salesTaxGroups: [],
      forecastChannels: ["Athlete", "B2B", "D2CE", "D2CM", "D2CR", "DIST", "Markt-EMEA", "N/A"].sort(),
      priceGroups: [],
      sites: ["PAR", "ATL", "LUX", "DUS", "MEL", "NYC", "HKG", "LAX"].sort(),
      finAccounts: [],
      companyNames: []
    };
  }
}

/** Duplicate detection for "[company + IC code]" combinations. */
class DuplicateChecker {
  constructor(gateway, environment, masterData) {
    this.gateway = gateway;
    this.environment = environment;
    this.masterData = masterData;
  }

  /** Looks in Master_Customers (PROD only) and then in Requests_Customers. */
  check(companyCode, customerCode) {
    if (!companyCode || !customerCode) return { exists: false };
    var searchCo = companyCode.toString().trim().toUpperCase();
    var searchCode = customerCode.toString().trim().toUpperCase();
    var isMatch = function(row) {
      return row[0] && row[1] && row[0].toString().trim().toUpperCase() === searchCo && row[1].toString().trim().toUpperCase() === searchCode;
    };

    var masterSheet = this.gateway.sheet(APP_CONFIG.sheets.masterCustomers);
    if (!this.environment.isUat() && masterSheet && masterSheet.getLastRow() > 1) {
      var masterData = masterSheet.getDataRange().getValues();
      var m = RequestTable.findIndex(masterData, isMatch);
      if (m !== -1) return { exists: true, source: "Active Master Data (PROD)", name: masterData[m][2] };
    }

    var reqSheet = this.gateway.sheet(APP_CONFIG.sheets.customers);
    if (reqSheet && reqSheet.getLastRow() > 1) {
      var reqData = reqSheet.getDataRange().getValues();
      var r = RequestTable.findIndex(reqData, isMatch);
      if (r !== -1) return { exists: true, source: "Requests Workflow", name: reqData[r][2] };
    }

    return { exists: false };
  }

  /**
   * Snapshot of every existing combination, for bulk imports. Equivalent to calling
   * check() before each insert as long as add() is called for every inserted row.
   */
  snapshot() {
    var keys = new Set();
    var collect = function(data) {
      if (!data) return;
      for (var i = 1; i < data.length; i++) {
        if (data[i][0] && data[i][1]) keys.add(DuplicateChecker.key(data[i][0], data[i][1]));
      }
    };
    if (!this.environment.isUat()) collect(this.masterData.customerValues());
    var reqSheet = this.gateway.sheet(APP_CONFIG.sheets.customers);
    if (reqSheet && reqSheet.getLastRow() > 1) collect(reqSheet.getDataRange().getValues());
    return {
      has: function(companyCode, customerCode) {
        if (!companyCode || !customerCode) return false;
        return keys.has(DuplicateChecker.key(companyCode, customerCode));
      },
      add: function(companyCode, customerCode) {
        keys.add(DuplicateChecker.key(companyCode, customerCode));
      }
    };
  }

  static key(companyCode, customerCode) {
    return companyCode.toString().trim().toUpperCase() + '\u0000' + customerCode.toString().trim().toUpperCase();
  }
}

/** Access_Logs tab of the separate log spreadsheet. */
class AccessLogRepository {
  constructor(gateway) {
    this.gateway = gateway;
  }

  append(user, action) {
    var logSheet = this.gateway.accessLog().getSheetByName(APP_CONFIG.sheets.accessLogs);
    if (logSheet) logSheet.appendRow([new Date(), user, action]);
  }
}
