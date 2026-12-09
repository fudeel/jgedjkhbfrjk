// =====================================================================
// 06 · REQUEST SERVICES (use cases around a request's data)
// ---------------------------------------------------------------------
// Listing, drafting, importing, saving, ticketing, deleting and access
// logging. Each class handles one use case and gets its collaborators
// through the constructor (see 09_Container.gs).
// =====================================================================

/** Lists all requests with their vendor side, pending actions and re-evaluated stage. */
class RequestQueryService {
  constructor(environment, requests, masterData) {
    this.environment = environment;
    this.requests = requests;
    this.masterData = masterData;
  }

  list() {
    return this.read();
  }

  findPair(companyCode, id) {
    const matches = this.read({ companyCode, id });
    return matches.length === 1 && matches[0].vendorData.id ? matches[0] : null;
  }

  read(target) {
    var custTable = this.requests.customers();
    var vendTable = this.requests.vendors();
    if (!custTable.exists()) throw new Error('Tab "Requests_Customers" was not found in the ' + this.environment.label() + ' spreadsheet.');
    if (custTable.lastRow() <= 1) return [];

    var custData = custTable.values();
    custData.shift();
    if (target) custData = custData.filter(row => RequestTable.matches(row, target.companyCode, target.id));

    var vendData = [];
    if (vendTable.exists() && vendTable.lastRow() > 1) {
      vendData = vendTable.values();
      vendData.shift();
    }

    var activeCustomerKeys = new Set(this.masterData.activeKeys(APP_CONFIG.sheets.masterCustomers));
    var activeVendorKeys = new Set(this.masterData.activeKeys(APP_CONFIG.sheets.masterVendors));

    return custData.map(function(row, index) {
      var rec = RequestRecordMapper.toCustomerRecord(row);
      var vRow = vendData.find(v => RequestTable.matches(v, rec.vendorCompanyCode, rec.id));
      rec.vendorData = RequestRecordMapper.toVendorData(vRow);
      rec.pendingActions = PendingActionsCalculator.calculate(rec);

      var realStage = StageEvaluator.evaluate(rec, activeCustomerKeys, activeVendorKeys);
      if (rec.stage !== realStage) {
        rec.stage = realStage;
        if (!target) custTable.setCell(index + 1, COL.STAGE, realStage);
      }
      return rec;
    });
  }
}

/** "Create Draft": writes the customer + vendor rows of a new IC relationship. */
class DraftRequestService {
  constructor(environment, requests, duplicates, session, locks) {
    this.environment = environment;
    this.requests = requests;
    this.duplicates = duplicates;
    this.session = session;
    this.locks = locks;
  }

  create(formData) {
    var lock = this.locks.scriptLock();
    var env = this.environment.label();
    var step = "acquiring the draft lock";
    try {
      if (!lock.tryLock(APP_CONFIG.lockTimeoutMs)) {
        return { success: false, message: "Another draft operation is running. Please try again." };
      }
      var coCust = this.environment.normalizeCompanyCode(formData.companyCode);
      var coVend = this.environment.normalizeCompanyCode(formData.vendorCompanyCode);
      if (!coCust || !coVend || !formData.id || !String(formData.id).trim()) return { success: false, message: "IC Code, Shipping Company and Receiving Company are required." };

      step = "opening the request tabs";
      var custTable = this.requests.customers();
      var vendTable = this.requests.vendors();
      if (!custTable.exists() || !vendTable.exists()) {
        throw new Error("Missing tab: " + (!custTable.exists() ? APP_CONFIG.sheets.customers : APP_CONFIG.sheets.vendors));
      }

      step = "checking for an existing customer";
      var check = this.duplicates.check(coCust, formData.id);
      if (check.exists) return { success: false, message: `Combination [${formData.companyCode} + ${formData.id}] already exists.` };

      step = "reading the current user";
      var user = this.session.email();
      var newTime = new Date();
      var isChainOf4 = ChainRules.isChainOf4ByCodes(coCust, coVend);
      var custRow = DraftRowFactory.customerRow(formData, coCust, coVend, isChainOf4, user, newTime);
      var vendRow = DraftRowFactory.vendorRow(formData, coCust, coVend, isChainOf4, user, newTime);

      step = "reading the request tabs";
      var customerRow = custTable.lastRow() + 1;
      var vendorRowsBefore = vendTable.lastRow();

      step = "writing Requests_Customers";
      custTable.append(custRow);
      step = "writing Requests_Vendors";
      try {
        vendTable.append(vendRow);
        step = "committing the draft";
        this.requests.flush();
      } catch (writeError) {
        this.rollbackCustomerRow(custTable, vendTable, customerRow, vendorRowsBefore, custRow, user);
        throw writeError;
      }

      return { success: true };
    } catch (e) {
      var detail = String(e.message || e);
      console.error(JSON.stringify({ action: "createRequest", environment: env, icCode: formData.id, step: step, error: detail, stack: e.stack }));
      // The existing toast renders the message as HTML.
      return { success: false, message: env + " draft failed while " + step + ". " + Values.escapeHtml(detail) };
    } finally {
      if (lock.hasLock()) lock.releaseLock();
    }
  }

  /** Undo only this draft if the vendor append did not add a row. */
  rollbackCustomerRow(custTable, vendTable, customerRow, vendorRowsBefore, custRow, user) {
    try {
      if (vendTable.lastRow() === vendorRowsBefore && custTable.lastRow() === customerRow) {
        var added = custTable.rowRange(customerRow, custRow.length);
        var saved = added.getValues()[0];
        if (saved[COL.COMPANY] === custRow[COL.COMPANY] && saved[COL.IC_CODE] === custRow[COL.IC_CODE] &&
            saved[COL.COUNTERPART_COMPANY] === custRow[COL.COUNTERPART_COMPANY] && saved[COL.CREATED_BY] === user) {
          added.clearContent();
          this.requests.flush();
        }
      }
    } catch (cleanupError) {
      console.error("createRequest cleanup: " + cleanupError);
    }
  }
}

/** Resolves the legal entity of an IC-code segment through Ref_Sites_Warehouses (site, warehouse or store code). */
class SiteLegalEntityResolver {
  constructor(sitesWarehouses) {
    this.sites = sitesWarehouses || [];
  }

  resolve(siteCode) {
    if (!siteCode) return null;
    var upper = String(siteCode).trim().toUpperCase();
    if (Object.prototype.hasOwnProperty.call(SITE_ALIASES, upper)) upper = SITE_ALIASES[upper];
    var s = this.sites.find(function(x) {
      return (x.siteId && x.siteId.toUpperCase() === upper) ||
             (x.warehouseId && x.warehouseId.toUpperCase() === upper) ||
             (x.storeCode && x.storeCode.toUpperCase() === upper);
    });
    return s ? s.companyCode : null;
  }
}

/** Imports open requests: rich D365 DMF files (UI) and the plain batch format (no UI caller). */
class RequestImportService {
  constructor(environment, requests, duplicates, referenceData, session, locks) {
    this.environment = environment;
    this.requests = requests;
    this.duplicates = duplicates;
    this.referenceData = referenceData;
    this.session = session;
    this.locks = locks;
  }

  /** Records parsed in the browser from Customers V3 / Vendors V2 files. */
  importRichDmf(payloadArray) {
    var self = this;
    return this.locks.run(function() {
      var user = self.session.email();
      var custTable = self.requests.customers();
      var vendTable = self.requests.vendors();
      var newTime = new Date();
      var importedCount = 0;
      var resolver = new SiteLegalEntityResolver(self.referenceData.build().sitesWarehouses || []);
      var existing = self.duplicates.snapshot();

      for (var i = 0; i < payloadArray.length; i++) {
        var req = payloadArray[i];
        var id = req.id ? String(req.id).trim().toUpperCase() : "";
        if (!id) continue;

        var parts = id.split('_');
        if (parts.length < 3) continue;

        var midCode = parts[1];
        var sufCode = parts.slice(2).join('_');
        var companyCode = (midCode.toUpperCase() === IC_CODE_SEGMENTS.VENDOR_SENDER) ? LEGAL_ENTITIES.MIDDLEMAN : resolver.resolve(midCode);
        var vendorCompanyCode = (sufCode.toUpperCase() === IC_CODE_SEGMENTS.DISTRIBUTOR_RECEIVER) ? LEGAL_ENTITIES.MIDDLEMAN : resolver.resolve(sufCode);
        if (!companyCode || !vendorCompanyCode) continue;
        if (existing.has(companyCode, id)) continue;

        var isChainOf4 = ChainRules.isChainOf4ByCodes(companyCode, vendorCompanyCode);
        custTable.append(RichImportRowFactory.customerRow(req, id, companyCode, vendorCompanyCode, isChainOf4, user, newTime));
        existing.add(companyCode, id);
        vendTable.append(RichImportRowFactory.vendorRow(req, id, companyCode, vendorCompanyCode, isChainOf4, user, newTime));
        importedCount++;
      }
      return { success: true, count: importedCount };
    }, function(e) {
      return { success: false, message: "Error importing DMF batch: " + e.toString() };
    });
  }

  /** Plain records {companyCode, vendorCompanyCode, id, ...}. */
  importBatch(payloadArray) {
    var self = this;
    return this.locks.run(function() {
      var user = self.session.email();
      var custTable = self.requests.customers();
      var vendTable = self.requests.vendors();
      var newTime = new Date();
      var importedCount = 0;
      var skippedCount = 0;
      var existing = self.duplicates.snapshot();

      for (var i = 0; i < payloadArray.length; i++) {
        var req = payloadArray[i];
        var companyCode = req.companyCode ? self.environment.normalizeCompanyCode(req.companyCode.toString().trim()) : "";
        var vendorCompanyCode = req.vendorCompanyCode ? self.environment.normalizeCompanyCode(req.vendorCompanyCode.toString().trim()) : "";
        var id = req.id ? req.id.toString().trim() : "";

        if (!companyCode || !vendorCompanyCode || !id) {
          skippedCount++;
          continue;
        }
        if (existing.has(companyCode, id)) {
          skippedCount++;
          continue;
        }

        var isChainOf4 = ChainRules.isChainOf4ByCodes(companyCode, vendorCompanyCode);
        custTable.append(BatchImportRowFactory.customerRow(req, id, companyCode, vendorCompanyCode, isChainOf4, user, newTime));
        existing.add(companyCode, id);
        vendTable.append(BatchImportRowFactory.vendorRow(req, id, companyCode, vendorCompanyCode, isChainOf4, user, newTime));
        importedCount++;
      }
      return { success: true, count: importedCount, skipped: skippedCount };
    }, function(e) {
      return { success: false, message: "Error during batch import: " + e.toString() };
    });
  }
}

/**
 * Field writers for "save": which columns each role may update, and from which payload property.
 * Built on first use, so this file does not depend on the load order of the other files.
 */
class StageFieldSpec {
  static get customer() {
    return StageFieldSpec.definition().customer;
  }

  static get vendor() {
    return StageFieldSpec.definition().vendor;
  }

  static definition() {
    if (!StageFieldSpec.cached) StageFieldSpec.cached = buildStageFieldSpec_();
    return StageFieldSpec.cached;
  }
}

function buildStageFieldSpec_() {
  function text(col, prop, fallback) {
    var dflt = fallback === undefined ? "" : fallback;
    return { col: col, value: function(side) { return side[prop] || dflt; } };
  }
  function custom(col, valueFn) {
    return { col: col, value: valueFn };
  }
  function address() {
    return [
      text(COL.ADDR_NAME, 'addrName'), text(COL.ADDR_PURPOSE, 'addrPurpose', DEFAULTS.addressPurpose),
      text(COL.ADDR_COUNTRY, 'addrCountry'), text(COL.ADDR_ZIP, 'addrZip'), text(COL.ADDR_STREET, 'addrStreet'),
      text(COL.ADDR_CITY, 'addrCity'), text(COL.ADDR_STATE, 'addrState'), text(COL.ADDR_COUNTY, 'addrCounty'),
      text(COL.ADDR_DISTRICT, 'addrDistrict')
    ];
  }
  function requestorFields() {
    return [text(COL.NAME, 'name'), text(COL.NAME_ALIAS, 'nameAlias'), text(COL.LANGUAGE, 'languageId', DEFAULTS.languageId)].concat(address());
  }
  // Company codes: this side's own code in column A, the counterpart's in column AW.
  function companyCodes(ownSide, ownOriginal, otherSide, otherOriginal) {
    return [
      custom(COL.COMPANY, function(side, payload, row, env) { return env.normalizeCompanyCode(payload[ownSide].companyCode || payload[ownOriginal]); }),
      custom(COL.COUNTERPART_COMPANY, function(side, payload, row, env) { return env.normalizeCompanyCode(payload[otherSide].companyCode || payload[otherOriginal]); })
    ];
  }

  return Object.freeze({
    customer: [
      { roles: ROLE_PERMISSIONS.supplyChainFields, ownsCompanyCode: true, fields: companyCodes('cust', 'originalCompanyCode', 'vend', 'originalVendorCompanyCode').concat([
        text(COL.DELIVERY_MODE, 'deliveryMode'), text(COL.DELIVERY_TERMS, 'deliveryTerms'), text(COL.SITE, 'siteId'), text(COL.WAREHOUSE, 'warehouseId'),
        text(COL.FORECAST_CHANNEL, 'sunTAFForecastChannelId'), text(COL.RELEASE_THRESHOLD, 'sunTAFReleaseThreshold'), text(COL.THRESHOLD_METHOD, 'sunTAFReleaseThreshMethod')
      ]) },
      { roles: ROLE_PERMISSIONS.requestorFields, fields: requestorFields() },
      { roles: ROLE_PERMISSIONS.taxFields, fields: [
        text(COL.SALES_TAX_GROUP, 'salesTaxGroup'), text(COL.TAX_ID, 'taxId'), text(COL.TAX_EXEMPT, 'taxExempt', DEFAULTS.taxExempt)
      ] },
      { roles: ROLE_PERMISSIONS.financeFields, fields: [
        text(COL.PARTY_TYPE, 'partyType', DEFAULTS.partyType), text(COL.GROUP_ID, 'customerGroupId', DEFAULTS.customerGroup),
        text(COL.PRICE_GROUP, 'discountPriceGroupId'), text(COL.CURRENCY, 'currency'), text(COL.TERMS, 'terms', DEFAULTS.paymentTerms),
        text(COL.COST_CENTER, 'costCenter'), text(COL.MGMT_COUNTRY, 'mgmtCountry'), text(COL.SALES_CHANNEL, 'salesChannel'),
        custom(COL.ACCOUNT, function(side, payload, row) { return side.finAccount || row[COL.ACCOUNT]; }),
        text(COL.INVOICE_ACCOUNT, 'invoiceAccount'),
        custom(COL.EXCLUDE_CREDIT, function(side) { return side.excludeCredit; })
      ] }
    ],
    vendor: [
      { roles: ROLE_PERMISSIONS.supplyChainFields, ownsCompanyCode: true, fields: companyCodes('vend', 'originalVendorCompanyCode', 'cust', 'originalCompanyCode').concat([
        text(COL.DELIVERY_MODE, 'deliveryMode'), text(COL.DELIVERY_TERMS, 'deliveryTerms'), text(COL.SITE, 'siteId'), text(COL.WAREHOUSE, 'warehouseId')
      ]) },
      { roles: ROLE_PERMISSIONS.requestorFields, fields: requestorFields() },
      { roles: ROLE_PERMISSIONS.taxFields, fields: [text(COL.SALES_TAX_GROUP, 'salesTaxGroup'), text(COL.TAX_ID, 'taxId')] },
      { roles: ROLE_PERMISSIONS.financeFields, fields: [
        text(COL.PARTY_TYPE, 'partyType', DEFAULTS.partyType), text(COL.GROUP_ID, 'group', DEFAULTS.vendorGroup),
        text(COL.INTERNAL_GROUP, 'group', DEFAULTS.vendorGroup), text(COL.PRICE_GROUP, 'priceVendorGroupId'),
        text(COL.PO_POOL, 'purchaseOrderPoolId', DEFAULTS.purchaseOrderPool), text(COL.HSO_OSCA, 'hsoOscaEnabled', DEFAULTS.hsoOscaEnabled),
        text(COL.CURRENCY, 'currency'), text(COL.TERMS, 'terms', DEFAULTS.paymentTerms), text(COL.COST_CENTER, 'costCenter'),
        text(COL.MGMT_COUNTRY, 'mgmtCountry'), text(COL.SALES_CHANNEL, 'salesChannel'),
        text(COL.ACCOUNT, 'vendorAccount'), text(COL.INVOICE_ACCOUNT, 'invoiceAccount')
      ] }
    ]
  });
}

/** Applies a save payload to a row according to the role's permissions. */
class RoleFieldWriter {
  /**
   * @return {boolean} true when the role may change the company codes (column A was rewritten)
   */
  static apply(groups, role, row, side, payload, environment) {
    var companyChanged = false;
    groups.forEach(function(group) {
      if (group.roles.indexOf(role) === -1) return;
      group.fields.forEach(function(field) {
        row[field.col] = field.value(side, payload, row, environment);
      });
      if (group.ownsCompanyCode) companyChanged = true;
    });
    return companyChanged;
  }

  /** Audit columns written on every save. */
  static stamp(row, user, newTime) {
    row[COL.UPDATED_BY] = user;
    if (!row[COL.CREATED_BY]) row[COL.CREATED_BY] = row[COL.UPDATED_BY];
    if (!row[COL.CREATION_DATE]) row[COL.CREATION_DATE] = newTime;
    row[COL.LAST_UPDATE] = newTime;
    row[COL.APF_TICKET] = row[COL.APF_TICKET] || "";
    RequestTable.pad(row);
  }
}

/** Saves the edit modal (manual "Save & Close", background autosave, before validation). */
class StageDataService {
  constructor(environment, requests, session, locks) {
    this.environment = environment;
    this.requests = requests;
    this.session = session;
    this.locks = locks;
  }

  save(payload) {
    var self = this;
    return this.locks.run(function() {
      var user = self.session.email();
      var custTable = self.requests.customers();
      var vendTable = self.requests.vendors();
      var updatedCustCo = payload.originalCompanyCode;
      var updatedVendCo = payload.originalVendorCompanyCode;
      var success = false;
      var newTime = new Date();
      var newTs = newTime.getTime();

      var custData = custTable.values();
      var custRowIndex = RequestTable.findIndex(custData, row => RequestTable.matches(row, payload.originalCompanyCode, payload.originalId));
      if (custRowIndex !== -1 && OptimisticLock.isConflict(custData[custRowIndex][COL.LAST_UPDATE], payload.lastUpdateDate)) {
        return { success: false, message: "Another user has modified this record.", isConflict: true };
      }

      if (custRowIndex !== -1) {
        var row = custData[custRowIndex];
        if (RoleFieldWriter.apply(StageFieldSpec.customer, payload.role, row, payload.cust, payload, self.environment)) {
          updatedCustCo = row[COL.COMPANY];
        }
        RoleFieldWriter.stamp(row, user, newTime);
        custTable.writeRow(custRowIndex, row);
        success = true;
      }

      if (vendTable.hasRows()) {
        var vendData = vendTable.values();
        var vendRowIndex = RequestTable.findIndex(vendData, r => RequestTable.matches(r, payload.originalVendorCompanyCode, payload.originalId));
        if (vendRowIndex !== -1) {
          var vRow = vendData[vendRowIndex];
          if (RoleFieldWriter.apply(StageFieldSpec.vendor, payload.role, vRow, payload.vend, payload, self.environment)) {
            updatedVendCo = vRow[COL.COMPANY];
          }
          RoleFieldWriter.stamp(vRow, user, newTime);
          vendTable.writeRow(vendRowIndex, vRow);
          success = true;
        }
      }

      return {
        success: success,
        updatedCustCompanyCode: updatedCustCo,
        updatedVendCompanyCode: updatedVendCo,
        newLastUpdateDate: newTs
      };
    }, function() {
      return { success: false, message: "System busy." };
    });
  }
}

/** Stores the Finance Systems APF ticket (moves the request to "Pending Activation in D365"). */
class ApfTicketService {
  constructor(requests, locks) {
    this.requests = requests;
    this.locks = locks;
  }

  save(companyCode, id, apfTicket) {
    var rawApf = String(apfTicket || "").trim();
    var apfMatch = rawApf.match(APF_TICKET_PATTERN);
    if (!apfMatch) {
      return { success: false, message: "Invalid APF ticket format. Expected APF-XXXXX (e.g. APF-12345)." };
    }
    var cleanApf = apfMatch[1].toUpperCase();
    var self = this;
    return this.locks.run(function() {
      var custTable = self.requests.customers();
      var vendTable = self.requests.vendors();
      var newTime = new Date();
      var cData = custTable.values();
      for (var i = 1; i < cData.length; i++) {
        if (RequestTable.matches(cData[i], companyCode, id)) {
          custTable.setCell(i, COL.APF_TICKET, cleanApf);
          custTable.setCell(i, COL.LAST_UPDATE, newTime);
        }
      }
      if (vendTable.hasRows()) {
        var vData = vendTable.values();
        for (var j = 1; j < vData.length; j++) {
          if ((vData[j][COL.COUNTERPART_COMPANY] == companyCode || vData[j][COL.COMPANY] == companyCode) && vData[j][COL.IC_CODE] == id) {
            vendTable.setCell(j, COL.APF_TICKET, cleanApf);
            vendTable.setCell(j, COL.LAST_UPDATE, newTime);
          }
        }
      }
      return { success: true };
    }, function(e) {
      return { success: false, message: e.toString() };
    });
  }
}

/** Deletes a request pair (only while it is "In Progress" or "Open"). */
class RequestDeletionService {
  constructor(requests, locks) {
    this.requests = requests;
    this.locks = locks;
  }

  delete(payload) {
    var self = this;
    return this.locks.run(function() {
      var custTable = self.requests.customers();
      var vendTable = self.requests.vendors();
      var cData = custTable.values();
      var cRowIndex = -1;
      for (var i = 1; i < cData.length; i++) {
        if (RequestTable.matches(cData[i], payload.companyCode, payload.id)) {
          var stage = cData[i][COL.STAGE];
          if (stage !== STAGES.IN_PROGRESS && stage !== STAGES.OPEN) {
            return { success: false, message: "Only 'In Progress' requests can be deleted." };
          }
          cRowIndex = i + 1;
          break;
        }
      }
      if (cRowIndex === -1) return { success: false, message: "Record not found." };
      custTable.deleteSheetRow(cRowIndex);
      if (vendTable.hasRows()) {
        var vData = vendTable.values();
        for (var j = 1; j < vData.length; j++) {
          if (vData[j][COL.IC_CODE] == payload.id && vData[j][COL.COUNTERPART_COMPANY] == payload.companyCode) {
            vendTable.deleteSheetRow(j + 1);
            break;
          }
        }
      }
      return { success: true };
    }, function() {
      return { success: false, message: "System busy. Please try again." };
    });
  }
}

/** Writes "App Opened" / "Switched to ..." entries to the access log. Never throws. */
class AccessLogService {
  constructor(environment, accessLog, session) {
    this.environment = environment;
    this.accessLog = accessLog;
    this.session = session;
  }

  logAppOpened() {
    try {
      var user = this.session.email();
      this.accessLog.append(user, this.environment.isUat() ? "App Opened (UAT)" : "App Opened");
    } catch (e) {
      Logger.log("Failed to log access: " + e.toString());
    }
  }

  logEnvironmentSwitch(isUat) {
    try {
      var user = this.session.email();
      this.accessLog.append(user, isUat ? "Switched to UAT" : "Switched to PROD");
    } catch (e) {
      Logger.log("Failed to log env switch: " + e.toString());
    }
  }
}
