// ==========================================
// 1. CONFIGURATION & CONSTANTS
// ==========================================
const SPREADSHEET_ID = "1eazNAwkvC9gCcu-rlVAepQyQUyFbH_qIkt1zB3nA0wE";
const LOG_SPREADSHEET_ID = "1tcEpKL23SJvc9642LtcThpO8fWRtN7lylubK74_C50o";
// UAT - Vendor & Customer Onboarding DB
const UAT_SPREADSHEET_ID = "15P84QIu1GYCCxpWuG5HGBvEPHK5Ze2ZaD61ZcL5JQJk";

var UAT_MODE = false;
const COL_1 = 1; 

// ==========================================
// 2. HELPER & SHEET GETTERS
// ==========================================
function getSpreadsheet() {
  return SpreadsheetApp.openById(UAT_MODE ? UAT_SPREADSHEET_ID : SPREADSHEET_ID);
}

function getRequestsSheet() {
  return getSpreadsheet().getSheetByName("Requests_Customers");
}

function getRequestsVendorsSheet() {
  return getSpreadsheet().getSheetByName("Requests_Vendors");
}

function setEnvironment_(isUat) {
  if (isUat === undefined || isUat === null) return;
  UAT_MODE = (isUat === true || isUat === 'true' || isUat === 'UAT');
}

function normCo_(code) {
  if (!UAT_MODE) return code;
  return String(code === null || code === undefined ? "" : code).trim().toUpperCase();
}

function getAppUrl_() {
  var url = ScriptApp.getService().getUrl();
  return UAT_MODE ? url + (url.indexOf('?') === -1 ? '?' : '&') + 'env=uat' : url;
}

function doGet(e) {
  var startInUat = !!(e && e.parameter && String(e.parameter.env).toLowerCase() === 'uat');
  setEnvironment_(startInUat);
  logUserAccessToExternalSheet();
  var template = HtmlService.createTemplateFromFile('Index');
  template.initialEnv = startInUat ? 'UAT' : 'PROD';
  return template.evaluate()
    .setTitle('Intercompany Onboarding Portal')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getCurrentUser() {
  return Session.getActiveUser().getEmail() || "system.user@company.com";
}

function logUserAccessToExternalSheet() {
  try {
    var user = getCurrentUser();
    var logSpreadsheet = SpreadsheetApp.openById(LOG_SPREADSHEET_ID);
    var logSheet = logSpreadsheet.getSheetByName("Access_Logs");
    if (logSheet) {
      logSheet.appendRow([new Date(), user, UAT_MODE ? "App Opened (UAT)" : "App Opened"]);
    }
  } catch (e) {
    Logger.log("Failed to log access: " + e.toString());
  }
}

function logEnvironmentSwitch(isUat) {
  try {
    var user = getCurrentUser();
    var logSpreadsheet = SpreadsheetApp.openById(LOG_SPREADSHEET_ID);
    var logSheet = logSpreadsheet.getSheetByName("Access_Logs");
    if (logSheet) {
      var action = isUat ? "Switched to UAT" : "Switched to PROD";
      logSheet.appendRow([new Date(), user, action]);
    }
  } catch (e) {
    Logger.log("Failed to log env switch: " + e.toString());
  }
}

// ==========================================
// 3. EMAIL NOTIFICATION ENGINE
// ==========================================
function sendEmailNotification(to, subject, bodyContent, details) {
  details = details || {};
  const recipients = String(to || '').split(',').map(s => s.trim());
  const log = {
    id: Utilities.getUuid(),
    environment: UAT_MODE ? 'UAT' : 'PROD',
    action: details.action || 'notification',
    icCode: details.icCode || '',
    to: recipients.join(', ')
  };

  const corporateEmail = /^[^\s@,;<>]+@(?:on\.com|on-running\.com)$/i;
  if (!recipients.every(address => corporateEmail.test(address))) {
    console.warn(JSON.stringify({ ...log, status: 'invalid_recipient' }));
    return 'Check the recipient address. Email was not sent. Log ID ' + log.id;
  }

  var envTag = UAT_MODE ? ' (UAT)' : '';
  var headerColor = UAT_MODE ? '#fd7e14' : '#0d6efd';
  if (UAT_MODE) subject = '[UAT] ' + subject;

  var htmlTemplate = `
    <div style="font-family: Arial, sans-serif; max-width: 600px; margin: 0 auto; border: 1px solid #e0e0e0; border-radius: 8px; overflow: hidden;">
      <div style="background-color: ${headerColor}; color: #ffffff; padding: 16px 20px;">
        <h2 style="margin: 0; font-size: 18px;">Intercompany Onboarding Portal${envTag}</h2>
      </div>
      <div style="padding: 20px; color: #333333; line-height: 1.5;">
        ${bodyContent}
      </div>
    </div>`;
  const plain = [subject, details.icCode, details.appUrl].filter(Boolean).join('\n\n');

  console.info(JSON.stringify({ ...log, status: 'attempt' }));
  try {
    MailApp.sendEmail({ to: recipients.join(','), subject: subject, body: plain, htmlBody: htmlTemplate });
  } catch (error) {
    console.error(JSON.stringify({ ...log, status: 'send_error', error: String(error) }));
    return 'Apps Script could not confirm the email send. Log ID ' + log.id;
  }
  console.info(JSON.stringify({ ...log, status: 'accepted' }));
  return '';
}

function triggerValidatorEmails(payload) {
  setEnvironment_(payload.isUat);
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    var custSheet = getRequestsSheet();
    var vendSheet = getRequestsVendorsSheet();
    var newTime = new Date();

    var cData = custSheet.getDataRange().getValues();
    for (var i = 1; i < cData.length; i++) {
      if (cData[i][0] == payload.companyCode && cData[i][COL_1] == payload.id) {
        custSheet.getRange(i + 1, 6).setValue("Pending Validation");
        custSheet.getRange(i + 1, 40).setValue(payload.scAssignee || "");
        custSheet.getRange(i + 1, 41).setValue(payload.taxAssignee || "");
        custSheet.getRange(i + 1, 42).setValue(payload.finAssignee || "");
        custSheet.getRange(i + 1, 52).setValue(newTime);
        break;
      }
    }

    if (vendSheet.getLastRow() > 1) {
      var vData = vendSheet.getDataRange().getValues();
      for (var j = 1; j < vData.length; j++) {
        if (vData[j][0] == payload.vendorCompanyCode && vData[j][COL_1] == payload.id) {
          vendSheet.getRange(j + 1, 6).setValue("Pending Validation");
          vendSheet.getRange(j + 1, 40).setValue(payload.scAssignee || "");
          vendSheet.getRange(j + 1, 41).setValue(payload.taxAssignee || "");
          vendSheet.getRange(j + 1, 42).setValue(payload.finAssignee || "");
          vendSheet.getRange(j + 1, 52).setValue(newTime);
          break;
        }
      }
    }

    var appUrl = getAppUrl_();
    var assignments = [
      { dept: "Supply Chain", email: payload.scAssignee },
      { dept: "Tax", email: payload.taxAssignee },
      { dept: "Finance", email: payload.finAssignee }
    ];

    const warnings = [];
    assignments.forEach(function(item) {
      var subject = `[IC Portal] Action Required: Validate ${item.dept} Setup for ${payload.id}`;
      var body = `
        <p>Hello,</p>
        <p>A new intercompany relationship setup (<strong>[${payload.companyCode}] &lt;-&gt; [${payload.vendorCompanyCode}] - ${payload.id}</strong>) is ready for <strong>${item.dept}</strong> validation.</p>
        <p>Please review and validate both the Customer and Vendor sections in the portal.</p>
        <br>
        <a href="${appUrl}" style="display: inline-block; padding: 10px 20px; background-color: #0d6efd; color: #ffffff; text-decoration: none; border-radius: 5px; font-weight: bold; font-family: sans-serif;">Open IC Portal</a>`;
      const warning = sendEmailNotification(item.email, subject, body, {
        action: 'submit ' + item.dept, icCode: payload.id, appUrl: appUrl
      });
      if (warning) warnings.push(item.dept + ' — ' + warning);
    });
    return { success: true, mailWarning: warnings.join(' ') };
  } catch (e) {
    return { success: false, message: e.toString() };
  } finally {
    lock.releaseLock();
  }
}

// ==========================================
// 4. WORKFLOW EVALUATION LOGIC
// ==========================================
function isVal(val) {
  if (val === null || val === undefined) return false;
  var s = String(val).trim();
  if (s === "") return false;
  if (s.indexOf("--") === 0 && s.substring(s.length - 2) === "--") return false;
  return true;
}

function getVal(val) {
  if (val === null || val === undefined) return "";
  return String(val).trim();
}

function evaluateStage(rec, activeCustomerKeys, activeVendorKeys) {
  var vend = rec.vendorData || {};
  var customerKey = `${String(rec.companyCode).toUpperCase()}_${String(rec.id).toUpperCase()}`;
  var vendorKey = `${String(vend.companyCode || rec.finAccount).toUpperCase()}_${String(rec.id).toUpperCase()}`;
  var onchCustKey = `ONCH_${String(rec.id).toUpperCase()}`;
  var onchVendKey = `ONCH_${String(rec.id).toUpperCase()}`;

  var isChainOf4 = (String(rec.companyCode).toUpperCase() !== 'ONCH' &&
                    String(vend.companyCode || rec.finAccount).toUpperCase() !== 'ONCH' &&
                    String(vend.companyCode || rec.finAccount).trim() !== '');

  var isActivated = false;
  if (activeCustomerKeys && activeVendorKeys) {
    if (isChainOf4) {
      isActivated = activeCustomerKeys.includes(customerKey) &&
                    activeCustomerKeys.includes(onchCustKey) &&
                    activeVendorKeys.includes(vendorKey) &&
                    activeVendorKeys.includes(onchVendKey);
    } else {
      isActivated = activeCustomerKeys.includes(customerKey) && activeVendorKeys.includes(vendorKey);
    }
  }

  if (isActivated) {
    return "Activated in D365";
  }

  var scCustVal = rec.sc_validated_by && String(rec.sc_validated_by).trim() !== "";
  var taxCustVal = rec.tax_validated_by && String(rec.tax_validated_by).trim() !== "";
  var finCustVal = rec.fin_validated_by && String(rec.fin_validated_by).trim() !== "";
  var reqCustVal = rec.req_validated_by && String(rec.req_validated_by).trim() !== "";

  var scVendVal = vend.sc_validated_by && String(vend.sc_validated_by).trim() !== "";
  var taxVendVal = vend.tax_validated_by && String(vend.tax_validated_by).trim() !== "";
  var finVendVal = vend.fin_validated_by && String(vend.fin_validated_by).trim() !== "";
  var reqVendVal = vend.req_validated_by && String(vend.req_validated_by).trim() !== "";

  var scCustComplete = scCustVal || !!(isVal(rec.companyCode) && isVal(rec.name) && isVal(rec.deliveryMode) && isVal(rec.deliveryTerms) && isVal(rec.siteId) && isVal(rec.warehouseId) && isVal(rec.discountPriceGroupId) && isVal(rec.languageId) && isVal(rec.partyType) && isVal(rec.sunTAFReleaseThreshold) && isVal(rec.sunTAFReleaseThreshMethod));
  var taxCustComplete = taxCustVal || !!isVal(rec.salesTaxGroup);
  var finCustComplete = finCustVal || !!(isVal(rec.finAccount) && isVal(rec.terms) && isVal(rec.invoiceAccount) && isVal(rec.currency) && isVal(rec.costCenter));
  var reqCustComplete = reqCustVal || !!(isVal(rec.addrCountry) && isVal(rec.addrStreet) && isVal(rec.addrCity));

  var scVendComplete = scVendVal || !!(isVal(vend.companyCode) && isVal(vend.name) && isVal(vend.siteId) && isVal(vend.warehouseId) && isVal(vend.deliveryMode) && isVal(vend.deliveryTerms) && isVal(vend.languageId) && isVal(vend.partyType) && isVal(vend.purchaseOrderPoolId));
  var taxVendComplete = taxVendVal || true;
  var finVendComplete = finVendVal || !!(isVal(vend.invoiceAccount) && isVal(vend.costCenter) && isVal(vend.currency) && isVal(vend.terms) && isVal(vend.vendorAccount));
  var reqVendComplete = reqVendVal || !!(isVal(vend.addrCountry) && isVal(vend.addrStreet) && isVal(vend.addrCity));

  var completedCount = 0;
  if (reqCustComplete) completedCount++;
  if (scCustComplete) completedCount++;
  if (taxCustComplete) completedCount++;
  if (finCustComplete) completedCount++;
  if (reqVendComplete) completedCount++;
  if (scVendComplete) completedCount++;
  if (taxVendComplete) completedCount++;
  if (finVendComplete) completedCount++;
  rec.completionPct = Math.round((completedCount / 8) * 100);

  if (scCustVal && taxCustVal && finCustVal && scVendVal && taxVendVal && finVendVal && reqCustVal && reqVendVal) {
    if (rec.apfTicket && String(rec.apfTicket).trim() !== "") return "Pending Activation in D365";
    return "Fully Validated";
  }

  // Auto-promote to Pending Validation as soon as it hits 100% completion (8 out of 8)
  if (completedCount === 8) {
    return "Pending Validation";
  }

  if (rec.stage === "Fully Validated") return rec.stage;

  // A submitted pair stays with the validators even if some fields still need work.
  if (reqCustVal && reqVendVal && ["sc_assignee", "tax_assignee", "fin_assignee"].every(function(key) {
    return getVal(rec[key]) || getVal(vend[key]);
  })) return "Pending Validation";
  
  // Fallback if not 100% complete
  return "In Progress";
}

function getActiveEntityKeys(sheetName) {
  var sheet = getSpreadsheet().getSheetByName(sheetName);
  if (!sheet || sheet.getLastRow() <= 1) return [];
  var data = sheet.getDataRange().getValues();
  data.shift();
  return data.map(function(row) {
    return (row[0] ? row[0].toString().trim().toUpperCase() : "") + "_" + (row[COL_1] ? row[COL_1].toString().trim().toUpperCase() : "");
  });
}

// ==========================================
// 5. MASTER DATA & REFERENCE PICKLISTS ENGINE
// ==========================================
function getReferenceData(isUat) {
  setEnvironment_(isUat);
  return buildReferenceData_();
}

function buildReferenceData_() {
  if (UAT_MODE) return buildUatReferenceData_();
  var ss = getSpreadsheet();
  var refData = {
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

  var currSheet = ss.getSheetByName("Ref_Currencies");
  if (currSheet && currSheet.getLastRow() > 1) {
    var currData = currSheet.getDataRange().getValues();
    currData.shift();
    var currList = [];
    currData.forEach(function(r) { if (r[0]) currList.push(String(r[0]).trim().toUpperCase()); });
    if (currList.length > 0) refData.currencies = currList.sort();
  }

  var refSheet = ss.getSheetByName("Ref_Dropdowns");
  if (refSheet && refSheet.getLastRow() > 1) {
    var data = refSheet.getDataRange().getValues();
    data.shift();
    var dynamicCC = [];
    data.forEach(function(row) {
      if (row[0]) dynamicCC.push({ code: String(row[0]).trim(), mgmtCountry: String(row[COL_1] || 'GL').trim(), salesChannel: String(row[2] || 'HQTR').trim() });
    });
    if (dynamicCC.length > 0) {
      dynamicCC.sort(function(a, b) { return a.code.localeCompare(b.code); });
      refData.costCenters = dynamicCC;
    }
  }

  refData.companyNames = readCompanyNames_(ss);

  var allCompanyCodes = refData.companyNames.map(function(c) { return String(c.code).trim().toUpperCase(); });
  if (!allCompanyCodes.includes("ONAG")) allCompanyCodes.push("ONAG");
  if (!allCompanyCodes.includes("ONMX")) allCompanyCodes.push("ONMX");
  refData.finAccounts = [...new Set(allCompanyCodes)].filter(Boolean).sort();

  var ptSheet = ss.getSheetByName("Ref_Payment_Terms");
  if (ptSheet && ptSheet.getLastRow() > 1) {
    var ptData = ptSheet.getDataRange().getValues();
    ptData.shift();
    var ptList = [];
    ptData.forEach(function(r) { if (r[0] !== null && r[0] !== undefined && String(r[0]).trim() !== "") ptList.push(String(r[0]).trim()); });
    if (ptList.length > 0) refData.terms = ptList.sort(function(a, b) { return a.localeCompare(b, undefined, {numeric: true}); });
  }

  refData.sitesWarehouses = readSitesWarehouses_(ss);

  var relSheet = ss.getSheetByName("Ref_IC_Relationships");
  if (relSheet && relSheet.getLastRow() > 1) {
    var relData = relSheet.getDataRange().getValues();
    relData.shift();
    var rels = [];
    relData.forEach(function(r) {
      if (r[0] && r[COL_1]) rels.push({ custCompany: String(r[0]).trim().toUpperCase(), vendCompany: String(r[COL_1]).trim().toUpperCase() });
    });
    refData.icRelationships = rels;
  }

  var delSheet = ss.getSheetByName("Ref_Delivery_Modes");
  if (delSheet && delSheet.getLastRow() > 1) {
    var delData = delSheet.getDataRange().getValues();
    delData.shift();
    var delModes = [];
    delData.forEach(function(r) { if (r[0]) delModes.push(String(r[0]).trim()); });
    if (delModes.length > 0) refData.deliveryModes = delModes.sort();
  }

  var taxSheet = ss.getSheetByName("Ref_Sales_Tax_Groups");
  if (taxSheet && taxSheet.getLastRow() > 1) {
    var taxData = taxSheet.getDataRange().getValues();
    taxData.shift();
    var taxList = [];
    taxData.forEach(function(r) {
      if (r[0] && r[COL_1]) taxList.push({ companyCode: String(r[0]).trim().toUpperCase(), taxGroup: String(r[COL_1]).trim(), description: String(r[2] || '').trim() });
    });
    refData.salesTaxGroups = taxList;
  }

  var fcSheet = ss.getSheetByName("Ref_Forecast_Channels");
  if (fcSheet && fcSheet.getLastRow() > 1) {
    var fcData = fcSheet.getDataRange().getValues();
    fcData.shift();
    var fcList = [];
    fcData.forEach(function(r) { if (r[0]) fcList.push(String(r[0]).trim()); });
    if (fcList.length > 0) refData.forecastChannels = fcList.sort();
  }

  var pgSheet = ss.getSheetByName("Ref_Price_Groups");
  if (pgSheet && pgSheet.getLastRow() > 1) {
    var pgData = pgSheet.getDataRange().getValues();
    pgData.shift();
    var pgList = [];
    pgData.forEach(function(r) {
      if (r[0] && r[COL_1]) pgList.push({ companyCode: String(r[0]).trim().toUpperCase(), priceGroup: String(r[COL_1]).trim(), type: String(r[2] || 'Customer').trim() });
    });
    refData.priceGroups = pgList;
  }

  return refData;
}

function readCompanyNames_(ss) {
  var out = [];
  var coSheet = ss.getSheetByName("Ref_CompanyCodeMapping");
  if (coSheet && coSheet.getLastRow() > 1) {
    var coData = coSheet.getDataRange().getValues();
    coData.shift();
    coData.forEach(function(r) { if (r[0]) out.push({ code: String(r[0]).trim().toUpperCase(), name: String(r[COL_1] || '').trim() }); });
  }
  return out;
}

function readSitesWarehouses_(ss) {
  var out = [];
  var siteSheet = ss.getSheetByName("Ref_Sites_Warehouses");
  if (siteSheet && siteSheet.getLastRow() > 1) {
    var siteData = siteSheet.getDataRange().getValues();
    siteData.shift();
    siteData.forEach(function(r) {
      if (r[0]) {
        out.push({
          companyCode: String(r[0]).trim().toUpperCase(),
          siteId: String(r[COL_1] || '').trim().toUpperCase(),
          siteName: String(r[2] || '').trim(),
          warehouseId: String(r[3] || '').trim().toUpperCase(),
          warehouseName: String(r[2] || '').trim(),
          storeCode: String(r[4] || '').trim().toUpperCase()
        });
      }
    });
  }
  return out;
}

function buildUatReferenceData_() {
  var names = [];
  var sites = [];
  try { names = readCompanyNames_(getSpreadsheet()); } catch (e) { }
  try { sites = readSitesWarehouses_(getSpreadsheet()); } catch (e) { }
  if (names.length === 0 || sites.length === 0) {
    try {
      var prodSs = SpreadsheetApp.openById(SPREADSHEET_ID);
      if (names.length === 0) names = readCompanyNames_(prodSs);
      if (sites.length === 0) sites = readSitesWarehouses_(prodSs);
    } catch (e) { }
  }
  return {
    costCenters: [], currencies: [], terms: [], deliveryModes: [], deliveryTerms: [],
    sitesWarehouses: sites, icRelationships: [], salesTaxGroups: [], forecastChannels: [],
    priceGroups: [], sites: [], finAccounts: [], companyNames: names
  };
}

function getActiveMasterCustomers() {
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName("Master_Customers");
  if (!sheet || sheet.getLastRow() <= 1) return [];
  var data = sheet.getDataRange().getValues();
  data.shift();
  return data.map(function(row) {
    return {
      companyCode: row[0] ? row[0].toString().trim() : "", code: row[COL_1] ? row[COL_1].toString().trim() : "",
      name: row[2] ? row[2].toString().trim() : "", costCenter: row[3] ? row[3].toString().trim() : "",
      salesChannel: row[4] ? row[4].toString().trim() : "", mgmtCountry: row[5] ? row[5].toString().trim() : "",
      accountCode: row[6] ? row[6].toString().trim() : "", creditExcluded: row[7] ? row[7].toString().trim() : "",
      taxGroup: row[8] ? row[8].toString().trim() : "", vatCode: row[9] ? row[9].toString().trim() : "",
      currency: row[11] ? row[11].toString().trim() : "", siteCode: row[12] ? row[12].toString().trim() : ""
    };
  });
}

function getActiveMasterVendors() {
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName("Master_Vendors");
  if (!sheet || sheet.getLastRow() <= 1) return [];
  var data = sheet.getDataRange().getValues();
  data.shift();
  return data.map(function(row) {
    return {
      companyCode: row[0] ? row[0].toString().trim() : "", code: row[COL_1] ? row[COL_1].toString().trim() : "",
      name: row[2] ? row[2].toString().trim() : "", currency: row[9] ? row[9].toString().trim() : "",
      invoiceAccount: row[10] ? row[10].toString().trim() : "", siteCode: row[13] ? row[13].toString().trim() : "",
      terms: row[16] ? row[16].toString().trim() : "", costCenter: row[17] ? row[17].toString().trim() : ""
    };
  });
}

function checkCustomerExists(companyCode, customerCode, isUat) {
  setEnvironment_(isUat);
  if (!companyCode || !customerCode) return { exists: false };
  var searchCo = companyCode.toString().trim().toUpperCase();
  var searchCode = customerCode.toString().trim().toUpperCase();
  var ss = getSpreadsheet();
  var masterSheet = ss.getSheetByName("Master_Customers");

  if (!UAT_MODE && masterSheet && masterSheet.getLastRow() > 1) {
    var masterData = masterSheet.getDataRange().getValues();
    for (var i = 1; i < masterData.length; i++) {
      if (masterData[i][0] && masterData[i][COL_1] && masterData[i][0].toString().trim().toUpperCase() === searchCo && masterData[i][COL_1].toString().trim().toUpperCase() === searchCode) {
        return { exists: true, source: "Active Master Data (PROD)", name: masterData[i][2] };
      }
    }
  }

  var reqSheet = getRequestsSheet();
  if (reqSheet && reqSheet.getLastRow() > 1) {
    var reqData = reqSheet.getDataRange().getValues();
    for (var j = 1; j < reqData.length; j++) {
      if (reqData[j][0] && reqData[j][COL_1] && reqData[j][0].toString().trim().toUpperCase() === searchCo && reqData[j][COL_1].toString().trim().toUpperCase() === searchCode) {
        return { exists: true, source: "Requests Workflow", name: reqData[j][2] };
      }
    }
  }

  return { exists: false };
}

function getRequests(isUat) {
  return readRequests_(isUat);
}

// A reminder reads only its selected pair and does not write dashboard stage updates.
function readRequests_(isUat, target) {
  setEnvironment_(isUat);
  var custSheet = getRequestsSheet();
  var vendSheet = getRequestsVendorsSheet();
  if (!custSheet) throw new Error('Tab "Requests_Customers" was not found in the ' + (UAT_MODE ? 'UAT' : 'PROD') + ' spreadsheet.');

  var lastRow = custSheet.getLastRow();
  if (lastRow <= 1) return [];

  var custData = custSheet.getDataRange().getValues();
  custData.shift();
  if (target) custData = custData.filter(row => row[0] == target.companyCode && row[COL_1] == target.id);

  var vendData = [];
  if (vendSheet && vendSheet.getLastRow() > 1) {
    vendData = vendSheet.getDataRange().getValues();
    vendData.shift();
  }

  var activeCustomerKeys = getActiveEntityKeys("Master_Customers");
  var activeVendorKeys = getActiveEntityKeys("Master_Vendors");

  return custData.map(function(row, index) {
    var rec = {
      companyCode: row[0] || "", id: row[COL_1] || "", name: row[2] || "", nameAlias: row[3] || "",
      type: row[4] || "Customer", stage: row[5] || "Open", updatedBy: row[6] || "", addrName: row[7] || "",
      addrPurpose: row[8] || "Business;Delivery;Invoice", addrCountry: row[9] || "", addrZip: row[10] || "",
      addrStreet: row[11] || "", addrCity: row[12] || "", addrState: row[13] || "", addrCounty: row[14] || "",
      addrDistrict: row[15] || "", deliveryMode: row[16] || "", deliveryTerms: row[17] || "", siteId: row[18] || "",
      warehouseId: row[19] || "", languageId: row[20] || "en-us", partyType: row[21] || "Organization",
      customerGroupId: row[22] || "InterCo", discountPriceGroupId: row[23] || "", partyNumber: row[24] || "",
      sunTAFForecastChannelId: row[25] || "", sunTAFReleaseThreshold: row[26] || "", sunTAFReleaseThreshMethod: row[27] || "",
      salesTaxGroup: row[28] || "", taxId: row[29] || "", taxExempt: row[30] || "No", currency: row[31] || "",
      terms: row[32] || "90", costCenter: row[33] || "HQTR_GL_SAL", mgmtCountry: row[34] || "GL",
      salesChannel: row[35] || "HQTR", finAccount: row[36] || "", invoiceAccount: row[37] || "",
      excludeCredit: row[38] === true || row[38] === "TRUE", sc_assignee: row[39] || "", tax_assignee: row[40] || "",
      fin_assignee: row[41] || "", req_validated_by: row[42] || "", sc_validated_by: row[43] || "",
      tax_validated_by: row[44] || "", fin_validated_by: row[45] || "", dmfUrl: row[46] || "", group: row[47] || "InterCo",
      vendorCompanyCode: row[48] || row[36] || "", createdBy: row[49] || row[6] || "",
      creationDate: row[50] ? new Date(row[50]).getTime() : "", lastUpdateDate: row[51] ? new Date(row[51]).getTime() : "",
      apfTicket: row[52] || ""
    };

    var vRow = vendData.find(v => v[0] == rec.vendorCompanyCode && v[COL_1] == rec.id);
    rec.vendorData = vRow ? {
      companyCode: vRow[0] || "", id: vRow[COL_1] || "", name: vRow[2] || "", nameAlias: vRow[3] || "",
      type: vRow[4] || "Vendor", stage: vRow[5] || "Open", updatedBy: vRow[6] || "", addrName: vRow[7] || "",
      addrPurpose: vRow[8] || "Business;Delivery;Invoice", addrCountry: vRow[9] || "", addrZip: vRow[10] || "",
      addrStreet: vRow[11] || "", addrCity: vRow[12] || "", addrState: vRow[13] || "", addrCounty: vRow[14] || "",
      addrDistrict: vRow[15] || "", deliveryMode: vRow[16] || "", deliveryTerms: vRow[17] || "", siteId: vRow[18] || "",
      warehouseId: vRow[19] || "", languageId: vRow[20] || "en-us", partyType: vRow[21] || "Organization",
      group: vRow[22] || vRow[47] || "Interco", discountPriceGroupId: vRow[23] || "", partyNumber: vRow[24] || "",
      purchaseOrderPoolId: vRow[25] || "Bulk", hsoOscaEnabled: vRow[26] || "No", salesTaxGroup: vRow[28] || "",
      taxId: vRow[29] || "", currency: vRow[31] || "", terms: vRow[32] || "90", costCenter: vRow[33] || "HQTR_GL_FIN",
      mgmtCountry: vRow[34] || "GL", salesChannel: vRow[35] || "HQTR", vendorAccount: vRow[36] || "",
      invoiceAccount: vRow[37] || "", sc_assignee: vRow[39] || "", tax_assignee: vRow[40] || "", fin_assignee: vRow[41] || "",
      req_validated_by: vRow[42] || "", sc_validated_by: vRow[43] || "", tax_validated_by: vRow[44] || "",
      fin_validated_by: vRow[45] || "", dmfUrl: vRow[46] || "", vendorCompanyCode: vRow[48] || vRow[36] || "",
      createdBy: vRow[49] || vRow[6] || "", creationDate: vRow[50] ? new Date(vRow[50]).getTime() : "",
      lastUpdateDate: vRow[51] ? new Date(vRow[51]).getTime() : "", apfTicket: vRow[52] || ""
    } : {};

    var pending = [];
    if (String(rec.req_validated_by).trim() === "") pending.push("Cust-Req");
    if (String(rec.sc_validated_by).trim() === "") pending.push("Cust-SC");
    if (String(rec.tax_validated_by).trim() === "") pending.push("Cust-Tax");
    if (String(rec.fin_validated_by).trim() === "") pending.push("Cust-Fin");
    if (String(rec.vendorData.req_validated_by || "").trim() === "") pending.push("Vend-Req");
    if (String(rec.vendorData.sc_validated_by || "").trim() === "") pending.push("Vend-SC");
    if (String(rec.vendorData.tax_validated_by || "").trim() === "") pending.push("Vend-Tax");
    if (String(rec.vendorData.fin_validated_by || "").trim() === "") pending.push("Vend-Fin");
    rec.pendingActions = pending;

    var realStage = evaluateStage(rec, activeCustomerKeys, activeVendorKeys);
    if (rec.stage !== realStage) {
      rec.stage = realStage;
      if (!target) custSheet.getRange(index + 2, 6).setValue(realStage);
    }
    return rec;
  });
}

function remindPendingValidators(payload) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    var matches = readRequests_(payload.isUat, { companyCode: payload.companyCode, id: payload.id });
    if (matches.length !== 1 || !matches[0].vendorData.id) {
      return { success: false, message: "Could not identify the saved customer and vendor pair. Refresh and check the request." };
    }
    var rec = matches[0];
    if (rec.stage !== "In Progress" && rec.stage !== "Pending Validation") {
      return { success: false, message: "This request is closed for validation." };
    }
    var accepted = [], warnings = [];
    var url = getAppUrl_();
    [["SC", "Supply Chain"], ["Tax", "Tax"], ["Fin", "Finance"]].forEach(function(dept) {
      var label = dept[0], name = dept[1], key = label.toLowerCase() + "_assignee";
      var email = getVal(rec[key]) || getVal(rec.vendorData[key]);
      var sides = [];
      if (rec.pendingActions.includes("Cust-" + label)) sides.push("Customer");
      if (rec.pendingActions.includes("Vend-" + label)) sides.push("Vendor");
      if (!email || !sides.length) return;
      var subject = "[IC Portal] Reminder: " + name + " setup for " + rec.companyCode + " / " + rec.id;
      var body = "<p>Select <strong>" + name + "</strong> in the portal and open the request named in the subject under <strong>" + rec.stage +
        "</strong>. Your outstanding sections are <strong>" + sides.join(" and ") + "</strong>.</p><p><a href=\"" + url + "\">Open IC Portal</a></p>";
      var warning = sendEmailNotification(email, subject, body, { action: "remind " + name, icCode: rec.id, appUrl: url });
      if (warning) warnings.push(name + " — " + warning);
      else accepted.push(name);
    });
    var message = accepted.length ? "Email accepted for " + accepted.join(", ") + "." : "";
    return { success: accepted.length > 0 && !warnings.length, message: [message, ...warnings].filter(Boolean).join(" ") || "No assigned department has outstanding work." };
  } catch (e) {
    return { success: false, message: e.toString() };
  } finally {
    lock.releaseLock();
  }
}

function createRequest(formData) {
  setEnvironment_(formData.isUat);
  var lock = LockService.getScriptLock();
  var env = UAT_MODE ? "UAT" : "PROD";
  var step = "acquiring the draft lock";
  try {
    if (!lock.tryLock(15000)) {
      return { success: false, message: "Another draft operation is running. Please try again." };
    }
    var coCust = normCo_(formData.companyCode);
    var coVend = normCo_(formData.vendorCompanyCode);
    if (!coCust || !coVend || !formData.id || !String(formData.id).trim()) return { success: false, message: "IC Code, Shipping Company and Receiving Company are required." };
    step = "opening the request tabs";
    var ss = getSpreadsheet();
    var custSheet = ss.getSheetByName("Requests_Customers");
    var vendSheet = ss.getSheetByName("Requests_Vendors");
    if (!custSheet || !vendSheet) {
      throw new Error("Missing tab: " + (!custSheet ? "Requests_Customers" : "Requests_Vendors"));
    }
    step = "checking for an existing customer";
    var check = checkCustomerExists(coCust, formData.id);
    if (check.exists) return { success: false, message: `Combination [${formData.companyCode} + ${formData.id}] already exists.` };

    step = "reading the current user";
    var user = getCurrentUser();
    var newTime = new Date();
    let isChainOf4 = (String(coCust).trim().toUpperCase() !== 'ONCH' && String(coVend).trim().toUpperCase() !== 'ONCH');

    let custRow = Array(53).fill("");
    custRow[0] = String(coCust).trim();
    custRow[COL_1] = formData.id.trim();
    custRow[2] = String(formData.custName || '').trim();
    custRow[3] = String(formData.custName || '').trim();
    custRow[4] = "Customer";
    custRow[5] = "In Progress";
    custRow[6] = user;
    custRow[7] = "";
    custRow[8] = "Business;Delivery;Invoice";
    custRow[20] = "en-us";
    custRow[21] = "Organization";
    custRow[22] = "InterCo";
    custRow[27] = "Quantity"; // Default to Quantity for IC customers
    custRow[30] = "No";
    let custOffset = isChainOf4 ? 'ONAG' : ((String(coVend).trim().toUpperCase() === 'ONCH') ? 'ONAG' : String(coVend).trim().toUpperCase());
    custRow[32] = "90";
    custRow[33] = "HQTR_GL_SAL";
    custRow[34] = "GL";
    custRow[35] = "HQTR";
    custRow[36] = custOffset;
    custRow[37] = custOffset;
    custRow[38] = true;
    custRow[47] = "InterCo";
    custRow[48] = String(coVend).trim();
    custRow[49] = user;
    custRow[50] = newTime;
    custRow[51] = newTime;
    custRow[52] = "";

    let vendRow = Array(53).fill("");
    vendRow[0] = String(coVend).trim();
    vendRow[COL_1] = formData.id.trim();
    vendRow[2] = String(formData.vendName || '').trim();
    vendRow[3] = String(formData.vendName || '').trim();
    vendRow[4] = "Vendor";
    vendRow[5] = "In Progress";
    vendRow[6] = user;
    vendRow[7] = "";
    vendRow[8] = "Business;Delivery;Invoice";
    vendRow[20] = "en-us";
    vendRow[21] = "Organization";
    vendRow[22] = "Interco";
    vendRow[25] = "Bulk";
    vendRow[26] = "No";
    let vendOffset = isChainOf4 ? 'ONAG' : ((String(coCust).trim().toUpperCase() === 'ONCH') ? 'ONAG' : String(coCust).trim().toUpperCase());
    vendRow[32] = "90";
    vendRow[33] = "HQTR_GL_FIN";
    vendRow[34] = "GL";
    vendRow[35] = "HQTR";
    vendRow[36] = vendOffset;
    vendRow[37] = vendOffset;
    vendRow[47] = "Interco";
    vendRow[48] = String(coCust).trim();
    vendRow[49] = user;
    vendRow[50] = newTime;
    vendRow[51] = newTime;
    vendRow[52] = "";
    step = "reading the request tabs";
    var customerRow = custSheet.getLastRow() + 1;
    var vendorRowsBefore = vendSheet.getLastRow();
    step = "writing Requests_Customers";
    custSheet.appendRow(custRow);
    step = "writing Requests_Vendors";
    try {
      vendSheet.appendRow(vendRow);
      step = "committing the draft";
      SpreadsheetApp.flush();
    } catch (writeError) {
      // Undo only this draft if the vendor append did not add a row.
      try {
        if (vendSheet.getLastRow() === vendorRowsBefore && custSheet.getLastRow() === customerRow) {
          var added = custSheet.getRange(customerRow, 1, 1, custRow.length);
          var saved = added.getValues()[0];
          if (saved[0] === custRow[0] && saved[COL_1] === custRow[COL_1] && saved[48] === custRow[48] && saved[49] === user) {
            added.clearContent();
            SpreadsheetApp.flush();
          }
        }
      } catch (cleanupError) {
        console.error("createRequest cleanup: " + cleanupError);
      }
      throw writeError;
    }

    return { success: true };
  } catch (e) {
    var detail = String(e.message || e);
    console.error(JSON.stringify({ action: "createRequest", environment: env, icCode: formData.id, step: step, error: detail, stack: e.stack }));
    // The existing toast renders the message as HTML.
    var text = detail.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
    return { success: false, message: env + " draft failed while " + step + ". " + text };
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

// ------------------------------------------------------------------
// IMPORT RICH DMF (2-FILE) REQUESTS
// ------------------------------------------------------------------
function importRichDmfRequests(payloadArray, isUat) {
  setEnvironment_(isUat);
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    var user = getCurrentUser();
    var custSheet = getRequestsSheet();
    var vendSheet = getRequestsVendorsSheet();
    var newTime = new Date();
    var importedCount = 0;

    var siteMap = buildReferenceData_().sitesWarehouses || [];
    function getLeFromSite(siteCode) {
      if (!siteCode) return null;
      var upper = String(siteCode).trim().toUpperCase();
      if (upper === 'SOU') upper = 'GBR';
      var s = siteMap.find(function(x) {
        return (x.siteId && x.siteId.toUpperCase() === upper) ||
               (x.warehouseId && x.warehouseId.toUpperCase() === upper) ||
               (x.storeCode && x.storeCode.toUpperCase() === upper);
      });
      return s ? s.companyCode : null;
    }

    for (var i = 0; i < payloadArray.length; i++) {
      var req = payloadArray[i];
      var id = req.id ? String(req.id).trim().toUpperCase() : "";
      if (!id) continue;

      var parts = id.split('_');
      if (parts.length < 3) continue; 

      var midCode = parts[1];
      var sufCode = parts.slice(2).join('_');
      
      var companyCode = (midCode.toUpperCase() === 'VEN') ? 'ONCH' : getLeFromSite(midCode);
      var vendorCompanyCode = (sufCode.toUpperCase() === 'DST') ? 'ONCH' : getLeFromSite(sufCode);

      if (!companyCode || !vendorCompanyCode) continue;

      var check = checkCustomerExists(companyCode, id);
      if (check.exists) continue;

      let isChainOf4 = (companyCode !== 'ONCH' && vendorCompanyCode !== 'ONCH');

      let custRow = Array(53).fill("");
      custRow[0] = companyCode;
      custRow[COL_1] = id;
      custRow[2] = req.custName || companyCode;
      custRow[3] = req.nameAlias || req.custName || companyCode;
      custRow[4] = "Customer";
      custRow[5] = "In Progress";
      custRow[6] = user;
      custRow[7] = req.cust.addrName || "";
      custRow[8] = "Business;Delivery;Invoice";
      custRow[9] = req.cust.addrCountry || "";
      custRow[10] = req.cust.addrZip || "";
      custRow[11] = req.cust.addrStreet || "";
      custRow[12] = req.cust.addrCity || "";
      custRow[13] = req.cust.addrState || "";
      custRow[14] = req.cust.addrCounty || "";
      custRow[15] = req.cust.addrDistrict || "";
      custRow[16] = req.deliveryMode || "";
      custRow[17] = req.deliveryTerms || "";
      custRow[18] = req.siteId || "";
      custRow[19] = req.warehouseId || "";
      custRow[20] = req.languageId || "en-us";
      custRow[21] = req.cust.partyType || "Organization";
      custRow[22] = "InterCo";
      custRow[23] = req.cust.discountPriceGroupId || "";
      custRow[25] = req.cust.sunTAFForecastChannelId || "";
      custRow[26] = req.cust.sunTAFReleaseThreshold || "";
      custRow[27] = req.cust.sunTAFReleaseThreshMethod || "";
      custRow[28] = req.cust.salesTaxGroup || "";
      custRow[29] = req.cust.taxId || "";
      custRow[30] = "No";
      custRow[31] = req.currency || "";
      custRow[32] = req.cust.terms || "90";
      
      custRow[33] = "HQTR_GL_SAL";
      custRow[34] = "GL";
      custRow[35] = "HQTR";
      custRow[36] = isChainOf4 ? 'ONAG' : (vendorCompanyCode === 'ONCH' ? 'ONAG' : vendorCompanyCode);
      custRow[37] = req.cust.invoiceAccount || custRow[36];
      
      custRow[38] = !!req.cust.excludeCredit;
      custRow[47] = "InterCo";
      custRow[48] = vendorCompanyCode;
      custRow[49] = user;
      custRow[50] = newTime;
      custRow[51] = newTime;
      custSheet.appendRow(custRow);

      let vendRow = Array(53).fill("");
      vendRow[0] = vendorCompanyCode;
      vendRow[COL_1] = id;
      vendRow[2] = req.vendName || vendorCompanyCode;
      vendRow[3] = req.vend.nameAlias || req.vendName || vendorCompanyCode;
      vendRow[4] = "Vendor";
      vendRow[5] = "In Progress";
      vendRow[6] = user;
      vendRow[7] = req.vend.addrName || "";
      vendRow[8] = "Business;Delivery;Invoice";
      vendRow[9] = req.vend.addrCountry || "";
      vendRow[10] = req.vend.addrZip || "";
      vendRow[11] = req.vend.addrStreet || "";
      vendRow[12] = req.vend.addrCity || "";
      vendRow[13] = req.vend.addrState || "";
      vendRow[14] = req.vend.addrCounty || "";
      vendRow[15] = req.vend.addrDistrict || "";
      vendRow[16] = req.deliveryMode || "";
      vendRow[17] = req.deliveryTerms || "";
      vendRow[18] = req.vend.siteId || "";
      vendRow[19] = req.vend.warehouseId || "";
      vendRow[20] = req.languageId || "en-us";
      vendRow[21] = req.vend.partyType || "Organization";
      vendRow[22] = "Interco";
      vendRow[23] = req.vend.discountPriceGroupId || "";
      vendRow[25] = req.vend.purchaseOrderPoolId || "Bulk";
      vendRow[26] = "No";
      vendRow[28] = req.vend.salesTaxGroup || "";
      vendRow[31] = req.vend.currency || req.currency || "";
      vendRow[32] = req.vend.terms || "90";
      
      vendRow[33] = "HQTR_GL_FIN";
      vendRow[34] = "GL";
      vendRow[35] = "HQTR";
      vendRow[36] = isChainOf4 ? 'ONAG' : (companyCode === 'ONCH' ? 'ONAG' : companyCode);
      vendRow[37] = req.vend.invoiceAccount || vendRow[36];
      
      vendRow[47] = "Interco";
      vendRow[48] = companyCode;
      vendRow[49] = user;
      vendRow[50] = newTime;
      vendRow[51] = newTime;
      vendSheet.appendRow(vendRow);

      importedCount++;
    }

    return { success: true, count: importedCount };
  } catch (e) {
    return { success: false, message: "Error importing DMF batch: " + e.toString() };
  } finally {
    lock.releaseLock();
  }
}

function importBatchRequests(payloadArray, isUat) {
  setEnvironment_(isUat);
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    var user = getCurrentUser();
    var custSheet = getRequestsSheet();
    var vendSheet = getRequestsVendorsSheet();
    var newTime = new Date();
    var importedCount = 0;
    var skippedCount = 0;

    for (var i = 0; i < payloadArray.length; i++) {
      var req = payloadArray[i];
      var companyCode = req.companyCode ? normCo_(req.companyCode.toString().trim()) : "";
      var vendorCompanyCode = req.vendorCompanyCode ? normCo_(req.vendorCompanyCode.toString().trim()) : "";
      var id = req.id ? req.id.toString().trim() : "";

      if (!companyCode || !vendorCompanyCode || !id) {
        skippedCount++;
        continue;
      }

      var check = checkCustomerExists(companyCode, id);
      if (check.exists) {
        skippedCount++;
        continue;
      }

      let isChainOf4 = (companyCode.toUpperCase() !== 'ONCH' && vendorCompanyCode.toUpperCase() !== 'ONCH');

      let custRow = Array(53).fill("");
      custRow[0] = companyCode;
      custRow[COL_1] = id;
      custRow[2] = req.custName || companyCode;
      custRow[3] = req.nameAlias || req.custName || companyCode;
      custRow[4] = "Customer";
      custRow[5] = "In Progress";
      custRow[6] = user;
      custRow[8] = "Business;Delivery;Invoice";
      custRow[16] = req.deliveryMode || "";
      custRow[17] = req.deliveryTerms || "";
      custRow[18] = req.siteId || "";
      custRow[19] = req.warehouseId || "";
      custRow[20] = req.languageId || "en-us";
      custRow[21] = "Organization";
      custRow[22] = "InterCo";
      custRow[30] = "No";
      let custOffset = isChainOf4 ? 'ONAG' : ((vendorCompanyCode.toUpperCase() === 'ONCH') ? 'ONAG' : vendorCompanyCode);
      custRow[31] = req.currency || "";
      custRow[32] = "90";
      custRow[33] = "HQTR_GL_SAL";
      custRow[34] = "GL";
      custRow[35] = "HQTR";
      custRow[36] = custOffset;
      custRow[37] = custOffset;
      custRow[38] = true;
      custRow[47] = "InterCo";
      custRow[48] = vendorCompanyCode;
      custRow[49] = user;
      custRow[50] = newTime;
      custRow[51] = newTime;
      custSheet.appendRow(custRow);

      let vendRow = Array(53).fill("");
      vendRow[0] = vendorCompanyCode;
      vendRow[COL_1] = id;
      vendRow[2] = req.vendName || vendorCompanyCode;
      vendRow[3] = req.nameAlias || req.vendName || vendorCompanyCode;
      vendRow[4] = "Vendor";
      vendRow[5] = "In Progress";
      vendRow[6] = user;
      vendRow[8] = "Business;Delivery;Invoice";
      vendRow[16] = req.deliveryMode || "";
      vendRow[17] = req.deliveryTerms || "";
      vendRow[20] = req.languageId || "en-us";
      vendRow[21] = "Organization";
      vendRow[22] = "Interco";
      vendRow[25] = "Bulk";
      vendRow[26] = "No";
      let vendOffset = isChainOf4 ? 'ONAG' : ((companyCode.toUpperCase() === 'ONCH') ? 'ONAG' : companyCode);
      vendRow[31] = req.currency || "";
      vendRow[32] = "90";
      vendRow[33] = "HQTR_GL_FIN";
      vendRow[34] = "GL";
      vendRow[35] = "HQTR";
      vendRow[36] = vendOffset;
      vendRow[37] = vendOffset;
      vendRow[47] = "Interco";
      vendRow[48] = companyCode;
      vendRow[49] = user;
      vendRow[50] = newTime;
      vendRow[51] = newTime;
      vendSheet.appendRow(vendRow);

      importedCount++;
    }

    return { success: true, count: importedCount, skipped: skippedCount };
  } catch (e) {
    return { success: false, message: "Error during batch import: " + e.toString() };
  } finally {
    lock.releaseLock();
  }
}

function saveStageData(payload) {
  setEnvironment_(payload.isUat);
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    var user = getCurrentUser();
    var custSheet = getRequestsSheet();
    var vendSheet = getRequestsVendorsSheet();
    var updatedCustCo = payload.originalCompanyCode;
    var updatedVendCo = payload.originalVendorCompanyCode;
    var success = false;
    var newTime = new Date();
    var newTs = newTime.getTime();

    var custData = custSheet.getDataRange().getValues();
    var custRowIndex = -1;
    for (var i = 1; i < custData.length; i++) {
      if (custData[i][0] == payload.originalCompanyCode && custData[i][COL_1] == payload.originalId) {
        custRowIndex = i;
        var currentTs = custData[i][51] ? new Date(custData[i][51]).getTime() : "";
        if (payload.lastUpdateDate && currentTs && String(currentTs) !== String(payload.lastUpdateDate)) {
          return { success: false, message: "Another user has modified this record.", isConflict: true };
        }
        break;
      }
    }

    if (custRowIndex !== -1) {
      var row = custData[custRowIndex];
      if (payload.role === 'supply-chain' || payload.role === 'all' || payload.role === 'validator' || payload.role === 'requestor') {
        row[0] = normCo_(payload.cust.companyCode || payload.originalCompanyCode);
        updatedCustCo = row[0];
        row[48] = normCo_(payload.vend.companyCode || payload.originalVendorCompanyCode);
        row[16] = payload.cust.deliveryMode || "";
        row[17] = payload.cust.deliveryTerms || "";
        row[18] = payload.cust.siteId || "";
        row[19] = payload.cust.warehouseId || "";
        row[25] = payload.cust.sunTAFForecastChannelId || "";
        row[26] = payload.cust.sunTAFReleaseThreshold || "";
        row[27] = payload.cust.sunTAFReleaseThreshMethod || "";
      }
      if (payload.role === 'requestor' || payload.role === 'all' || payload.role === 'validator') {
        row[2] = payload.cust.name || "";
        row[3] = payload.cust.nameAlias || "";
        row[20] = payload.cust.languageId || "en-us";
        row[7] = payload.cust.addrName || "";
        row[8] = payload.cust.addrPurpose || "Business;Delivery;Invoice";
        row[9] = payload.cust.addrCountry || "";
        row[10] = payload.cust.addrZip || "";
        row[11] = payload.cust.addrStreet || "";
        row[12] = payload.cust.addrCity || "";
        row[13] = payload.cust.addrState || "";
        row[14] = payload.cust.addrCounty || "";
        row[15] = payload.cust.addrDistrict || "";
      }
      if (payload.role === 'tax' || payload.role === 'all' || payload.role === 'validator' || payload.role === 'requestor') {
        row[28] = payload.cust.salesTaxGroup || "";
        row[29] = payload.cust.taxId || "";
        row[30] = payload.cust.taxExempt || "No";
      }
      if (payload.role === 'finance' || payload.role === 'all' || payload.role === 'validator' || payload.role === 'requestor') {
        row[21] = payload.cust.partyType || "Organization";
        row[22] = payload.cust.customerGroupId || "InterCo";
        row[23] = payload.cust.discountPriceGroupId || "";
        row[31] = payload.cust.currency || "";
        row[32] = payload.cust.terms || "90";
        row[33] = payload.cust.costCenter || "";
        row[34] = payload.cust.mgmtCountry || "";
        row[35] = payload.cust.salesChannel || "";
        row[36] = payload.cust.finAccount || row[36];
        row[37] = payload.cust.invoiceAccount || "";
        row[38] = payload.cust.excludeCredit;
      }
      row[6] = user;
      if (!row[49]) row[49] = row[6];
      if (!row[50]) row[50] = newTime;
      row[51] = newTime;
      row[52] = row[52] || "";
      while (row.length < 53) row.push("");
      custSheet.getRange(custRowIndex + 1, 1, 1, row.length).setValues([row]);
      success = true;
    }

    if (vendSheet.getLastRow() > 1) {
      var vendData = vendSheet.getDataRange().getValues();
      var vendRowIndex = -1;
      for (var j = 1; j < vendData.length; j++) {
        if (vendData[j][0] == payload.originalVendorCompanyCode && vendData[j][COL_1] == payload.originalId) {
          vendRowIndex = j;
          break;
        }
      }
      if (vendRowIndex !== -1) {
        var vRow = vendData[vendRowIndex];
        if (payload.role === 'supply-chain' || payload.role === 'all' || payload.role === 'validator' || payload.role === 'requestor') {
          vRow[0] = normCo_(payload.vend.companyCode || payload.originalVendorCompanyCode);
          updatedVendCo = vRow[0];
          vRow[48] = normCo_(payload.cust.companyCode || payload.originalCompanyCode);
          vRow[16] = payload.vend.deliveryMode || "";
          vRow[17] = payload.vend.deliveryTerms || "";
          vRow[18] = payload.vend.siteId || "";
          vRow[19] = payload.vend.warehouseId || "";
        }
        if (payload.role === 'requestor' || payload.role === 'all' || payload.role === 'validator') {
          vRow[2] = payload.vend.name || "";
          vRow[3] = payload.vend.nameAlias || "";
          vRow[20] = payload.vend.languageId || "en-us";
          vRow[7] = payload.vend.addrName || "";
          vRow[8] = payload.vend.addrPurpose || "Business;Delivery;Invoice";
          vRow[9] = payload.vend.addrCountry || "";
          vRow[10] = payload.vend.addrZip || "";
          vRow[11] = payload.vend.addrStreet || "";
          vRow[12] = payload.vend.addrCity || "";
          vRow[13] = payload.vend.addrState || "";
          vRow[14] = payload.vend.addrCounty || "";
          vRow[15] = payload.vend.addrDistrict || "";
        }
        if (payload.role === 'tax' || payload.role === 'all' || payload.role === 'validator' || payload.role === 'requestor') {
          vRow[28] = payload.vend.salesTaxGroup || "";
          vRow[29] = payload.vend.taxId || "";
        }
        if (payload.role === 'finance' || payload.role === 'all' || payload.role === 'validator' || payload.role === 'requestor') {
          vRow[21] = payload.vend.partyType || "Organization";
          vRow[22] = payload.vend.group || "Interco";
          vRow[47] = payload.vend.group || "Interco";
          vRow[23] = payload.vend.priceVendorGroupId || "";
          vRow[25] = payload.vend.purchaseOrderPoolId || "Bulk";
          vRow[26] = payload.vend.hsoOscaEnabled || "No";
          vRow[31] = payload.vend.currency || "";
          vRow[32] = payload.vend.terms || "90";
          vRow[33] = payload.vend.costCenter || "";
          vRow[34] = payload.vend.mgmtCountry || "";
          vRow[35] = payload.vend.salesChannel || "";
          vRow[36] = payload.vend.vendorAccount || "";
          vRow[37] = payload.vend.invoiceAccount || "";
        }
        vRow[6] = user;
        if (!vRow[49]) vRow[49] = vRow[6];
        if (!vRow[50]) vRow[50] = newTime;
        vRow[51] = newTime;
        vRow[52] = vRow[52] || "";
        while (vRow.length < 53) vRow.push("");
        vendSheet.getRange(vendRowIndex + 1, 1, 1, vRow.length).setValues([vRow]);
        success = true;
      }
    }

    return {
      success: success,
      updatedCustCompanyCode: updatedCustCo,
      updatedVendCompanyCode: updatedVendCo,
      newLastUpdateDate: newTs
    };
  } catch (e) {
    return { success: false, message: "System busy." };
  } finally {
    lock.releaseLock();
  }
}

function saveApfTicket(companyCode, id, apfTicket, isUat) {
  setEnvironment_(isUat);
  var rawApf = String(apfTicket || "").trim();
  var apfMatch = rawApf.match(/^(?:https?:\/\/[^\s]+\/browse\/)?(APF-\d+)$/i);
  if (!apfMatch) {
    return { success: false, message: "Invalid APF ticket format. Expected APF-XXXXX (e.g. APF-12345)." };
  }
  var cleanApf = apfMatch[COL_1].toUpperCase();
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    var custSheet = getRequestsSheet();
    var vendSheet = getRequestsVendorsSheet();
    var newTime = new Date();
    var cData = custSheet.getDataRange().getValues();
    for (var i = 1; i < cData.length; i++) {
      if (cData[i][0] == companyCode && cData[i][COL_1] == id) {
        custSheet.getRange(i + 1, 53).setValue(cleanApf);
        custSheet.getRange(i + 1, 52).setValue(newTime);
      }
    }
    if (vendSheet.getLastRow() > 1) {
      var vData = vendSheet.getDataRange().getValues();
      for (var j = 1; j < vData.length; j++) {
        if ((vData[j][48] == companyCode || vData[j][0] == companyCode) && vData[j][COL_1] == id) {
          vendSheet.getRange(j + 1, 53).setValue(cleanApf);
          vendSheet.getRange(j + 1, 52).setValue(newTime);
        }
      }
    }
    return { success: true };
  } catch (e) {
    return { success: false, message: e.toString() };
  } finally {
    lock.releaseLock();
  }
}

function saveAndTriggerValidation(payload) {
  var saveResult = saveStageData(payload);
  if (!saveResult.success) return saveResult;
  return triggerValidatorEmails({
    id: payload.originalId,
    isUat: payload.isUat,
    companyCode: normCo_(payload.cust.companyCode || payload.originalCompanyCode),
    vendorCompanyCode: normCo_(payload.vend.companyCode || payload.originalVendorCompanyCode),
    scAssignee: payload.validators.scAssignee,
    taxAssignee: payload.validators.taxAssignee,
    finAssignee: payload.validators.finAssignee
  });
}

function toggleDepartmentValidation(payload) {
  setEnvironment_(payload.isUat);
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    var custSheet = getRequestsSheet();
    var vendSheet = getRequestsVendorsSheet();
    var user = getCurrentUser();
    var newTime = new Date();
    
    var cData = custSheet.getDataRange().getValues();
    var vData = vendSheet.getLastRow() > 1 ? vendSheet.getDataRange().getValues() : [];
    
    var cRowIndex = -1;
    for (var i = 1; i < cData.length; i++) {
      if (cData[i][0] == payload.custCompanyCode && cData[i][COL_1] == payload.id) {
        cRowIndex = i;
        break;
      }
    }
    
    var vRowIndex = -1;
    for (var j = 1; j < vData.length; j++) {
      if (vData[j][0] == payload.vendCompanyCode && vData[j][COL_1] == payload.id) {
        vRowIndex = j;
        break;
      }
    }

    if (cRowIndex === -1) return { success: false, message: "Record not found" };

    var currentTs = cData[cRowIndex][51] ? new Date(cData[cRowIndex][51]).getTime() : "";
    if (payload.lastUpdateDate && currentTs && String(currentTs) !== String(payload.lastUpdateDate)) {
      return { success: false, message: "Another user modified this record.", isConflict: true };
    }

    var validationColumn;
    if (payload.department === 'supply-chain') validationColumn = 43; // Array index 43 = Col 44
    else if (payload.department === 'tax') validationColumn = 44;     // Array index 44 = Col 45
    else if (payload.department === 'finance') validationColumn = 45; // Array index 45 = Col 46
    else if (payload.department === 'requestor') validationColumn = 42; // Array index 42 = Col 43
    else return { success: false, message: "Invalid department specified." };

    var valUser = payload.validate ? user : "";

    // OPTIMIZATION: Update the array in memory and push as a single row write
    if (payload.entity === 'cust') {
      let row = cData[cRowIndex];
      row[validationColumn] = valUser;
      row[6] = user; 
      row[51] = newTime; 
      row[52] = row[52] || ""; // Keep ticket if exists
      while (row.length < 53) row.push("");
      custSheet.getRange(cRowIndex + 1, 1, 1, row.length).setValues([row]);
    } else if (payload.entity === 'vend' && vRowIndex !== -1) {
      let vRow = vData[vRowIndex];
      vRow[validationColumn] = valUser;
      vRow[6] = user; 
      vRow[51] = newTime; 
      vRow[52] = vRow[52] || "";
      while (vRow.length < 53) vRow.push("");
      vendSheet.getRange(vRowIndex + 1, 1, 1, vRow.length).setValues([vRow]);
    }
    
    // OPTIMIZATION: Decouple heavy evaluateStage loops from validation check
    let mailWarning = '';
    if (payload.validate) {
      // Re-read strictly only what was just updated in memory
      if (payload.entity === 'cust') cData[cRowIndex][validationColumn] = valUser;
      if (payload.entity === 'vend' && vRowIndex !== -1) vData[vRowIndex][validationColumn] = valUser;
      
      mailWarning = checkAndNotifyIfFullyValidatedFast(cData[cRowIndex], vRowIndex !== -1 ? vData[vRowIndex] : null) || '';
    }

    return {
      success: true,
      validator: valUser,
      newLastUpdateDate: newTime.getTime(),
      mailWarning: mailWarning
    };
  } catch (e) {
    return { success: false, message: "System busy processing another request." };
  } finally {
    lock.releaseLock();
  }
}

// FAST EVALUATION FOR NOTIFICATIONS (Bypasses getRequests UI rendering loop)
function checkAndNotifyIfFullyValidatedFast(custRow, vendRow) {
  if (!custRow) return;
  
  var scCustVal = String(custRow[43] || "").trim() !== "";
  var taxCustVal = String(custRow[44] || "").trim() !== "";
  var finCustVal = String(custRow[45] || "").trim() !== "";
  var reqCustVal = String(custRow[42] || "").trim() !== "";
  
  var scVendVal = vendRow ? String(vendRow[43] || "").trim() !== "" : true;
  var taxVendVal = vendRow ? String(vendRow[44] || "").trim() !== "" : true;
  var finVendVal = vendRow ? String(vendRow[45] || "").trim() !== "" : true;
  var reqVendVal = vendRow ? String(vendRow[42] || "").trim() !== "" : true;

  if (scCustVal && taxCustVal && finCustVal && scVendVal && taxVendVal && finVendVal && reqCustVal && reqVendVal) {
    var requestorEmail = String(custRow[42] || (vendRow && vendRow[42]) || custRow[6]).trim();
    if (requestorEmail) {
      var appUrl = getAppUrl_();
      var companyCode = custRow[0];
      var id = custRow[COL_1];
      var subject = `[IC Portal] Approved: Setup Validated for ${companyCode} <> ${id}`;
      var body = `
        <p>Great news!</p>
        <p>The intercompany setup for <strong>[${companyCode}] ${id}</strong> has been fully validated by all departments.</p>
        <p>It is now ready to be exported (DMF ZIP) and activated in D365.</p>
        <br>
        <a href="${appUrl}" style="display: inline-block; padding: 10px 20px; background-color: #198754; color: #ffffff; text-decoration: none; border-radius: 5px; font-weight: bold; font-family: sans-serif;">Open IC Portal to Export</a>`;
      return sendEmailNotification(requestorEmail, subject, body, {
        action: 'notify requestor of approval', icCode: id, appUrl: appUrl
      });
    }
  }
}

function reassignDepartment(payload) {
  setEnvironment_(payload.isUat);
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    var custSheet = getRequestsSheet();
    var vendSheet = getRequestsVendorsSheet();
    var user = getCurrentUser();
    var newTime = new Date();
    var assigneeColumn;
    if (payload.department === 'supply-chain') assigneeColumn = 40;
    else if (payload.department === 'tax') assigneeColumn = 41;
    else if (payload.department === 'finance') assigneeColumn = 42;
    else return { success: false, message: "Invalid department." };

    var cData = custSheet.getDataRange().getValues();
    for (var i = 1; i < cData.length; i++) {
      if (cData[i][0] == payload.originalCompanyCode && cData[i][COL_1] == payload.id) {
        var currentTs = cData[i][51] ? new Date(cData[i][51]).getTime() : "";
        if (payload.lastUpdateDate && currentTs && String(currentTs) !== String(payload.lastUpdateDate)) {
          return { success: false, message: "Another user modified this record.", isConflict: true };
        }
        custSheet.getRange(i + 1, assigneeColumn).setValue(payload.newAssignee);
        custSheet.getRange(i + 1, 52).setValue(newTime);
      }
    }
    if (vendSheet.getLastRow() > 1) {
      var vData = vendSheet.getDataRange().getValues();
      for (var j = 1; j < vData.length; j++) {
        if (vData[j][0] == payload.originalVendorCompanyCode && vData[j][COL_1] == payload.id) {
          vendSheet.getRange(j + 1, assigneeColumn).setValue(payload.newAssignee);
          vendSheet.getRange(j + 1, 52).setValue(newTime);
        }
      }
    }
    var appUrl = getAppUrl_();
    var subject = `[IC Portal] You have been assigned to a relationship setup`;
    var body = `
      <p>You have been assigned to complete the ${payload.department} section for the Customer/Vendor pair <strong>${payload.id}</strong> by ${user}.</p>
      <br>
      <a href="${appUrl}" style="display: inline-block; padding: 10px 20px; background-color: #0d6efd; color: #ffffff; text-decoration: none; border-radius: 5px; font-weight: bold; font-family: sans-serif;">Open IC Portal</a>`;
    const mailWarning = sendEmailNotification(payload.newAssignee, subject, body, {
      action: 'reassign ' + payload.department, icCode: payload.id, appUrl: appUrl
    });
    return {
      success: true,
      newAssignee: payload.newAssignee,
      newLastUpdateDate: newTime.getTime(),
      mailWarning: mailWarning
    };
  } catch (e) {
    return { success: false, message: "System busy." };
  } finally {
    lock.releaseLock();
  }
}

function generateDmfCsv(isUat) {
  setEnvironment_(isUat);
  var requests = getRequests();
  var exportable = requests.filter(function(r) { return r.stage === "Fully Validated" || r.stage === "Pending Activation in D365" || r.stage === "Activated in D365"; });
  if (exportable.length === 0) return null;
  var refData = buildReferenceData_();
  return buildAllProjects(exportable, refData);
}

function generateSingleDmfCsv(companyCode, id, isUat) {
  setEnvironment_(isUat);
  var requests = getRequests();
  var match = requests.filter(function(r) { return r.companyCode === companyCode && r.id === id && (r.stage === "Fully Validated" || r.stage === "Pending Activation in D365" || r.stage === "Activated in D365"); });
  if (match.length === 0) return null;
  var refData = buildReferenceData_();
  return buildAllProjects(match, refData);
}

function generateSelectedDmfCsv(selectedItems, isUat) {
  setEnvironment_(isUat);
  if (!selectedItems || !Array.isArray(selectedItems) || selectedItems.length === 0) return null;
  var requests = getRequests();
  var matches = requests.filter(function(r) {
    var isSelected = selectedItems.some(function(sel) {
      return sel.companyCode === r.companyCode && sel.id === r.id;
    });
    var isExportable = (r.stage === "Fully Validated" || r.stage === "Pending Activation in D365" || r.stage === "Activated in D365");
    return isSelected && isExportable;
  });
  if (matches.length === 0) return null;
  var refData = buildReferenceData_();
  return buildAllProjects(matches, refData);
}

function getCompanyName(code, refData) {
  if (!code || !refData || !refData.companyNames) return code;
  var match = refData.companyNames.find(c => c.code === code.toUpperCase());
  return match ? match.name : code;
}

function buildAllProjects(records, refData) {
  let unmergedFiles = [];
  records.forEach(r => {
    var v = r.vendorData || {};
    let isChainOf4 = (r.companyCode.toUpperCase() !== 'ONCH' && (v.companyCode || r.finAccount || '').toUpperCase() !== 'ONCH');
    let cCode = getVal(r.companyCode).toUpperCase();
    let vCode = getVal(v.companyCode || r.finAccount).toUpperCase();

    if (isChainOf4) {
      unmergedFiles.push({
        name: `01_${cCode}_IMP_New_IC_Customer.xlsx`,
        sheets: [{ name: "Customers V3", data: buildArray_CustomersV3_Single(r, v, 'sender', refData) }]
      });
      unmergedFiles.push({
        name: `03_ONCH_IMP_New_IC_Trad_Partnership.xlsx`,
        sheets: [{ name: "IC trading partnership", data: buildArray_TradPartnership_Single(r, v, 'sender') }]
      });
      unmergedFiles.push({
        name: `04_ONCH_IMP_New_IC_SO_PO_Configs.xlsx`,
        sheets: [
          { name: "IC sales policies", data: buildArray_SalesPolicies_Single(r, v, 'sender') },
          { name: "IC sales value mappings", data: buildArray_SalesValMappings_Single(r, v, 'sender') },
          { name: "IC procurement policies", data: buildArray_ProcPolicies_Single(r, v, 'sender') },
          { name: "IC procurement value mappings", data: buildArray_ProcValMappings_Single(r, v, 'sender') }
        ]
      });

      unmergedFiles.push({
        name: `02_ONCH_IMP_New_IC_Vendor.xlsx`,
        sheets: [{ name: "Vendors V2", data: buildArray_VendorsV2_Single(r, v, 'middleman_vendor', refData) }]
      });
      unmergedFiles.push({
        name: `01_ONCH_IMP_New_IC_Customer.xlsx`,
        sheets: [{ name: "Customers V3", data: buildArray_CustomersV3_Single(r, v, 'middleman_customer', refData) }]
      });
      unmergedFiles.push({
        name: `03_ONCH_IMP_New_IC_Trad_Partnership.xlsx`,
        sheets: [{ name: "IC trading partnership", data: buildArray_TradPartnership_Single(r, v, 'middleman') }]
      });
      unmergedFiles.push({
        name: `04_ONCH_IMP_New_IC_SO_PO_Configs.xlsx`,
        sheets: [
          { name: "IC sales policies", data: buildArray_SalesPolicies_Single(r, v, 'middleman') },
          { name: "IC sales value mappings", data: buildArray_SalesValMappings_Single(r, v, 'middleman') },
          { name: "IC procurement policies", data: buildArray_ProcPolicies_Single(r, v, 'middleman') },
          { name: "IC procurement value mappings", data: buildArray_ProcValMappings_Single(r, v, 'middleman') }
        ]
      });

      unmergedFiles.push({
        name: `02_${vCode}_IMP_New_IC_Vendor.xlsx`,
        sheets: [{ name: "Vendors V2", data: buildArray_VendorsV2_Single(r, v, 'receiver', refData) }]
      });
    } else {
      unmergedFiles.push({
        name: `01_${cCode}_IMP_New_IC_Customer.xlsx`,
        sheets: [{ name: "Customers V3", data: buildArray_CustomersV3_Single(r, v, 'standard', refData) }]
      });
      unmergedFiles.push({
        name: `02_${vCode}_IMP_New_IC_Vendor.xlsx`,
        sheets: [{ name: "Vendors V2", data: buildArray_VendorsV2_Single(r, v, 'standard', refData) }]
      });
      unmergedFiles.push({
        name: `03_${cCode}_IMP_New_IC_Trad_Partnership.xlsx`,
        sheets: [{ name: "IC trading partnership", data: buildArray_TradPartnership_Single(r, v, 'standard') }]
      });
      unmergedFiles.push({
        name: `04_${cCode}_IMP_New_IC_SO_PO_Configs.xlsx`,
        sheets: [
          { name: "IC sales policies", data: buildArray_SalesPolicies_Single(r, v, 'standard') },
          { name: "IC sales value mappings", data: buildArray_SalesValMappings_Single(r, v, 'standard') },
          { name: "IC procurement policies", data: buildArray_ProcPolicies_Single(r, v, 'standard') },
          { name: "IC procurement value mappings", data: buildArray_ProcValMappings_Single(r, v, 'standard') }
        ]
      });
    }
  });

  let fileMap = {};
  unmergedFiles.forEach(function(f) {
    if (!fileMap[f.name]) {
      fileMap[f.name] = {};
    }
    f.sheets.forEach(function(s) {
      if (!fileMap[f.name][s.name]) {
        fileMap[f.name][s.name] = {
          headers: s.data[0],
          rows: s.data.slice(COL_1)
        };
      } else {
        for (var i = 1; i < s.data.length; i++) {
          fileMap[f.name][s.name].rows.push(s.data[i]);
        }
      }
    });
  });

  let mergedFiles = [];
  Object.keys(fileMap).sort().forEach(function(fileName) {
    let sheets = [];
    Object.keys(fileMap[fileName]).forEach(function(sheetName) {
      sheets.push({
        name: sheetName,
        data: [fileMap[fileName][sheetName].headers].concat(fileMap[fileName][sheetName].rows)
      });
    });
    mergedFiles.push({
      name: fileName,
      sheets: sheets
    });
  });

  return mergedFiles;
}

function buildArray_CustomersV3_Single(r, v, roleType, refData) {
  var headers = [
    "CUSTOMERACCOUNT", "ORGANIZATIONNAME", "NAMEALIAS", "SALESCURRENCYCODE", 
    "DELIVERYMODE", "DELIVERYTERMS", "SITEID", "WAREHOUSEID", "SALESTAXGROUP", 
    "CUSTOMERGROUPID", "DISCOUNTPRICEGROUPID", "LANGUAGEID", "PARTYNUMBER", 
    "INVOICEACCOUNT", "PARTYTYPE", "SUNTAFFORECASTCHANNEL", "sunTAFReleaseOrderDateThreshold", 
    "sunTAFReleaseThresholdMethod", "TAXEXEMPTNUMBER", "PAYMENTTERMS", "CREDMANEXCLUDE", 
    "ADDRESSDESCRIPTION", "ADDRESSLOCATIONROLES", "ADDRESSCOUNTRYREGIONID", "ADDRESSZIPCODE", 
    "ADDRESSSTREET", "ADDRESSDISTRICTNAME", "ADDRESSCITY", "ADDRESSCOUNTY", "ADDRESSSTATE", 
    "ADDRESSLOCATIONID"
  ];
  
  var orgName = roleType === 'middleman_customer' ? getCompanyName(v.companyCode, refData) : getVal(r.name);
  var alias = roleType === 'middleman_customer' ? getCompanyName(v.companyCode, refData) : getVal(r.nameAlias || r.name);
  var invAcc = roleType === 'middleman_customer' ? getVal(v.companyCode) : getVal(r.invoiceAccount);
  
  var threshMethod = getVal(r.sunTAFReleaseThreshMethod);
  if (threshMethod.toUpperCase() === 'QUANTITY') {
    threshMethod = 'Qty';
  }

  // DEFAULT VALS
  var site = getVal(r.siteId);
  var warehouse = getVal(r.warehouseId);
  var taxGroup = getVal(r.salesTaxGroup);
  var priceGroup = getVal(r.discountPriceGroupId);
  var currency = getVal(r.currency); // <-- Default to Shipper
  
  // OVERRIDE FOR ONCH MIDDLEMAN (Chain of 4)
  if (roleType === 'middleman_customer') {
    site = 'IC TRANS';
    warehouse = 'IC TRANS';
    taxGroup = 'CH_DISTR';
    // Dynamically map to receiver LE
    priceGroup = 'IC-' + getVal(v.companyCode || r.finAccount).toUpperCase();
    currency = getVal(v.currency); // <-- Override to Receiver 
  }

  var row = [
    getVal(r.id), // CUSTOMERACCOUNT
    orgName, // ORGANIZATIONNAME
    alias, // NAMEALIAS
    currency, // SALESCURRENCYCODE
    getVal(r.deliveryMode), // DELIVERYMODE
    getVal(r.deliveryTerms), // DELIVERYTERMS
    site, // SITEID
    warehouse, // WAREHOUSEID
    taxGroup, // SALESTAXGROUP
    getVal(r.customerGroupId || "InterCo"), // CUSTOMERGROUPID
    priceGroup, // DISCOUNTPRICEGROUPID
    getVal(r.languageId || "en-us"), // LANGUAGEID
    getVal(r.partyNumber), // PARTYNUMBER
    invAcc, // INVOICEACCOUNT
    getVal(r.partyType || "Organization"), // PARTYTYPE
    getVal(r.sunTAFForecastChannelId), // SUNTAFFORECASTCHANNEL
    getVal(r.sunTAFReleaseThreshold), // sunTAFReleaseOrderDateThreshold
    threshMethod, // sunTAFReleaseThresholdMethod
    getVal(r.taxId), // TAXEXEMPTNUMBER
    getVal(r.terms || "90"), // PAYMENTTERMS
    r.excludeCredit ? "Yes" : "No", // CREDMANEXCLUDE
    getVal(r.addrName), // ADDRESSDESCRIPTION
    getVal(r.addrPurpose || "Business;Delivery;Invoice"), // ADDRESSLOCATIONROLES
    getVal(r.addrCountry), // ADDRESSCOUNTRYREGIONID
    getVal(r.addrZip), // ADDRESSZIPCODE
    getVal(r.addrStreet), // ADDRESSSTREET
    getVal(r.addrDistrict), // ADDRESSDISTRICTNAME
    getVal(r.addrCity), // ADDRESSCITY
    getVal(r.addrCounty), // ADDRESSCOUNTY
    getVal(r.addrState), // ADDRESSSTATE
    "" // ADDRESSLOCATIONID
  ];
  
  return [headers, row];
}

function buildArray_VendorsV2_Single(r, v, roleType, refData) {
  var headers = [
    "VENDORACCOUNTNUMBER", "VENDORORGANIZATIONNAME", "DEFAULTPURCHASESITEID", 
    "DEFAULTPROCUMENTWAREHOUSEID", "PRICEVENDORGROUPID", "VENDORSEARCHNAME", 
    "CURRENCYCODE", "DEFAULTDELIVERYMODEID", "DEFAULTDELIVERYTERMSCODE", 
    "DEFAULTPURCHASEORDERPOOLID", "LANGUAGEID", "VENDORGROUPID", "VENDORPARTYTYPE", 
    "VENDORPARTYNUMBER", "SALESTAXGROUPCODE", "INVOICEVENDORACCOUNTNUMBER", 
    "DEFAULTPAYMENTTERMSNAME", "ADDRESSLOCATIONID", "ADDRESSLOCATIONROLES", 
    "ADDRESSDESCRIPTION", "ADDRESSCOUNTRYREGIONID", "ADDRESSCITY", "ADDRESSSTATEID", 
    "ADDRESSCOUNTYID", "ADDRESSDISTRICTNAME", "ADDRESSSTREET", "ADDRESSZIPCODE"
  ];
  
  var orgName = roleType === 'middleman_vendor' ? getCompanyName(r.companyCode, refData) : getVal(v.name);
  var alias = roleType === 'middleman_vendor' ? getCompanyName(r.companyCode, refData) : getVal(v.nameAlias || v.name);
  var invAcc = roleType === 'middleman_vendor' ? getVal(r.companyCode) : getVal(v.invoiceAccount);
  
  // DEFAULT VALS
  var site = getVal(v.siteId);
  var warehouse = getVal(v.warehouseId);
  var taxGroup = getVal(v.salesTaxGroup);
  var priceGroup = getVal(v.discountPriceGroupId);
  var currency = getVal(v.currency || r.currency); // <-- Default to Receiver
  
  // OVERRIDE FOR ONCH MIDDLEMAN (Chain of 4)
  if (roleType === 'middleman_vendor') {
    site = 'IC TRANS';
    warehouse = 'IC TRANS';
    taxGroup = 'CH_DISTR';
    // Dynamically map to shipper LE
    priceGroup = 'IC-' + getVal(r.companyCode).toUpperCase();
    currency = getVal(r.currency); // <-- Override to Shipper 
  }
  
  var row = [
    getVal(v.id || r.id), // VENDORACCOUNTNUMBER
    orgName, // VENDORORGANIZATIONNAME
    site, // DEFAULTPURCHASESITEID
    warehouse, // DEFAULTPROCUMENTWAREHOUSEID
    priceGroup, // PRICEVENDORGROUPID
    alias, // VENDORSEARCHNAME
    currency, // CURRENCYCODE
    getVal(v.deliveryMode), // DEFAULTDELIVERYMODEID
    getVal(v.deliveryTerms), // DEFAULTDELIVERYTERMSCODE
    getVal(v.purchaseOrderPoolId || "Bulk"), // DEFAULTPURCHASEORDERPOOLID
    getVal(v.languageId || "en-us"), // LANGUAGEID
    getVal(v.group || "Interco"), // VENDORGROUPID
    getVal(v.partyType || "Organization"), // VENDORPARTYTYPE
    getVal(v.partyNumber), // VENDORPARTYNUMBER
    taxGroup, // SALESTAXGROUPCODE
    invAcc, // INVOICEVENDORACCOUNTNUMBER
    getVal(v.terms || "90"), // DEFAULTPAYMENTTERMSNAME
    "", // ADDRESSLOCATIONID 
    getVal(v.addrPurpose || "Business;Delivery;Invoice"), // ADDRESSLOCATIONROLES
    getVal(v.addrName), // ADDRESSDESCRIPTION
    getVal(v.addrCountry), // ADDRESSCOUNTRYREGIONID
    getVal(v.addrCity), // ADDRESSCITY
    getVal(v.addrState), // ADDRESSSTATEID
    getVal(v.addrCounty), // ADDRESSCOUNTYID
    getVal(v.addrDistrict), // ADDRESSDISTRICTNAME
    getVal(v.addrStreet), // ADDRESSSTREET
    getVal(v.addrZip) // ADDRESSZIPCODE
  ];
  return [headers, row];
}

function buildArray_TradPartnership_Single(r, v, roleType) {
  var headers = [
    "CUSTOMERLEGALENTITYID", "CUSTOMERACCOUNTNUMBER", 
    "VENDORLEGALENTITYID", "VENDORACCOUNTNUMBER", 
    "ISTRADINGPARTNERSHIPACTIVE"
  ];
  var custLe = roleType === 'middleman' ? 'ONCH' : getVal(r.companyCode).toUpperCase();
  var vendLe = roleType === 'sender' ? 'ONCH' : getVal(v.companyCode || r.finAccount).toUpperCase();
  
  return [headers, [custLe, getVal(r.id), vendLe, getVal(r.id), "Yes"]];
}

function buildArray_SalesPolicies_Single(r, v, roleType) {
  var headers = [
    "CUSTOMERLEGALENTITYID", "CUSTOMERACCOUNTNUMBER",
    "ISINTERCOMPAYSALESORDERCREATIONUSINGPRICEDISCOUNTSEARCH",
    "INTERCOMPANYSALESORDERNUMBERINGMETHOD",
    "ISINTERCOMPANYPURCHASEORDERINTERCOMPANYSALESORDERCUSTOMERREFEREN",
    "ISINTERCOMPANYPURCHASEORDERINTERCOMPANYSALESORDERLINEBATCHNUMBER",
    "ISINTERCOMPANYPURCHASEORDERINTERCOMPANYSALESORDERLINESERIALNUMBE",
    "ISINTERCOMPANYPURCHASEORDERINTERCOMPANYSALESORDERRMANUMBERSYNCHR",
    "ISINTERCOMPANYSALESORDERLINEDISCOUNTCHANGEALLOWED",
    "ISINTERCOMPANYSALESORDERLINEPRICECHANGEALLOWED",
    "ISINTERCOMPANYSALESORDERLINEUNITPRICEEQUALCOSTPRICEWHENINVOICEPO",
    "ISINTERCOMPANYSALESORDERORIGINALCUSTOMERSUMMARYUPDATEALLOWED",
    "ISINTERCOMPANYSALESORDERPICKINGLISTAUTOMATICALLYPRINTED",
    "ISINTERCOMPANYVENDORPAYMENTJOURNALAUTOMATICALLYPOSTED",
    "ISORIGINALSALESORDERINVOICEPOSTINGALLOWEDWITHUNPOSTEDINTERCOMPAN",
    "ISINTERCOMPAYSALESORDERCREATIONUSINGPRICEDISCOUNTSEARCHDERIVEDSA"
  ];
  
  var custLe = roleType === 'middleman' ? 'ONCH' : getVal(r.companyCode).toUpperCase();
  
  var row = [
    custLe, getVal(r.id),
    "Yes", // ISINTERCOMPAYSALESORDERCREATIONUSINGPRICEDISCOUNTSEARCH
    "NumberSequence", // INTERCOMPANYSALESORDERNUMBERINGMETHOD
    "Yes", // ISINTERCOMPANYPURCHASEORDERINTERCOMPANYSALESORDERCUSTOMERREFEREN
    "Yes", // ISINTERCOMPANYPURCHASEORDERINTERCOMPANYSALESORDERLINEBATCHNUMBER
    "Yes", // ISINTERCOMPANYPURCHASEORDERINTERCOMPANYSALESORDERLINESERIALNUMBE
    "Yes", // ISINTERCOMPANYPURCHASEORDERINTERCOMPANYSALESORDERRMANUMBERSYNCHR
    "Yes", // ISINTERCOMPANYSALESORDERLINEDISCOUNTCHANGEALLOWED
    "Yes", // ISINTERCOMPANYSALESORDERLINEPRICECHANGEALLOWED
    "No",  // ISINTERCOMPANYSALESORDERLINEUNITPRICEEQUALCOSTPRICEWHENINVOICEPO
    "Yes", // ISINTERCOMPANYSALESORDERORIGINALCUSTOMERSUMMARYUPDATEALLOWED
    "No",  // ISINTERCOMPANYSALESORDERPICKINGLISTAUTOMATICALLYPRINTED
    "No",  // ISINTERCOMPANYVENDORPAYMENTJOURNALAUTOMATICALLYPOSTED
    "Yes", // ISORIGINALSALESORDERINVOICEPOSTINGALLOWEDWITHUNPOSTEDINTERCOMPAN
    "No"   // ISINTERCOMPAYSALESORDERCREATIONUSINGPRICEDISCOUNTSEARCHDERIVEDSA
  ];
  
  return [headers, row];
}

function buildArray_SalesValMappings_Single(r, v, roleType) {
  var headers = [
    "CUSTOMERLEGALENTITYID", "CUSTOMERACCOUNTNUMBER",
    "AGREEMENTCLASSIFICATIONDEFINITION", "CHARGECODEDEFINITION",
    "DELIVERYMODECODEDEFINITION", "DELIVERYTERMSCODEDEFINITION",
    "EXTERNALAGREEMENTCLASSIFICATIONCODE", "EXTERNALCHARGECODE",
    "EXTERNALDELIVERYMODECODE", "EXTERNALDELIVERYTERMSCODE",
    "EXTERNALORDERRETURNDISPOSITIONCODE", "EXTERNALORDERRETURNREASONCODE",
    "ORDERINVENTORYPROFILECODEDEFINITION", "ORDERRETURNDISPOSITIONCODEDEFINITION",
    "ORDERRETURNREASONCODEDEFINITION"
  ];
  
  var custLe = roleType === 'middleman' ? 'ONCH' : getVal(r.companyCode).toUpperCase();
  
  var row = [
    custLe, getVal(r.id),
    "Our", // AGREEMENTCLASSIFICATIONDEFINITION
    "Our", // CHARGECODEDEFINITION
    "Our", // DELIVERYMODECODEDEFINITION
    "Our", // DELIVERYTERMSCODEDEFINITION
    "", "", "", "", "", "", // EXTERNAL mappings left intentionally blank
    "Our", // ORDERINVENTORYPROFILECODEDEFINITION
    "Our", // ORDERRETURNDISPOSITIONCODEDEFINITION
    "Our"  // ORDERRETURNREASONCODEDEFINITION
  ];
  
  return [headers, row];
}

function buildArray_ProcPolicies_Single(r, v, roleType) {
  var headers = [
    "VENDORLEGALENTITYID", "VENDORACCOUNTNUMBER",
    "ISINTERCOMPAYPURCHASEORDERCREATIONUSINGPRICEDISCOUNTSEARCH",
    "ISORIGINALSALESORDERINTERCOMPANYPURCHASEORDERLINEPRICEDISCOUNTSY",
    "FIXEDCHARGEALLOCATIONMETHOD",
    "ISDIRECTDELIVERYINTERCOMPANYPURCHASEORDERINVOICEAUTOMATICALLYPOS",
    "ISDIRECTDELIVERYINTERCOMPANYPURCHASEORDERINVOICEAUTOMATICALLYPRI",
    "ISDIRECTDELIVERYINTERCOMPANYPURCHASEORDERPRODUCTRECEIPTAUTOMATIC",
    "ISDIRECTDELIVERYORIGINALSALESORDERINVOICEAUTOMATICALLYPOSTED",
    "ISDIRECTDELIVERYORIGINALSALESORDERINVOICEAUTOMATICALLYPRINTED",
    "ISDIRECTDELIVERYORIGINALSALESORDERPACKINGSLIPAUTOMATICALLYPRINTE",
    "ISINTERCOMPANYPURCHASEORDERINTERCOMPANYSALESORDERCUSTOMERREFEREN",
    "ISINTERCOMPANYPURCHASEORDERINTERCOMPANYSALESORDERLINEBATCHNUMBER",
    "ISINTERCOMPANYPURCHASEORDERINTERCOMPANYSALESORDERLINESERIALNUMBE",
    "ISINTERCOMPANYPURCHASEORDERINTERCOMPANYSALESORDERRMANUMBERSYNCHR",
    "ISINTERCOMPANYPURCHASEORDERLINEDISCOUNTCHANGEALLOWED",
    "ISINTERCOMPANYPURCHASEORDERLINEPRICECHANGEALLOWED",
    "ISONLYSTOCKEDPRODUCTALLOCATEDFIXEDCHARGE",
    "ISORIGINALSALESORDERINTERCOMPANYPURCHASEORDERCUSTOMERREFERENCESY",
    "ISORIGINALSALESORDERINTERCOMPANYPURCHASEORDERRMANUMBERSYNCHRONIZ",
    "ISINTERCOMPANYPURCHASEAGREEMENTDISCOUNTCHANGEALLOWED",
    "ISINTERCOMPANYPURCHASEAGREEMENTEFFECTIVEONHOLDCHANGEALLOWED",
    "ISINTERCOMPANYPURCHASEAGREEMENTPRICECHANGEALLOWED",
    "ISINTERCOMPANYPURCHASEAGREEMENTVALIDITYPERIODCHANGEALLOWED"
  ];
  
  var vendLe = roleType === 'sender' ? 'ONCH' : getVal(v.companyCode || r.finAccount).toUpperCase();
  
  var row = [
    vendLe, getVal(r.id),
    "No", // ISINTERCOMPAYPURCHASEORDERCREATIONUSINGPRICEDISCOUNTSEARCH
    "Yes", // ISORIGINALSALESORDERINTERCOMPANYPURCHASEORDERLINEPRICEDISCOUNTSY
    "NetAmount", // FIXEDCHARGEALLOCATIONMETHOD
    "No", "No", "No", "No", "No", "No", // Auto-postings & Direct Delivery configs (all No)
    "Yes", // ISINTERCOMPANYPURCHASEORDERINTERCOMPANYSALESORDERCUSTOMERREFEREN
    "Yes", // ISINTERCOMPANYPURCHASEORDERINTERCOMPANYSALESORDERLINEBATCHNUMBER
    "Yes", // ISINTERCOMPANYPURCHASEORDERINTERCOMPANYSALESORDERLINESERIALNUMBE
    "Yes", // ISINTERCOMPANYPURCHASEORDERINTERCOMPANYSALESORDERRMANUMBERSYNCHR
    "Yes", // ISINTERCOMPANYPURCHASEORDERLINEDISCOUNTCHANGEALLOWED
    "Yes", // ISINTERCOMPANYPURCHASEORDERLINEPRICECHANGEALLOWED
    "No",  // ISONLYSTOCKEDPRODUCTALLOCATEDFIXEDCHARGE
    "Yes", // ISORIGINALSALESORDERINTERCOMPANYPURCHASEORDERCUSTOMERREFERENCESY
    "Yes", // ISORIGINALSALESORDERINTERCOMPANYPURCHASEORDERRMANUMBERSYNCHRONIZ
    "Yes", // ISINTERCOMPANYPURCHASEAGREEMENTDISCOUNTCHANGEALLOWED
    "Yes", // ISINTERCOMPANYPURCHASEAGREEMENTEFFECTIVEONHOLDCHANGEALLOWED
    "Yes", // ISINTERCOMPANYPURCHASEAGREEMENTPRICECHANGEALLOWED
    "Yes"  // ISINTERCOMPANYPURCHASEAGREEMENTVALIDITYPERIODCHANGEALLOWED
  ];
  
  return [headers, row];
}

function buildArray_ProcValMappings_Single(r, v, roleType) {
  var headers = [
    "VENDORLEGALENTITYID", "VENDORACCOUNTNUMBER",
    "AGREEMENTCLASSIFICATIONDEFINITION", "CHARGECODEDEFINITION",
    "DELIVERYMODECODEDEFINITION", "DELIVERYTERMSCODEDEFINITION",
    "EXTERNALAGREEMENTCLASSIFICATIONCODE", "EXTERNALCHARGECODE",
    "EXTERNALDELIVERYMODECODE", "EXTERNALDELIVERYTERMSCODE",
    "EXTERNALORDERRETURNDISPOSITIONCODE", "EXTERNALORDERRETURNREASONCODE",
    "ORDERINVENTORYPROFILECODEDEFINITION", "ORDERRETURNDISPOSITIONCODEDEFINITION",
    "ORDERRETURNREASONCODEDEFINITION"
  ];
  
  var vendLe = roleType === 'sender' ? 'ONCH' : getVal(v.companyCode || r.finAccount).toUpperCase();
  
  var row = [
    vendLe, getVal(r.id),
    "Our", // AGREEMENTCLASSIFICATIONDEFINITION
    "Our", // CHARGECODEDEFINITION
    "Our", // DELIVERYMODECODEDEFINITION
    "Our", // DELIVERYTERMSCODEDEFINITION
    "", "", "", "", "", "", // EXTERNAL mappings left intentionally blank
    "Our", // ORDERINVENTORYPROFILECODEDEFINITION
    "Our", // ORDERRETURNDISPOSITIONCODEDEFINITION
    "Our"  // ORDERRETURNREASONCODEDEFINITION
  ];
  
  return [headers, row];
}

function deleteRequest(payload) {
  setEnvironment_(payload.isUat);
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    var custSheet = getRequestsSheet();
    var vendSheet = getRequestsVendorsSheet();
    var cData = custSheet.getDataRange().getValues();
    var cRowIndex = -1;
    for (var i = 1; i < cData.length; i++) {
      if (cData[i][0] == payload.companyCode && cData[i][COL_1] == payload.id) {
        var stage = cData[i][5];
        if (stage !== "In Progress" && stage !== "Open") {
          return { success: false, message: "Only 'In Progress' requests can be deleted." };
        }
        cRowIndex = i + 1;
        break;
      }
    }
    if (cRowIndex === -1) return { success: false, message: "Record not found." };
    custSheet.deleteRow(cRowIndex);
    if (vendSheet.getLastRow() > 1) {
      var vData = vendSheet.getDataRange().getValues();
      for (var j = 1; j < vData.length; j++) {
        if (vData[j][COL_1] == payload.id && vData[j][48] == payload.companyCode) {
          vendSheet.deleteRow(j + 1);
          break;
        }
      }
    }
    return { success: true };
  } catch (e) {
    return { success: false, message: "System busy. Please try again." };
  } finally {
    lock.releaseLock();
  }
}
