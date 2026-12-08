// =====================================================================
// LEGACY API · COMPATIBILITY LAYER
// ---------------------------------------------------------------------
// Every other global function of the original Code.gs, kept with the
// same name, parameters and result so that nothing that may call them
// (editor runs, triggers, other scripts, google.script.run) breaks.
// The page itself does not need any of them. Each one is a one-line
// delegation to the class that now owns the logic.
// =====================================================================

// ---------- Environment & sheets ----------

function getSpreadsheet() {
  return app_().gateway.active();
}

function getRequestsSheet() {
  return app_().gateway.sheet(APP_CONFIG.sheets.customers);
}

function getRequestsVendorsSheet() {
  return app_().gateway.sheet(APP_CONFIG.sheets.vendors);
}

function setEnvironment_(isUat) {
  app_().environment.apply(isUat);
}

function normCo_(code) {
  return app_().environment.normalizeCompanyCode(code);
}

function getAppUrl_() {
  return app_().appUrl.url();
}

function logUserAccessToExternalSheet() {
  app_().accessLog.logAppOpened();
}

// ---------- E-mail ----------

function sendEmailNotification(to, subject, bodyContent, details) {
  return app_().notifier.send(to, subject, bodyContent, details);
}

function checkAndNotifyIfFullyValidatedFast(custRow, vendRow) {
  return app_().fullValidation.notifyIfFullyValidated(custRow, vendRow);
}

// ---------- Workflow rules ----------

function isVal(val) {
  return Values.isVal(val);
}

function getVal(val) {
  return Values.getVal(val);
}

function evaluateStage(rec, activeCustomerKeys, activeVendorKeys) {
  return StageEvaluator.evaluate(rec, KeyLookup.from(activeCustomerKeys), KeyLookup.from(activeVendorKeys));
}

function getActiveEntityKeys(sheetName) {
  return app_().masterData.activeKeys(sheetName);
}

// ---------- Reference data ----------

function buildReferenceData_() {
  return app_().referenceData.build();
}

function buildUatReferenceData_() {
  return app_().referenceData.buildUat();
}

function readCompanyNames_(ss) {
  return app_().referenceData.readCompanyNames(ss);
}

function readSitesWarehouses_(ss) {
  return app_().referenceData.readSitesWarehouses(ss);
}

// ---------- DMF builders ----------

function getCompanyName(code, refData) {
  return new CompanyDirectory(refData).nameOf(code);
}

function buildAllProjects(records, refData) {
  return DmfProjectBuilder.build(records, refData);
}

function buildArray_CustomersV3_Single(r, v, roleType, refData) {
  return DmfEntityBuilders.customersV3(r, v, roleType, refData);
}

function buildArray_VendorsV2_Single(r, v, roleType, refData) {
  return DmfEntityBuilders.vendorsV2(r, v, roleType, refData);
}

function buildArray_TradPartnership_Single(r, v, roleType) {
  return DmfEntityBuilders.tradingPartnership(r, v, roleType);
}

function buildArray_SalesPolicies_Single(r, v, roleType) {
  return DmfEntityBuilders.salesPolicies(r, v, roleType);
}

function buildArray_SalesValMappings_Single(r, v, roleType) {
  return DmfEntityBuilders.salesValueMappings(r, v, roleType);
}

function buildArray_ProcPolicies_Single(r, v, roleType) {
  return DmfEntityBuilders.procurementPolicies(r, v, roleType);
}

function buildArray_ProcValMappings_Single(r, v, roleType) {
  return DmfEntityBuilders.procurementValueMappings(r, v, roleType);
}
