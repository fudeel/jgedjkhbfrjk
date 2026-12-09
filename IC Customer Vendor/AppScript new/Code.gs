// =====================================================================
// CODE · PUBLIC API
// ---------------------------------------------------------------------
// The web-app entry point and every function the browser calls through
// google.script.run. Names, parameters and return values are exactly
// those of the original Code.gs, so the page works unchanged. Each
// function only selects the environment and delegates to a service.
// =====================================================================

function doGet(e) {
  var startInUat = !!(e && e.parameter && String(e.parameter.env).toLowerCase() === 'uat');
  var app = app_();
  app.environment.apply(startInUat);
  app.accessLog.logAppOpened();
  return app.webApp.render(startInUat);
}

function getCurrentUser() {
  return app_().session.email();
}

function logEnvironmentSwitch(isUat) {
  app_().accessLog.logEnvironmentSwitch(isUat);
}

// ---------- Reference & master data ----------

function getReferenceData(isUat) {
  var app = app_();
  app.environment.apply(isUat);
  return app.referenceData.build();
}

function getActiveMasterCustomers() {
  return app_().masterData.customers();
}

function getActiveMasterVendors() {
  return app_().masterData.vendors();
}

function checkCustomerExists(companyCode, customerCode, isUat) {
  var app = app_();
  app.environment.apply(isUat);
  return app.duplicates.check(companyCode, customerCode);
}

// ---------- Requests ----------

function getRequests(isUat) {
  var app = app_();
  app.environment.apply(isUat);
  return app.requestQuery.list();
}

function createRequest(formData) {
  var app = app_();
  app.environment.apply(formData.isUat);
  return app.drafts.create(formData);
}

function importRichDmfRequests(payloadArray, isUat) {
  var app = app_();
  app.environment.apply(isUat);
  return app.imports.importRichDmf(payloadArray);
}

function importBatchRequests(payloadArray, isUat) {
  var app = app_();
  app.environment.apply(isUat);
  return app.imports.importBatch(payloadArray);
}

function saveStageData(payload) {
  var app = app_();
  app.environment.apply(payload.isUat);
  return app.stageData.save(payload);
}

function saveApfTicket(companyCode, id, apfTicket, isUat) {
  var app = app_();
  app.environment.apply(isUat);
  return app.apfTickets.save(companyCode, id, apfTicket);
}

function deleteRequest(payload) {
  var app = app_();
  app.environment.apply(payload.isUat);
  return app.deletions.delete(payload);
}

// ---------- Validation workflow ----------

function remindPendingValidators(payload) {
  var app = app_();
  app.environment.apply(payload.isUat);
  return app.validatorReminders.send(payload.companyCode, payload.id);
}

function triggerValidatorEmails(payload) {
  var app = app_();
  app.environment.apply(payload.isUat);
  return app.validationSubmission.submit(payload);
}

function saveAndTriggerValidation(payload) {
  var app = app_();
  app.environment.apply(payload.isUat);
  return app.validationSubmission.saveAndSubmit(payload);
}

function toggleDepartmentValidation(payload) {
  var app = app_();
  app.environment.apply(payload.isUat);
  return app.validationToggle.toggle(payload);
}

function reassignDepartment(payload) {
  var app = app_();
  app.environment.apply(payload.isUat);
  return app.assignments.reassign(payload);
}

// ---------- DMF export ----------

function generateDmfCsv(isUat) {
  var app = app_();
  app.environment.apply(isUat);
  return app.dmfExport.exportAll();
}

function generateSingleDmfCsv(companyCode, id, isUat) {
  var app = app_();
  app.environment.apply(isUat);
  return app.dmfExport.exportOne(companyCode, id);
}

function generateSelectedDmfCsv(selectedItems, isUat) {
  var app = app_();
  app.environment.apply(isUat);
  return app.dmfExport.exportSelected(selectedItems);
}
