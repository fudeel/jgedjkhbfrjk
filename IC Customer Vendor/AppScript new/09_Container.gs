// =====================================================================
// 09 · COMPOSITION ROOT
// ---------------------------------------------------------------------
// Wires every class together (dependency injection by constructor).
// One container is created lazily per server execution: Apps Script
// starts each google.script.run call in a fresh runtime, so nothing
// leaks between users or calls.
// =====================================================================

/** Renders the single-page web app. */
class WebAppRenderer {
  /** @param {boolean} startInUat opened with ?env=uat */
  render(startInUat) {
    var template = HtmlService.createTemplateFromFile(APP_CONFIG.web.templateFile);
    template.initialEnv = startInUat ? 'UAT' : 'PROD';
    template.clientBundle = WebAppRenderer.clientBundle();
    return template.evaluate()
      .setTitle(APP_CONFIG.web.title)
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  /** The browser code, split over several HTML files, concatenated in load order. */
  static clientBundle() {
    return CLIENT_FILES.map(function(file) {
      return HtmlService.createHtmlOutputFromFile(file).getContent();
    }).join('\n');
  }
}

/** Browser script files, in the order they must load (see the client/ folder). */
const CLIENT_FILES = Object.freeze([
  'client_01_Core',
  'client_02_State',
  'client_03_Reference',
  'client_04_Dashboard',
  'client_05_MasterData',
  'client_06_EditModal',
  'client_07_Workflow',
  'client_08_DmfExport',
  'client_09_DmfImport',
  'client_10_NewRequest',
  'client_11_App'
]);

class AppContainer {
  constructor() {
    // Infrastructure
    this.environment = new Environment();
    this.gateway = new SpreadsheetGateway(this.environment);
    this.session = new SessionUser();
    this.locks = new LockRunner(APP_CONFIG.lockTimeoutMs);
    this.appUrl = new AppUrlProvider(this.environment);
    this.notifier = new EmailNotifier(this.environment);

    // Repositories
    this.requests = new RequestRepository(this.gateway);
    this.masterData = new MasterDataRepository(this.gateway);
    this.referenceData = new ReferenceDataRepository(this.gateway, this.environment);
    this.duplicates = new DuplicateChecker(this.gateway, this.environment, this.masterData);
    this.accessLogRepository = new AccessLogRepository(this.gateway);

    // Use cases
    this.webApp = new WebAppRenderer();
    this.accessLog = new AccessLogService(this.environment, this.accessLogRepository, this.session);
    this.requestQuery = new RequestQueryService(this.environment, this.requests, this.masterData);
    this.validatorReminders = new ValidatorReminderService(this.requestQuery, this.notifier, this.appUrl, this.locks);
    this.drafts = new DraftRequestService(this.environment, this.requests, this.duplicates, this.session, this.locks);
    this.imports = new RequestImportService(this.environment, this.requests, this.duplicates, this.referenceData, this.session, this.locks);
    this.stageData = new StageDataService(this.environment, this.requests, this.session, this.locks);
    this.apfTickets = new ApfTicketService(this.requests, this.locks);
    this.deletions = new RequestDeletionService(this.requests, this.locks);
    this.fullValidation = new FullValidationNotifier(this.notifier, this.appUrl);
    this.validationSubmission = new ValidationSubmissionService(this.environment, this.requests, this.stageData, this.notifier, this.appUrl, this.locks);
    this.validationToggle = new ValidationToggleService(this.requests, this.session, this.fullValidation, this.locks);
    this.assignments = new AssignmentService(this.requests, this.session, this.notifier, this.appUrl, this.locks);
    this.dmfExport = new DmfExportService(this.requestQuery, this.referenceData);
  }
}

var appContainer_ = null;

/** The container of the current execution. */
function app_() {
  if (!appContainer_) appContainer_ = new AppContainer();
  return appContainer_;
}
