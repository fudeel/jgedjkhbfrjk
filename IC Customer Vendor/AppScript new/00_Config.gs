// =====================================================================
// 00 · CONFIGURATION
// ---------------------------------------------------------------------
// Single source of truth for IDs, tab names, stage labels, column
// positions and business defaults. This file only declares frozen
// constants and never calls into other files while it loads, so the
// order of files in the Apps Script project does not matter.
// =====================================================================

const APP_CONFIG = Object.freeze({
  spreadsheets: Object.freeze({
    prod: '1eazNAwkvC9gCcu-rlVAepQyQUyFbH_qIkt1zB3nA0wE',
    uat: '15P84QIu1GYCCxpWuG5HGBvEPHK5Ze2ZaD61ZcL5JQJk', // UAT - Vendor & Customer Onboarding DB
    accessLog: '1tcEpKL23SJvc9642LtcThpO8fWRtN7lylubK74_C50o'
  }),
  sheets: Object.freeze({
    customers: 'Requests_Customers',
    vendors: 'Requests_Vendors',
    masterCustomers: 'Master_Customers',
    masterVendors: 'Master_Vendors',
    accessLogs: 'Access_Logs',
    currencies: 'Ref_Currencies',
    costCenters: 'Ref_Dropdowns',
    companyCodes: 'Ref_CompanyCodeMapping',
    paymentTerms: 'Ref_Payment_Terms',
    sitesWarehouses: 'Ref_Sites_Warehouses',
    icRelationships: 'Ref_IC_Relationships',
    deliveryModes: 'Ref_Delivery_Modes',
    salesTaxGroups: 'Ref_Sales_Tax_Groups',
    forecastChannels: 'Ref_Forecast_Channels',
    priceGroups: 'Ref_Price_Groups'
  }),
  web: Object.freeze({
    templateFile: 'Index',
    title: 'Intercompany Onboarding Portal'
  }),
  lockTimeoutMs: 15000,
  fallbackUserEmail: 'system.user@company.com',
  requestRowWidth: 53
});

/** Workflow stage labels exactly as stored in column F of the request tabs. */
const STAGES = Object.freeze({
  OPEN: 'Open',
  IN_PROGRESS: 'In Progress',
  PENDING_VALIDATION: 'Pending Validation',
  FULLY_VALIDATED: 'Fully Validated',
  PENDING_ACTIVATION: 'Pending Activation in D365',
  ACTIVATED: 'Activated in D365'
});

/** Stages from which DMF files may be exported. */
const EXPORTABLE_STAGES = Object.freeze([
  STAGES.FULLY_VALIDATED, STAGES.PENDING_ACTIVATION, STAGES.ACTIVATED
]);

/** Business defaults used when drafts are created, rows are imported or values are missing. */
const DEFAULTS = Object.freeze({
  addressPurpose: 'Business;Delivery;Invoice',
  languageId: 'en-us',
  partyType: 'Organization',
  customerGroup: 'InterCo',
  vendorGroup: 'Interco',
  paymentTerms: '90',
  taxExempt: 'No',
  customerCostCenter: 'HQTR_GL_SAL',
  vendorCostCenter: 'HQTR_GL_FIN',
  mgmtCountry: 'GL',
  salesChannel: 'HQTR',
  thresholdMethod: 'Quantity',
  purchaseOrderPool: 'Bulk',
  hsoOscaEnabled: 'No',
  customerType: 'Customer',
  vendorType: 'Vendor'
});

/** Legal-entity codes with a special meaning in the IC process. */
const LEGAL_ENTITIES = Object.freeze({
  MIDDLEMAN: 'ONCH',     // sits in the middle of every Chain of 4
  OFFSET_ACCOUNT: 'ONAG' // legacy code Finance keeps for invoice / account codes
});

/**
 * Zero-based column positions of the Requests_Customers / Requests_Vendors tabs
 * (both tabs share the same 53-column layout).
 * Where a column has a different meaning on the vendor tab, an alias is provided.
 */
const COL = Object.freeze({
  COMPANY: 0,
  IC_CODE: 1,
  NAME: 2,
  NAME_ALIAS: 3,
  ENTITY_TYPE: 4,
  STAGE: 5,
  UPDATED_BY: 6,
  ADDR_NAME: 7,
  ADDR_PURPOSE: 8,
  ADDR_COUNTRY: 9,
  ADDR_ZIP: 10,
  ADDR_STREET: 11,
  ADDR_CITY: 12,
  ADDR_STATE: 13,
  ADDR_COUNTY: 14,
  ADDR_DISTRICT: 15,
  DELIVERY_MODE: 16,
  DELIVERY_TERMS: 17,
  SITE: 18,
  WAREHOUSE: 19,
  LANGUAGE: 20,
  PARTY_TYPE: 21,
  GROUP_ID: 22,
  PRICE_GROUP: 23,
  PARTY_NUMBER: 24,
  FORECAST_CHANNEL: 25,  // customer tab
  PO_POOL: 25,           // vendor tab
  RELEASE_THRESHOLD: 26, // customer tab
  HSO_OSCA: 26,          // vendor tab
  THRESHOLD_METHOD: 27,
  SALES_TAX_GROUP: 28,
  TAX_ID: 29,
  TAX_EXEMPT: 30,
  CURRENCY: 31,
  TERMS: 32,
  COST_CENTER: 33,
  MGMT_COUNTRY: 34,
  SALES_CHANNEL: 35,
  ACCOUNT: 36,           // customer: Account Code · vendor: Vendor Account
  INVOICE_ACCOUNT: 37,
  EXCLUDE_CREDIT: 38,
  SC_ASSIGNEE: 39,
  TAX_ASSIGNEE: 40,
  FIN_ASSIGNEE: 41,
  REQ_VALIDATED_BY: 42,
  SC_VALIDATED_BY: 43,
  TAX_VALIDATED_BY: 44,
  FIN_VALIDATED_BY: 45,
  DMF_URL: 46,
  INTERNAL_GROUP: 47,
  COUNTERPART_COMPANY: 48,
  CREATED_BY: 49,
  CREATION_DATE: 50,
  LAST_UPDATE: 51,
  APF_TICKET: 52
});

/** Departments that sign off a request and the columns that hold their data. */
const DEPARTMENTS = Object.freeze({
  'requestor': Object.freeze({ validatedByCol: COL.REQ_VALIDATED_BY, assigneeCol: null }),
  'supply-chain': Object.freeze({ validatedByCol: COL.SC_VALIDATED_BY, assigneeCol: COL.SC_ASSIGNEE }),
  'tax': Object.freeze({ validatedByCol: COL.TAX_VALIDATED_BY, assigneeCol: COL.TAX_ASSIGNEE }),
  'finance': Object.freeze({ validatedByCol: COL.FIN_VALIDATED_BY, assigneeCol: COL.FIN_ASSIGNEE })
});

/** Roles allowed to write each group of fields when a record is saved. */
const ROLE_PERMISSIONS = Object.freeze({
  supplyChainFields: Object.freeze(['supply-chain', 'all', 'validator', 'requestor']),
  requestorFields: Object.freeze(['requestor', 'all', 'validator']),
  taxFields: Object.freeze(['tax', 'all', 'validator', 'requestor']),
  financeFields: Object.freeze(['finance', 'all', 'validator', 'requestor'])
});

/** IC-code segments that stand for ONCH instead of a site (shipper "VEN", receiver "DST"). */
const IC_CODE_SEGMENTS = Object.freeze({
  VENDOR_SENDER: 'VEN',
  DISTRIBUTOR_RECEIVER: 'DST'
});

/** Site codes used in IC naming that differ from the D365 site id (ONUK: SOU in IC codes, GBR in D365). */
const SITE_ALIASES = Object.freeze({
  SOU: 'GBR'
});

/** Fixed values of the ONCH middleman customer/vendor generated for Chain of 4. */
const MIDDLEMAN_DMF_VALUES = Object.freeze({
  site: 'IC TRANS',
  warehouse: 'IC TRANS',
  salesTaxGroup: 'CH_DISTR',
  priceGroupPrefix: 'IC-'
});

/** Allowed recipient domains for portal notifications. */
const CORPORATE_EMAIL_PATTERN = /^[^\s@,;<>]+@(?:on\.com|on-running\.com)$/i;

/** Accepted APF ticket input: "APF-123" or a ".../browse/APF-123" link. */
const APF_TICKET_PATTERN = /^(?:https?:\/\/[^\s]+\/browse\/)?(APF-\d+)$/i;
