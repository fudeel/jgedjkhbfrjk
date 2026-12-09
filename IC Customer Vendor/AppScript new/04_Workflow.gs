// =====================================================================
// 04 · WORKFLOW RULES
// ---------------------------------------------------------------------
// Pure business rules: which sections are complete, which departments
// are still pending and which stage a request is in. No I/O here.
// =====================================================================

/**
 * Server-side completeness rules per section (the fields that must hold a value).
 * A section that has been validated always counts as complete.
 */
const SECTION_RULES = Object.freeze({
  customer: Object.freeze({
    req: { validatedBy: 'req_validated_by', required: ['addrCountry', 'addrStreet', 'addrCity'] },
    sc: { validatedBy: 'sc_validated_by', required: ['companyCode', 'name', 'deliveryMode', 'deliveryTerms', 'siteId', 'warehouseId', 'discountPriceGroupId', 'languageId', 'partyType', 'sunTAFReleaseThreshold', 'sunTAFReleaseThreshMethod'] },
    tax: { validatedBy: 'tax_validated_by', required: ['salesTaxGroup'] },
    fin: { validatedBy: 'fin_validated_by', required: ['finAccount', 'terms', 'invoiceAccount', 'currency', 'costCenter'] }
  }),
  vendor: Object.freeze({
    req: { validatedBy: 'req_validated_by', required: ['addrCountry', 'addrStreet', 'addrCity'] },
    sc: { validatedBy: 'sc_validated_by', required: ['companyCode', 'name', 'siteId', 'warehouseId', 'deliveryMode', 'deliveryTerms', 'languageId', 'partyType', 'purchaseOrderPoolId'] },
    tax: { validatedBy: 'tax_validated_by', required: [] }, // vendor tax section is always complete
    fin: { validatedBy: 'fin_validated_by', required: ['invoiceAccount', 'costCenter', 'currency', 'terms', 'vendorAccount'] }
  })
});

/** Order in which sections are listed (also the order of pending-action badges). */
const SECTION_ORDER = Object.freeze([
  { key: 'req', label: 'Req' },
  { key: 'sc', label: 'SC' },
  { key: 'tax', label: 'Tax' },
  { key: 'fin', label: 'Fin' }
]);

/** Section completeness and validation state of one side (customer or vendor). */
class SectionStatus {
  /** @param {Object} entity customer record or vendorData  @param {Object} rules SECTION_RULES.customer|vendor */
  constructor(entity, rules) {
    this.entity = entity || {};
    this.rules = rules;
  }

  isValidated(sectionKey) {
    return Values.isFilled(this.entity[this.rules[sectionKey].validatedBy]);
  }

  isAssigned(sectionKey) {
    return Values.isFilled(this.entity[sectionKey + '_assignee']);
  }

  isComplete(sectionKey) {
    if (this.isValidated(sectionKey)) return true;
    var entity = this.entity;
    return this.rules[sectionKey].required.every(function(field) { return Values.isVal(entity[field]); });
  }
}

/** Departments still to validate, e.g. ["Cust-Req", "Cust-SC", ..., "Vend-Fin"]. */
class PendingActionsCalculator {
  static calculate(rec) {
    var pending = [];
    var sides = [{ prefix: 'Cust', entity: rec, rules: SECTION_RULES.customer },
                 { prefix: 'Vend', entity: rec.vendorData || {}, rules: SECTION_RULES.vendor }];
    sides.forEach(function(side) {
      SECTION_ORDER.forEach(function(section) {
        var value = side.entity[side.rules[section.key].validatedBy];
        if (String(value || "").trim() === "") pending.push(side.prefix + '-' + section.label);
      });
    });
    return pending;
  }
}

/** Saved assignments that still have an actionable customer or vendor section. */
class ValidatorReminderPlan {
  static forRequest(rec) {
    if (rec.stage !== STAGES.IN_PROGRESS && rec.stage !== STAGES.PENDING_VALIDATION) return [];
    const names = { sc: 'Supply Chain', tax: 'Tax', fin: 'Finance' };
    const tasks = [];
    SECTION_ORDER.forEach(({ key, label }) => {
      if (!names[key]) return;
      const field = key + '_assignee';
      const email = String(rec[field] || '').trim() || String(rec.vendorData[field] || '').trim();
      const sides = [];
      if (rec.pendingActions.includes('Cust-' + label)) sides.push('Customer');
      if (rec.pendingActions.includes('Vend-' + label)) sides.push('Vendor');
      if (email && sides.length) tasks.push({ department: names[key], email, sides });
    });
    return tasks;
  }
}

/** Derives the workflow stage of a request and its completion percentage. */
class StageEvaluator {
  /**
   * @param {Object} rec request record (with vendorData); rec.completionPct is set as a side effect
   * @param {{has: function(string): boolean}|undefined} activeCustomerKeys keys from Master_Customers
   * @param {{has: function(string): boolean}|undefined} activeVendorKeys keys from Master_Vendors
   * @return {string} the stage label
   */
  static evaluate(rec, activeCustomerKeys, activeVendorKeys) {
    if (StageEvaluator.isActivated(rec, activeCustomerKeys, activeVendorKeys)) {
      return STAGES.ACTIVATED;
    }

    var customer = new SectionStatus(rec, SECTION_RULES.customer);
    var vendor = new SectionStatus(rec.vendorData || {}, SECTION_RULES.vendor);
    var completedCount = 0;
    var allValidated = true;
    [customer, vendor].forEach(function(side) {
      SECTION_ORDER.forEach(function(section) {
        if (side.isComplete(section.key)) completedCount++;
        if (!side.isValidated(section.key)) allValidated = false;
      });
    });
    rec.completionPct = Math.round((completedCount / 8) * 100);

    if (allValidated) {
      if (rec.apfTicket && String(rec.apfTicket).trim() !== "") return STAGES.PENDING_ACTIVATION;
      return STAGES.FULLY_VALIDATED;
    }

    // Auto-promote to Pending Validation as soon as it hits 100% completion (8 out of 8)
    if (completedCount === 8) return STAGES.PENDING_VALIDATION;

    if (rec.stage === STAGES.FULLY_VALIDATED) return rec.stage;

    if (StageEvaluator.hasValidatorHandoff(customer, vendor)) return STAGES.PENDING_VALIDATION;

    // Fallback if not 100% complete
    return STAGES.IN_PROGRESS;
  }

  /** Both requestor sign-offs and all three assignments survive edits and dashboard refreshes. */
  static hasValidatorHandoff(customer, vendor) {
    return customer.isValidated('req') && vendor.isValidated('req') &&
      ['sc', 'tax', 'fin'].every(key => customer.isAssigned(key) || vendor.isAssigned(key));
  }

  /** Activated once D365 master data (via BigQuery) holds the customer and the vendor (and ONCH's pair for Chain of 4). */
  static isActivated(rec, activeCustomerKeys, activeVendorKeys) {
    if (!(activeCustomerKeys && activeVendorKeys)) return false;
    var vend = rec.vendorData || {};
    var id = String(rec.id).toUpperCase();
    var customerKey = `${String(rec.companyCode).toUpperCase()}_${id}`;
    var vendorKey = `${String(vend.companyCode || rec.finAccount).toUpperCase()}_${id}`;
    var onchKey = `${LEGAL_ENTITIES.MIDDLEMAN}_${id}`;

    if (ChainRules.isChainOf4ForStage(rec)) {
      return activeCustomerKeys.has(customerKey) && activeCustomerKeys.has(onchKey) &&
             activeVendorKeys.has(vendorKey) && activeVendorKeys.has(onchKey);
    }
    return activeCustomerKeys.has(customerKey) && activeVendorKeys.has(vendorKey);
  }
}

/** Wraps an array of keys so it can be passed where a Set-like lookup is expected. */
class KeyLookup {
  static from(keys) {
    if (!keys) return keys;
    if (typeof keys.has === 'function') return keys;
    return { has: function(key) { return keys.includes(key); } };
  }
}
