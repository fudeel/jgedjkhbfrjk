// =====================================================================
// 02 · REQUEST SCHEMA
// ---------------------------------------------------------------------
// Converts request-tab rows into the record objects the client uses and
// builds new rows (draft, rich DMF import, plain batch import).
// =====================================================================

/** Maps a Requests_Customers / Requests_Vendors row to the record shape sent to the browser. */
class RequestRecordMapper {
  /** Customer row → request record (without vendorData, pendingActions, completionPct). */
  static toCustomerRecord(row) {
    return {
      companyCode: row[COL.COMPANY] || "", id: row[COL.IC_CODE] || "", name: row[COL.NAME] || "", nameAlias: row[COL.NAME_ALIAS] || "",
      type: row[COL.ENTITY_TYPE] || DEFAULTS.customerType, stage: row[COL.STAGE] || STAGES.OPEN, updatedBy: row[COL.UPDATED_BY] || "", addrName: row[COL.ADDR_NAME] || "",
      addrPurpose: row[COL.ADDR_PURPOSE] || DEFAULTS.addressPurpose, addrCountry: row[COL.ADDR_COUNTRY] || "", addrZip: row[COL.ADDR_ZIP] || "",
      addrStreet: row[COL.ADDR_STREET] || "", addrCity: row[COL.ADDR_CITY] || "", addrState: row[COL.ADDR_STATE] || "", addrCounty: row[COL.ADDR_COUNTY] || "",
      addrDistrict: row[COL.ADDR_DISTRICT] || "", deliveryMode: row[COL.DELIVERY_MODE] || "", deliveryTerms: row[COL.DELIVERY_TERMS] || "", siteId: row[COL.SITE] || "",
      warehouseId: row[COL.WAREHOUSE] || "", languageId: row[COL.LANGUAGE] || DEFAULTS.languageId, partyType: row[COL.PARTY_TYPE] || DEFAULTS.partyType,
      customerGroupId: row[COL.GROUP_ID] || DEFAULTS.customerGroup, discountPriceGroupId: row[COL.PRICE_GROUP] || "", partyNumber: row[COL.PARTY_NUMBER] || "",
      sunTAFForecastChannelId: row[COL.FORECAST_CHANNEL] || "", sunTAFReleaseThreshold: row[COL.RELEASE_THRESHOLD] || "", sunTAFReleaseThreshMethod: row[COL.THRESHOLD_METHOD] || "",
      salesTaxGroup: row[COL.SALES_TAX_GROUP] || "", taxId: row[COL.TAX_ID] || "", taxExempt: row[COL.TAX_EXEMPT] || DEFAULTS.taxExempt, currency: row[COL.CURRENCY] || "",
      terms: row[COL.TERMS] || DEFAULTS.paymentTerms, costCenter: row[COL.COST_CENTER] || DEFAULTS.customerCostCenter, mgmtCountry: row[COL.MGMT_COUNTRY] || DEFAULTS.mgmtCountry,
      salesChannel: row[COL.SALES_CHANNEL] || DEFAULTS.salesChannel, finAccount: row[COL.ACCOUNT] || "", invoiceAccount: row[COL.INVOICE_ACCOUNT] || "",
      excludeCredit: row[COL.EXCLUDE_CREDIT] === true || row[COL.EXCLUDE_CREDIT] === "TRUE", sc_assignee: row[COL.SC_ASSIGNEE] || "", tax_assignee: row[COL.TAX_ASSIGNEE] || "",
      fin_assignee: row[COL.FIN_ASSIGNEE] || "", req_validated_by: row[COL.REQ_VALIDATED_BY] || "", sc_validated_by: row[COL.SC_VALIDATED_BY] || "",
      tax_validated_by: row[COL.TAX_VALIDATED_BY] || "", fin_validated_by: row[COL.FIN_VALIDATED_BY] || "", dmfUrl: row[COL.DMF_URL] || "", group: row[COL.INTERNAL_GROUP] || DEFAULTS.customerGroup,
      vendorCompanyCode: row[COL.COUNTERPART_COMPANY] || row[COL.ACCOUNT] || "", createdBy: row[COL.CREATED_BY] || row[COL.UPDATED_BY] || "",
      creationDate: Values.toEpoch(row[COL.CREATION_DATE]), lastUpdateDate: Values.toEpoch(row[COL.LAST_UPDATE]),
      apfTicket: row[COL.APF_TICKET] || ""
    };
  }

  /** Vendor row → the record's vendorData object ({} when there is no vendor row). */
  static toVendorData(vRow) {
    if (!vRow) return {};
    return {
      companyCode: vRow[COL.COMPANY] || "", id: vRow[COL.IC_CODE] || "", name: vRow[COL.NAME] || "", nameAlias: vRow[COL.NAME_ALIAS] || "",
      type: vRow[COL.ENTITY_TYPE] || DEFAULTS.vendorType, stage: vRow[COL.STAGE] || STAGES.OPEN, updatedBy: vRow[COL.UPDATED_BY] || "", addrName: vRow[COL.ADDR_NAME] || "",
      addrPurpose: vRow[COL.ADDR_PURPOSE] || DEFAULTS.addressPurpose, addrCountry: vRow[COL.ADDR_COUNTRY] || "", addrZip: vRow[COL.ADDR_ZIP] || "",
      addrStreet: vRow[COL.ADDR_STREET] || "", addrCity: vRow[COL.ADDR_CITY] || "", addrState: vRow[COL.ADDR_STATE] || "", addrCounty: vRow[COL.ADDR_COUNTY] || "",
      addrDistrict: vRow[COL.ADDR_DISTRICT] || "", deliveryMode: vRow[COL.DELIVERY_MODE] || "", deliveryTerms: vRow[COL.DELIVERY_TERMS] || "", siteId: vRow[COL.SITE] || "",
      warehouseId: vRow[COL.WAREHOUSE] || "", languageId: vRow[COL.LANGUAGE] || DEFAULTS.languageId, partyType: vRow[COL.PARTY_TYPE] || DEFAULTS.partyType,
      group: vRow[COL.GROUP_ID] || vRow[COL.INTERNAL_GROUP] || DEFAULTS.vendorGroup, discountPriceGroupId: vRow[COL.PRICE_GROUP] || "", partyNumber: vRow[COL.PARTY_NUMBER] || "",
      purchaseOrderPoolId: vRow[COL.PO_POOL] || DEFAULTS.purchaseOrderPool, hsoOscaEnabled: vRow[COL.HSO_OSCA] || DEFAULTS.hsoOscaEnabled, salesTaxGroup: vRow[COL.SALES_TAX_GROUP] || "",
      taxId: vRow[COL.TAX_ID] || "", currency: vRow[COL.CURRENCY] || "", terms: vRow[COL.TERMS] || DEFAULTS.paymentTerms, costCenter: vRow[COL.COST_CENTER] || DEFAULTS.vendorCostCenter,
      mgmtCountry: vRow[COL.MGMT_COUNTRY] || DEFAULTS.mgmtCountry, salesChannel: vRow[COL.SALES_CHANNEL] || DEFAULTS.salesChannel, vendorAccount: vRow[COL.ACCOUNT] || "",
      invoiceAccount: vRow[COL.INVOICE_ACCOUNT] || "", sc_assignee: vRow[COL.SC_ASSIGNEE] || "", tax_assignee: vRow[COL.TAX_ASSIGNEE] || "", fin_assignee: vRow[COL.FIN_ASSIGNEE] || "",
      req_validated_by: vRow[COL.REQ_VALIDATED_BY] || "", sc_validated_by: vRow[COL.SC_VALIDATED_BY] || "", tax_validated_by: vRow[COL.TAX_VALIDATED_BY] || "",
      fin_validated_by: vRow[COL.FIN_VALIDATED_BY] || "", dmfUrl: vRow[COL.DMF_URL] || "", vendorCompanyCode: vRow[COL.COUNTERPART_COMPANY] || vRow[COL.ACCOUNT] || "",
      createdBy: vRow[COL.CREATED_BY] || vRow[COL.UPDATED_BY] || "", creationDate: Values.toEpoch(vRow[COL.CREATION_DATE]),
      lastUpdateDate: Values.toEpoch(vRow[COL.LAST_UPDATE]), apfTicket: vRow[COL.APF_TICKET] || ""
    };
  }
}

/** Fluent builder for a blank 53-column request row. */
class RequestRowBuilder {
  constructor() {
    this.row = Array(APP_CONFIG.requestRowWidth).fill("");
  }

  set(col, value) {
    this.row[col] = value;
    return this;
  }

  /** Writes the fields every new row gets: identity, type, stage, audit trail. */
  identity(companyCode, icCode, entityType, user, timestamp) {
    return this.set(COL.COMPANY, companyCode)
      .set(COL.IC_CODE, icCode)
      .set(COL.ENTITY_TYPE, entityType)
      .set(COL.STAGE, STAGES.IN_PROGRESS)
      .set(COL.UPDATED_BY, user)
      .set(COL.ADDR_PURPOSE, DEFAULTS.addressPurpose)
      .set(COL.CREATED_BY, user)
      .set(COL.CREATION_DATE, timestamp)
      .set(COL.LAST_UPDATE, timestamp);
  }

  /** Finance dimension defaults (cost center, mgmt country, sales channel). */
  dimensions(costCenter) {
    return this.set(COL.COST_CENTER, costCenter)
      .set(COL.MGMT_COUNTRY, DEFAULTS.mgmtCountry)
      .set(COL.SALES_CHANNEL, DEFAULTS.salesChannel);
  }

  /** Copies an address object ({addrName, addrCountry, ...}) into the row. */
  address(addr) {
    return this.set(COL.ADDR_NAME, addr.addrName || "")
      .set(COL.ADDR_COUNTRY, addr.addrCountry || "")
      .set(COL.ADDR_ZIP, addr.addrZip || "")
      .set(COL.ADDR_STREET, addr.addrStreet || "")
      .set(COL.ADDR_CITY, addr.addrCity || "")
      .set(COL.ADDR_STATE, addr.addrState || "")
      .set(COL.ADDR_COUNTY, addr.addrCounty || "")
      .set(COL.ADDR_DISTRICT, addr.addrDistrict || "");
  }

  build() {
    return this.row;
  }
}

/** Rows written by "Create Draft" (New IC Relationship modal). */
class DraftRowFactory {
  /**
   * @param {Object} formData client payload ({id, custName, vendName, ...})
   * @param {string} coCust  normalised shipping company
   * @param {string} coVend  normalised receiving company
   */
  static customerRow(formData, coCust, coVend, isChainOf4, user, newTime) {
    var vendUpper = String(coVend).trim().toUpperCase();
    var offset = OffsetAccountPolicy.resolve(isChainOf4, vendUpper === LEGAL_ENTITIES.MIDDLEMAN, vendUpper);
    var name = String(formData.custName || '').trim();
    return new RequestRowBuilder()
      .identity(String(coCust).trim(), formData.id.trim(), DEFAULTS.customerType, user, newTime)
      .set(COL.NAME, name)
      .set(COL.NAME_ALIAS, name)
      .set(COL.LANGUAGE, DEFAULTS.languageId)
      .set(COL.PARTY_TYPE, DEFAULTS.partyType)
      .set(COL.GROUP_ID, DEFAULTS.customerGroup)
      .set(COL.THRESHOLD_METHOD, DEFAULTS.thresholdMethod) // Default to Quantity for IC customers
      .set(COL.TAX_EXEMPT, DEFAULTS.taxExempt)
      .set(COL.TERMS, DEFAULTS.paymentTerms)
      .dimensions(DEFAULTS.customerCostCenter)
      .set(COL.ACCOUNT, offset)
      .set(COL.INVOICE_ACCOUNT, offset)
      .set(COL.EXCLUDE_CREDIT, true)
      .set(COL.INTERNAL_GROUP, DEFAULTS.customerGroup)
      .set(COL.COUNTERPART_COMPANY, String(coVend).trim())
      .build();
  }

  static vendorRow(formData, coCust, coVend, isChainOf4, user, newTime) {
    var custUpper = String(coCust).trim().toUpperCase();
    var offset = OffsetAccountPolicy.resolve(isChainOf4, custUpper === LEGAL_ENTITIES.MIDDLEMAN, custUpper);
    var name = String(formData.vendName || '').trim();
    return new RequestRowBuilder()
      .identity(String(coVend).trim(), formData.id.trim(), DEFAULTS.vendorType, user, newTime)
      .set(COL.NAME, name)
      .set(COL.NAME_ALIAS, name)
      .set(COL.LANGUAGE, DEFAULTS.languageId)
      .set(COL.PARTY_TYPE, DEFAULTS.partyType)
      .set(COL.GROUP_ID, DEFAULTS.vendorGroup)
      .set(COL.PO_POOL, DEFAULTS.purchaseOrderPool)
      .set(COL.HSO_OSCA, DEFAULTS.hsoOscaEnabled)
      .set(COL.TERMS, DEFAULTS.paymentTerms)
      .dimensions(DEFAULTS.vendorCostCenter)
      .set(COL.ACCOUNT, offset)
      .set(COL.INVOICE_ACCOUNT, offset)
      .set(COL.INTERNAL_GROUP, DEFAULTS.vendorGroup)
      .set(COL.COUNTERPART_COMPANY, String(coCust).trim())
      .build();
  }
}

/** Rows written by the "Import D365 DMF" flow (Customers V3 + Vendors V2 files). */
class RichImportRowFactory {
  static customerRow(req, id, companyCode, vendorCompanyCode, isChainOf4, user, newTime) {
    var cust = req.cust;
    var account = OffsetAccountPolicy.resolve(isChainOf4, vendorCompanyCode === LEGAL_ENTITIES.MIDDLEMAN, vendorCompanyCode);
    return new RequestRowBuilder()
      .identity(companyCode, id, DEFAULTS.customerType, user, newTime)
      .set(COL.NAME, req.custName || companyCode)
      .set(COL.NAME_ALIAS, req.nameAlias || req.custName || companyCode)
      .address(cust)
      .set(COL.DELIVERY_MODE, req.deliveryMode || "")
      .set(COL.DELIVERY_TERMS, req.deliveryTerms || "")
      .set(COL.SITE, req.siteId || "")
      .set(COL.WAREHOUSE, req.warehouseId || "")
      .set(COL.LANGUAGE, req.languageId || DEFAULTS.languageId)
      .set(COL.PARTY_TYPE, cust.partyType || DEFAULTS.partyType)
      .set(COL.GROUP_ID, DEFAULTS.customerGroup)
      .set(COL.PRICE_GROUP, cust.discountPriceGroupId || "")
      .set(COL.FORECAST_CHANNEL, cust.sunTAFForecastChannelId || "")
      .set(COL.RELEASE_THRESHOLD, cust.sunTAFReleaseThreshold || "")
      .set(COL.THRESHOLD_METHOD, cust.sunTAFReleaseThreshMethod || "")
      .set(COL.SALES_TAX_GROUP, cust.salesTaxGroup || "")
      .set(COL.TAX_ID, cust.taxId || "")
      .set(COL.TAX_EXEMPT, DEFAULTS.taxExempt)
      .set(COL.CURRENCY, req.currency || "")
      .set(COL.TERMS, cust.terms || DEFAULTS.paymentTerms)
      .dimensions(DEFAULTS.customerCostCenter)
      .set(COL.ACCOUNT, account)
      .set(COL.INVOICE_ACCOUNT, cust.invoiceAccount || account)
      .set(COL.EXCLUDE_CREDIT, !!cust.excludeCredit)
      .set(COL.INTERNAL_GROUP, DEFAULTS.customerGroup)
      .set(COL.COUNTERPART_COMPANY, vendorCompanyCode)
      .build();
  }

  static vendorRow(req, id, companyCode, vendorCompanyCode, isChainOf4, user, newTime) {
    var vend = req.vend;
    var account = OffsetAccountPolicy.resolve(isChainOf4, companyCode === LEGAL_ENTITIES.MIDDLEMAN, companyCode);
    return new RequestRowBuilder()
      .identity(vendorCompanyCode, id, DEFAULTS.vendorType, user, newTime)
      .set(COL.NAME, req.vendName || vendorCompanyCode)
      .set(COL.NAME_ALIAS, vend.nameAlias || req.vendName || vendorCompanyCode)
      .address(vend)
      .set(COL.DELIVERY_MODE, req.deliveryMode || "")
      .set(COL.DELIVERY_TERMS, req.deliveryTerms || "")
      .set(COL.SITE, vend.siteId || "")
      .set(COL.WAREHOUSE, vend.warehouseId || "")
      .set(COL.LANGUAGE, req.languageId || DEFAULTS.languageId)
      .set(COL.PARTY_TYPE, vend.partyType || DEFAULTS.partyType)
      .set(COL.GROUP_ID, DEFAULTS.vendorGroup)
      .set(COL.PRICE_GROUP, vend.discountPriceGroupId || "")
      .set(COL.PO_POOL, vend.purchaseOrderPoolId || DEFAULTS.purchaseOrderPool)
      .set(COL.HSO_OSCA, DEFAULTS.hsoOscaEnabled)
      .set(COL.SALES_TAX_GROUP, vend.salesTaxGroup || "")
      .set(COL.CURRENCY, vend.currency || req.currency || "")
      .set(COL.TERMS, vend.terms || DEFAULTS.paymentTerms)
      .dimensions(DEFAULTS.vendorCostCenter)
      .set(COL.ACCOUNT, account)
      .set(COL.INVOICE_ACCOUNT, vend.invoiceAccount || account)
      .set(COL.INTERNAL_GROUP, DEFAULTS.vendorGroup)
      .set(COL.COUNTERPART_COMPANY, companyCode)
      .build();
  }
}

/** Rows written by importBatchRequests (plain CSV import). */
class BatchImportRowFactory {
  static customerRow(req, id, companyCode, vendorCompanyCode, isChainOf4, user, newTime) {
    var offset = OffsetAccountPolicy.resolve(isChainOf4, vendorCompanyCode.toUpperCase() === LEGAL_ENTITIES.MIDDLEMAN, vendorCompanyCode);
    return new RequestRowBuilder()
      .identity(companyCode, id, DEFAULTS.customerType, user, newTime)
      .set(COL.NAME, req.custName || companyCode)
      .set(COL.NAME_ALIAS, req.nameAlias || req.custName || companyCode)
      .set(COL.DELIVERY_MODE, req.deliveryMode || "")
      .set(COL.DELIVERY_TERMS, req.deliveryTerms || "")
      .set(COL.SITE, req.siteId || "")
      .set(COL.WAREHOUSE, req.warehouseId || "")
      .set(COL.LANGUAGE, req.languageId || DEFAULTS.languageId)
      .set(COL.PARTY_TYPE, DEFAULTS.partyType)
      .set(COL.GROUP_ID, DEFAULTS.customerGroup)
      .set(COL.TAX_EXEMPT, DEFAULTS.taxExempt)
      .set(COL.CURRENCY, req.currency || "")
      .set(COL.TERMS, DEFAULTS.paymentTerms)
      .dimensions(DEFAULTS.customerCostCenter)
      .set(COL.ACCOUNT, offset)
      .set(COL.INVOICE_ACCOUNT, offset)
      .set(COL.EXCLUDE_CREDIT, true)
      .set(COL.INTERNAL_GROUP, DEFAULTS.customerGroup)
      .set(COL.COUNTERPART_COMPANY, vendorCompanyCode)
      .build();
  }

  static vendorRow(req, id, companyCode, vendorCompanyCode, isChainOf4, user, newTime) {
    var offset = OffsetAccountPolicy.resolve(isChainOf4, companyCode.toUpperCase() === LEGAL_ENTITIES.MIDDLEMAN, companyCode);
    return new RequestRowBuilder()
      .identity(vendorCompanyCode, id, DEFAULTS.vendorType, user, newTime)
      .set(COL.NAME, req.vendName || vendorCompanyCode)
      .set(COL.NAME_ALIAS, req.nameAlias || req.vendName || vendorCompanyCode)
      .set(COL.DELIVERY_MODE, req.deliveryMode || "")
      .set(COL.DELIVERY_TERMS, req.deliveryTerms || "")
      .set(COL.LANGUAGE, req.languageId || DEFAULTS.languageId)
      .set(COL.PARTY_TYPE, DEFAULTS.partyType)
      .set(COL.GROUP_ID, DEFAULTS.vendorGroup)
      .set(COL.PO_POOL, DEFAULTS.purchaseOrderPool)
      .set(COL.HSO_OSCA, DEFAULTS.hsoOscaEnabled)
      .set(COL.CURRENCY, req.currency || "")
      .set(COL.TERMS, DEFAULTS.paymentTerms)
      .dimensions(DEFAULTS.vendorCostCenter)
      .set(COL.ACCOUNT, offset)
      .set(COL.INVOICE_ACCOUNT, offset)
      .set(COL.INTERNAL_GROUP, DEFAULTS.vendorGroup)
      .set(COL.COUNTERPART_COMPANY, companyCode)
      .build();
  }
}
