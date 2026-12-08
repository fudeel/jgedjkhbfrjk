// =====================================================================
// 08 · DMF EXPORT (D365 Data Management packages)
// ---------------------------------------------------------------------
// Builds the workbook definitions the browser turns into .xlsx files
// and zips. Headers, values, file names, sheet names and file order are
// exactly those of the original export, because the D365 batch job
// reads them as they are.
// =====================================================================

/** Which party a generated row stands for. */
const DMF_ROLES = Object.freeze({
  STANDARD: 'standard',                     // Chain of 2: shipper and receiver trade directly
  SENDER: 'sender',                         // Chain of 4: shipper side, sells to ONCH
  MIDDLEMAN: 'middleman',                   // Chain of 4: ONCH trading-partnership / policies
  MIDDLEMAN_CUSTOMER: 'middleman_customer', // Chain of 4: ONCH sells to the receiver
  MIDDLEMAN_VENDOR: 'middleman_vendor',     // Chain of 4: ONCH buys from the shipper
  RECEIVER: 'receiver'                      // Chain of 4: receiver side, buys from ONCH
});

/** Column headers of each D365 entity, in the order the import templates expect. */
const DMF_HEADERS = Object.freeze({
  customersV3: Object.freeze([
    "CUSTOMERACCOUNT", "ORGANIZATIONNAME", "NAMEALIAS", "SALESCURRENCYCODE",
    "DELIVERYMODE", "DELIVERYTERMS", "SITEID", "WAREHOUSEID", "SALESTAXGROUP",
    "CUSTOMERGROUPID", "DISCOUNTPRICEGROUPID", "LANGUAGEID", "PARTYNUMBER",
    "INVOICEACCOUNT", "PARTYTYPE", "SUNTAFFORECASTCHANNEL", "sunTAFReleaseOrderDateThreshold",
    "sunTAFReleaseThresholdMethod", "TAXEXEMPTNUMBER", "PAYMENTTERMS", "CREDMANEXCLUDE",
    "ADDRESSDESCRIPTION", "ADDRESSLOCATIONROLES", "ADDRESSCOUNTRYREGIONID", "ADDRESSZIPCODE",
    "ADDRESSSTREET", "ADDRESSDISTRICTNAME", "ADDRESSCITY", "ADDRESSCOUNTY", "ADDRESSSTATE",
    "ADDRESSLOCATIONID"
  ]),
  vendorsV2: Object.freeze([
    "VENDORACCOUNTNUMBER", "VENDORORGANIZATIONNAME", "DEFAULTPURCHASESITEID",
    "DEFAULTPROCUMENTWAREHOUSEID", "PRICEVENDORGROUPID", "VENDORSEARCHNAME",
    "CURRENCYCODE", "DEFAULTDELIVERYMODEID", "DEFAULTDELIVERYTERMSCODE",
    "DEFAULTPURCHASEORDERPOOLID", "LANGUAGEID", "VENDORGROUPID", "VENDORPARTYTYPE",
    "VENDORPARTYNUMBER", "SALESTAXGROUPCODE", "INVOICEVENDORACCOUNTNUMBER",
    "DEFAULTPAYMENTTERMSNAME", "ADDRESSLOCATIONID", "ADDRESSLOCATIONROLES",
    "ADDRESSDESCRIPTION", "ADDRESSCOUNTRYREGIONID", "ADDRESSCITY", "ADDRESSSTATEID",
    "ADDRESSCOUNTYID", "ADDRESSDISTRICTNAME", "ADDRESSSTREET", "ADDRESSZIPCODE"
  ]),
  tradingPartnership: Object.freeze([
    "CUSTOMERLEGALENTITYID", "CUSTOMERACCOUNTNUMBER",
    "VENDORLEGALENTITYID", "VENDORACCOUNTNUMBER",
    "ISTRADINGPARTNERSHIPACTIVE"
  ]),
  salesPolicies: Object.freeze([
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
  ]),
  valueMappings: Object.freeze([
    "AGREEMENTCLASSIFICATIONDEFINITION", "CHARGECODEDEFINITION",
    "DELIVERYMODECODEDEFINITION", "DELIVERYTERMSCODEDEFINITION",
    "EXTERNALAGREEMENTCLASSIFICATIONCODE", "EXTERNALCHARGECODE",
    "EXTERNALDELIVERYMODECODE", "EXTERNALDELIVERYTERMSCODE",
    "EXTERNALORDERRETURNDISPOSITIONCODE", "EXTERNALORDERRETURNREASONCODE",
    "ORDERINVENTORYPROFILECODEDEFINITION", "ORDERRETURNDISPOSITIONCODEDEFINITION",
    "ORDERRETURNREASONCODEDEFINITION"
  ]),
  procurementPolicies: Object.freeze([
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
  ])
});

/** Fixed policy values (after the legal entity + account columns). */
const DMF_FIXED_VALUES = Object.freeze({
  salesPolicies: Object.freeze([
    "Yes", "NumberSequence", "Yes", "Yes", "Yes", "Yes", "Yes", "Yes",
    "No", "Yes", "No", "No", "Yes", "No"
  ]),
  // AGREEMENT / CHARGE / DELIVERY MODE / DELIVERY TERMS = Our, EXTERNAL mappings blank, the last three = Our
  valueMappings: Object.freeze(["Our", "Our", "Our", "Our", "", "", "", "", "", "", "Our", "Our", "Our"]),
  procurementPolicies: Object.freeze([
    "No", "Yes", "NetAmount", "No", "No", "No", "No", "No", "No",
    "Yes", "Yes", "Yes", "Yes", "Yes", "Yes", "No", "Yes", "Yes", "Yes", "Yes", "Yes", "Yes"
  ])
});

/** Legal-entity names from Ref_CompanyCodeMapping. */
class CompanyDirectory {
  constructor(refData) {
    this.refData = refData;
  }

  /** Company name for an LE code, or the code itself when it is unknown. */
  nameOf(code) {
    var refData = this.refData;
    if (!code || !refData || !refData.companyNames) return code;
    var match = refData.companyNames.find(c => c.code === code.toUpperCase());
    return match ? match.name : code;
  }
}

/** Resolves the customer / vendor legal entity of a request for each role. */
class DmfParties {
  static customerLe(r, roleType) {
    return roleType === DMF_ROLES.MIDDLEMAN ? LEGAL_ENTITIES.MIDDLEMAN : Values.getVal(r.companyCode).toUpperCase();
  }

  static vendorLe(r, v, roleType) {
    return roleType === DMF_ROLES.SENDER ? LEGAL_ENTITIES.MIDDLEMAN : Values.getVal(v.companyCode || r.finAccount).toUpperCase();
  }
}

/** One builder per D365 entity. Each returns [headers, row]. */
class DmfEntityBuilders {
  /** Customers V3 (the shipper's customer, or ONCH's customer for the receiver in Chain of 4). */
  static customersV3(r, v, roleType, refData) {
    var directory = new CompanyDirectory(refData);
    var isMiddleman = roleType === DMF_ROLES.MIDDLEMAN_CUSTOMER;
    var orgName = isMiddleman ? directory.nameOf(v.companyCode) : Values.getVal(r.name);
    var alias = isMiddleman ? directory.nameOf(v.companyCode) : Values.getVal(r.nameAlias || r.name);
    var invAcc = isMiddleman ? Values.getVal(v.companyCode) : Values.getVal(r.invoiceAccount);

    var threshMethod = Values.getVal(r.sunTAFReleaseThreshMethod);
    if (threshMethod.toUpperCase() === 'QUANTITY') threshMethod = 'Qty';

    var site = Values.getVal(r.siteId);
    var warehouse = Values.getVal(r.warehouseId);
    var taxGroup = Values.getVal(r.salesTaxGroup);
    var priceGroup = Values.getVal(r.discountPriceGroupId);
    var currency = Values.getVal(r.currency); // shipper currency by default

    if (isMiddleman) {
      site = MIDDLEMAN_DMF_VALUES.site;
      warehouse = MIDDLEMAN_DMF_VALUES.warehouse;
      taxGroup = MIDDLEMAN_DMF_VALUES.salesTaxGroup;
      priceGroup = MIDDLEMAN_DMF_VALUES.priceGroupPrefix + Values.getVal(v.companyCode || r.finAccount).toUpperCase(); // receiver LE
      currency = Values.getVal(v.currency); // receiver currency
    }

    var row = [
      Values.getVal(r.id),                                          // CUSTOMERACCOUNT
      orgName,                                               // ORGANIZATIONNAME
      alias,                                                 // NAMEALIAS
      currency,                                              // SALESCURRENCYCODE
      Values.getVal(r.deliveryMode),                                // DELIVERYMODE
      Values.getVal(r.deliveryTerms),                               // DELIVERYTERMS
      site,                                                  // SITEID
      warehouse,                                             // WAREHOUSEID
      taxGroup,                                              // SALESTAXGROUP
      Values.getVal(r.customerGroupId || DEFAULTS.customerGroup),   // CUSTOMERGROUPID
      priceGroup,                                            // DISCOUNTPRICEGROUPID
      Values.getVal(r.languageId || DEFAULTS.languageId),           // LANGUAGEID
      Values.getVal(r.partyNumber),                                 // PARTYNUMBER
      invAcc,                                                // INVOICEACCOUNT
      Values.getVal(r.partyType || DEFAULTS.partyType),             // PARTYTYPE
      Values.getVal(r.sunTAFForecastChannelId),                     // SUNTAFFORECASTCHANNEL
      Values.getVal(r.sunTAFReleaseThreshold),                      // sunTAFReleaseOrderDateThreshold
      threshMethod,                                          // sunTAFReleaseThresholdMethod
      Values.getVal(r.taxId),                                       // TAXEXEMPTNUMBER
      Values.getVal(r.terms || DEFAULTS.paymentTerms),              // PAYMENTTERMS
      r.excludeCredit ? "Yes" : "No",                        // CREDMANEXCLUDE
      Values.getVal(r.addrName),                                    // ADDRESSDESCRIPTION
      Values.getVal(r.addrPurpose || DEFAULTS.addressPurpose),      // ADDRESSLOCATIONROLES
      Values.getVal(r.addrCountry),                                 // ADDRESSCOUNTRYREGIONID
      Values.getVal(r.addrZip),                                     // ADDRESSZIPCODE
      Values.getVal(r.addrStreet),                                  // ADDRESSSTREET
      Values.getVal(r.addrDistrict),                                // ADDRESSDISTRICTNAME
      Values.getVal(r.addrCity),                                    // ADDRESSCITY
      Values.getVal(r.addrCounty),                                  // ADDRESSCOUNTY
      Values.getVal(r.addrState),                                   // ADDRESSSTATE
      ""                                                     // ADDRESSLOCATIONID
    ];
    return [DMF_HEADERS.customersV3.slice(), row];
  }

  /** Vendors V2 (the receiver's vendor, or ONCH's vendor for the shipper in Chain of 4). */
  static vendorsV2(r, v, roleType, refData) {
    var directory = new CompanyDirectory(refData);
    var isMiddleman = roleType === DMF_ROLES.MIDDLEMAN_VENDOR;
    var orgName = isMiddleman ? directory.nameOf(r.companyCode) : Values.getVal(v.name);
    var alias = isMiddleman ? directory.nameOf(r.companyCode) : Values.getVal(v.nameAlias || v.name);
    var invAcc = isMiddleman ? Values.getVal(r.companyCode) : Values.getVal(v.invoiceAccount);

    var site = Values.getVal(v.siteId);
    var warehouse = Values.getVal(v.warehouseId);
    var taxGroup = Values.getVal(v.salesTaxGroup);
    var priceGroup = Values.getVal(v.discountPriceGroupId);
    var currency = Values.getVal(v.currency || r.currency); // receiver currency by default

    if (isMiddleman) {
      site = MIDDLEMAN_DMF_VALUES.site;
      warehouse = MIDDLEMAN_DMF_VALUES.warehouse;
      taxGroup = MIDDLEMAN_DMF_VALUES.salesTaxGroup;
      priceGroup = MIDDLEMAN_DMF_VALUES.priceGroupPrefix + Values.getVal(r.companyCode).toUpperCase(); // shipper LE
      currency = Values.getVal(r.currency); // shipper currency
    }

    var row = [
      Values.getVal(v.id || r.id),                                  // VENDORACCOUNTNUMBER
      orgName,                                               // VENDORORGANIZATIONNAME
      site,                                                  // DEFAULTPURCHASESITEID
      warehouse,                                             // DEFAULTPROCUMENTWAREHOUSEID
      priceGroup,                                            // PRICEVENDORGROUPID
      alias,                                                 // VENDORSEARCHNAME
      currency,                                              // CURRENCYCODE
      Values.getVal(v.deliveryMode),                                // DEFAULTDELIVERYMODEID
      Values.getVal(v.deliveryTerms),                               // DEFAULTDELIVERYTERMSCODE
      Values.getVal(v.purchaseOrderPoolId || DEFAULTS.purchaseOrderPool), // DEFAULTPURCHASEORDERPOOLID
      Values.getVal(v.languageId || DEFAULTS.languageId),           // LANGUAGEID
      Values.getVal(v.group || DEFAULTS.vendorGroup),               // VENDORGROUPID
      Values.getVal(v.partyType || DEFAULTS.partyType),             // VENDORPARTYTYPE
      Values.getVal(v.partyNumber),                                 // VENDORPARTYNUMBER
      taxGroup,                                              // SALESTAXGROUPCODE
      invAcc,                                                // INVOICEVENDORACCOUNTNUMBER
      Values.getVal(v.terms || DEFAULTS.paymentTerms),              // DEFAULTPAYMENTTERMSNAME
      "",                                                    // ADDRESSLOCATIONID
      Values.getVal(v.addrPurpose || DEFAULTS.addressPurpose),      // ADDRESSLOCATIONROLES
      Values.getVal(v.addrName),                                    // ADDRESSDESCRIPTION
      Values.getVal(v.addrCountry),                                 // ADDRESSCOUNTRYREGIONID
      Values.getVal(v.addrCity),                                    // ADDRESSCITY
      Values.getVal(v.addrState),                                   // ADDRESSSTATEID
      Values.getVal(v.addrCounty),                                  // ADDRESSCOUNTYID
      Values.getVal(v.addrDistrict),                                // ADDRESSDISTRICTNAME
      Values.getVal(v.addrStreet),                                  // ADDRESSSTREET
      Values.getVal(v.addrZip)                                      // ADDRESSZIPCODE
    ];
    return [DMF_HEADERS.vendorsV2.slice(), row];
  }

  static tradingPartnership(r, v, roleType) {
    return [DMF_HEADERS.tradingPartnership.slice(),
      [DmfParties.customerLe(r, roleType), Values.getVal(r.id), DmfParties.vendorLe(r, v, roleType), Values.getVal(r.id), "Yes"]];
  }

  static salesPolicies(r, v, roleType) {
    return [DMF_HEADERS.salesPolicies.slice(),
      [DmfParties.customerLe(r, roleType), Values.getVal(r.id)].concat(DMF_FIXED_VALUES.salesPolicies)];
  }

  static salesValueMappings(r, v, roleType) {
    return [["CUSTOMERLEGALENTITYID", "CUSTOMERACCOUNTNUMBER"].concat(DMF_HEADERS.valueMappings),
      [DmfParties.customerLe(r, roleType), Values.getVal(r.id)].concat(DMF_FIXED_VALUES.valueMappings)];
  }

  static procurementPolicies(r, v, roleType) {
    return [DMF_HEADERS.procurementPolicies.slice(),
      [DmfParties.vendorLe(r, v, roleType), Values.getVal(r.id)].concat(DMF_FIXED_VALUES.procurementPolicies)];
  }

  static procurementValueMappings(r, v, roleType) {
    return [["VENDORLEGALENTITYID", "VENDORACCOUNTNUMBER"].concat(DMF_HEADERS.valueMappings),
      [DmfParties.vendorLe(r, v, roleType), Values.getVal(r.id)].concat(DMF_FIXED_VALUES.valueMappings)];
  }
}

/** The four workbook kinds of a DMF package: file name pattern and sheets. */
const DMF_WORKBOOKS = Object.freeze({
  customer: Object.freeze({
    fileName: function(le) { return `01_${le}_IMP_New_IC_Customer.xlsx`; },
    sheets: function(r, v, role, refData) {
      return [{ name: "Customers V3", data: DmfEntityBuilders.customersV3(r, v, role, refData) }];
    }
  }),
  vendor: Object.freeze({
    fileName: function(le) { return `02_${le}_IMP_New_IC_Vendor.xlsx`; },
    sheets: function(r, v, role, refData) {
      return [{ name: "Vendors V2", data: DmfEntityBuilders.vendorsV2(r, v, role, refData) }];
    }
  }),
  tradingPartnership: Object.freeze({
    fileName: function(le) { return `03_${le}_IMP_New_IC_Trad_Partnership.xlsx`; },
    sheets: function(r, v, role) {
      return [{ name: "IC trading partnership", data: DmfEntityBuilders.tradingPartnership(r, v, role) }];
    }
  }),
  soPoConfigs: Object.freeze({
    fileName: function(le) { return `04_${le}_IMP_New_IC_SO_PO_Configs.xlsx`; },
    sheets: function(r, v, role) {
      return [
        { name: "IC sales policies", data: DmfEntityBuilders.salesPolicies(r, v, role) },
        { name: "IC sales value mappings", data: DmfEntityBuilders.salesValueMappings(r, v, role) },
        { name: "IC procurement policies", data: DmfEntityBuilders.procurementPolicies(r, v, role) },
        { name: "IC procurement value mappings", data: DmfEntityBuilders.procurementValueMappings(r, v, role) }
      ];
    }
  })
});

/** Decides which workbooks one request produces (Chain of 2 or Chain of 4). */
class DmfFilePlanner {
  /** @return {Array<{workbook: string, le: string, role: string}>} in generation order */
  static plan(r, v) {
    var isChainOf4 = ChainRules.isChainOf4ForExport(r, v);
    var cCode = Values.getVal(r.companyCode).toUpperCase();
    var vCode = Values.getVal(v.companyCode || r.finAccount).toUpperCase();
    var onch = LEGAL_ENTITIES.MIDDLEMAN;

    if (isChainOf4) {
      return [
        { workbook: 'customer', le: cCode, role: DMF_ROLES.SENDER },
        { workbook: 'tradingPartnership', le: onch, role: DMF_ROLES.SENDER },
        { workbook: 'soPoConfigs', le: onch, role: DMF_ROLES.SENDER },
        { workbook: 'vendor', le: onch, role: DMF_ROLES.MIDDLEMAN_VENDOR },
        { workbook: 'customer', le: onch, role: DMF_ROLES.MIDDLEMAN_CUSTOMER },
        { workbook: 'tradingPartnership', le: onch, role: DMF_ROLES.MIDDLEMAN },
        { workbook: 'soPoConfigs', le: onch, role: DMF_ROLES.MIDDLEMAN },
        { workbook: 'vendor', le: vCode, role: DMF_ROLES.RECEIVER }
      ];
    }
    return [
      { workbook: 'customer', le: cCode, role: DMF_ROLES.STANDARD },
      { workbook: 'vendor', le: vCode, role: DMF_ROLES.STANDARD },
      { workbook: 'tradingPartnership', le: cCode, role: DMF_ROLES.STANDARD },
      { workbook: 'soPoConfigs', le: cCode, role: DMF_ROLES.STANDARD }
    ];
  }

  /** Workbook definitions of one request, before merging. */
  static filesFor(r, refData) {
    var v = r.vendorData || {};
    return DmfFilePlanner.plan(r, v).map(function(step) {
      var workbook = DMF_WORKBOOKS[step.workbook];
      return { name: workbook.fileName(step.le), sheets: workbook.sheets(r, v, step.role, refData) };
    });
  }
}

/** Merges same-named workbooks/sheets of several requests into one package. */
class DmfPackageMerger {
  /** Keeps the first header row, appends every data row, and sorts the files by name. */
  static merge(unmergedFiles) {
    let fileMap = {};
    unmergedFiles.forEach(function(f) {
      if (!fileMap[f.name]) fileMap[f.name] = {};
      f.sheets.forEach(function(s) {
        if (!fileMap[f.name][s.name]) {
          fileMap[f.name][s.name] = { headers: s.data[0], rows: s.data.slice(1) };
        } else {
          for (var i = 1; i < s.data.length; i++) fileMap[f.name][s.name].rows.push(s.data[i]);
        }
      });
    });

    return Object.keys(fileMap).sort().map(function(fileName) {
      return {
        name: fileName,
        sheets: Object.keys(fileMap[fileName]).map(function(sheetName) {
          var sheet = fileMap[fileName][sheetName];
          return { name: sheetName, data: [sheet.headers].concat(sheet.rows) };
        })
      };
    });
  }
}

/** Builds a full DMF package for a list of requests. */
class DmfProjectBuilder {
  static build(records, refData) {
    var unmergedFiles = [];
    records.forEach(function(r) {
      DmfFilePlanner.filesFor(r, refData).forEach(function(f) { unmergedFiles.push(f); });
    });
    return DmfPackageMerger.merge(unmergedFiles);
  }
}

/** "Export DMF" entry points: all, one, or the selected validated requests. */
class DmfExportService {
  constructor(requestQuery, referenceData) {
    this.requestQuery = requestQuery;
    this.referenceData = referenceData;
  }

  exportAll() {
    var exportable = this.requestQuery.list().filter(DmfExportService.isExportable);
    return this.build(exportable);
  }

  exportOne(companyCode, id) {
    var match = this.requestQuery.list().filter(function(r) {
      return r.companyCode === companyCode && r.id === id && DmfExportService.isExportable(r);
    });
    return this.build(match);
  }

  exportSelected(selectedItems) {
    if (!selectedItems || !Array.isArray(selectedItems) || selectedItems.length === 0) return null;
    var matches = this.requestQuery.list().filter(function(r) {
      var isSelected = selectedItems.some(function(sel) {
        return sel.companyCode === r.companyCode && sel.id === r.id;
      });
      return isSelected && DmfExportService.isExportable(r);
    });
    return this.build(matches);
  }

  /** null when nothing is exportable (the client shows its own message). */
  build(records) {
    if (records.length === 0) return null;
    return DmfProjectBuilder.build(records, this.referenceData.build());
  }

  static isExportable(r) {
    return EXPORTABLE_STAGES.indexOf(r.stage) !== -1;
  }
}
