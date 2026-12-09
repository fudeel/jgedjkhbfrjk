// =====================================================================
// 07 · VALIDATION SERVICES (sign-off workflow)
// ---------------------------------------------------------------------
// Submitting a request to the validators, department sign-offs,
// the "fully validated" notice to the Requestor and reassignments.
// =====================================================================

/** Sends reminders using a fresh snapshot of the selected pair in the dashboard's environment. */
class ValidatorReminderService {
  constructor(query, notifier, appUrl, locks) {
    this.query = query;
    this.notifier = notifier;
    this.appUrl = appUrl;
    this.locks = locks;
  }

  send(companyCode, id) {
    return this.locks.run(() => {
      const rec = this.query.findPair(companyCode, id);
      if (!rec) return { success: false, message: 'Could not identify the saved customer and vendor pair. Refresh and check the request.' };
      if (EXPORTABLE_STAGES.includes(rec.stage)) return { success: false, message: 'This request is closed for validation.' };
      const tasks = ValidatorReminderPlan.forRequest(rec);
      if (!tasks.length) return { success: false, message: 'No assigned department has outstanding work.' };

      const url = this.appUrl.url();
      const accepted = [], warnings = [];
      for (const task of tasks) {
        const mail = EmailTemplates.validatorReminder(rec, task, url);
        const warning = this.notifier.send(task.email, mail.subject, mail.body, {
          action: 'remind ' + task.department, icCode: rec.id, appUrl: url
        });
        if (warning) warnings.push(task.department + ' — ' + warning);
        else accepted.push(task.department);
      }
      const messages = accepted.length ? ['Email accepted for ' + accepted.join(', ') + '.'] : [];
      return { success: !warnings.length, message: messages.concat(warnings).join(' ') };
    }, e => ({ success: false, message: e.toString() }));
  }
}

/** "Submit for Validation": stores the assignees, moves the pair to Pending Validation and e-mails each validator. */
class ValidationSubmissionService {
  constructor(environment, requests, stageData, notifier, appUrl, locks) {
    this.environment = environment;
    this.requests = requests;
    this.stageData = stageData;
    this.notifier = notifier;
    this.appUrl = appUrl;
    this.locks = locks;
  }

  /**
   * @param {{id, companyCode, vendorCompanyCode, scAssignee, taxAssignee, finAssignee}} payload
   */
  submit(payload) {
    var self = this;
    return this.locks.run(function() {
      var custTable = self.requests.customers();
      var vendTable = self.requests.vendors();
      var newTime = new Date();

      ValidationSubmissionService.markPending(custTable, payload.companyCode, payload, newTime);
      if (vendTable.hasRows()) {
        ValidationSubmissionService.markPending(vendTable, payload.vendorCompanyCode, payload, newTime);
      }

      var appUrl = self.appUrl.url();
      const warnings = [];
      ValidationSubmissionService.assignments(payload).forEach(function(item) {
        var mail = EmailTemplates.validationRequest(item.dept, payload.companyCode, payload.vendorCompanyCode, payload.id, appUrl);
        const warning = self.notifier.send(item.email, mail.subject, mail.body, {
          action: 'submit ' + item.dept, icCode: payload.id, appUrl: appUrl
        });
        if (warning) warnings.push(item.dept + ' — ' + warning);
      });
      return { success: true, mailWarning: warnings.join(' ') };
    }, function(e) {
      return { success: false, message: e.toString() };
    });
  }

  /** Saves the modal first, then submits with the (possibly changed) company codes. */
  saveAndSubmit(payload) {
    var saveResult = this.stageData.save(payload);
    if (!saveResult.success) return saveResult;
    return this.submit({
      id: payload.originalId,
      isUat: payload.isUat,
      companyCode: this.environment.normalizeCompanyCode(payload.cust.companyCode || payload.originalCompanyCode),
      vendorCompanyCode: this.environment.normalizeCompanyCode(payload.vend.companyCode || payload.originalVendorCompanyCode),
      scAssignee: payload.validators.scAssignee,
      taxAssignee: payload.validators.taxAssignee,
      finAssignee: payload.validators.finAssignee
    });
  }

  /** Updates the first row of the pair on one tab. */
  static markPending(table, companyCode, payload, newTime) {
    var data = table.values();
    var index = RequestTable.findIndex(data, row => RequestTable.matches(row, companyCode, payload.id));
    if (index === -1) return;
    table.setCell(index, COL.STAGE, STAGES.PENDING_VALIDATION);
    table.setCell(index, COL.SC_ASSIGNEE, payload.scAssignee || "");
    table.setCell(index, COL.TAX_ASSIGNEE, payload.taxAssignee || "");
    table.setCell(index, COL.FIN_ASSIGNEE, payload.finAssignee || "");
    table.setCell(index, COL.LAST_UPDATE, newTime);
  }

  static assignments(payload) {
    return [
      { dept: "Supply Chain", email: payload.scAssignee },
      { dept: "Tax", email: payload.taxAssignee },
      { dept: "Finance", email: payload.finAssignee }
    ];
  }
}

/** Mark Complete / Validate / Revoke on one side (customer or vendor) for one department. */
class ValidationToggleService {
  constructor(requests, session, fullValidation, locks) {
    this.requests = requests;
    this.session = session;
    this.fullValidation = fullValidation;
    this.locks = locks;
  }

  /**
   * @param {{custCompanyCode, vendCompanyCode, id, entity: 'cust'|'vend', department, validate: boolean, lastUpdateDate}} payload
   */
  toggle(payload) {
    var self = this;
    return this.locks.run(function() {
      var custTable = self.requests.customers();
      var vendTable = self.requests.vendors();
      var user = self.session.email();
      var newTime = new Date();

      var cData = custTable.values();
      var vData = vendTable.hasRows() ? vendTable.values() : [];
      var cRowIndex = RequestTable.findIndex(cData, row => RequestTable.matches(row, payload.custCompanyCode, payload.id));
      var vRowIndex = RequestTable.findIndex(vData, row => RequestTable.matches(row, payload.vendCompanyCode, payload.id));

      if (cRowIndex === -1) return { success: false, message: "Record not found" };
      if (OptimisticLock.isConflict(cData[cRowIndex][COL.LAST_UPDATE], payload.lastUpdateDate)) {
        return { success: false, message: "Another user modified this record.", isConflict: true };
      }

      var validationColumn = DepartmentRegistry.validatedByColumn(payload.department);
      if (validationColumn === null) return { success: false, message: "Invalid department specified." };

      var valUser = payload.validate ? user : "";
      if (payload.entity === 'cust') {
        ValidationToggleService.writeSignOff(custTable, cRowIndex, cData[cRowIndex], validationColumn, valUser, user, newTime);
      } else if (payload.entity === 'vend' && vRowIndex !== -1) {
        ValidationToggleService.writeSignOff(vendTable, vRowIndex, vData[vRowIndex], validationColumn, valUser, user, newTime);
      }

      let mailWarning = '';
      if (payload.validate) {
        // The rows above were updated in memory, so the check sees the new sign-off.
        mailWarning = self.fullValidation.notifyIfFullyValidated(cData[cRowIndex], vRowIndex !== -1 ? vData[vRowIndex] : null) || '';
      }

      return {
        success: true,
        validator: valUser,
        newLastUpdateDate: newTime.getTime(),
        mailWarning: mailWarning
      };
    }, function() {
      return { success: false, message: "System busy processing another request." };
    });
  }

  /** Updates the row in memory and writes it back in a single call. */
  static writeSignOff(table, rowIndex, row, column, valUser, user, newTime) {
    row[column] = valUser;
    row[COL.UPDATED_BY] = user;
    row[COL.LAST_UPDATE] = newTime;
    row[COL.APF_TICKET] = row[COL.APF_TICKET] || ""; // keep the ticket if there is one
    RequestTable.pad(row);
    table.writeRow(rowIndex, row);
  }
}

/** Tells the Requestor when every department has validated both sides. */
class FullValidationNotifier {
  constructor(notifier, appUrl) {
    this.notifier = notifier;
    this.appUrl = appUrl;
  }

  /**
   * @return {string|undefined} the mail warning, or undefined when nothing was sent
   */
  notifyIfFullyValidated(custRow, vendRow) {
    if (!custRow) return;
    if (!FullValidationNotifier.isFullySigned(custRow, vendRow)) return;

    var requestorEmail = String(custRow[COL.REQ_VALIDATED_BY] || (vendRow && vendRow[COL.REQ_VALIDATED_BY]) || custRow[COL.UPDATED_BY]).trim();
    if (!requestorEmail) return;

    var appUrl = this.appUrl.url();
    var id = custRow[COL.IC_CODE];
    var mail = EmailTemplates.fullyValidated(custRow[COL.COMPANY], id, appUrl);
    return this.notifier.send(requestorEmail, mail.subject, mail.body, {
      action: 'notify requestor of approval', icCode: id, appUrl: appUrl
    });
  }

  /** All four sign-offs on the customer row and, when there is one, on the vendor row. */
  static isFullySigned(custRow, vendRow) {
    var signOffColumns = [COL.SC_VALIDATED_BY, COL.TAX_VALIDATED_BY, COL.FIN_VALIDATED_BY, COL.REQ_VALIDATED_BY];
    var signed = function(row) {
      return signOffColumns.every(function(col) { return String(row[col] || "").trim() !== ""; });
    };
    return signed(custRow) && (!vendRow || signed(vendRow));
  }
}

/** Reassigns a department's validator on both sides and e-mails the new assignee. */
class AssignmentService {
  constructor(requests, session, notifier, appUrl, locks) {
    this.requests = requests;
    this.session = session;
    this.notifier = notifier;
    this.appUrl = appUrl;
    this.locks = locks;
  }

  /**
   * @param {{originalCompanyCode, originalVendorCompanyCode, id, department, newAssignee, lastUpdateDate}} payload
   */
  reassign(payload) {
    var self = this;
    return this.locks.run(function() {
      var custTable = self.requests.customers();
      var vendTable = self.requests.vendors();
      var user = self.session.email();
      var newTime = new Date();

      var assigneeColumn = DepartmentRegistry.assigneeColumn(payload.department);
      if (assigneeColumn === null) return { success: false, message: "Invalid department." };

      var cData = custTable.values();
      for (var i = 1; i < cData.length; i++) {
        if (RequestTable.matches(cData[i], payload.originalCompanyCode, payload.id)) {
          if (OptimisticLock.isConflict(cData[i][COL.LAST_UPDATE], payload.lastUpdateDate)) {
            return { success: false, message: "Another user modified this record.", isConflict: true };
          }
          custTable.setCell(i, assigneeColumn, payload.newAssignee);
          custTable.setCell(i, COL.LAST_UPDATE, newTime);
        }
      }
      if (vendTable.hasRows()) {
        var vData = vendTable.values();
        for (var j = 1; j < vData.length; j++) {
          if (RequestTable.matches(vData[j], payload.originalVendorCompanyCode, payload.id)) {
            vendTable.setCell(j, assigneeColumn, payload.newAssignee);
            vendTable.setCell(j, COL.LAST_UPDATE, newTime);
          }
        }
      }

      var appUrl = self.appUrl.url();
      var mail = EmailTemplates.reassignment(payload.department, payload.id, user, appUrl);
      const mailWarning = self.notifier.send(payload.newAssignee, mail.subject, mail.body, {
        action: 'reassign ' + payload.department, icCode: payload.id, appUrl: appUrl
      });
      return {
        success: true,
        newAssignee: payload.newAssignee,
        newLastUpdateDate: newTime.getTime(),
        mailWarning: mailWarning
      };
    }, function() {
      return { success: false, message: "System busy." };
    });
  }
}
