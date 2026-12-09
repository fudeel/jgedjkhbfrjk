// =====================================================================
// 05 · NOTIFICATIONS
// ---------------------------------------------------------------------
// E-mail layout, message templates and the MailApp sender with its
// structured execution logs. Template whitespace is kept exactly as the
// original messages so recipients receive identical e-mails.
// =====================================================================

/** Message bodies and subjects of the portal e-mails. */
class EmailTemplates {
  static button(appUrl, color, label) {
    return '<a href="' + appUrl + '" style="display: inline-block; padding: 10px 20px; background-color: ' + color +
      '; color: #ffffff; text-decoration: none; border-radius: 5px; font-weight: bold; font-family: sans-serif;">' + label + '</a>';
  }

  /** Branded wrapper around every message (blue in PROD, orange with "(UAT)" in UAT). */
  static layout(bodyContent, isUat) {
    var envTag = isUat ? ' (UAT)' : '';
    var headerColor = isUat ? '#fd7e14' : '#0d6efd';
    return [
      '',
      '    <div style="font-family: Arial, sans-serif; max-width: 600px; margin: 0 auto; border: 1px solid #e0e0e0; border-radius: 8px; overflow: hidden;">',
      '      <div style="background-color: ' + headerColor + '; color: #ffffff; padding: 16px 20px;">',
      '        <h2 style="margin: 0; font-size: 18px;">Intercompany Onboarding Portal' + envTag + '</h2>',
      '      </div>',
      '      <div style="padding: 20px; color: #333333; line-height: 1.5;">',
      '        ' + bodyContent,
      '      </div>',
      '    </div>'
    ].join('\n');
  }

  /** Sent to each validator when the Requestor submits a request. */
  static validationRequest(dept, companyCode, vendorCompanyCode, id, appUrl) {
    return {
      subject: `[IC Portal] Action Required: Validate ${dept} Setup for ${id}`,
      body: [
        '',
        '        <p>Hello,</p>',
        `        <p>A new intercompany relationship setup (<strong>[${companyCode}] &lt;-&gt; [${vendorCompanyCode}] - ${id}</strong>) is ready for <strong>${dept}</strong> validation.</p>`,
        '        <p>Please review and validate both the Customer and Vendor sections in the portal.</p>',
        '        <br>',
        '        ' + EmailTemplates.button(appUrl, '#0d6efd', 'Open IC Portal')
      ].join('\n')
    };
  }

  /** Names the queue and the remaining sides on a previously assigned request. */
  static validatorReminder(rec, task, url) {
    return {
      subject: `[IC Portal] Reminder: ${task.department} setup for ${rec.companyCode} / ${rec.id}`,
      body: `<p>Select <strong>${task.department}</strong> in the portal and open the request named in the subject under <strong>${rec.stage}</strong>. Your outstanding sections are <strong>${task.sides.join(' and ')}</strong>.</p>` +
        EmailTemplates.button(url, '#0d6efd', 'Open IC Portal')
    };
  }

  /** Sent to the Requestor once every department has validated both sides. */
  static fullyValidated(companyCode, id, appUrl) {
    return {
      subject: `[IC Portal] Approved: Setup Validated for ${companyCode} <> ${id}`,
      body: [
        '',
        '        <p>Great news!</p>',
        `        <p>The intercompany setup for <strong>[${companyCode}] ${id}</strong> has been fully validated by all departments.</p>`,
        '        <p>It is now ready to be exported (DMF ZIP) and activated in D365.</p>',
        '        <br>',
        '        ' + EmailTemplates.button(appUrl, '#198754', 'Open IC Portal to Export')
      ].join('\n')
    };
  }

  /** Sent to a new assignee after a reassignment. */
  static reassignment(department, id, assignedBy, appUrl) {
    return {
      subject: `[IC Portal] You have been assigned to a relationship setup`,
      body: [
        '',
        `      <p>You have been assigned to complete the ${department} section for the Customer/Vendor pair <strong>${id}</strong> by ${assignedBy}.</p>`,
        '      <br>',
        '      ' + EmailTemplates.button(appUrl, '#0d6efd', 'Open IC Portal')
      ].join('\n')
    };
  }
}

/**
 * Sends portal e-mails. Returns '' when MailApp accepted the message, otherwise a
 * warning that includes the log id written to the Apps Script execution log.
 */
class EmailNotifier {
  constructor(environment) {
    this.environment = environment;
  }

  send(to, subject, bodyContent, details) {
    details = details || {};
    var isUat = this.environment.isUat();
    const recipients = String(to || '').split(',').map(s => s.trim());
    const log = {
      id: Utilities.getUuid(),
      environment: isUat ? 'UAT' : 'PROD',
      action: details.action || 'notification',
      icCode: details.icCode || '',
      to: recipients.join(', ')
    };

    if (!recipients.every(address => CORPORATE_EMAIL_PATTERN.test(address))) {
      console.warn(JSON.stringify({ ...log, status: 'invalid_recipient' }));
      return 'Check the recipient address. Email was not sent. Log ID ' + log.id;
    }

    if (isUat) subject = '[UAT] ' + subject;
    var htmlBody = EmailTemplates.layout(bodyContent, isUat);
    const plain = [subject, details.icCode, details.appUrl].filter(Boolean).join('\n\n');

    console.info(JSON.stringify({ ...log, status: 'attempt' }));
    try {
      MailApp.sendEmail({ to: recipients.join(','), subject: subject, body: plain, htmlBody: htmlBody });
    } catch (error) {
      console.error(JSON.stringify({ ...log, status: 'send_error', error: String(error) }));
      return 'Apps Script could not confirm the email send. Log ID ' + log.id;
    }
    console.info(JSON.stringify({ ...log, status: 'accepted' }));
    return '';
  }
}
