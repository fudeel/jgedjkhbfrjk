const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

// Run each public Apps Script entry point against in-memory tabs and a recording mailer.
function setup(folder, isUat) {
  const dir = path.resolve(__dirname, '../..', folder);
  const customer = Object.assign(Array(53).fill(''), {
    0: 'ONCH', 1: 'IC_OLD', 5: 'In Progress', 39: 'sc@on.com', 41: 'fin@on.com',
    42: 'requestor', 43: 'sc', 44: 'tax', 48: 'ONEU'
  });
  const vendor = Object.assign(Array(53).fill(''), {
    0: 'ONEU', 1: 'IC_OLD', 5: 'Pending Validation', 40: 'tax@on.com', 42: 'requestor', 43: 'sc'
  });
  const rows = { Requests_Customers: [[], customer], Requests_Vendors: [[], vendor], Master_Customers: [[]], Master_Vendors: [[]] };
  const mail = [], writes = [], opened = [];
  const ctx = vm.createContext({
    SpreadsheetApp: { flush() {}, openById(id) {
      opened.push(id);
      return { getSheetByName(name) {
        const tab = rows[name];
        return {
          getLastRow: () => tab.length,
          getDataRange: () => ({ getValues: () => tab.map(row => row.slice()) }),
          getRange: (r, c) => ({
            setValue(value) { writes.push([name, r, c]); tab[r - 1][c - 1] = value; },
            setValues([values]) { writes.push([name, r, c]); tab[r - 1].splice(c - 1, values.length, ...values); }
          })
        };
      } };
    } },
    MailApp: { sendEmail(message) { mail.push(message); } },
    Session: { getActiveUser: () => ({ getEmail: () => 'requestor@on.com' }) },
    LockService: { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) },
    Utilities: { getUuid: () => 'reminder-test' },
    ScriptApp: { getService: () => ({ getUrl: () => 'https://example.test/portal' }) }
  });
  fs.readdirSync(dir).filter(name => name.endsWith('.gs')).sort().forEach(name => {
    vm.runInContext(fs.readFileSync(path.join(dir, name), 'utf8'), ctx, { filename: name });
  });
  const ids = vm.runInContext(folder === 'AppScript Original'
    ? '[SPREADSHEET_ID, UAT_SPREADSHEET_ID]' : '[APP_CONFIG.spreadsheets.prod, APP_CONFIG.spreadsheets.uat]', ctx);
  const remind = () => ctx.remindPendingValidators({ companyCode: 'ONCH', id: 'IC_OLD', isUat });
  return { remind, customer, vendor, rows, writes, mail, opened, expectedDb: ids[Number(isUat)], ctx };
}

for (const folder of ['AppScript Original', 'AppScript new']) {
  for (const isUat of [false, true]) {
    const name = folder + (isUat ? ' UAT' : ' PROD');
    test(name + ' assigns the submitted validators to both saved rows before notification', () => {
      const f = setup(folder, isUat);
      const emails = ['supply@on.com', 'tax-new@on.com', 'finance@on.com'];
      f.ctx.MailApp.sendEmail = message => {
        for (const row of [f.customer, f.vendor]) assert.deepEqual(row.slice(39, 42), emails);
        f.mail.push(message);
      };
      const result = f.ctx.saveAndTriggerValidation({
        originalId: 'IC_OLD', originalCompanyCode: 'ONCH', originalVendorCompanyCode: 'ONEU', isUat,
        role: 'requestor', cust: {companyCode: 'ONMX'}, vend: {companyCode: 'ONMX'},
        validators: { scAssignee: emails[0], taxAssignee: emails[1], finAssignee: emails[2] }
      });
      assert.equal(result.success, true, result.message);
      assert.deepEqual(f.mail.map(m => m.to), emails);
      const [saved] = f.ctx.getRequests(isUat);
      for (const side of [saved, saved.vendorData]) {
        assert.deepEqual([side.sc_assignee, side.tax_assignee, side.fin_assignee], emails);
      }
      assert.equal(f.ctx.remindPendingValidators({companyCode:'ONMX', id:'IC_OLD', isUat}).success, true);
    });

    test(name + ' rejects a missing or ambiguous vendor before assignment or mail', () => {
      const f = setup(folder, isUat);
      const submit = () => f.ctx.triggerValidatorEmails({companyCode: 'ONCH', vendorCompanyCode: 'ONEU', id: 'IC_OLD',
        isUat, scAssignee: 's@on.com', taxAssignee: 't@on.com', finAssignee: 'f@on.com'});
      f.rows.Requests_Vendors.push(f.vendor.slice());
      assert.equal(submit().success, false);
      f.rows.Requests_Vendors.length = 1;
      assert.equal(submit().success, false);
      assert.deepEqual(f.writes, []);
      assert.deepEqual(f.mail, []);
    });
    test(name + ' reminds only pending departments on an older pair, then verifies the dashboard', () => {
      const f = setup(folder, isUat);
      const before = structuredClone(f.rows);
      const result = f.remind();
      assert.equal(result.success, true);
      assert.deepEqual(f.mail.map(m => m.to), ['tax@on.com', 'fin@on.com']);
      assert.match(f.mail[0].htmlBody, /outstanding sections are <strong>Vendor</);
      assert.match(f.mail[1].htmlBody, /outstanding sections are <strong>Customer and Vendor</);
      assert.equal(f.mail[0].body.includes('env=uat'), isUat);
      assert.ok(f.opened.length && f.opened.every(id => id === f.expectedDb));
      assert.deepEqual(f.writes, []);
      assert.deepEqual(f.rows, before);

      const [record] = f.ctx.getRequests(isUat);
      assert.equal(record.stage, 'Pending Validation');
      assert.ok(record.pendingActions.includes('Vend-Tax'));
      assert.ok(!record.pendingActions.includes('Cust-Tax'));
      f.vendor[44] = 'signed after the page opened';
      f.customer[41] = 'new-fin@on.com';
      f.mail.length = 0;
      assert.equal(f.remind().success, true);
      assert.deepEqual(f.mail.map(m => m.to), ['new-fin@on.com']);
    });

    test(name + ' reminds an early assignee and reports a failed recipient independently', () => {
      const f = setup(folder, isUat);
      f.customer[39] = f.customer[42] = f.vendor[42] = '';
      f.customer[41] = 'invalid';
      const result = f.remind();
      assert.equal(result.success, false);
      assert.match(result.message, /accepted for Tax/);
      assert.match(result.message, /Finance.*reminder-test/);
      assert.deepEqual(f.mail.map(m => m.to), ['tax@on.com']);
      assert.match(f.mail[0].htmlBody, /In Progress/);
    });

    test(name + ' skips fully signed, activated, unassigned and missing pairs', () => {
      const f = setup(folder, isUat);
      f.customer.fill('signed', 42, 46);
      f.vendor.fill('signed', 42, 46);
      assert.equal(f.remind().success, false);
      f.customer[52] = 'APF-123';
      assert.equal(f.remind().success, false);
      f.vendor[44] = '';
      f.rows.Master_Customers.push(['ONCH', 'IC_OLD']);
      f.rows.Master_Vendors.push(['ONEU', 'IC_OLD']);
      assert.equal(f.remind().success, false);
      f.rows.Master_Customers.pop();
      f.vendor[40] = '';
      assert.match(f.remind().message, /No assigned department/);
      f.rows.Requests_Vendors.pop();
      assert.match(f.remind().message, /saved customer and vendor pair/);
      assert.deepEqual(f.mail, []);
      assert.deepEqual(f.writes, []);
    });
  }
}
