const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

for (const folder of ['AppScript Original', 'AppScript new']) {
  test(folder + ' keeps the open modal in sync when a pre-submission read finishes last', () => {
    const original = folder === 'AppScript Original';
    const dir = path.resolve(__dirname, '../..', folder);
    const files = original ? ['index.html'] : fs.readdirSync(dir).filter(name => name.startsWith('client_')).sort();
    const elements = new Map();
    function element(id) {
      if (!elements.has(id)) elements.set(id, {
        value: '', style: {}, dataset: {}, closest: () => null,
        classList: { add() {}, remove() {}, toggle() {}, contains: () => id === 'editModal' }
      });
      return elements.get(id);
    }
    const replies = [];
    const runner = { withSuccessHandler(reply) {
      return { withFailureHandler: () => ({ getRequests: () => replies.push(reply) }) };
    } };
    const ctx = vm.createContext({ window: {}, INITIAL_ENV: 'PROD', document: { getElementById: element },
      google: { script: { run: runner } }, console: { error(err) { throw err; } }, setTimeout() {} });
    for (const file of files) {
      const html = fs.readFileSync(path.join(dir, file), 'utf8');
      for (const script of html.matchAll(/<script>([\s\S]*?)<\/script>/g)) vm.runInContext(script[1], ctx);
    }

    const open = { id: 'IC_TEST', companyCode: 'ONMX', stage: 'In Progress', lastUpdateDate: 1000,
      pendingActions: ['Vend-Tax'], vendorData: { id: 'IC_TEST', companyCode: 'ONMX' } };
    ctx.openRecord = open;
    element('modalRoleFilter').value = 'requestor';
    element('editCustName').value = 'Unsaved edit';
    vm.runInContext(original
      ? 'currentRecord = openRecord; updateDashboardStats = renderRequests = () => {};'
      : 'AppState.currentRecord = openRecord; DashboardStats.update = RequestBoard.render = () => {};', ctx);
    const load = vm.runInContext(original ? 'loadPortalData' : 'PortalData.load', ctx);
    load(null, true);
    load(null, false, true);
    assert.equal(replies.length, 2);
    const before = structuredClone(open);
    replies[1]([{ ...before, stage: 'Pending Validation', lastUpdateDate: 2000,
      vendorData: { ...before.vendorData, tax_assignee: 'tax@on.com' } }]);
    replies[0]([before]);
    assert.equal(open.stage, 'Pending Validation');
    assert.equal(element('labelDeptTaxAssignee').innerText, 'Assigned: tax');
    assert.equal(element('btnRemindValidators').disabled, false);
    assert.equal(element('editCustName').value, 'Unsaved edit');
    assert.equal(open.lastUpdateDate, 1000);
  });
}
