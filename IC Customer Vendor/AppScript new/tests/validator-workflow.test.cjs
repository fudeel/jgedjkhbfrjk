const { test } = require('node:test');
const assert = require('node:assert/strict');
const { readFileSync } = require('node:fs');
const { join } = require('node:path');
const vm = require('node:vm');

// Exercise the same server rules and browser filter used when the dashboard reloads.
const context = vm.createContext({});
for (const name of ['00_Config.gs', '01_Core.gs', '04_Workflow.gs', 'client_01_Core.html', 'client_04_Dashboard.html']) {
  const source = readFileSync(join(__dirname, '..', name), 'utf8').replace(/<\/?script>/g, '');
  vm.runInContext(source, context, { filename: name });
}
const { StageEvaluator, PendingActionsCalculator, RequestVisibility } = vm.runInContext(
  '({ StageEvaluator, PendingActionsCalculator, RequestVisibility })', context
);

function refresh(request) {
  request.stage = StageEvaluator.evaluate(request);
  request.pendingActions = PendingActionsCalculator.calculate(request);
}

test('refresh restores an incomplete submitted pair, including assignments on the vendor row', () => {
  const request = {
    stage: 'In Progress', req_validated_by: 'requestor', sc_assignee: 'requestor',
    vendorData: { req_validated_by: 'requestor', tax_assignee: 'reviewer', fin_assignee: 'reviewer' }
  };
  for (let i = 0; i < 2; i++) {
    refresh(request);
    assert.equal(request.stage, 'Pending Validation');
    assert.ok(request.completionPct < 100);
    for (const role of ['supply-chain', 'tax', 'finance']) {
      assert.equal(RequestVisibility.isVisible(request, role), true);
    }
  }
  request.tax_validated_by = 'reviewer';
  refresh(request);
  assert.equal(RequestVisibility.isVisible(request, 'tax'), true);
  request.vendorData.tax_validated_by = 'reviewer';
  refresh(request);
  assert.equal(RequestVisibility.isVisible(request, 'tax'), false);
  assert.equal(RequestVisibility.isVisible(request, 'finance'), true);
});

test('an early assignment makes a draft available to its department for data entry', () => {
  const request = { stage: 'Open', sc_assignee: ' ', vendorData: {} };
  refresh(request);
  assert.equal(RequestVisibility.isVisible(request, 'supply-chain'), false);
  request.vendorData.sc_assignee = 'reviewer';
  refresh(request);
  assert.equal(request.stage, 'In Progress');
  assert.equal(RequestVisibility.isVisible(request, 'supply-chain'), true);
  assert.equal(RequestVisibility.isVisible(request, 'tax'), false);
  assert.equal(RequestVisibility.isVisible(request, 'finance'), false);
  assert.equal(RequestVisibility.isVisible(request, 'requestor'), true);
});

test('assignments alone do not complete intake or any sign-off', () => {
  const request = {
    req_validated_by: 'requestor', sc_assignee: 'sc', tax_assignee: 'tax', fin_assignee: 'fin',
    vendorData: {}
  };
  refresh(request);
  assert.equal(request.stage, 'In Progress');
  assert.ok(request.pendingActions.includes('Vend-Req'));
  request.vendorData.req_validated_by = 'requestor';
  refresh(request);
  assert.equal(request.stage, 'Pending Validation');
  assert.equal(request.pendingActions.length, 6);
});
