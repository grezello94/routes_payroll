const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');

const source = fs.readFileSync('app.js', 'utf8');
const saveFunctions = source.slice(
  source.indexOf('function scheduleSave('),
  source.indexOf('function pickRandomMessage(')
);

function createSaveFixture(put = async () => {}) {
  let selectedMonth = '2026-11';
  let selectedCompanyId = 1;
  let timerId = 0;
  const writes = [];
  const statuses = [];
  const context = vm.createContext({
    payrollRecordScope: { month: selectedMonth, companyId: selectedCompanyId },
    currentRecords: [{
      employeeId: 'TEST-001',
      presentSalary: 33500,
      oldAdvanceTaken: 87699,
      deductionEntered: 5000,
    }],
    pendingPayrollSave: null,
    payrollSaveInFlight: null,
    pendingSaveTimer: null,
    dirtyPayrollEmployeeIds: new Set(['TEST-001']),
    window: {},
    setTimeout: () => ++timerId,
    clearTimeout() {},
    getSelectedMonth: () => selectedMonth,
    getSelectedCompanyId: () => selectedCompanyId,
    payrollMonthUrl: (month, companyId = selectedCompanyId) => `/api/payroll/${month}?companyId=${companyId}`,
    setSaveStatus: (message) => statuses.push(message),
    renderDashboardInsights() {},
    computePayroll: (record) => ({
      presentSalary: record.presentSalary,
      advanceRemained: record.oldAdvanceTaken - record.deductionEntered,
    }),
    apiRequest: async (url, options) => {
      assert.equal(options.method, 'PUT');
      writes.push({ url, records: JSON.parse(JSON.stringify(options.body.records)) });
      await put(writes.length);
    },
  });
  vm.runInContext(saveFunctions, context);

  return {
    context,
    writes,
    statuses,
    select(month, companyId) {
      selectedMonth = month;
      selectedCompanyId = companyId;
    },
  };
}

async function testPendingSaveKeepsItsMonthAndCompany() {
  const fixture = createSaveFixture();
  const { context, writes } = fixture;

  context.scheduleSave(false);
  assert.equal(writes.length, 0);
  fixture.select('2026-12', 2);
  await context.flushPendingSave();

  assert.equal(writes.length, 1);
  assert.equal(writes[0].url, '/api/payroll/2026-11?companyId=1');
  assert.equal(writes[0].records[0].deductionEntered, 5000);
}

async function testFlushWaitsForAllEdits() {
  const firstSave = Promise.withResolvers();
  const secondSave = Promise.withResolvers();
  const { context, writes } = createSaveFixture((writeCount) =>
    writeCount === 1 ? firstSave.promise : secondSave.promise
  );

  context.scheduleSave(true);
  await new Promise(setImmediate);
  assert.equal(writes.length, 1);

  context.currentRecords[0].deductionEntered = 6000;
  context.dirtyPayrollEmployeeIds.add('TEST-001');
  context.scheduleSave(false);
  let flushed = false;
  const flush = context.flushPendingSave().then(() => { flushed = true; });
  await new Promise(setImmediate);
  assert.equal(writes.length, 1, 'Payroll saves must finish in order');
  assert.equal(flushed, false, 'Flush must wait for the save already in flight');

  firstSave.resolve();
  await new Promise(setImmediate);
  assert.deepEqual(writes.map(({ records }) => records[0].deductionEntered), [5000, 6000]);
  assert.equal(flushed, false, 'Flush must wait for the latest deduction to save');

  secondSave.resolve();
  await flush;
  assert.equal(flushed, true);
}

async function testFailedSaveCanRetry() {
  const { context, writes, statuses } = createSaveFixture(async (writeCount) => {
    if (writeCount === 1) throw new Error('Synthetic save failure');
  });

  context.scheduleSave(false);
  await assert.rejects(context.flushPendingSave(), /Synthetic save failure/);
  assert.equal(context.dirtyPayrollEmployeeIds.has('TEST-001'), true);
  assert.equal(statuses.includes('All changes saved.'), false);

  await context.flushPendingSave();
  assert.equal(writes.length, 2);
  assert.deepEqual(writes[1], writes[0], 'Retry must keep the original deduction and its scope');
  assert.equal(context.dirtyPayrollEmployeeIds.size, 0);
  assert.equal(statuses.at(-1), 'All changes saved.');
}

function testLiveDeductionReadouts() {
  const { context } = createSaveFixture();
  const [record] = context.currentRecords;
  const savedAmount = {};
  const savedDeduction = { querySelector: () => savedAmount };
  const zeroPay = {};
  const readouts = Object.fromEntries(
    ['deductionApplied', 'netSalary', 'advanceRemained'].map((key) => [key, {
      dataset: { payrollValue: key },
      hasAttribute: (name) => name === 'data-payroll-minus' && key === 'deductionApplied',
      classList: { toggle() {} },
    }])
  );
  const nodes = { '[data-saved-deduction]': savedDeduction, '.payroll-zero-pay-note': zeroPay };
  const editor = {
    querySelector: (selector) => nodes[selector],
    querySelectorAll: () => Object.values(readouts),
    classList: { add() {} },
  };

  Object.assign(context, {
    savedPayrollDeductions: new Map([[record.employeeId, 5000]]),
    toMoney: (value) => Number(value) || 0,
    clamp: (value, min, max) => Math.min(max, Math.max(min, value)),
    isPayrollBlocked: () => false,
    payrollMonthDayCount: () => 30,
    systemWorkedDaysInMonth: () => 30,
    payrollZeroSalaryReason: () => '',
    getPayrollEntries: () => [],
    renderPayrollTotalsAndReview() {},
    updateMetrics() {},
  });
  for (const [start, end] of [
    ['function computePayroll(', 'function payrollWorkedDaysNote('],
    ['function formatCurrency(', 'function formatCompactCurrency('],
    ['function getSavedDeductionDifference(', 'function renderPayrollTable('],
  ]) {
    vm.runInContext(source.slice(source.indexOf(start), source.indexOf(end)), context);
  }

  record.deductionEntered = '5000';
  context.updatePayrollEntryTotals(editor, record, '2026-11');
  assert.equal(readouts.deductionApplied.textContent, '− ₹5,000.00');
  assert.equal(readouts.netSalary.textContent, '₹28,500.00');
  assert.equal(readouts.advanceRemained.textContent, '₹82,699.00');
  assert.equal(savedDeduction.hidden, true, 'Matching deduction needs no suggestion');

  record.deductionEntered = '0';
  context.updatePayrollEntryTotals(editor, record, '2026-11');
  assert.equal(readouts.deductionApplied.textContent, '− ₹0.00');
  assert.equal(readouts.netSalary.textContent, '₹33,500.00');
  assert.equal(readouts.advanceRemained.textContent, '₹87,699.00');
  assert.equal(record.deductionEntered, '0', 'The saved suggestion does not change an explicit zero');
  assert.equal(savedDeduction.hidden, false);
  assert.equal(savedAmount.textContent, '₹5,000.00');
}

(async () => {
  await testPendingSaveKeepsItsMonthAndCompany();
  await testFlushWaitsForAllEdits();
  await testFailedSaveCanRetry();
  testLiveDeductionReadouts();
  console.log('Payroll save tests passed: scope isolation, ordered saves, failed-save retry, and live deduction readouts.');
})().catch((error) => {
  console.error(error);
  process.exitCode = 1;
});
