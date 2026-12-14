const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');
const source = fs.readFileSync('app.js', 'utf8');
let releaseSave;
let saveBarrier = new Promise((resolve) => { releaseSave = resolve; });
let releaseReport;
let reportBarrier = new Promise((resolve) => { releaseReport = resolve; });
let startRequest;
const requestStarted = new Promise((resolve) => { startRequest = resolve; });
let startBulkRequest;
const bulkRequestStarted = new Promise((resolve) => { startBulkRequest = resolve; });
let requests = 0;
let bulkRequests = 0;
let navigations = 0;
let updates = 0;
let month = '2026-09';
let shouldFail = false;
let shouldFailSave = false;
let generatedEmployeeId = 'E001';
let savedReport = { id: 7 };
const messages = [];
const notifications = [];
const context = vm.createContext({
  authToken: 'test-token',
  currentRecords: [{ employeeId: 'E001', employeeName: 'Test Employee', presentSalary: 15000 }],
  getSelectedMonth: () => month,
  getSelectedCompanyId: () => 1,
  getActiveCompany: () => ({ id: 1, name: 'Test Company' }),
  openPayslip: () => assert.fail('Generation must not open the preview'),
  setWorkspace: () => { navigations++; assert.fail('Generation must stay in Payroll'); },
  setReportPanel: () => assert.fail('Generation must not switch report tabs'),
  SELECTORS: { railButtons: [{ dataset: { railAction: 'reports' }, classList: { toggle: (name, active) => assert.equal(active, true) } }], reportsSection: { scrollIntoView() {} } },
  showAppMessage: (message) => messages.push(message),
  showPayslipNotification: (message) => notifications.push(message),
  setPayslipGenerationButton() {},
  setBulkPayslipGenerationButton() {},
  formatMonth: () => 'September 2026',
  flushPendingSave: async () => {
    if (shouldFailSave) throw Error('Deduction could not be saved');
    await saveBarrier;
  },
  apiRequest: async (url, options) => {
    if (url === '/api/payroll-reports/generate') {
      bulkRequests++;
      assert.equal(options.body.month, '2026-09');
      assert.deepEqual(Array.from(options.body.employeeIds), ['E001', 'E002']);
      startBulkRequest();
      await reportBarrier;
      return { report: savedReport, snapshot: {}, generatedCount: 2 };
    }
    requests++;
    assert.equal(url, '/api/payroll-reports/generate-entry');
    assert.equal(options.body.month, '2026-09');
    assert.equal(options.body.employeeId, 'E001');
    startRequest();
    if (shouldFail) throw Error('Connection unavailable');
    await reportBarrier;
    return { report: savedReport, snapshot: {}, generatedEmployeeId };
  },
  applyGeneratedPayrollResponse: () => { updates++; },
  renderPayrollWorkflow() {},
});
const start = source.indexOf('const pendingPayslipGenerations');
const end = source.indexOf('\nfunction renderGeneratedPayrollReports', start);
vm.runInContext(source.slice(start, end), context);
const timeout = setTimeout(() => {
  throw Error('Payslip generation test did not finish');
}, 2000);
(async () => {
  const first = context.generatePayslipForCurrentRecord(0);
  assert.equal(navigations, 0, 'Wait for successful generation before opening reports');
  assert.equal(requests, 0);
  await context.generatePayslipForCurrentRecord(0);
  assert.equal(requests, 0, 'Repeated clicks must not start another generation while payroll saves');
  releaseSave();
  await requestStarted;
  assert.equal(requests, 1);
  await context.generatePayslipForCurrentRecord(0);
  assert.equal(requests, 1, 'Repeated clicks must not start another generation while the report saves');
  assert.equal(notifications.length, 0, 'Success must wait for the database acknowledgment');
  month = '2026-10';
  releaseReport();
  await first;
  assert.equal(updates, 0, 'Previous-month response cannot replace current workspace');
  assert.deepEqual(notifications, ['Payslip generated for Test Employee.'], 'Show confirmation after the save completes during navigation');
  month = '2026-09';
  saveBarrier = Promise.resolve();
  shouldFailSave = true;
  await context.generatePayslipForCurrentRecord(0);
  assert.equal(requests, 1, 'A failed deduction save must prevent payslip generation');
  assert.ok(messages.some((message) => message.includes('Deduction could not be saved')));
  shouldFailSave = false;
  shouldFail = true;
  await context.generatePayslipForCurrentRecord(0);
  assert.ok(messages.some((message) => message.includes('generation failed')));
  assert.equal(navigations, 0, 'Failed generation stays in payroll');
  shouldFail = false;
  savedReport = null;
  await context.generatePayslipForCurrentRecord(0);
  assert.equal(notifications.length, 1, 'A missing saved report must not show success');
  assert.equal(updates, 0);
  savedReport = { id: 7 };
  generatedEmployeeId = 'E002';
  await context.generatePayslipForCurrentRecord(0);
  assert.equal(notifications.length, 1, 'A confirmation for a different employee must not show success');
  assert.equal(updates, 0);
  generatedEmployeeId = 'E001';
  await context.generatePayslipForCurrentRecord(0);
  assert.equal(updates, 1, 'Generation can be retried after failure');
  assert.equal(requests, 5);
  assert.equal(navigations, 0, "Successful generation stays in Payroll");
  assert.deepEqual(notifications, ['Payslip generated for Test Employee.', 'Payslip generated for Test Employee.']);

  reportBarrier = new Promise((resolve) => { releaseReport = resolve; });
  const entries = [{ record: context.currentRecords[0] }, { record: { employeeId: 'E002' } }];
  const bulkGeneration = context.generatePayslipsForEntries(entries);
  await bulkRequestStarted;
  await context.generatePayslipsForEntries(entries);
  assert.equal(bulkRequests, 1, 'A repeated bulk click must not send a duplicate request');
  assert.equal(notifications.length, 2, 'Bulk success must wait for the database acknowledgment');
  releaseReport();
  await bulkGeneration;
  assert.equal(updates, 2);
  assert.equal(notifications.at(-1), '2 payslips generated for September 2026.');
  console.log('Payslip navigation tests passed: confirmed database save, employee notification, duplicate prevention, workspace isolation, failure, and retry.');
})().catch((error) => { console.error(error); process.exitCode = 1; })
  .finally(() => clearTimeout(timeout));
