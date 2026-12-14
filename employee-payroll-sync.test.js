const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');
const { effectiveSalary } = require('./salary-progression');
const server = fs.readFileSync('server.js', 'utf8');
const client = fs.readFileSync('app.js', 'utf8');
let employee = { employee_id: 'E001', employee_name: 'Old Name', designation: 'Chef', base_salary: 15000, joining_date: '2026-01-01', opening_advance: 1000 };
const stored = { id: 1, company_id: 1, month: '2026-09', employee_id: 'E001', employee_name: 'Old Name', designation: 'Chef', increment: 500, extra_advance_added: 100, deduction_entered: 200, days_absent: 2, comment: 'Keep note' };
const history = [{ employee_id: 'E001', company_id: 1, month: '2026-08', present_salary: 15000, increment: 1000 }];
let monthReads = 0;
let historyReads = 0;
const employeeHistoryReads = [];
const context = vm.createContext({
  store: {
    listPayrollByMonthCompany: async () => { monthReads++; return [stored]; },
    listEmployeesByCompany: async () => [employee],
    listPayrollEntriesAll: async () => { historyReads++; return history; },
    listEmployeePayrollThroughMonth: async (...args) => { employeeHistoryReads.push(args); return [...history, stored]; },
  },
  effectiveSalary,
  buildAdvanceLedger: () => ({ latestAdvanceByEmployeeId: new Map([['E001', 800]]) }),
  resolveEmployeeStatusForMonth: (item) => ({ employeeStatus: item.status || 'working', leaveFrom: item.leave_from || '', leaveTo: '', terminatedOn: '' }),
});
const start = server.indexOf('async function listMergedPayrollMonthRecords');
const end = server.indexOf('\nfunction createToken', start);
vm.runInContext(server.slice(start, end), context);

function testPayrollIncrementBadge() {
  const badge = { hidden: true, textContent: '' };
  const record = { employeeId: 'E001', increment: 0 };
  const editor = {
    dataset: { index: '0' },
    querySelector(selector) {
      assert.equal(selector, '[data-payroll-increment]');
      return badge;
    },
  };
  const browser = vm.createContext({
    payrollEditorIsCurrent: () => true,
    payrollRecordScope: { companyId: 2, month: '2026-09' },
    currentRecords: [record],
    SELECTORS: {
      payrollBody: {
        querySelector(selector) {
          assert.equal(selector, '.payroll-entry-card');
          return editor;
        },
      },
    },
    window: {},
  });
  for (const [first, next] of [
    ['getSalaryIncrements', 'renderEmployeeTable'],
    ['updatePayrollIncrementBadge', 'renderPayrollTable'],
    ['formatCurrency', 'formatDateTime'],
  ]) {
    const start = client.indexOf(`function ${first}(`);
    const end = client.indexOf(`\nfunction ${next}(`, start);
    vm.runInContext(client.slice(start, end), browser);
  }

  browser.updatePayrollIncrementBadge();
  assert.equal(badge.hidden, true, 'A zero increment and no history should hide the badge');

  browser.window.allPayrollRecords = [
    { companyId: 2, employeeId: 'E001', month: '2026-07', increment: '1500' },
    { company_id: 2, employeeId: 'E001', month: '2026-06', increment: 1000 },
    { companyId: 2, employeeId: 'E001', month: '2026-08', increment: -500 },
    { companyId: 2, employeeId: 'E001', month: '2026-09', increment: 9500 },
    { companyId: 2, employeeId: 'E001', month: '2026-10', increment: 9000 },
    { companyId: 2, employeeId: 'E002', month: '2026-08', increment: 8500 },
    { companyId: 1, employeeId: 'E001', month: '2026-08', increment: 8000 },
    { companyId: 2, employeeId: 'E001', month: '2026-00', increment: 7500 },
  ];
  browser.updatePayrollIncrementBadge();
  assert.equal(badge.hidden, false, 'The badge should appear when payroll history finishes loading');
  assert.equal(badge.textContent, 'Last increment · July 2026 · +₹1,500.00', 'Only positive increments for this employee, company and month are eligible');

  record.increment = '2000';
  browser.updatePayrollIncrementBadge();
  assert.equal(badge.textContent, 'Last increment · September 2026 · +₹2,000.00', 'The current payroll record should supersede a cached value for the same month');

  record.increment = '0';
  browser.updatePayrollIncrementBadge();
  assert.equal(badge.textContent, 'Last increment · July 2026 · +₹1,500.00', 'Clearing the current increment should recover the previous month without showing a stale cached value');

  record.employeeId = 'E003';
  browser.updatePayrollIncrementBadge();
  assert.equal(badge.hidden, true, 'An employee without an increment should have no badge');
  assert.equal(badge.textContent, '');
}

(async () => {
  const first = (await context.listMergedPayrollMonthRecords('2026-09', 1))[0];
  assert.equal(first.presentSalary, 16000);
  employee = { ...employee, employee_name: 'Updated Name', designation: 'Head Chef', base_salary: 18000, joining_date: '2026-02-01', nationality: 'Indian', status: 'leave', leave_from: '2026-09-20' };
  const updated = (await context.listMergedPayrollMonthRecords('2026-09', 1))[0];
  assert.equal(updated.employeeName, 'Updated Name');
  assert.equal(updated.designation, 'Head Chef', 'Old monthly designation cannot override employee edits');
  assert.equal(updated.presentSalary, 18000);
  assert.equal(updated.joiningDate, '2026-02-01');
  assert.equal(updated.nationality, 'Indian');
  assert.equal(updated.employeeStatus, 'leave');
  assert.equal(updated.leaveFrom, '2026-09-20');
  assert.equal(updated.increment, 500);
  assert.equal(updated.extraAdvanceAdded, 100);
  assert.equal(updated.deductionEntered, 200);
  assert.equal(updated.daysAbsent, 2);
  assert.equal(updated.comment, 'Keep note');
  assert.equal(updated.oldAdvanceTaken, 800);

  const selected = await context.listMergedPayrollMonthRecords('2026-09', 1, 'E001');
  assert.equal(selected.length, 1);
  assert.deepEqual(selected[0], updated, 'Single generation must calculate payroll like the full editor');
  assert.deepEqual(employeeHistoryReads, [[1, 'E001', '2026-09']]);
  assert.equal(monthReads, 2, 'Single generation uses its scoped history for the current month');
  assert.equal(historyReads, 2, 'Single generation does not load company-wide or cross-company history');

  let selectedMonth = '2026-09';
  let selectedCompanyId = 1;
  const earlierRequest = Promise.withResolvers();
  const requests = [];
  const browser = vm.createContext({
    getSelectedMonth: () => selectedMonth,
    getSelectedCompanyId: () => selectedCompanyId,
    payrollMonthUrl: (month, companyId) => `/api/payroll/${month}?companyId=${companyId}`,
    flushPendingSave: async () => {},
    toMoney: (value) => Number(value) || 0,
    payrollRecordScope: null,
    payrollLoadRequest: null,
    savedPayrollDeductions: new Map(),
    apiRequest: async (url) => {
      requests.push(url);
      if (url === '/api/payroll/2026-10?companyId=1') return earlierRequest.promise;
      if (url === '/api/payroll/2026-11?companyId=2') {
        return {
          records: [{ ...updated, companyId: 2, month: '2026-11', employeeName: 'Second Company Employee', deductionEntered: 0 }],
          savedDeductions: [{ employeeId: 'E001', deductionEntered: 5000 }],
        };
      }
      return {
        records: [{ ...updated, id: null, presentSalary: 19000, employeeName: 'Stale Name', designation: 'Stale Role' }],
      };
    },
    employeeMaster: [{ employeeId: 'E001', employeeName: 'Updated Name', designation: 'Head Chef', baseSalary: 18000 }],
    employeeMasterCompanyId: 1,
    resolveEmployeeStatusForMonth: () => ({ employeeStatus: 'working' }),
    isPayrollVisibleForMonth: () => true,
    activePayrollEmployeeId: '', renderPayrollTable() {}, setSaveStatus() {}, renderPayrollWorkflow() {}, renderDashboardInsights() {}, showAppMessage(message) { throw Error(message); },
  });
  const clientStart = client.indexOf('function payrollScopeIsSelected(');
  const clientEnd = client.indexOf('\nfunction payrollReportsUrl', clientStart);
  vm.runInContext(client.slice(clientStart, clientEnd), browser);
  const differenceStart = client.indexOf('function getSavedDeductionDifference(');
  const differenceEnd = client.indexOf('\nfunction updateSavedDeductionNotice(', differenceStart);
  vm.runInContext(client.slice(differenceStart, differenceEnd), browser);
  await browser.loadMonthRecords();
  assert.equal(browser.currentRecords[0].presentSalary, 19000, 'Carried-forward salary survives loading an unsaved month');
  assert.equal(browser.currentRecords[0].employeeName, 'Updated Name');
  assert.equal(browser.currentRecords[0].designation, 'Head Chef');

  selectedMonth = '2026-10';
  const earlierLoad = browser.loadMonthRecords();
  await new Promise(setImmediate);
  assert.equal(requests.at(-1), '/api/payroll/2026-10?companyId=1');
  assert.equal(browser.payrollEditorIsCurrent(), false);

  selectedMonth = '2026-11';
  selectedCompanyId = 2;
  assert.equal(await browser.loadMonthRecords(), true);
  assert.equal(requests.at(-1), '/api/payroll/2026-11?companyId=2');
  assert.equal(browser.payrollEditorIsCurrent(), true);

  earlierRequest.resolve({
    records: [{ ...updated, companyId: 1, month: '2026-10', deductionEntered: 1000 }],
    savedDeductions: [{ employeeId: 'E001', deductionEntered: 2500 }],
  });
  assert.equal(await earlierLoad, false, 'Older GET must not overwrite the current payroll');
  const [currentRecord] = browser.currentRecords;
  assert.equal(currentRecord.companyId, 2);
  assert.equal(currentRecord.month, '2026-11');
  assert.equal(currentRecord.employeeName, 'Second Company Employee', 'Matching IDs must not merge employee details across companies');
  assert.equal(currentRecord.deductionEntered, 0, 'Loading must preserve an explicit zero live deduction');
  assert.equal(browser.getSavedDeductionDifference(currentRecord), 5000, 'Offer only the deduction saved in the selected payroll report');
  assert.equal(browser.getSavedDeductionDifference({ ...currentRecord, deductionEntered: '5000' }), null, 'A matching deduction needs no recovery');
  testPayrollIncrementBadge();
  console.log('Employee payroll sync tests passed: current employee details, pay carry-forward, isolated monthly loads, saved deduction comparison, and increment history.');
})().catch((error) => { console.error(error); process.exitCode = 1; });
