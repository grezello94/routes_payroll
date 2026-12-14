const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');
const source = fs.readFileSync('server.js', 'utf8');
const handlers = {};
const records = Array.from({ length: 27 }, (_, index) => ({ employeeId: `E${index + 1}`, positionIndex: index, presentSalary: 15000 + index }));
let saves = 0;
let builds = 0;
let payload;
let buildEmployeeId;
const previousRecord = { employeeId: 'E27', positionIndex: 26, presentSalary: 9000 };
let getReportByMonthCompany = async () => ({ snapshot_json: JSON.stringify({ records: [previousRecord] }) });
let saveReport = async () => {};
const context = vm.createContext({
  app: {
    post: (route, ...args) => { handlers[route] = args.at(-1); },
    get: (route, ...args) => { handlers[route] = args.at(-1); },
  },
  authMiddleware() {},
  isValidMonth: (month) => /^\d{4}-(0[1-9]|1[0-2])$/.test(month),
  sanitizeText: (value, max) => String(value ?? '').trim().slice(0, max),
  resolveCompanyId: async () => 1,
  buildPayrollReportSnapshot: async (month, companyId, employeeId) => {
    builds++;
    buildEmployeeId = employeeId;
    return { company: { id: companyId }, month, records: employeeId ? records.filter((record) => record.employeeId === employeeId) : records };
  },
  listMergedPayrollMonthRecords: async () => [{ employeeId: 'E1', deductionEntered: 0 }],
  parseSnapshotJson: (value) => JSON.parse(value || '{}'),
  toNumber: (value) => Number.isFinite(Number(value)) ? Number(value) : 0,
  dbRowToPayrollReport: (row) => ({ id: row.id, month: row.month, employeeCount: row.employee_count }),
  isStoreUnavailableError: () => false,
  console,
  store: {
    getPayrollReportByMonthCompany: (...args) => getReportByMonthCompany(...args),
    savePayrollReportSnapshot: async (month, companyId, data, existing) => {
      saves++;
      payload = data;
      await saveReport(month, companyId, data, existing);
      return { id: 7 };
    },
  },
});
const start = source.indexOf('const pendingPayrollReportWrites');
const end = source.indexOf('app.post("/api/payroll/restore",', start);
vm.runInContext(source.slice(start, end), context);
const payrollGetStart = source.indexOf('async function getSavedPayrollDeductions(');
const payrollGetEnd = source.indexOf('app.put("/api/payroll/:month",', payrollGetStart);
vm.runInContext(source.slice(payrollGetStart, payrollGetEnd), context);
async function call(route, body, params) {
  let status = 200;
  let result;
  await handlers[route]({ body, params }, { status(code) { status = code; return this; }, json(data) { result = data; } });
  return { status, result };
}
(async () => {
  let response = await call('/api/payroll-reports/generate', { month: '2026-09', employeeIds: records.map((record) => record.employeeId) });
  assert.equal(response.status, 200);
  assert.equal(response.result.generatedCount, 27);
  assert.equal(saves, 1, '27 employees must use one report save');
  assert.equal(builds, 1, '27 employees must use one payroll build');
  assert.equal(payload.employeeCount, 27);
  response = await call('/api/payroll-reports/generate', { month: '2026-09', employeeIds: ['E1', 'E1', 'E2'] });
  assert.equal(response.result.generatedCount, 2);
  assert.equal(payload.snapshot.records.length, 3);
  assert.equal(payload.snapshot.records.find((record) => record.employeeId === 'E27').presentSalary, 9000, 'Filtered generation preserves unselected payslips');
  const before = saves;
  assert.equal((await call('/api/payroll-reports/generate', { month: '2026-09', employeeIds: ['missing'] })).status, 404);
  assert.equal((await call('/api/payroll-reports/generate', { month: '2026-09', employeeIds: [] })).status, 400);
  assert.equal(saves, before, 'Invalid selections must not save reports');
  response = await call('/api/payroll-reports/generate', { month: '2026-09' });
  assert.equal(response.result.generatedCount, 27, 'Existing whole-month API remains supported');
  const beforeBuild = builds;
  response = await call('/api/payroll-reports/generate-entry', { month: '2026-09', employeeId: 'E1' });
  assert.equal(response.status, 200);
  assert.equal(builds - beforeBuild, 1, 'Single payslip must not rebuild payroll twice');
  assert.equal(buildEmployeeId, 'E1', 'Single generation must build only the requested employee');
  assert.equal(response.result.generatedEmployeeId, 'E1');
  assert.equal(response.result.report.employeeCount, 2);

  const delayedWrite = Promise.withResolvers();
  const firstStarted = Promise.withResolvers();
  let savedReport = null;
  let reportReads = 0;
  let firstResponseSent = false;
  getReportByMonthCompany = async () => { reportReads++; return savedReport; };
  saveReport = async (_month, _companyId, data, existing) => {
    if (!existing) {
      firstStarted.resolve();
      await delayedWrite.promise;
    }
    savedReport = { id: 7, checked_at: data.checkedAt, snapshot_json: JSON.stringify(data.snapshot) };
  };
  const firstGeneration = call('/api/payroll-reports/generate-entry', { month: '2026-09', employeeId: 'E1' })
    .then((result) => { firstResponseSent = true; return result; });
  await firstStarted.promise;
  const secondGeneration = call('/api/payroll-reports/generate', { month: '2026-09', employeeIds: ['E2'] });
  await new Promise(setImmediate);
  assert.equal(firstResponseSent, false, 'Generation must wait for the database write');
  assert.equal(reportReads, 1, 'Parallel requests wait before loading the snapshot they will replace');
  delayedWrite.resolve();
  assert.equal((await firstGeneration).status, 200);
  assert.equal((await secondGeneration).status, 200);
  assert.deepEqual(JSON.parse(savedReport.snapshot_json).records.map((record) => record.employeeId), ['E1', 'E2']);

  const successfulWrite = saveReport;
  saveReport = async () => { throw new Error('Synthetic persistence failure'); };
  const failedGeneration = await call('/api/payroll-reports/generate', { month: '2026-09', employeeIds: ['E3'] });
  assert.equal(failedGeneration.status, 500);
  assert.equal(failedGeneration.result.report, undefined, 'A rejected database write must not return a generated report');
  saveReport = successfulWrite;
  assert.equal((await call('/api/payroll-reports/generate-entry', { month: '2026-09', employeeId: 'E3' })).status, 200);
  assert.deepEqual(JSON.parse(savedReport.snapshot_json).records.map((record) => record.employeeId), ['E1', 'E2', 'E3']);

  const month = '2026-11';
  const savedSnapshot = { company: { id: 1 }, month, records: [
    { employeeId: 'E1', deductionEntered: '5000.50' },
    { employeeId: 'E2', deductionEntered: 0 },
    { employeeId: 'E3', deductionEntered: -100 },
    { employeeId: 'E4', deductionEntered: 'Infinity' },
  ] };
  let report = { generated_at: '2026-12-01', snapshot_json: JSON.stringify(savedSnapshot) };
  let lookupArgs;
  getReportByMonthCompany = async (...args) => { lookupArgs = args; return report; };
  const getPayroll = () => call('/api/payroll/:month', undefined, { month });
  response = await getPayroll();
  assert.equal(response.status, 200);
  assert.deepEqual(lookupArgs, [month, 1]);
  assert.equal(response.result.records[0].deductionEntered, 0, 'A saved payslip must leave the live deduction unchanged');
  assert.deepEqual(JSON.parse(JSON.stringify(response.result.savedDeductions)), [{ employeeId: 'E1', deductionEntered: 5000.5 }]);
  report = { ...report, snapshot_json: JSON.stringify({ ...savedSnapshot, month: '2026-10' }) };
  assert.equal((await getPayroll()).result.savedDeductions.length, 0);
  report = { ...report, generated_at: '', snapshot_json: JSON.stringify(savedSnapshot) };
  assert.equal((await getPayroll()).result.savedDeductions.length, 0);
  getReportByMonthCompany = async () => { throw new Error('Report store unavailable'); };
  response = await getPayroll();
  assert.equal(response.status, 200, 'Report lookup failure must leave live payroll available');
  assert.equal(response.result.savedDeductions.length, 0);
  console.log('Payroll generation and saved deduction comparison tests passed.');
})().catch((error) => { console.error(error); process.exitCode = 1; });
