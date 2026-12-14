const express = require("express");
const fs = require("fs");
const path = require("path");
const crypto = require("crypto");
const os = require("os");
const bcrypt = require("bcryptjs");
const jwt = require("jsonwebtoken");
const nodemailer = require("nodemailer");
const admin = require("firebase-admin");
const { effectiveSalary } = require("./salary-progression");
const { createBackupScheduler } = require("./backup-scheduler");
const { createDriveBackupUploader } = require("./google-drive-backup");

function loadLocalEnv(baseDir) {
  const possiblePaths = [".env.local", ".env.local.txt", "env.local", ".env", ".env.txt"];
  let envPath = null;
  let content = "";

  for (const p of possiblePaths) {
    const candidate = path.join(baseDir, p);
    if (fs.existsSync(candidate)) {
      envPath = candidate;
      content = fs.readFileSync(candidate, "utf8");
      if (content.includes("{\\rtf1")) {
        console.error(`\n[!] ERROR: Your ${p} file is saved as Rich Text (RTF). Please save it as Plain Text.\n`);
        return;
      }
      break;
    }
  }

  if (!envPath) return;

  const lines = content.split(/\r?\n/);
  let loadedCount = 0;
  for (const rawLine of lines) {
    const line = rawLine.trim();
    if (!line || line.startsWith("#")) continue;
    const eqIndex = line.indexOf("=");
    if (eqIndex <= 0) continue;

    let key = line.slice(0, eqIndex).trim();
    if (key.toLowerCase().startsWith("export ")) key = key.slice(7).trim();
    if (!key || Object.prototype.hasOwnProperty.call(process.env, key)) continue;

    let value = line.slice(eqIndex + 1).trim();
    if (/^["'“‘].*["'”’]$/.test(value)) {
      value = value.slice(1, -1);
    }
    process.env[key] = value;
    loadedCount++;
  }
  console.log(`[System] Loaded ${loadedCount} environment variables from ${path.basename(envPath)}`);
}

loadLocalEnv(__dirname);

const { createStore } = require("./datastore");

const app = express();
const PORT = Number(process.env.PORT || 5501);
const HOST = process.env.HOST || "0.0.0.0";
const IS_VERCEL = String(process.env.VERCEL || "").toLowerCase() === "1";
const IS_PRODUCTION = String(process.env.NODE_ENV || "").toLowerCase() === "production";
const JWT_SECRET = process.env.JWT_SECRET || "routes_payroll_dev_secret_change_me";
const FIREBASE_WEB_API_KEY = process.env.FIREBASE_WEB_API_KEY || "AIzaSyCqK3ZVR-9qN9WmsXycGzYkar5hnZBEpW0";
const SUPABASE_URL = String(process.env.SUPABASE_URL || "").replace(/\/+$/, "");
const SUPABASE_ANON_KEY = String(process.env.SUPABASE_ANON_KEY || "").trim();
const SUPABASE_SERVICE_ROLE_KEY = String(process.env.SUPABASE_SERVICE_ROLE_KEY || "").trim();
const SUPABASE_REQUEST_TIMEOUT_MS = Math.max(1000, Number(process.env.SUPABASE_REQUEST_TIMEOUT_MS || 30000));
const CRON_SECRET = String(process.env.CRON_SECRET || "").trim();
const store = createStore({ baseDir: __dirname });
const RATE_BUCKETS = new Map();
const AUTH_CACHE = new Map();
let startupDegradedError = null;
let startupReady = false;
let startupState = "pending";
let startupInitPromise = null;

app.use(express.json({ limit: "10mb" }));
// Serve only public application assets; database files and backups stay private.
const PUBLIC_ASSETS = new Set([
  "/", "/index.html", "/styles.css", "/employee-workspace.css", "/payroll-workspace.css", "/dashboard-workspace.css", "/reports-workspace.css", "/workspace-states.css", "/app.js", "/salary-progression.js",
  "/sw.js", "/manifest.webmanifest", "/reset-password.html", "/reset-password.js",
  "/verify-email.html", "/verify-email.js",
  "/icons/icon-192.svg", "/icons/icon-512.svg",
  "/icons/routes-logo.png", "/icons/routes-logo-no-bg.png",
]);
app.use((req, res, next) => {
  if (req.path === "/api" || req.path.startsWith("/api/")) {
    res.set("Cache-Control", "no-store");
    return next();
  }
  if (PUBLIC_ASSETS.has(req.path)) return next();
  // Preserve client-side navigation while blocking direct access to private files.
  if (req.path.includes(".") || req.path.startsWith("/data/") || req.path.startsWith("/node_modules/")) {
    return res.status(404).end();
  }
  next();
});
const servePublicAsset = express.static(__dirname, { index: "index.html", dotfiles: "deny" });
app.use((req, res, next) => {
  if (!PUBLIC_ASSETS.has(req.path)) return next();
  return servePublicAsset(req, res, next);
});

function isValidMonth(month) {
  return /^\d{4}-(0[1-9]|1[0-2])$/.test(month);
}

function toNumber(value) {
  const num = Number(value);
  return Number.isFinite(num) ? num : 0;
}

function clamp(value, min, max) {
  return Math.max(min, Math.min(max, value));
}

function sanitizeText(value, maxLength = 200) {
  return String(value ?? "")
    .replace(/\s+/g, " ")
    .trim()
    .slice(0, maxLength);
}

function sanitizeEmail(value) {
  return String(value ?? "")
    .trim()
    .toLowerCase()
    .slice(0, 120);
}

function isValidEmail(value) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(value || ""));
}

function isStrongPassword(value) {
  const raw = String(value || "");
  if (raw.length < 8 || raw.length > 80) return false;
  if (!/[a-z]/.test(raw)) return false;
  if (!/[A-Z]/.test(raw)) return false;
  if (!/[0-9]/.test(raw)) return false;
  return true;
}

function getLanAddress() {
  const interfaces = os.networkInterfaces();
  const candidates = [];
  for (const entries of Object.values(interfaces)) {
    for (const entry of entries || []) {
      if (entry.family === "IPv4" && !entry.internal && entry.address) {
        candidates.push(entry.address);
      }
    }
  }
  return candidates.find((address) => (
    address.startsWith("192.168.")
    || address.startsWith("10.")
    || /^172\.(1[6-9]|2\d|3[0-1])\./.test(address)
  )) || candidates.find((address) => !address.startsWith("169.254.")) || "";
}

function isUserEmailVerified(user) {
  return user?.email_verified !== false && user?.email_verified !== 0;
}

function cacheUser(user) {
  if (!user) return;
  const normalizedUser = {
    id: String(user.id || ""),
    username: String(user.username || ""),
    email: String(user.email || ""),
    email_verified: isUserEmailVerified(user),
    password_hash: String(user.password_hash || ""),
  };
  if (normalizedUser.id) AUTH_CACHE.set(`id:${normalizedUser.id}`, normalizedUser);
  if (normalizedUser.username) AUTH_CACHE.set(`username:${normalizedUser.username.toLowerCase()}`, normalizedUser);
  if (normalizedUser.email) AUTH_CACHE.set(`email:${normalizedUser.email.toLowerCase()}`, normalizedUser);
}

function getCachedUserByIdentifier(identifier) {
  const normalized = String(identifier || "").trim().toLowerCase();
  return AUTH_CACHE.get(`username:${normalized}`) || AUTH_CACHE.get(`email:${normalized}`) || null;
}

function isQuotaExceededError(error) {
  const message = String(error?.message || "").toLowerCase();
  return error?.code === 8 || message.includes("quota exceeded");
}

function isStoreUnavailableError(error) {
  const message = String(error?.message || "").toLowerCase();
  const causeMessage = String(error?.cause?.message || "").toLowerCase();
  return message.includes("fetch failed")
    || message.includes("request timed out")
    || message.includes("network")
    || message.includes("socket")
    || causeMessage.includes("enotfound")
    || causeMessage.includes("eai_again")
    || causeMessage.includes("timed out")
    || causeMessage.includes("network");
}

function startupStatusPayload() {
  if (startupState === "pending") {
    return { ok: true, pending: true, degraded: false, provider: store.provider };
  }
  if (!startupDegradedError) {
    return { ok: true, pending: false, degraded: false, provider: store.provider };
  }
  return {
    ok: true,
    pending: false,
    degraded: true,
    provider: store.provider,
    reason: isQuotaExceededError(startupDegradedError) ? "cloud_quota_exceeded" : "startup_failed",
  };
}

function fallbackCompanies() {
  return [
    {
      id: 1,
      name: "Red Lantern Restaurant",
      logo_data_url: "",
    },
  ];
}

const MONTHLY_BACKUP_DIR = IS_VERCEL
  ? path.join("/tmp", "routes-payroll", "monthly-backups")
  : path.join(__dirname, "data", "monthly-backups");

function ensureMonthlyBackupDir() {
  fs.mkdirSync(MONTHLY_BACKUP_DIR, { recursive: true });
}

function monthIsoFromDate(date) {
  return `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, "0")}`;
}

function monthBounds(isoMonth) {
  const [year, month] = String(isoMonth || "").split("-").map((item) => Number(item));
  return {
    start: new Date(year, month - 1, 1),
    end: new Date(year, month, 0),
  };
}

function parseIsoDate(value) {
  if (!isIsoDate(value)) return null;
  const parsed = new Date(`${value}T00:00:00`);
  return Number.isNaN(parsed.getTime()) ? null : parsed;
}

function resolveEmployeeStatusForMonth(employee, month) {
  const rawStatus = String(employee?.status || "working").toLowerCase();
  const status = rawStatus === "leave" || rawStatus === "resumed" || rawStatus === "terminated" ? rawStatus : "working";
  const leaveFrom = String(employee?.leave_from || employee?.leaveFrom || "");
  const leaveTo = String(employee?.leave_to || employee?.leaveTo || "");
  const terminatedOn = String(employee?.terminated_on || employee?.terminatedOn || "");
  const { start, end } = monthBounds(month);
  const leaveFromDate = parseIsoDate(leaveFrom);
  const leaveToDate = parseIsoDate(leaveTo);
  const terminatedOnDate = parseIsoDate(terminatedOn);

  if (terminatedOnDate && terminatedOnDate <= end) {
    return {
      employeeStatus: "terminated",
      leaveFrom: "",
      leaveTo: "",
      terminatedOn,
    };
  }

  if (leaveFromDate) {
    if (leaveFromDate > end) {
      return {
        employeeStatus: "working",
        leaveFrom: "",
        leaveTo: "",
        terminatedOn: "",
      };
    }

    if (leaveToDate) {
      if (leaveToDate <= start) {
        return {
          employeeStatus: status === "resumed" ? "resumed" : "working",
          leaveFrom,
          leaveTo,
          terminatedOn: "",
        };
      }
      if (leaveToDate <= end) {
        return {
          employeeStatus: "resumed",
          leaveFrom,
          leaveTo,
          terminatedOn: "",
        };
      }
    }

    return {
      employeeStatus: "leave",
      leaveFrom,
      leaveTo: "",
      terminatedOn: "",
    };
  }

  return {
    employeeStatus: status,
    leaveFrom: status === "leave" ? leaveFrom : "",
    leaveTo: status === "resumed" ? leaveTo : "",
    terminatedOn: status === "terminated" ? terminatedOn : "",
  };
}

const backupScheduler = createBackupScheduler({
  driveUploader: createDriveBackupUploader(),
  directory: process.env.BACKUP_DIR || MONTHLY_BACKUP_DIR,
  getPayload: () => getSystemBackupPayload(),
  getProvider: () => store.provider,
});

async function getSystemBackupPayload(userId = null) {
  let companies = await store.listCompaniesById();
  if (userId) {
    companies = companies.filter(c => c.owner_id === userId || !c.owner_id);
  }
  const rows = await store.listPayrollEntriesAll();
  const employees = [];
  const entries = [];
  const designations = [];
  const reports = [];
  for (const company of companies) {
    // eslint-disable-next-line no-await-in-loop
    const companyEmployees = await store.listEmployeesByCompany(company.id);
    employees.push(...companyEmployees.map(dbRowToEmployee));
    const openingAdvanceByEmployeeId = new Map(
      companyEmployees.map((employee) => [
        String(employee.employee_id || ""),
        Number(employee.opening_advance || 0),
      ])
    );
    const companyRows = rows.filter((row) => Number(row.company_id) === Number(company.id));
    const advanceLedger = buildAdvanceLedger(companyRows, openingAdvanceByEmployeeId);
    entries.push(
      ...companyRows.map((row) => dbRowToRecord(
        row,
        advanceLedger.normalizedByRowId.get(Number(row.id)) || null
      ))
    );
    // eslint-disable-next-line no-await-in-loop
    const companyDesignations = await store.listDesignationPresets(company.id);
    designations.push(...companyDesignations.map(dbRowToDesignation));
    // eslint-disable-next-line no-await-in-loop
    const companyReports = await store.listPayrollReportsByCompany(company.id);
    for (const r of companyReports) {
      reports.push({
        id: r.id,
        companyId: r.company_id || r.companyId || company.id,
        month: r.month,
        checkedAt: r.checked_at || r.checkedAt || "",
        generatedAt: r.generated_at || r.generatedAt || "",
        employeeCount: r.employee_count || r.employeeCount || 0,
        snapshotJson: r.snapshot_json || r.snapshotJson || "",
        legacy: r.legacy || false,
      });
    }
  }

  return {
    companies: companies.map((company) => ({
      id: company.id,
      name: company.name,
      logoDataUrl: company.logo_data_url || "",
    })),
    employees,
    designations,
    entries,
    reports,
  };
}


function authProvider() {
  return store.provider === "supabase" ? "supabase" : "firebase";
}

function firebaseAuth() {
  return admin.auth();
}

function hasSupabaseAuthConfig() {
  return Boolean(SUPABASE_URL && SUPABASE_ANON_KEY && SUPABASE_SERVICE_ROLE_KEY);
}

async function fetchWithTimeout(url, options = {}, timeoutMs = SUPABASE_REQUEST_TIMEOUT_MS) {
  const maxRetries = (!options.method || options.method === "GET") ? 3 : 2;
  let lastError;

  for (let attempt = 0; attempt < maxRetries; attempt += 1) {
    const controller = new AbortController();
    const timeoutId = setTimeout(() => controller.abort(), timeoutMs);

    try {
      const response = await fetch(url, { cache: "no-store", ...options, signal: controller.signal });
      clearTimeout(timeoutId);
      if (response.status >= 502 && response.status <= 504) {
        throw new Error(`Gateway Error ${response.status}`);
      }
      return response;
    } catch (error) {
      clearTimeout(timeoutId);
      lastError = error;
      if (error?.name === "AbortError") {
        lastError = new Error(`Request timed out after ${timeoutMs}ms.`);
      }
      if (attempt < maxRetries - 1) {
        await new Promise((resolve) => setTimeout(resolve, 1000 * (attempt + 1)));
      }
    }
  }
  throw lastError;
}

async function supabaseAuthAdmin(pathname, { method = "GET", body } = {}) {
  if (!hasSupabaseAuthConfig()) {
    throw new Error("Supabase Auth is not configured. Set SUPABASE_URL, SUPABASE_ANON_KEY, and SUPABASE_SERVICE_ROLE_KEY.");
  }

  const response = await fetchWithTimeout(`${SUPABASE_URL}${pathname}`, {
    method,
    headers: {
      apikey: SUPABASE_SERVICE_ROLE_KEY,
      Authorization: `Bearer ${SUPABASE_SERVICE_ROLE_KEY}`,
      "Content-Type": "application/json",
    },
    body: body === undefined ? undefined : JSON.stringify(body),
  });

  const payload = await response.json().catch(() => ({}));
  if (!response.ok) {
    const error = new Error(payload?.msg || payload?.error_description || payload?.message || "Supabase auth request failed.");
    error.code = payload?.code || response.status;
    throw error;
  }
  return payload;
}

async function supabaseAuthPasswordSignIn(email, password) {
  if (!hasSupabaseAuthConfig()) {
    throw new Error("Supabase Auth is not configured. Set SUPABASE_URL, SUPABASE_ANON_KEY, and SUPABASE_SERVICE_ROLE_KEY.");
  }

  const response = await fetchWithTimeout(`${SUPABASE_URL}/auth/v1/token?grant_type=password`, {
    method: "POST",
    headers: {
      apikey: SUPABASE_ANON_KEY,
      Authorization: `Bearer ${SUPABASE_ANON_KEY}`,
      "Content-Type": "application/json",
    },
    body: JSON.stringify({ email, password }),
  });

  const payload = await response.json().catch(() => ({}));
  if (!response.ok) {
    const message = String(payload?.error_code || payload?.error || payload?.msg || "").toLowerCase();
    if (message.includes("invalid") || message.includes("credentials")) {
      const error = new Error("Invalid username or password.");
      error.code = "auth/invalid-login";
      throw error;
    }
    throw new Error(payload?.msg || payload?.error_description || payload?.message || "Supabase sign-in failed.");
  }

  return payload;
}

async function listAllFirebaseAuthUsers() {
  const users = [];
  let nextPageToken;
  do {
    // eslint-disable-next-line no-await-in-loop
    const page = await firebaseAuth().listUsers(1000, nextPageToken);
    users.push(...(page.users || []));
    nextPageToken = page.pageToken;
  } while (nextPageToken);
  return users;
}

async function listAllSupabaseAuthUsers() {
  const users = [];
  let page = 1;

  while (true) {
    // eslint-disable-next-line no-await-in-loop
    const payload = await supabaseAuthAdmin(`/auth/v1/admin/users?page=${page}&per_page=200`);
    const batch = Array.isArray(payload?.users) ? payload.users : [];
    users.push(...batch);
    if (batch.length < 200) break;
    page += 1;
  }

  return users;
}

async function listAllAuthUsers() {
  if (authProvider() === "supabase") {
    return listAllSupabaseAuthUsers();
  }
  return listAllFirebaseAuthUsers();
}

async function countAuthUsers() {
  return store.countUsers();
}

function authUserEmailVerified(authUser) {
  if (!authUser) return false;
  if (typeof authUser.email_confirmed_at === "string" && authUser.email_confirmed_at) return true;
  if (authUser.email_confirmed_at instanceof Date) return true;
  return Boolean(authUser.user_metadata?.email_verified);
}

function authUserUsername(authUser) {
  const metadataUsername = sanitizeText(authUser?.user_metadata?.username, 40);
  if (metadataUsername) return metadataUsername;
  const email = sanitizeEmail(authUser?.email);
  if (!email) return "";
  return sanitizeText(email.split("@")[0], 40);
}

async function reconcileSupabaseUserFromAuth(identifier) {
  if (store.provider !== "supabase") return null;

  const normalized = sanitizeEmail(identifier) || sanitizeText(identifier, 120).toLowerCase();
  if (!normalized) return null;

  const authUsers = await listAllSupabaseAuthUsers();
  const authUser = authUsers.find((candidate) => {
    const email = sanitizeEmail(candidate?.email);
    const username = sanitizeText(candidate?.user_metadata?.username, 40).toLowerCase();
    return email === normalized || username === normalized;
  });

  if (!authUser?.id || !authUser?.email) return null;

  let storeUser = await store.getUserById(String(authUser.id));
  if (storeUser) return storeUser;

  storeUser = await store.findUserByEmail(String(authUser.email));
  if (storeUser) return storeUser;

  const username = authUserUsername(authUser);
  if (!username) return null;

  await store.createUser(username, String(authUser.email), "", {
    id: String(authUser.id),
    emailVerified: authUserEmailVerified(authUser),
  });

  return store.getUserById(String(authUser.id));
}

async function signInWithFirebasePassword(email, password) {
  const response = await fetchWithTimeout(
    `https://identitytoolkit.googleapis.com/v1/accounts:signInWithPassword?key=${encodeURIComponent(FIREBASE_WEB_API_KEY)}`,
    {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        email,
        password,
        returnSecureToken: true,
      }),
    }
  );

  const payload = await response.json().catch(() => ({}));
  if (!response.ok) {
    const message = String(payload?.error?.message || "").toUpperCase();
    if (message.includes("INVALID_LOGIN_CREDENTIALS") || message.includes("INVALID_PASSWORD") || message.includes("EMAIL_NOT_FOUND")) {
      const error = new Error("Invalid username or password.");
      error.code = "auth/invalid-login";
      throw error;
    }
    throw new Error(payload?.error?.message || "Firebase sign-in failed.");
  }

  return payload;
}

async function createAuthUser({ email, password, username, emailVerified }) {
  if (store.provider !== "firebase") {
    return {
      id: crypto.randomUUID(),
      email,
    };
  }

  const firebaseUser = await firebaseAuth().createUser({
    email,
    password,
    displayName: username,
    emailVerified: Boolean(emailVerified),
  });
  return {
    id: String(firebaseUser.uid || ""),
    email: String(firebaseUser.email || email || ""),
  };
}

async function signInWithAuthPassword(email, password, passwordHash = "") {
  if (store.provider !== "firebase") {
    const normalizedHash = String(passwordHash || "");
    if (!normalizedHash) {
      const error = new Error("Invalid username or password.");
      error.code = "auth/invalid-login";
      throw error;
    }
    const valid = await bcrypt.compare(password, normalizedHash);
    if (!valid) {
      const error = new Error("Invalid username or password.");
      error.code = "auth/invalid-login";
      throw error;
    }
    return { ok: true };
  }
  return signInWithFirebasePassword(email, password);
}

async function updateAuthUserPassword(userId, newPassword) {
  if (store.provider !== "firebase") {
    return;
  }
  await firebaseAuth().updateUser(String(userId || ""), { password: newPassword });
}

function checkRateLimit(key, limit, windowMs) {
  const now = Date.now();
  const slot = RATE_BUCKETS.get(key) || { count: 0, resetAt: now + windowMs };
  if (now > slot.resetAt) {
    slot.count = 0;
    slot.resetAt = now + windowMs;
  }
  slot.count += 1;
  RATE_BUCKETS.set(key, slot);
  return slot.count <= limit;
}

function clientIp(req) {
  const xf = String(req.headers["x-forwarded-for"] || "");
  if (xf) return xf.split(",")[0].trim();
  return req.ip || "unknown";
}

function hashResetCode(rawCode) {
  return crypto.createHash("sha256").update(String(rawCode)).digest("hex");
}

function createMailer() {
  const host = process.env.SMTP_HOST || "";
  const port = Number(process.env.SMTP_PORT || 587);
  const user = process.env.SMTP_USER || "";
  const pass = process.env.SMTP_PASS || "";
  const from = process.env.SMTP_FROM || `"Routes Payroll" <${user}>`;
  const secure = String(process.env.SMTP_SECURE || "").toLowerCase() === "true";

  const missing = [];
  if (!host) missing.push("SMTP_HOST");
  if (!user) missing.push("SMTP_USER");
  if (!pass) missing.push("SMTP_PASS");

  if (missing.length > 0) {
    throw new Error(`Email not configured. Missing in .env.local: ${missing.join(", ")}`);
  }

  const transport = nodemailer.createTransport({
    host,
    port,
    secure,
    auth: { user, pass },
  });

  return { transport, from };
}

function describeSmtpError(error) {
  return {
    name: String(error?.name || "Error"),
    code: String(error?.code || ""),
    command: String(error?.command || ""),
    responseCode: Number.isFinite(Number(error?.responseCode)) ? Number(error.responseCode) : null,
    message: String(error?.message || "Unknown SMTP error"),
    response: String(error?.response || ""),
    host: String(error?.hostname || error?.host || ""),
  };
}

function logSmtpError(context, error) {
  console.error(`${context}:`, describeSmtpError(error));
}

async function sendUsernameRecoveryEmail({ to, username }) {
  const mailer = createMailer();

  await mailer.transport.sendMail({
    from: mailer.from,
    to,
    subject: "Routes Payroll Username Recovery",
    text: [
      "You requested username recovery for Routes Payroll.",
      `Username: ${username}`,
      "If this was not you, please ignore this email.",
    ].join("\n"),
  });
}

async function sendPasswordResetLinkEmail({ to, resetLink }) {
  const mailer = createMailer();

  await mailer.transport.sendMail({
    from: mailer.from,
    to,
    subject: "Routes Payroll Password Reset Link",
    text: [
      "You requested a password reset for Routes Payroll.",
      "Open this link to set a new password:",
      resetLink,
      "This link expires in 15 minutes.",
      "If this was not you, please ignore this email.",
    ].join("\n"),
  });
}

async function sendEmailVerificationLinkEmail({ to, verifyLink }) {
  const mailer = createMailer();

  await mailer.transport.sendMail({
    from: mailer.from,
    to,
    subject: "Verify Your Routes Payroll Email",
    text: [
      "Welcome to Routes Payroll.",
      "Please verify your registered email by opening this link:",
      verifyLink,
      "After verification, you can go back to your system or log in to your system.",
      "If this was not you, please ignore this email.",
    ].join("\n"),
  });
}

function appBaseUrl(req) {
  const forwardedProto = String(req.headers["x-forwarded-proto"] || "").split(",")[0].trim();
  const protocol = forwardedProto || req.protocol || "http";
  const host = String(req.get("host") || `127.0.0.1:${PORT}`);
  return `${protocol}://${host}`;
}

function sanitizeLogoDataUrl(value) {
  const raw = String(value || "").trim();
  if (!raw) return "";
  if (!/^data:image\/[a-zA-Z0-9.+-]+;base64,/.test(raw)) return "";
  return raw.slice(0, 1_200_000);
}

function parseCompanyId(value, fallback = 1) {
  if (value === undefined || value === null || value === "") return fallback;
  const id = Number(value);
  if (!Number.isInteger(id) || id <= 0) return null;
  return id;
}

function normalizeEmploymentStatus(value) {
  return String(value || "").trim().toLowerCase();
}

async function resolveCompanyId(req, res, source = "query") {
  const rawValue = source === "body" ? req.body?.companyId : req.query?.companyId;
  let companyId = parseCompanyId(rawValue, null);

  if (!companyId) {
    try {
      const userComps = await store.listCompanies(req.user?.userId);
      if (userComps && userComps.length > 0) companyId = userComps[0].id;
      else companyId = 1;
    } catch {
      companyId = 1;
    }
  }

  try {
    if (startupDegradedError && companyId === 1) {
      return 1;
    }
    const company = await store.getCompanyById(companyId);
    if (!company) {
      res.status(404).json({ error: "Company not found." });
      return null;
    }
    
    const owner = company.owner_id || company.ownerId;
    if (owner && req.user?.userId && String(owner) !== String(req.user.userId)) {
      res.status(403).json({ error: "Access denied to this company's workspace." });
      return null;
    }
    
    return companyId;
  } catch (error) {
    if (companyId === 1 && (startupDegradedError || isStoreUnavailableError(error))) {
      return 1;
    }
    if (isStoreUnavailableError(error)) {
      res.status(503).json({ error: "Payroll data service is temporarily unreachable. Please retry in a moment." });
      return null;
    }
    res.status(500).json({ error: "Failed to resolve company." });
    return null;
  }
}

function normalizeRecord(record, index) {
  return {
    id: Number.isFinite(Number(record.id)) ? Number(record.id) : null,
    employeeId: sanitizeText(record.employeeId, 60),
    employeeName: sanitizeText(record.employeeName, 120),
    designation: sanitizeText(record.designation, 120),
    presentSalary: Math.max(0, toNumber(record.presentSalary)),
    increment: Math.max(0, toNumber(record.increment)),
    oldAdvanceTaken: Math.max(0, toNumber(record.oldAdvanceTaken)),
    extraAdvanceAdded: Math.max(0, toNumber(record.extraAdvanceAdded)),
    deductionEntered: Math.max(0, toNumber(record.deductionEntered)),
    daysAbsent: clamp(toNumber(record.daysAbsent), 0, 31),
    comment: sanitizeText(record.comment, 350),
    positionIndex: Number.isFinite(Number(record.positionIndex)) ? Number(record.positionIndex) : index,
  };
}

function isIsoDate(value) {
  const raw = String(value || "");
  if (!/^\d{4}-\d{2}-\d{2}$/.test(raw)) return false;
  const date = new Date(`${raw}T00:00:00`);
  return !Number.isNaN(date.getTime())
    && date.getFullYear() === Number(raw.slice(0, 4))
    && date.getMonth() + 1 === Number(raw.slice(5, 7))
    && date.getDate() === Number(raw.slice(8, 10));
}

function normalizeLeaveHistoryItems(history) {
  return (Array.isArray(history) ? history : [])
    .filter((item) => item && typeof item === "object")
    .map((item) => ({
      leaveFrom: isIsoDate(item.leaveFrom) ? String(item.leaveFrom) : "",
      resumeOn: isIsoDate(item.resumeOn) ? String(item.resumeOn) : "",
      terminatedOn: isIsoDate(item.terminatedOn) ? String(item.terminatedOn) : "",
      recordedAt: String(item.recordedAt || ""),
      updatedAt: String(item.updatedAt || ""),
    }))
    .filter((item) => item.leaveFrom || item.resumeOn || item.terminatedOn);
}

function parseLeaveNotesEnvelope(notes) {
  const rawNotes = String(notes || "");
  try {
    const parsed = JSON.parse(rawNotes);
    if (!parsed || typeof parsed !== "object" || !Array.isArray(parsed.leaveHistory)) {
      return { text: rawNotes, leaveHistory: [] };
    }
    return {
      text: sanitizeText(parsed.text || "", 20000),
      leaveHistory: normalizeLeaveHistoryItems(parsed.leaveHistory),
    };
  } catch {
    return { text: rawNotes, leaveHistory: [] };
  }
}

function parseLeaveHistoryNotes(notes) {
  return parseLeaveNotesEnvelope(notes).leaveHistory;
}

function stringifyLeaveHistoryNotes(history, text = "") {
  const cleanText = sanitizeText(text, 20000);
  const cleanHistory = normalizeLeaveHistoryItems(history);
  if (cleanHistory.length === 0) return cleanText;
  return JSON.stringify({
    text: cleanText,
    leaveHistory: cleanHistory,
  });
}

function mergeEmployeeLeaveHistory(existingRow, employee) {
  const existingNotes = parseLeaveNotesEnvelope(existingRow?.notes);
  const history = existingNotes.leaveHistory;
  const status = String(employee?.status || "working").toLowerCase();
  const leaveFrom = isIsoDate(employee?.leaveFrom) ? String(employee.leaveFrom) : "";
  const resumeOn = isIsoDate(employee?.leaveTo) ? String(employee.leaveTo) : "";
  const terminatedOn = isIsoDate(employee?.terminatedOn) ? String(employee.terminatedOn) : "";
  const now = new Date().toISOString();

  if (status === "leave" && leaveFrom) {
    const existingOpen = history.find((item) => item.leaveFrom === leaveFrom && !item.resumeOn && !item.terminatedOn);
    if (!existingOpen) {
      history.push({ leaveFrom, resumeOn: "", terminatedOn: "", recordedAt: now, updatedAt: now });
    }
  }

  if (status === "resumed" && resumeOn) {
    const matchingOpen = [...history].reverse().find((item) => !item.resumeOn && !item.terminatedOn && (!leaveFrom || item.leaveFrom === leaveFrom));
    if (matchingOpen) {
      matchingOpen.resumeOn = resumeOn;
      matchingOpen.updatedAt = now;
    } else if (leaveFrom) {
      history.push({ leaveFrom, resumeOn, terminatedOn: "", recordedAt: now, updatedAt: now });
    }
  }

  if (status === "terminated" && terminatedOn) {
    const matchingOpen = [...history].reverse().find((item) => !item.resumeOn && !item.terminatedOn);
    if (matchingOpen) {
      matchingOpen.terminatedOn = terminatedOn;
      matchingOpen.updatedAt = now;
    }
  }

  return stringifyLeaveHistoryNotes(history, existingNotes.text);
}

function normalizeEmployee(employee, index) {
  const rawStatus = String(employee?.status || "working").toLowerCase();
  const status = rawStatus === "leave" || rawStatus === "resumed" || rawStatus === "terminated" ? rawStatus : "working";
  const leaveFrom = isIsoDate(employee?.leaveFrom) ? String(employee.leaveFrom) : "";
  const leaveTo = isIsoDate(employee?.leaveTo) ? String(employee.leaveTo) : "";
  const terminatedOn = isIsoDate(employee?.terminatedOn) ? String(employee.terminatedOn) : "";

  return {
    id: Number.isFinite(Number(employee?.id)) ? Number(employee.id) : null,
    employeeId: sanitizeText(employee?.employeeId, 60),
    employeeName: sanitizeText(employee?.employeeName, 120),
    joiningDate: isIsoDate(employee?.joiningDate) ? String(employee.joiningDate) : "",
    birthDate: isIsoDate(employee?.birthDate) ? String(employee.birthDate) : "",
    nationality: sanitizeText(employee?.nationality, 80),
    state: sanitizeText(employee?.state, 80),
    baseSalary: Math.max(0, toNumber(employee?.baseSalary)),
    openingAdvance: Math.max(0, toNumber(employee?.openingAdvance)),
    designation: sanitizeText(employee?.designation, 120),
    mobileNumber: sanitizeText(employee?.mobileNumber, 30),
    status,
    leaveFrom,
    leaveTo,
    terminatedOn,
    notes: sanitizeText(employee?.notes, 20000),
    positionIndex: Number.isFinite(Number(employee?.positionIndex)) ? Number(employee.positionIndex) : index,
  };
}

function employeeTimelineError(employee) {
  const joiningDate = String(employee?.joiningDate || "");
  const leaveFrom = String(employee?.leaveFrom || "");
  const resumeOn = String(employee?.leaveTo || "");
  const terminatedOn = String(employee?.terminatedOn || "");
  if (leaveFrom && joiningDate && leaveFrom < joiningDate) {
    return "Leave date cannot be before the employee's joining date.";
  }
  if (resumeOn && !leaveFrom) {
    return "A leave date is required before setting a resume date.";
  }
  if (resumeOn && resumeOn < leaveFrom) {
    return "Resume date cannot be before the leave date.";
  }
  if (terminatedOn && joiningDate && terminatedOn < joiningDate) {
    return "Termination date cannot be before the employee's joining date.";
  }
  return "";
}

function dbRowToEmployee(row) {
  return {
    id: Number(row.id),
    companyId: Number(row.company_id),
    employeeId: row.employee_id,
    employeeName: row.employee_name,
    joiningDate: row.joining_date || "",
    birthDate: row.birth_date || "",
    nationality: row.nationality || "",
    state: row.state || "",
    baseSalary: Number(row.base_salary || 0),
    openingAdvance: Number(row.opening_advance || 0),
    designation: row.designation || "",
    mobileNumber: row.mobile_number || "",
    status: row.status || "working",
    leaveFrom: row.leave_from || "",
    leaveTo: row.leave_to || "",
    terminatedOn: row.terminated_on || "",
    notes: row.notes || "",
    leaveHistory: parseLeaveHistoryNotes(row.notes),
    positionIndex: Number(row.position_index || 0),
  };
}

function sanitizeDataUrl(value, maxLength = 2_500_000) {
  const raw = String(value || "").trim();
  if (!raw) return "";
  if (!/^data:(image\/[a-z0-9.+-]+|application\/pdf);base64,/i.test(raw)) return "";
  return raw.slice(0, maxLength);
}

function sanitizeVerificationProofs(value) {
  const proofs = Array.isArray(value) ? value : [];
  return proofs.slice(0, 12).map((proof) => ({
    type: sanitizeText(proof?.type, 80),
    reference: sanitizeText(proof?.reference, 160),
    fileName: sanitizeText(proof?.fileName, 180),
    fileDataUrl: sanitizeDataUrl(proof?.fileDataUrl),
  })).filter((proof) => proof.type || proof.reference || proof.fileName || proof.fileDataUrl);
}

function normalizeEmployeeVerification(raw, companyId) {
  const primary = raw?.primaryBioData || {};
  const media = raw?.mediaDocuments || {};
  const medical = raw?.medical || {};
  const screening = raw?.internalScreening || {};
  const emergency = raw?.emergencyVerification || {};
  const fitnessStatus = ["fit", "review", "unfit"].includes(String(medical.fitnessStatus || ""))
    ? String(medical.fitnessStatus)
    : "";

  return {
    id: Number.isFinite(Number(raw?.id)) ? Number(raw.id) : null,
    companyId: Number(companyId),
    primaryBioData: {
      fullName: sanitizeText(primary.fullName, 120),
      dateOfBirth: isIsoDate(primary.dateOfBirth) ? String(primary.dateOfBirth) : "",
      age: Number.isFinite(Number(primary.age)) ? clamp(Math.floor(Number(primary.age)), 0, 120) : null,
      currentAddress: sanitizeText(primary.currentAddress, 800),
      permanentAddress: sanitizeText(primary.permanentAddress, 800),
    },
    mediaDocuments: {
      photoDataUrl: sanitizeDataUrl(media.photoDataUrl),
      idProofs: sanitizeVerificationProofs(media.idProofs),
    },
    medical: {
      enabled: Boolean(medical.enabled),
      fitnessStatus,
      certificateFileName: sanitizeText(medical.certificateFileName, 180),
      certificateDataUrl: sanitizeDataUrl(medical.certificateDataUrl),
    },
    internalScreening: {
      classification: "sensitive/internal_only",
      consumesTobacco: Boolean(screening.consumesTobacco),
      consumesAlcohol: Boolean(screening.consumesAlcohol),
      substanceAbuseSigns: Boolean(screening.substanceAbuseSigns),
      zeroToleranceAcknowledged: Boolean(screening.zeroToleranceAcknowledged),
    },
    emergencyVerification: {
      emergencyContactName: sanitizeText(emergency.emergencyContactName, 120),
      relationship: sanitizeText(emergency.relationship, 80),
      phoneNumber: sanitizeText(emergency.phoneNumber, 30),
      consentToPoliceVerification: Boolean(emergency.consentToPoliceVerification),
    },
  };
}

function dbRowToEmployeeVerification(row) {
  let payload = {};
  try {
    payload = JSON.parse(row?.payload_json || "{}");
  } catch {
    payload = {};
  }
  return {
    ...payload,
    id: Number(row.id),
    companyId: Number(row.company_id),
    createdAt: row.created_at || "",
    updatedAt: row.updated_at || "",
  };
}

function advanceRemainedFromPayrollRow(row) {
  const oldAdvance = Math.max(0, toNumber(row?.old_advance_taken));
  const extraAdvance = Math.max(0, toNumber(row?.extra_advance_added));
  const totalAdvance = oldAdvance + extraAdvance;
  const deductionEntered = Math.max(0, toNumber(row?.deduction_entered));
  const deductionApplied = Math.min(deductionEntered, totalAdvance);
  return totalAdvance - deductionApplied;
}

function sortPayrollRowsChronologically(rows) {
  return [...rows].sort((a, b) => {
    const monthCmp = String(a?.month || "").localeCompare(String(b?.month || ""));
    if (monthCmp !== 0) return monthCmp;
    const posCmp = Number(a?.position_index || 0) - Number(b?.position_index || 0);
    if (posCmp !== 0) return posCmp;
    return Number(a?.id || 0) - Number(b?.id || 0);
  });
}

function buildAdvanceLedger(rows, openingAdvanceByEmployeeId, monthExclusive = "") {
  const latestAdvanceByEmployeeId = new Map();
  const normalizedByRowId = new Map();
  const scopedRows = monthExclusive
    ? rows.filter((row) => String(row?.month || "") < String(monthExclusive))
    : rows;

  sortPayrollRowsChronologically(scopedRows).forEach((row) => {
    const employeeId = String(row?.employee_id || "");
    if (!employeeId) return;

    const openingAdvance = Math.max(0, toNumber(openingAdvanceByEmployeeId.get(employeeId)));
    const rowOldAdvance = Math.max(0, toNumber(row?.old_advance_taken));
    const carriedAdvance = latestAdvanceByEmployeeId.has(employeeId)
      ? latestAdvanceByEmployeeId.get(employeeId)
      : (rowOldAdvance > 0 ? rowOldAdvance : openingAdvance);
    const extraAdvance = Math.max(0, toNumber(row?.extra_advance_added));
    const totalAdvance = carriedAdvance + extraAdvance;
    const deductionEntered = Math.max(0, toNumber(row?.deduction_entered));
    const deductionApplied = Math.min(deductionEntered, totalAdvance);
    const advanceRemained = totalAdvance - deductionApplied;

    latestAdvanceByEmployeeId.set(employeeId, advanceRemained);
    normalizedByRowId.set(Number(row?.id), {
      oldAdvanceTaken: carriedAdvance,
      advanceRemained,
    });
  });

  return {
    latestAdvanceByEmployeeId,
    normalizedByRowId,
  };
}

function dbRowToDesignation(row) {
  return {
    id: Number(row.id),
    companyId: Number(row.company_id),
    name: String(row.name || ""),
    positionIndex: Number(row.position_index || 0),
  };
}

function dbRowToPayrollReport(row) {
  return {
    id: Number(row.id),
    companyId: Number(row.company_id),
    month: String(row.month || ""),
    checkedAt: String(row.checked_at || ""),
    generatedAt: String(row.generated_at || ""),
    employeeCount: Number(row.employee_count || 0),
  };
}

function parseSnapshotJson(value) {
  try {
    const parsed = JSON.parse(String(value || "{}"));
    return parsed && typeof parsed === "object" ? parsed : {};
  } catch {
    return {};
  }
}

async function buildPayrollReportSnapshot(month, companyId, employeeId = "") {
  const [company, records] = await Promise.all([
    store.getCompanyById(companyId),
    listMergedPayrollMonthRecords(month, companyId, employeeId),
  ]);

  return {
    company: {
      id: Number(company?.id || companyId),
      name: String(company?.name || "Company"),
      logoDataUrl: String(company?.logo_data_url || ""),
    },
    month,
    records,
  };
}

async function listMergedPayrollMonthRecords(month, companyId, selectedEmployeeId = "") {
  const [monthRows, employees, history] = await Promise.all([
    selectedEmployeeId ? null : store.listPayrollByMonthCompany(month, companyId),
    store.listEmployeesByCompany(companyId),
    selectedEmployeeId
      ? store.listEmployeePayrollThroughMonth(companyId, selectedEmployeeId, month)
      : store.listPayrollEntriesAll(),
  ]);
  const companyPayrollRows = history.filter(
    (row) => Number(row.company_id) === Number(companyId)
  );
  const rows = monthRows ?? companyPayrollRows.filter((row) => row.month === month);
  const salaryRowsByEmployeeId = new Map();
  for (const row of companyPayrollRows) {
    const employeeId = String(row.employee_id || "");
    if (!salaryRowsByEmployeeId.has(employeeId)) salaryRowsByEmployeeId.set(employeeId, []);
    salaryRowsByEmployeeId.get(employeeId).push(row);
  }
  const openingAdvanceByEmployeeId = new Map(
    employees.map((employee) => [
      String(employee.employee_id || ""),
      Number(employee.opening_advance || 0),
    ])
  );
  const employeeByEmployeeId = new Map(
    employees.map((employee) => [String(employee.employee_id || ""), employee])
  );
  const advanceLedger = buildAdvanceLedger(
    companyPayrollRows,
    openingAdvanceByEmployeeId,
    month
  );
  const byEmployeeId = new Map(rows.map((row) => [String(row.employee_id || ""), row]));
  const records = [];

  employees.forEach((employee, index) => {
    const employeeId = String(employee.employee_id || "");
    if (selectedEmployeeId && selectedEmployeeId !== employeeId) return;
    const linked = byEmployeeId.get(employeeId) || null;
    const carriedAdvance = advanceLedger.latestAdvanceByEmployeeId.get(employeeId) ?? null;
    // Each payroll row is a salary checkpoint: its present salary plus that
    // month's increment. Use the highest prior checkpoint so an increment carries
    // forward without being counted again if a later row already includes it.
    const effectivePresentSalary = effectiveSalary(
      employee.base_salary,
      salaryRowsByEmployeeId.get(employeeId) || [],
      month,
      false
    );
    const monthStatus = resolveEmployeeStatusForMonth(employee, month);
    records.push({
      id: linked?.id || null,
      companyId,
      month,
      employeeId: employee.employee_id,
      employeeName: employee.employee_name,
      joiningDate: employee.joining_date || "",
      birthDate: employee.birth_date || "",
      nationality: employee.nationality || "",
      state: employee.state || "",
      mobileNumber: employee.mobile_number || "",
      designation: employee.designation || linked?.designation || "",
      presentSalary: effectivePresentSalary,
      increment: linked?.increment ?? 0,
      oldAdvanceTaken: carriedAdvance !== null ? carriedAdvance : (linked?.old_advance_taken ?? Number(employee.opening_advance || 0)),
      extraAdvanceAdded: linked?.extra_advance_added ?? 0,
      deductionEntered: linked?.deduction_entered ?? 0,
      daysAbsent: linked?.days_absent ?? 0,
      comment: linked?.comment || "",
      positionIndex: Number(employee.position_index ?? index),
      employeeStatus: monthStatus.employeeStatus,
      leaveFrom: monthStatus.leaveFrom,
      leaveTo: monthStatus.leaveTo,
      terminatedOn: monthStatus.terminatedOn,
    });
    byEmployeeId.delete(employeeId);
  });

  for (const extra of byEmployeeId.values()) {
    const linkedEmployee = employeeByEmployeeId.get(String(extra.employee_id || ""));
    if (!linkedEmployee) {
      continue;
    }
    const monthStatus = resolveEmployeeStatusForMonth(linkedEmployee, month);
    records.push({
      ...dbRowToRecord(extra),
      joiningDate: linkedEmployee?.joining_date || "",
      employeeStatus: monthStatus.employeeStatus,
      leaveFrom: monthStatus.leaveFrom,
      leaveTo: monthStatus.leaveTo,
      terminatedOn: monthStatus.terminatedOn,
    });
  }

  return records;
}

function createToken(user) {
  return jwt.sign(
    {
      userId: user.id,
      username: user.username,
      email: user.email || "",
      emailVerified: isUserEmailVerified(user),
    },
    JWT_SECRET,
    { expiresIn: "30d" }
  );
}

function authMiddleware(req, res, next) {
  const authHeader = req.headers.authorization || "";
  const token = authHeader.startsWith("Bearer ") ? authHeader.slice(7) : "";

  if (!token) {
    res.status(401).json({ error: "Missing authentication token." });
    return;
  }

  try {
    const payload = jwt.verify(token, JWT_SECRET);
    req.user = payload;
    next();
  } catch {
    res.status(401).json({ error: "Invalid or expired token." });
  }
}

app.get("/api/health", (_req, res) => {
  res.json({ ...startupStatusPayload(), time: new Date().toISOString() });
});

app.get("/api/keepalive", async (req, res) => {
  if (!CRON_SECRET) {
    res.status(503).json({ ok: false, error: "CRON_SECRET is not configured." });
    return;
  }

  if (req.headers.authorization !== `Bearer ${CRON_SECRET}`) {
    res.status(401).json({ ok: false, error: "Unauthorized." });
    return;
  }

  if (store.provider !== "supabase") {
    res.status(503).json({ ok: false, error: "Supabase is not the active database provider." });
    return;
  }

  try {
    await ensureStartupInit();
    await store.countUsers();
    res.json({ ok: true, provider: store.provider, checkedAt: new Date().toISOString() });
  } catch (error) {
    console.error("Supabase keep-alive check failed:", error);
    res.status(503).json({ ok: false, error: "Supabase database check failed." });
  }
});

app.get("/api/access-url", (_req, res) => {
  const lanAddress = getLanAddress();
  res.json({
    localUrl: `http://127.0.0.1:${PORT}`,
    lanUrl: lanAddress ? `http://${lanAddress}:${PORT}` : "",
    host: HOST,
    port: PORT,
  });
});

app.get("/api/debug/smtp", async (_req, res) => {
  if (IS_PRODUCTION) {
    res.status(404).json({ error: "Not found." });
    return;
  }

  try {
    const mailer = createMailer();
    await mailer.transport.verify();
    res.json({
      ok: true,
      host: String(process.env.SMTP_HOST || ""),
      port: Number(process.env.SMTP_PORT || 587),
      secure: String(process.env.SMTP_SECURE || "").toLowerCase() === "true",
      from: mailer.from,
      user: String(process.env.SMTP_USER || ""),
      message: "SMTP transport verified successfully.",
    });
  } catch (error) {
    const details = describeSmtpError(error);
    logSmtpError("SMTP Debug Check Failed", error);
    res.status(500).json({
      ok: false,
      host: String(process.env.SMTP_HOST || ""),
      port: Number(process.env.SMTP_PORT || 587),
      secure: String(process.env.SMTP_SECURE || "").toLowerCase() === "true",
      user: String(process.env.SMTP_USER || ""),
      error: details,
    });
  }
});

app.get("/api/auth/bootstrap", async (_req, res) => {
  await ensureStartupInit();

  if (startupDegradedError && store.provider === "supabase") {
    res.json({
      needsSetup: false,
      pending: false,
      degraded: true,
      message: startupDegradedError.message || "Cloud startup failed. Check internet access and Supabase settings.",
    });
    return;
  }

  try {
    const count = await countAuthUsers();
    res.json({
      needsSetup: count === 0,
      pending: false,
      degraded: Boolean(startupDegradedError && isQuotaExceededError(startupDegradedError) && store.provider !== "supabase"),
      message: startupDegradedError && isQuotaExceededError(startupDegradedError) && store.provider !== "supabase"
        ? "Cloud payroll data is temporarily busy, but sign-in remains available."
        : "",
    });
  } catch (error) {
    res.status(500).json({ error: "Failed to check bootstrap state." });
  }
});

app.post("/api/auth/register", async (req, res) => {
  const companyName = sanitizeText(req.body?.companyName, 120);
  const email = sanitizeEmail(req.body?.email);
  const username = sanitizeText(req.body?.username, 40);
  const password = String(req.body?.password || "");

  if (companyName.length < 2) {
    res.status(400).json({ error: "Company name must be at least 2 characters." });
    return;
  }
  if (!isValidEmail(email)) {
    res.status(400).json({ error: "Email is invalid." });
    return;
  }
  if (username.length < 3) {
    res.status(400).json({ error: "Username must be at least 3 characters." });
    return;
  }
  if (!isStrongPassword(password)) {
    res.status(400).json({ error: "Password must be at least 8 characters and include uppercase, lowercase, and a number." });
    return;
  }

  try {
    const userCount = await countAuthUsers();

    const passwordHash = await bcrypt.hash(password, 12);
    const authUser = await createAuthUser({
      email,
      password,
      username,
      emailVerified: false,
    });

    const verifyToken = crypto.randomBytes(24).toString("hex");
    const verifyTokenHash = hashResetCode(verifyToken);
    const expiresAtIso = new Date(Date.now() + (24 * 60 * 60 * 1000)).toISOString();
      const createdDbUser = await store.createUser(username, email, passwordHash, { id: authUser.id, emailVerified: false });
      await store.setUserEmailVerificationById(createdDbUser.id, verifyTokenHash, expiresAtIso);

    if (!startupDegradedError || store.provider === "supabase") {
      if (userCount === 0) {
        await store.updateCompanyName(1, companyName, "");
          if (store.setCompanyOwner) await store.setCompanyOwner(1, createdDbUser.id);
      } else {
          await store.createCompany(companyName, "", createdDbUser.id);
      }
    }

    const verifyLink = `${appBaseUrl(req)}/verify-email.html?token=${encodeURIComponent(verifyToken)}`;
    let verificationEmailSent = true;
      let message = "Account created. Verify your email from the link we sent. If lost, simply try logging in to resend it.";
    try {
      await sendEmailVerificationLinkEmail({ to: email, verifyLink });
    } catch (error) {
      logSmtpError("SMTP Warning: Failed to send initial verification email", error);
      verificationEmailSent = false;
        message = "Account created, but verification email could not be sent. Check SMTP settings, then try logging in to resend.";
    }

      const createdUser = { id: createdDbUser.id, username, email, email_verified: false, password_hash: passwordHash };
    cacheUser(createdUser);
    res.status(201).json({
      message,
      verificationEmailSent,
        user: { id: createdDbUser.id, username, email, emailVerified: false },
    });
  } catch (error) {
    if (
      error?.code === "auth/email-already-exists"
      || error?.code === "auth/uid-already-exists"
      || error?.code === "email_exists"
      || error?.code === "user_already_exists"
      || error?.code === "unique"
      || String(error?.message || "").toLowerCase().includes("already")
    ) {
        res.status(409).json({ error: "Admin account, email, or company name already exists." });
      return;
    }
    res.status(500).json({ error: "Failed to register admin account." });
  }
});

app.post("/api/auth/login", async (req, res) => {
  const identifier = sanitizeText(req.body?.username, 120);
  const password = String(req.body?.password || "");
  const ip = clientIp(req);

  if (!identifier || !password) {
    res.status(400).json({ error: "Username/email and password are required." });
    return;
  }
  if (!checkRateLimit(`login:${ip}`, 10, 60_000)) {
    res.status(429).json({ error: "Too many login attempts. Please wait and retry." });
    return;
  }

  try {
    const user = await store.findUserByIdentifier(identifier);
    if (!user) {
      res.status(401).json({ error: "Invalid username or password." });
      return;
    }

    await signInWithAuthPassword(user.email, password, user.password_hash);
    if (!isUserEmailVerified(user)) {
      try {
        const verifyToken = crypto.randomBytes(24).toString("hex");
        const verifyTokenHash = hashResetCode(verifyToken);
        const expiresAtIso = new Date(Date.now() + (24 * 60 * 60 * 1000)).toISOString();
        await store.setUserEmailVerificationById(user.id, verifyTokenHash, expiresAtIso);
        
        const verifyLink = `${appBaseUrl(req)}/verify-email.html?token=${encodeURIComponent(verifyToken)}`;
        await sendEmailVerificationLinkEmail({ to: user.email, verifyLink });
        res.status(403).json({ error: "Email not verified. We just sent a new verification link to your email." });
      } catch (smtpError) {
        logSmtpError("SMTP Error during login resend", smtpError);
        res.status(403).json({ error: "Email not verified. Check SMTP settings, unable to send a new verification link." });
      }
      return;
    }

    cacheUser(user);
    const token = createToken(user);
    res.json({
      token,
      user: {
        id: user.id,
        username: user.username,
        email: user.email || "",
        emailVerified: isUserEmailVerified(user),
      },
    });
  } catch (error) {
    if (error?.code === "auth/invalid-login") {
      res.status(401).json({ error: "Invalid username or password." });
      return;
    }
    if (isQuotaExceededError(error)) {
      res.status(503).json({ error: "Cloud login service is temporarily busy. Please keep the app open and retry shortly." });
      return;
    }
    res.status(500).json({ error: "Login failed." });
  }
});

app.post("/api/auth/send-email-verification", authMiddleware, async (req, res) => {
  const ip = clientIp(req);
  if (!checkRateLimit(`verify-email:${ip}`, 5, 60_000)) {
    res.status(429).json({ error: "Too many verification requests. Please wait and retry." });
    return;
  }

  try {
    const user = await store.getUserById(String(req.user.userId || ""));
    if (!user) {
      res.status(404).json({ error: "User not found." });
      return;
    }
    if (isUserEmailVerified(user)) {
      res.json({ ok: true, message: "Email is already verified." });
      return;
    }
    if (!isValidEmail(user.email || "")) {
      res.status(400).json({ error: "Registered email is invalid." });
      return;
    }

    const verifyToken = crypto.randomBytes(24).toString("hex");
    const verifyTokenHash = hashResetCode(verifyToken);
    const expiresAtIso = new Date(Date.now() + (24 * 60 * 60 * 1000)).toISOString();
    await store.setUserEmailVerificationById(user.id, verifyTokenHash, expiresAtIso);
    const verifyLink = `${appBaseUrl(req)}/verify-email.html?token=${encodeURIComponent(verifyToken)}`;
    await sendEmailVerificationLinkEmail({ to: user.email, verifyLink });
    res.json({ ok: true, message: "Verification email sent to your registered email address." });
  } catch (error) {
    logSmtpError("SMTP Error (verify-email)", error);
    res.status(500).json({ error: String(error?.message || "Failed to send verification email.") });
  }
});

app.post("/api/auth/recover-email", async (req, res) => {
  const companyName = sanitizeText(req.body?.companyName, 120);
  const email = sanitizeEmail(req.body?.email);
  const ip = clientIp(req);

  if (companyName.length < 2 || !isValidEmail(email)) {
    res.status(400).json({ error: "Company name or email is invalid." });
    return;
  }
  if (!checkRateLimit(`recover-email:${ip}`, 5, 60_000)) {
    res.status(429).json({ error: "Too many recovery attempts. Please wait and retry." });
    return;
  }

  try {
    const company = startupDegradedError ? { name: "Red Lantern Restaurant" } : await store.getCompanyById(1);
    const expectedCompanyName = sanitizeText(company?.name || "", 120).toLowerCase();
    const user = await store.findUserByEmail(email);
    const validMatch = expectedCompanyName
      && expectedCompanyName === companyName.toLowerCase()
      && user
      && isValidEmail(user.email || "")
      && String(user.email || "").toLowerCase() === email;

    if (validMatch) {
      await sendUsernameRecoveryEmail({
        to: user.email,
        username: user.username,
      });
    }

    res.json({ ok: true, message: "If account exists, recovery details have been sent." });
  } catch (error) {
    logSmtpError("SMTP Error (recover-email)", error);
    res.status(500).json({ error: String(error?.message || "Recovery request failed.") });
  }
});

app.post("/api/auth/request-password-reset", async (req, res) => {
  const identifier = sanitizeText(req.body?.identifier, 120);
  const ip = clientIp(req);
  if (!identifier) {
    res.status(400).json({ error: "Username or email is required." });
    return;
  }
  if (!checkRateLimit(`request-reset:${ip}`, 5, 60_000)) {
    res.status(429).json({ error: "Too many reset requests. Please wait and retry." });
    return;
  }

  try {
    const user = await store.findUserByIdentifier(identifier);
    if (!user) {
      res.json({ ok: true, message: "If account exists, password reset link has been sent." });
      return;
    }
    if (!isValidEmail(user.email || "")) {
      res.json({ ok: true, message: "If account exists, password reset link has been sent." });
      return;
    }

    const resetToken = crypto.randomBytes(24).toString("hex");
    const resetTokenHash = hashResetCode(resetToken);
    const expiresAtIso = new Date(Date.now() + (15 * 60 * 1000)).toISOString();
    await store.setUserResetCodeById(user.id, resetTokenHash, expiresAtIso);
    const resetLink = `${appBaseUrl(req)}/reset-password.html?token=${encodeURIComponent(resetToken)}`;
    await sendPasswordResetLinkEmail({
      to: user.email,
      resetLink,
    });

    res.json({ ok: true, message: "If account exists, password reset link has been sent." });
  } catch (error) {
    logSmtpError("SMTP Error (request-reset)", error);
    res.status(500).json({ error: String(error?.message || "Reset request failed.") });
  }
});

app.post("/api/auth/reset-password-with-token", async (req, res) => {
  const token = sanitizeText(req.body?.token, 200);
  const newPassword = String(req.body?.newPassword || "");
  const ip = clientIp(req);

  if (!token || !isStrongPassword(newPassword)) {
    res.status(400).json({ error: "Token or new password is invalid." });
    return;
  }
  if (!checkRateLimit(`confirm-reset:${ip}`, 10, 60_000)) {
    res.status(429).json({ error: "Too many attempts. Please wait and retry." });
    return;
  }

  try {
    const tokenHash = hashResetCode(token);
    const user = await store.findUserByResetCodeHash(tokenHash);
    if (!user) {
      res.status(401).json({ error: "Invalid or expired reset link." });
      return;
    }

    const expectedHash = String(user.reset_code_hash || "");
    const expiresAt = String(user.reset_code_expires_at || "");
    const isExpired = !expiresAt || Date.parse(expiresAt) < Date.now();
    if (!expectedHash || isExpired || expectedHash !== tokenHash) {
      res.status(401).json({ error: "Invalid or expired reset link." });
      return;
    }

    const passwordHash = await bcrypt.hash(newPassword, 12);
    await updateAuthUserPassword(user.id, newPassword);
    await store.updateUserPasswordById(user.id, passwordHash);
    await store.clearUserResetCodeById(user.id);
    res.json({ ok: true, message: "Password reset successful." });
  } catch (error) {
    res.status(500).json({ error: String(error?.message || "Password reset failed.") });
  }
});

app.post("/api/auth/verify-email-token", async (req, res) => {
  const token = sanitizeText(req.body?.token, 200);
  const ip = clientIp(req);

  if (!token) {
    res.status(400).json({ error: "Verification token is required." });
    return;
  }
  if (!checkRateLimit(`verify-email-token:${ip}`, 10, 60_000)) {
    res.status(429).json({ error: "Too many attempts. Please wait and retry." });
    return;
  }

  try {
    const tokenHash = hashResetCode(token);
    const user = await store.findUserByEmailVerificationHash(tokenHash);
    if (!user) {
      res.status(401).json({ error: "Invalid or expired verification link." });
      return;
    }

    const expectedHash = String(user.email_verification_hash || "");
    const expiresAt = String(user.email_verification_expires_at || "");
    const isExpired = !expiresAt || Date.parse(expiresAt) < Date.now();
    if (!expectedHash || isExpired || expectedHash !== tokenHash) {
      res.status(401).json({ error: "Invalid or expired verification link." });
      return;
    }

    await store.markUserEmailVerifiedById(user.id);
    res.json({ ok: true, message: "Email verified successfully. You can go back to your system or log in to your system." });
  } catch (error) {
    res.status(500).json({ error: String(error?.message || "Email verification failed.") });
  }
});

app.get("/api/auth/me", authMiddleware, async (req, res) => {
  try {
    res.json({
      user: {
        id: req.user.userId,
        username: req.user.username,
        email: req.user.email || "",
        emailVerified: req.user.emailVerified !== false,
      },
    });
  } catch {
    res.status(500).json({ error: "Failed to load user profile." });
  }
});

app.post("/api/auth/change-password", authMiddleware, async (req, res) => {
  const newPassword = String(req.body?.newPassword || "");
  const confirmPassword = String(req.body?.confirmPassword || "");

  if (!isStrongPassword(newPassword)) {
    res.status(400).json({ error: "Password must be 8+ chars with uppercase, lowercase, and number." });
    return;
  }
  if (newPassword !== confirmPassword) {
    res.status(400).json({ error: "New password and confirm password do not match." });
    return;
  }

  try {
    const user = await store.getUserById(String(req.user.userId || ""));
    if (!user) {
      res.status(404).json({ error: "User not found." });
      return;
    }
    await updateAuthUserPassword(String(req.user.userId || ""), newPassword);
    const passwordHash = await bcrypt.hash(newPassword, 12);
    await store.updateUserPasswordById(String(req.user.userId || ""), passwordHash);
    cacheUser(user);
    res.json({ ok: true });
  } catch (error) {
    res.status(500).json({ error: String(error?.message || "Failed to update password.") });
  }
});

app.get("/api/companies", authMiddleware, async (_req, res) => {
  try {
    const rows = await store.listCompanies(_req.user.userId);
    res.json({
      companies: rows.map((row) => ({
        id: row.id,
        name: row.name,
        logoDataUrl: row.logo_data_url || "",
      })),
    });
  } catch (error) {
    if (isQuotaExceededError(error) || startupDegradedError) {
      const rows = fallbackCompanies();
      res.json({
        companies: rows.map((row) => ({
          id: row.id,
          name: row.name,
          logoDataUrl: row.logo_data_url || "",
        })),
        degraded: true,
      });
      return;
    }
    if (isStoreUnavailableError(error)) {
      const rows = fallbackCompanies();
      res.json({
        companies: rows.map((row) => ({
          id: row.id,
          name: row.name,
          logoDataUrl: row.logo_data_url || "",
        })),
        degraded: true,
      });
      return;
    }
    res.status(500).json({ error: "Failed to fetch companies." });
  }
});

app.get("/api/employees", authMiddleware, async (req, res) => {
  const companyId = await resolveCompanyId(req, res, "query");
  if (!companyId) return;

  try {
    const rows = await store.listEmployeesByCompany(companyId);
    res.json({ employees: rows.map(dbRowToEmployee) });
  } catch {
    res.status(500).json({ error: "Failed to fetch employees." });
  }
});

app.post("/api/employees", authMiddleware, async (req, res) => {
  const companyId = await resolveCompanyId(req, res, "body");
  if (!companyId) return;

  const existing = await store.listEmployeesByCompany(companyId).catch(() => []);
  const normalized = normalizeEmployee(req.body, existing.length);
  normalized.notes = stringifyLeaveHistoryNotes(parseLeaveHistoryNotes(normalized.notes), normalized.notes);
  if (
    normalized.employeeName.length < 2
    || normalized.employeeId.length < 2
    || normalized.joiningDate.length !== 10
    || normalized.nationality.length < 2
    || normalized.designation.length < 2
  ) {
    res.status(400).json({ error: "Employee name, ID, joining date, nationality, and designation are required." });
    return;
  }
  const timelineError = employeeTimelineError(normalized);
  if (timelineError) {
    res.status(400).json({ error: timelineError });
    return;
  }

  try {
    const result = await store.createEmployee(companyId, normalized);
    const saved = await store.getEmployeeByIdCompany(result.id, companyId);
    res.status(201).json({ employee: dbRowToEmployee(saved) });
  } catch (error) {
    if (error?.code === "unique") {
      res.status(409).json({ error: "Employee ID already exists for this company." });
      return;
    }
    if (error?.code === "schema_migration_required") {
      res.status(500).json({ error: error.message });
      return;
    }
    res.status(500).json({ error: "Failed to create employee." });
  }
});

app.put("/api/employees/:id", authMiddleware, async (req, res) => {
  const id = Number(req.params.id);
  if (!Number.isInteger(id) || id <= 0) {
    res.status(400).json({ error: "Invalid employee id." });
    return;
  }
  const companyId = await resolveCompanyId(req, res, "body");
  if (!companyId) return;

  const existing = await store.getEmployeeByIdCompany(id, companyId);
  if (!existing) {
    res.status(404).json({ error: "Employee not found." });
    return;
  }

  const normalized = normalizeEmployee(req.body, Number(existing.position_index || 0));
  normalized.notes = mergeEmployeeLeaveHistory(existing, normalized);
  if (
    normalized.employeeName.length < 2
    || normalized.employeeId.length < 2
    || normalized.joiningDate.length !== 10
    || normalized.nationality.length < 2
    || normalized.designation.length < 2
  ) {
    res.status(400).json({ error: "Employee name, ID, joining date, nationality, and designation are required." });
    return;
  }
  const timelineError = employeeTimelineError(normalized);
  if (timelineError) {
    res.status(400).json({ error: timelineError });
    return;
  }

  try {
    await store.updateEmployee(companyId, id, normalized);
    const saved = await store.getEmployeeByIdCompany(id, companyId);
    res.json({ employee: dbRowToEmployee(saved) });
  } catch (error) {
    if (error?.code === "unique") {
      res.status(409).json({ error: "Employee ID already exists for this company." });
      return;
    }
    if (error?.code === "schema_migration_required") {
      res.status(500).json({ error: error.message });
      return;
    }
    res.status(500).json({ error: "Failed to update employee." });
  }
});

app.delete("/api/employees/:id", authMiddleware, async (req, res) => {
  const id = Number(req.params.id);
  if (!Number.isInteger(id) || id <= 0) {
    res.status(400).json({ error: "Invalid employee id." });
    return;
  }
  const companyId = await resolveCompanyId(req, res, "query");
  if (!companyId) return;

  try {
    await store.deleteEmployeeByIdCompany(id, companyId);
    res.json({ ok: true });
  } catch {
    res.status(500).json({ error: "Failed to delete employee." });
  }
});

app.get("/api/employee-verifications", authMiddleware, async (req, res) => {
  const companyId = await resolveCompanyId(req, res, "query");
  if (!companyId) return;

  try {
    const rows = await store.listEmployeeVerificationsByCompany(companyId);
    res.json({ verifications: rows.map(dbRowToEmployeeVerification) });
  } catch (error) {
    res.status(500).json({ error: error.message || "Failed to fetch employee verifications." });
  }
});

app.post("/api/employee-verifications", authMiddleware, async (req, res) => {
  const companyId = await resolveCompanyId(req, res, "body");
  if (!companyId) return;

  const normalized = normalizeEmployeeVerification(req.body, companyId);
  if (
    normalized.primaryBioData.fullName.length < 2
    || normalized.primaryBioData.dateOfBirth.length !== 10
    || normalized.primaryBioData.currentAddress.length < 4
    || normalized.primaryBioData.permanentAddress.length < 4
    || normalized.emergencyVerification.emergencyContactName.length < 2
    || normalized.emergencyVerification.relationship.length < 2
    || normalized.emergencyVerification.phoneNumber.length < 6
    || !normalized.emergencyVerification.consentToPoliceVerification
  ) {
    res.status(400).json({ error: "Bio-data, emergency contact, and police verification consent are required." });
    return;
  }

  try {
    if (normalized.id) {
      const existing = await store.getEmployeeVerificationByIdCompany(normalized.id, companyId);
      if (!existing) {
        res.status(404).json({ error: "Verification record not found." });
        return;
      }
    }
    const result = await store.saveEmployeeVerification(companyId, normalized);
    const saved = await store.getEmployeeVerificationByIdCompany(result.id, companyId);
    res.status(normalized.id ? 200 : 201).json({ verification: dbRowToEmployeeVerification(saved) });
  } catch (error) {
    res.status(500).json({ error: error.message || "Failed to save employee verification." });
  }
});

app.delete("/api/employee-verifications/:id", authMiddleware, async (req, res) => {
  const id = Number(req.params.id);
  if (!Number.isInteger(id) || id <= 0) {
    res.status(400).json({ error: "Invalid verification id." });
    return;
  }
  const companyId = await resolveCompanyId(req, res, "query");
  if (!companyId) return;

  try {
    await store.deleteEmployeeVerificationByIdCompany(id, companyId);
    res.json({ ok: true });
  } catch (error) {
    res.status(500).json({ error: error.message || "Failed to delete employee verification." });
  }
});

app.post("/api/companies", authMiddleware, async (req, res) => {
  const name = sanitizeText(req.body?.name, 120);
  const logoDataUrl = sanitizeLogoDataUrl(req.body?.logoDataUrl);
  if (name.length < 2) {
    res.status(400).json({ error: "Company name is too short." });
    return;
  }

  try {
    const result = await store.createCompany(name, logoDataUrl, req.user.userId);
    res.status(201).json({
      company: {
        id: result.id,
        name,
        logoDataUrl,
      },
    });
  } catch (error) {
    if (error?.code === "unique") {
      res.status(409).json({ error: "Company name already exists." });
      return;
    }
    res.status(500).json({ error: "Failed to create company." });
  }
});

app.put("/api/companies/:id", authMiddleware, async (req, res) => {
  const id = parseCompanyId(req.params.id, null);
  if (!id) {
    res.status(400).json({ error: "Invalid company id." });
    return;
  }

  const name = sanitizeText(req.body?.name, 120);
  if (name.length < 2) {
    res.status(400).json({ error: "Company name is too short." });
    return;
  }

  try {
    const existing = await store.getCompanyById(id);
    if (!existing) {
      res.status(404).json({ error: "Company not found." });
      return;
    }

    await store.updateCompanyName(id, name, String(existing.logo_data_url || ""));
    res.json({
      ok: true,
      company: {
        id,
        name,
        logoDataUrl: String(existing.logo_data_url || ""),
      },
    });
  } catch (error) {
    if (error?.code === "unique") {
      res.status(409).json({ error: "Company name already exists." });
      return;
    }
    res.status(500).json({ error: "Failed to update company name." });
  }
});

app.put("/api/companies/:id/logo", authMiddleware, async (req, res) => {
  const id = parseCompanyId(req.params.id, null);
  if (!id) {
    res.status(400).json({ error: "Invalid company id." });
    return;
  }

  const logoDataUrl = sanitizeLogoDataUrl(req.body?.logoDataUrl);
  try {
    const exists = await store.companyExists(id);
    if (!exists) {
      res.status(404).json({ error: "Company not found." });
      return;
    }
    await store.updateCompanyLogo(id, logoDataUrl);
    res.json({ ok: true, companyId: id, logoDataUrl });
  } catch {
    res.status(500).json({ error: "Failed to update company logo." });
  }
});

app.get("/api/settings/designations", authMiddleware, async (req, res) => {
  const companyId = await resolveCompanyId(req, res, "query");
  if (!companyId) return;
  try {
    const rows = await store.listDesignationPresets(companyId);
    res.json({ designations: rows.map(dbRowToDesignation) });
  } catch (error) {
    if (isStoreUnavailableError(error)) {
      res.json({ designations: [], degraded: true });
      return;
    }
    res.status(500).json({ error: "Failed to fetch designation presets." });
  }
});

app.post("/api/settings/designations", authMiddleware, async (req, res) => {
  const companyId = await resolveCompanyId(req, res, "body");
  if (!companyId) return;
  const name = sanitizeText(req.body?.name, 120);
  if (name.length < 2) {
    res.status(400).json({ error: "Designation name is too short." });
    return;
  }

  try {
    const existing = await store.listDesignationPresets(companyId);
    const result = await store.addDesignationPreset(companyId, name, existing.length);
    const rows = await store.listDesignationPresets(companyId);
    const created = rows.find((row) => Number(row.id) === Number(result.id));
    res.status(201).json({ designation: dbRowToDesignation(created) });
  } catch (error) {
    if (error?.code === "unique") {
      res.status(409).json({ error: "Designation already exists." });
      return;
    }
    res.status(500).json({ error: "Failed to add designation." });
  }
});

app.delete("/api/settings/designations/:id", authMiddleware, async (req, res) => {
  const id = Number(req.params.id);
  if (!Number.isInteger(id) || id <= 0) {
    res.status(400).json({ error: "Invalid designation id." });
    return;
  }
  const companyId = await resolveCompanyId(req, res, "query");
  if (!companyId) return;
  try {
    await store.deleteDesignationPreset(companyId, id);
    res.json({ ok: true });
  } catch (error) {
    if (isStoreUnavailableError(error)) {
      res.status(503).json({ error: "Payroll data service is temporarily unreachable. Designation was not deleted." });
      return;
    }
    res.status(500).json({ error: "Failed to delete designation." });
  }
});

app.get("/api/payroll/all", authMiddleware, async (req, res) => {
  try {
    res.json(await getSystemBackupPayload(req.user.userId));
  } catch (error) {
    if (isStoreUnavailableError(error) || startupDegradedError) {
      res.json({
        companies: fallbackCompanies().map((row) => ({
          id: row.id,
          name: row.name,
          logoDataUrl: row.logo_data_url || "",
        })),
        employees: [],
        designations: [],
        entries: [],
        degraded: true,
      });
      return;
    }
    res.status(500).json({ error: "Failed to fetch payroll backup data." });
  }
});

app.get("/api/system-backups/status", authMiddleware, async (_req, res) => {
  try {
    await backupScheduler.check();
    const status = backupScheduler.status();
    res.json(status);
  } catch {
    res.status(500).json({ error: "Failed to fetch automatic backup status." });
  }
});

app.get("/api/system-backups/latest", authMiddleware, async (_req, res) => {
  try {
    const recent = backupScheduler.list();
    const latest = recent[0];
    if (!latest) {
      res.status(404).json({ error: "No automatic backup found yet." });
      return;
    }
    res.setHeader("Content-Type", "application/json");
    res.setHeader("Content-Disposition", `attachment; filename="${latest.fileName}"`);
    res.sendFile(latest.fullPath);
  } catch {
    res.status(500).json({ error: "Failed to download automatic backup." });
  }
});

app.get("/api/payroll-reports", authMiddleware, async (req, res) => {
  const companyId = await resolveCompanyId(req, res, "query");
  if (!companyId) return;

  try {
    const rows = await store.listPayrollReportsByCompany(companyId);
    res.json({ reports: rows.map(dbRowToPayrollReport) });
  } catch (error) {
    // eslint-disable-next-line no-console
    console.error("Failed to fetch payroll reports:", error);
    res.status(500).json({ error: "Failed to fetch payroll reports." });
  }
});

app.get("/api/payroll-reports/:id", authMiddleware, async (req, res) => {
  const companyId = await resolveCompanyId(req, res, "query");
  if (!companyId) return;

  const id = Number(req.params.id);
  if (!Number.isInteger(id) || id <= 0) {
    res.status(400).json({ error: "Invalid payroll report id." });
    return;
  }

  try {
    const row = await store.getPayrollReportByIdCompany(id, companyId);
    if (!row) {
      res.status(404).json({ error: "Payroll report not found." });
      return;
    }
    res.json({
      report: dbRowToPayrollReport(row),
      snapshot: parseSnapshotJson(row.snapshot_json),
    });
  } catch {
    res.status(500).json({ error: "Failed to fetch payroll report." });
  }
});

app.post("/api/payroll-reports/check", authMiddleware, async (req, res) => {
  const month = String(req.body?.month || "");
  if (!isValidMonth(month)) {
    res.status(400).json({ error: "Invalid month format. Use YYYY-MM." });
    return;
  }

  const companyId = await resolveCompanyId(req, res, "body");
  if (!companyId) return;

  try {
    const rows = await store.listPayrollByMonthCompany(month, companyId);
    if (!rows.length) {
      res.status(400).json({ error: "No payroll rows found for this month." });
      return;
    }

    const checkedAt = new Date().toISOString();
    const result = await store.markPayrollChecked(month, companyId, checkedAt);
    const report = await store.getPayrollReportByIdCompany(result.id, companyId);
    res.json({ report: report ? dbRowToPayrollReport(report) : null });
  } catch {
    res.status(500).json({ error: "Failed to mark payroll as checked." });
  }
});

const pendingPayrollReportWrites = new Map();

async function generatePayrollReport(month, companyId, employeeIds = null) {
  const key = `${companyId}:${month}`;
  const previousWrite = pendingPayrollReportWrites.get(key);
  const selectedEmployeeId = employeeIds?.size === 1 ? employeeIds.values().next().value : "";
  const existingReport = async () => {
    // Concurrent requests must merge into the report left by the previous write.
    await previousWrite?.catch(() => {});
    return store.getPayrollReportByMonthCompany(month, companyId);
  };
  const write = Promise.allSettled([
    buildPayrollReportSnapshot(month, companyId, selectedEmployeeId),
    existingReport(),
  ]).then(async ([payrollResult, reportResult]) => {
    if (payrollResult.status === "rejected") throw payrollResult.reason;
    if (reportResult.status === "rejected") throw reportResult.reason;
    const snapshot = payrollResult.value;
    const existing = reportResult.value;

    let records = snapshot.records;
    let generatedCount = records.length;
    if (employeeIds) {
      const selected = records.filter((record) => employeeIds.has(String(record.employeeId)));
      if (selected.length !== employeeIds.size) {
        throw Object.assign(new Error("Payroll record not found for a selected employee."), { statusCode: 404 });
      }
      const previousRecords = parseSnapshotJson(existing?.snapshot_json).records;
      const merged = new Map((Array.isArray(previousRecords) ? previousRecords : [])
        .map((record) => [String(record.employeeId || ""), record]));
      selected.forEach((record) => merged.set(String(record.employeeId), record));
      records = Array.from(merged.values()).sort((a, b) => Number(a.positionIndex || 0) - Number(b.positionIndex || 0));
      generatedCount = selected.length;
    } else if (!generatedCount) {
      throw Object.assign(new Error("No payroll rows found for this month."), { statusCode: 400 });
    }

    const generatedAt = new Date().toISOString();
    const checkedAt = String(existing?.checked_at || generatedAt);
    const generatedSnapshot = { ...snapshot, records };
    const saved = await store.savePayrollReportSnapshot(month, companyId, {
      checkedAt,
      generatedAt,
      employeeCount: records.length,
      snapshot: generatedSnapshot,
    }, existing);
    if (!saved?.id) throw new Error("Payroll report could not be saved.");

    return {
      report: dbRowToPayrollReport({
        id: saved.id,
        company_id: companyId,
        month,
        checked_at: checkedAt,
        generated_at: generatedAt,
        employee_count: records.length,
      }),
      snapshot: generatedSnapshot,
      generatedCount,
    };
  });
  pendingPayrollReportWrites.set(key, write);
  try {
    return await write;
  } finally {
    if (pendingPayrollReportWrites.get(key) === write) pendingPayrollReportWrites.delete(key);
  }
}

app.post("/api/payroll-reports/generate", authMiddleware, async (req, res) => {
  const month = String(req.body?.month || "");
  if (!isValidMonth(month)) {
    res.status(400).json({ error: "Invalid month format. Use YYYY-MM." });
    return;
  }

  const companyId = await resolveCompanyId(req, res, "body");
  if (!companyId) return;

  const requestedIds = req.body?.employeeIds;
  if (requestedIds !== undefined && (!Array.isArray(requestedIds) || !requestedIds.length)) {
    return res.status(400).json({ error: "employeeIds must be a non-empty array." });
  }
  const employeeIds = requestedIds ? new Set(requestedIds.map((id) => sanitizeText(id, 60))) : null;
  try {
    res.json(await generatePayrollReport(month, companyId, employeeIds));
  } catch (error) {
    if (error?.statusCode) return res.status(error.statusCode).json({ error: error.message });
    res.status(500).json({ error: "Failed to generate payroll report." });
  }
});

app.post("/api/payroll-reports/generate-entry", authMiddleware, async (req, res) => {
  const month = String(req.body?.month || "");
  const employeeId = sanitizeText(req.body?.employeeId, 60);
  if (!isValidMonth(month)) {
    res.status(400).json({ error: "Invalid month format. Use YYYY-MM." });
    return;
  }
  if (employeeId.length < 2) {
    res.status(400).json({ error: "Employee id is required." });
    return;
  }

  const companyId = await resolveCompanyId(req, res, "body");
  if (!companyId) return;

  try {
    const { report, snapshot } = await generatePayrollReport(month, companyId, new Set([employeeId]));
    res.json({ report, snapshot, generatedEmployeeId: employeeId });
  } catch (error) {
    // eslint-disable-next-line no-console
    console.error("Failed to generate payroll report entry:", error);
    if (error?.statusCode) {
      res.status(error.statusCode).json({ error: error.message });
      return;
    }
    if (isStoreUnavailableError(error)) {
      res.status(503).json({ error: "Payroll data service is temporarily unreachable. Payslip generation can continue once the connection is back." });
      return;
    }
    res.status(500).json({ error: "Failed to generate payslip for this employee." });
  }
});

app.post("/api/payroll/restore", authMiddleware, async (req, res) => {
  if (["routes-payroll-weekly-emergency-backup", "routes-payroll-monthly-emergency-backup"].includes(req.body?.kind)) {
    req.body = req.body.payload;
  }
  const companiesPayload = req.body?.companies;
  const employeesPayload = req.body?.employees;
  const designationsPayload = req.body?.designations;
  const entriesPayload = req.body?.entries;
  const reportsPayload = req.body?.reports;
  const months = req.body?.months;
  const isLegacyPayload = months && typeof months === "object" && !Array.isArray(months);
  const isNewPayload = Array.isArray(companiesPayload) && Array.isArray(entriesPayload);

  if (!isLegacyPayload && !isNewPayload) {
    res.status(400).json({ error: "Invalid restore payload." });
    return;
  }

  try {
    await store.clearPayrollEntries();
    if (isNewPayload) {
      await store.clearCompanies();
      await store.clearEmployees();
      await store.clearDesignationPresets();
      for (const rawCompany of companiesPayload) {
        const id = parseCompanyId(rawCompany?.id, null);
        const name = sanitizeText(rawCompany?.name, 120);
        const logoDataUrl = sanitizeLogoDataUrl(rawCompany?.logoDataUrl);
        if (!id || name.length < 2) continue;
        await store.insertCompanyWithId(id, name, logoDataUrl);
      }
      await store.ensureDefaultCompany();

      if (Array.isArray(designationsPayload)) {
        for (const rawDesignation of designationsPayload) {
          const companyId = parseCompanyId(rawDesignation?.companyId, null);
          const name = sanitizeText(rawDesignation?.name, 120);
          if (!companyId || name.length < 2 || !(await store.companyExists(companyId))) continue;
          try {
            // eslint-disable-next-line no-await-in-loop
            await store.addDesignationPreset(companyId, name, Number(rawDesignation?.positionIndex) || 0);
          } catch {
            // Ignore duplicates during restore.
          }
        }
      }

      if (Array.isArray(employeesPayload)) {
        for (const rawEmployee of employeesPayload) {
          const companyId = parseCompanyId(rawEmployee?.companyId, null);
          if (!companyId || !(await store.companyExists(companyId))) continue;
          const employee = normalizeEmployee(rawEmployee, Number(rawEmployee?.positionIndex) || 0);
          if (employee.employeeId.length < 2 || employee.employeeName.length < 2) continue;
          try {
            // eslint-disable-next-line no-await-in-loop
            await store.createEmployee(companyId, employee);
          } catch {
            // Skip invalid/duplicate rows during bulk restore.
          }
        }
      }

      for (const rawEntry of entriesPayload) {
        const month = String(rawEntry?.month || "");
        const companyId = parseCompanyId(rawEntry?.companyId, null);
        if (!isValidMonth(month) || !companyId) {
          continue;
        }
        if (!(await store.companyExists(companyId))) continue;
        const record = normalizeRecord(rawEntry, Number(rawEntry?.positionIndex) || 0);
        await store.insertPayrollRecord(month, companyId, record);
      }

      if (Array.isArray(reportsPayload)) {
        for (const rawReport of reportsPayload) {
          const companyId = parseCompanyId(rawReport?.companyId, null);
          const month = String(rawReport?.month || "");
          if (!companyId || !isValidMonth(month) || !(await store.companyExists(companyId))) continue;
          try {
            // eslint-disable-next-line no-await-in-loop
            await store.savePayrollReportSnapshot(month, companyId, {
              checkedAt: rawReport.checkedAt || "",
              generatedAt: rawReport.generatedAt || "",
              employeeCount: rawReport.employeeCount || 0,
              snapshot: parseSnapshotJson(rawReport.snapshotJson),
            });
          } catch {
            // Ignore errors for individual reports during restore
          }
        }
      }
    } else {
      for (const [month, records] of Object.entries(months)) {
        if (!isValidMonth(month) || !Array.isArray(records)) {
          continue;
        }
        let idx = 0;
        for (const rawRecord of records) {
          const record = normalizeRecord(rawRecord, idx);
          await store.insertPayrollRecord(month, 1, record);
          idx += 1;
        }
      }
    }

    res.json({ ok: true });
  } catch (error) {
    res.status(500).json({ error: "Failed to restore backup data." });
  }
});

async function getSavedPayrollDeductions(month, companyId) {
  const report = await store.getPayrollReportByMonthCompany(month, companyId);
  if (!report?.generated_at) return [];

  const snapshot = parseSnapshotJson(report.snapshot_json);
  if ((snapshot.month && snapshot.month !== month)
      || (snapshot.company?.id != null && Number(snapshot.company.id) !== Number(companyId))
      || !Array.isArray(snapshot.records)) return [];

  return snapshot.records.flatMap((record) => {
    const employeeId = sanitizeText(record?.employeeId, 60);
    const deductionEntered = toNumber(record?.deductionEntered);
    return employeeId && deductionEntered > 0 ? [{ employeeId, deductionEntered }] : [];
  });
}

app.get("/api/payroll/:month", authMiddleware, async (req, res) => {
  const { month } = req.params;
  if (!isValidMonth(month)) {
    res.status(400).json({ error: "Invalid month format. Use YYYY-MM." });
    return;
  }

  const companyId = await resolveCompanyId(req, res, "query");
  if (!companyId) return;

  try {
    const [records, savedDeductions] = await Promise.all([
      listMergedPayrollMonthRecords(month, companyId),
      getSavedPayrollDeductions(month, companyId).catch(() => []),
    ]);
    res.json({ records, savedDeductions });
  } catch (error) {
    res.status(500).json({ error: "Failed to fetch payroll month data." });
  }
});

app.put("/api/payroll/:month", authMiddleware, async (req, res) => {
  const { month } = req.params;
  const records = req.body?.records;
  if (!isValidMonth(month)) {
    res.status(400).json({ error: "Invalid month format. Use YYYY-MM." });
    return;
  }
  if (!Array.isArray(records)) {
    res.status(400).json({ error: "records must be an array." });
    return;
  }

  const companyId = await resolveCompanyId(req, res, "query");
  if (!companyId) return;

  const normalized = records.map((record, index) => normalizeRecord(record, index));

  try {
    await store.replacePayrollRecords(month, companyId, normalized);
    res.json({ ok: true, count: normalized.length });
  } catch (error) {
    console.error(`Failed to save payroll month data for ${month} company ${companyId}:`, error);
    res.status(500).json({ error: "Failed to save payroll month data." });
  }
});

app.use("/api", (_req, res) => {
  res.status(404).json({ error: "Not found" });
});

app.get("/{*any}", (_req, res) => {
  res.sendFile(path.join(__dirname, "index.html"));
});

function dbRowToRecord(row, overrides = null) {
  const normalizedOldAdvance = overrides?.oldAdvanceTaken;
  const normalizedRow = normalizedOldAdvance == null
    ? row
    : {
      ...row,
      old_advance_taken: normalizedOldAdvance,
    };
  return {
    id: row.id,
    companyId: row.company_id,
    month: row.month,
    employeeId: row.employee_id,
    employeeName: row.employee_name,
    designation: row.designation,
    presentSalary: row.present_salary,
    increment: row.increment,
    oldAdvanceTaken: normalizedOldAdvance ?? row.old_advance_taken,
    extraAdvanceAdded: row.extra_advance_added,
    deductionEntered: row.deduction_entered,
    daysAbsent: row.days_absent,
    comment: row.comment,
    positionIndex: row.position_index,
    advanceRemained: overrides?.advanceRemained ?? advanceRemainedFromPayrollRow(normalizedRow),
  };
}

function ensureStartupInit() {
  if (!startupInitPromise) {
    startupInitPromise = store.init()
      .then(() => {
        startupReady = true;
        startupState = "ready";
        if (!IS_VERCEL) backupScheduler.start();
        // eslint-disable-next-line no-console
        console.log(`Routes Payroll cloud startup completed (db: ${store.provider})`);
      })
      .catch((error) => {
        startupDegradedError = error;
        startupState = "degraded";
        // eslint-disable-next-line no-console
        console.error("Database initialized in degraded mode:", error);
      });
  }

  return startupInitPromise;
}

ensureStartupInit();

if (require.main === module) {
  app.listen(PORT, HOST, () => {
    const lanAddress = getLanAddress();
    const displayUrl = HOST === "127.0.0.1" ? `http://127.0.0.1:${PORT}` : `http://127.0.0.1:${PORT}${lanAddress ? ` / phone: http://${lanAddress}:${PORT}` : ""}`;
    // eslint-disable-next-line no-console
    console.log(`Routes Payroll API running at ${displayUrl} (db: ${store.provider}, startup: ${startupState})`);
  });
}

module.exports = app;
