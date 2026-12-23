/**
 * Admin area of Cognos TestOps: password login, saved environments with several named
 * credentials each, and the saved test case library. Credentials go to .env.saved (git-ignored);
 * environments (no secrets) to config/environments.saved.yaml.
 */
import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import YAML from 'yaml';
import { PATHS, ROOT } from '../core/paths.js';
import { EnvironmentSchema } from '../core/env-schema.js';
import { loadEnvironmentsFile, resolveEnvironment } from '../core/env-loader.js';
import { ConfigError } from '../core/errors.js';
import { loadCases, parseCaseFile } from '../core/case-parser.js';
import { lintCases, indexIds } from '../core/linter.js';

// ---------- login ----------
const sessions = new Map<string, number>(); // token -> expiry (ms)
const SESSION_MS = 8 * 3600_000;
let failedLogins: number[] = [];

export const adminConfigured = () => !!process.env.CONSOLE_ADMIN_PASSWORD;

export function adminLogin(password: unknown): string {
  const want = process.env.CONSOLE_ADMIN_PASSWORD;
  if (!want) throw new ConfigError('Admin is not set up: add CONSOLE_ADMIN_PASSWORD=... to .env and restart the console (uta console).');
  const now = Date.now();
  failedLogins = failedLogins.filter((t) => now - t < 60_000);
  if (failedLogins.length >= 5) throw new ConfigError('Too many wrong passwords. Wait a minute and try again.');
  const a = crypto.createHash('sha256').update(String(password ?? '')).digest();
  const b = crypto.createHash('sha256').update(want).digest();
  if (!crypto.timingSafeEqual(a, b)) {
    failedLogins.push(now);
    throw new ConfigError('Wrong admin password.');
  }
  const token = crypto.randomBytes(24).toString('hex');
  sessions.set(token, now + SESSION_MS);
  return token;
}
export function adminLogout(token?: string) {
  if (token) sessions.delete(token);
}
export function isAdmin(token?: string): boolean {
  if (!token) return false;
  const exp = sessions.get(token);
  if (!exp || exp < Date.now()) {
    sessions.delete(token);
    return false;
  }
  return true;
}

// ---------- credentials file (.env.saved) ----------
const varBase = (envKey: string, role: string) => `UTA_${envKey}_${role}`.toUpperCase().replace(/[^A-Z0-9_]/g, '_');
function readCredFile(): Map<string, string> {
  const m = new Map<string, string>();
  if (!fs.existsSync(PATHS.savedCredentials)) return m;
  for (const line of fs.readFileSync(PATHS.savedCredentials, 'utf8').split(/\r?\n/)) {
    const x = line.match(/^([A-Z][A-Z0-9_]*)=(.*)$/);
    if (x) m.set(x[1], JSON.parse(x[2]));
  }
  return m;
}
function writeCredFile(m: Map<string, string>) {
  const body = '# Credentials saved from Cognos TestOps admin area. Git-ignored; never share.\n' +
    [...m].map(([k, v]) => `${k}=${JSON.stringify(v)}`).join('\n') + '\n';
  fs.writeFileSync(PATHS.savedCredentials, body, { mode: 0o600 });
}

// ---------- saved environments ----------
interface SavedFile { environments: Record<string, unknown> }
function readSaved(): SavedFile {
  if (!fs.existsSync(PATHS.savedEnvironments)) return { environments: {} };
  const raw = YAML.parse(fs.readFileSync(PATHS.savedEnvironments, 'utf8')) ?? {};
  return { environments: raw.environments ?? {} };
}
function writeSaved(f: SavedFile) {
  fs.mkdirSync(path.dirname(PATHS.savedEnvironments), { recursive: true });
  fs.writeFileSync(PATHS.savedEnvironments,
    '# Environments saved from Cognos TestOps admin area. No secrets here: credentials are in .env.saved.\n' + YAML.stringify(f));
}

export const roleKey = (label: string) =>
  label.toLowerCase().normalize('NFKD').replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '').replace(/^(\d)/, 'r$1').slice(0, 30);
export const envKeyOf = (name: string) =>
  name.toLowerCase().normalize('NFKD').replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '').replace(/^(\d)/, 'e$1').slice(0, 30);

export interface EnvInput {
  key?: string; name: string; baseUrl: string; isProduction?: boolean; allowMutations?: boolean;
  credentials?: { label: string; username: string; password?: string }[];
}

/** All environments for the admin page; credential usernames shown, passwords never. */
export function listEnvironments() {
  const cfg = loadEnvironmentsFile();
  const saved = readSaved().environments;
  return Object.entries(cfg.environments).filter(([k]) => k !== 'console').map(([key, e]) => ({
    key, name: e.name, baseUrl: e.baseUrl, isProduction: e.isProduction, allowMutations: e.allowMutations,
    authType: e.auth.type, editable: key in saved,
    credentials: Object.entries(e.auth.users).map(([role, u]) => ({
      role, username: key in saved ? process.env[u.usernameVar] ?? '' : '', passwordSet: !!process.env[u.passwordVar],
    })),
  }));
}

export function saveEnvironment(input: EnvInput) {
  const key = input.key || envKeyOf(input.name ?? '');
  if (!/^[a-z][a-z0-9_-]*$/.test(key)) throw new ConfigError('Give the environment a name that starts with a letter.');
  if (key === 'console') throw new ConfigError('"console" is reserved; pick another name.');
  const base = YAML.parse(fs.readFileSync(PATHS.environments, 'utf8'))?.environments ?? {};
  if (key in base) throw new ConfigError(`"${key}" is defined in config/environments.yaml; edit it there.`);
  const saved = readSaved();
  const creds = readCredFile();
  const prevUsers = Object.keys(((saved.environments[key] as any)?.auth?.users) ?? {});
  const users: Record<string, { usernameVar: string; passwordVar: string }> = {};
  for (const c of input.credentials ?? []) {
    if (!c.label?.trim() && !c.username?.trim()) continue;
    const role = roleKey(c.label || c.username);
    if (!role) throw new ConfigError(`Credential "${c.label}" needs a name with letters or digits.`);
    if (users[role]) throw new ConfigError(`Two credentials are both called "${role}".`);
    const v = varBase(key, role);
    users[role] = { usernameVar: `${v}_USER`, passwordVar: `${v}_PASS` };
    creds.set(`${v}_USER`, c.username ?? '');
    if (c.password) creds.set(`${v}_PASS`, c.password);
    else if (!creds.has(`${v}_PASS`)) throw new ConfigError(`Credential "${role}" needs a password.`);
  }
  const env = {
    name: input.name?.trim() || key, baseUrl: input.baseUrl?.trim(), loginPath: '/',
    auth: Object.keys(users).length ? { type: 'form', users } : { type: 'none', users: {} },
    allowMutations: !!input.allowMutations && !input.isProduction, isProduction: !!input.isProduction,
    timeouts: { navigation: 30000, element: 15000, slowLoad: 60000 },
  };
  const ok = EnvironmentSchema.safeParse(env);
  if (!ok.success) throw new ConfigError('Environment not saved', ok.error.issues.map((i) => `${i.path.join('.')}: ${i.message}`));
  for (const role of prevUsers.filter((r) => !users[r])) {
    creds.delete(`${varBase(key, role)}_USER`);
    creds.delete(`${varBase(key, role)}_PASS`);
    delete process.env[`${varBase(key, role)}_USER`];
    delete process.env[`${varBase(key, role)}_PASS`];
  }
  saved.environments[key] = env;
  writeSaved(saved);
  writeCredFile(creds);
  for (const [k, v] of creds) if (k.startsWith(varBase(key, ''))) process.env[k] = v;
  return { key };
}

export function deleteEnvironment(key: string) {
  const saved = readSaved();
  if (!(key in saved.environments)) throw new ConfigError(`"${key}" is not a saved environment.`);
  delete saved.environments[key];
  writeSaved(saved);
  const creds = readCredFile();
  for (const k of [...creds.keys()]) if (k.startsWith(varBase(key, ''))) {
    creds.delete(k);
    delete process.env[k];
  }
  writeCredFile(creds);
  for (const f of fs.existsSync(PATHS.authDir) ? fs.readdirSync(PATHS.authDir) : []) {
    if (f.startsWith(`${key}-`) && f.endsWith('.json')) fs.rmSync(path.join(PATHS.authDir, f), { force: true });
  }
}

// ---------- saved test cases ----------
const isConsoleRun = (file: string) => /^cases\/console\//.test(file);

/** Saved cases (excludes the throwaway ones each console run writes to cases/console/). */
export function listCases(opts: { includeRuns?: boolean } = {}) {
  const { cases, failures } = loadCases();
  // environment-neutral lint: roles are checked when a run picks an environment
  const base = resolveEnvironment();
  const neutral = { ...base, auth: { ...base.auth, type: 'none' as const, users: {} } };
  const lint = lintCases(cases, failures, neutral, indexIds([...cases, ...failures]));
  return lint
    .filter((l) => opts.includeRuns || !isConsoleRun(l.file))
    .map((l) => {
      const c = cases.find((x) => x.file === l.file);
      return { id: l.id, title: c?.title ?? '(cannot read)', suite: c?.suite ?? '', tags: c?.tags ?? [], role: c?.role ?? '', file: l.file, status: l.status,
        issues: l.issues.filter((i) => i.level === 'error').map((i) => i.message) };
    })
    .sort((a, b) => a.suite.localeCompare(b.suite) || a.id.localeCompare(b.id));
}

function caseFile(id: string) {
  const c = listCases({ includeRuns: true }).find((x) => x.id === id);
  if (!c) throw new ConfigError(`No case with id ${id}`);
  const abs = path.resolve(ROOT, c.file);
  if (!abs.startsWith(path.resolve(PATHS.cases) + path.sep)) throw new ConfigError('Case file is outside cases/');
  return abs;
}
export const readCase = (id: string) => fs.readFileSync(caseFile(id), 'utf8');

export function deleteCase(id: string) {
  const f = caseFile(id);
  fs.rmSync(f);
  const dir = path.dirname(f);
  if (dir !== path.resolve(PATHS.cases) && fs.readdirSync(dir).length === 0) fs.rmdirSync(dir);
}

/** Save a case file as written (YAML front matter + notes). Returns its lint result. */
export function saveCaseFile(markdown: string, suiteFolder?: string) {
  const id = markdown.match(/^id:\s*["']?([A-Za-z][A-Za-z0-9_-]*)/m)?.[1];
  const suite = (suiteFolder || markdown.match(/^suite:\s*["']?([A-Za-z0-9_-]+)/m)?.[1] || 'saved').toLowerCase().replace(/[^a-z0-9-]+/g, '-');
  if (!id) throw new ConfigError('The case needs an "id:" line in its front matter (e.g. id: LOGIN-001).');
  const existing = listCases({ includeRuns: true }).find((c) => c.id === id);
  const file = existing ? path.resolve(ROOT, existing.file) : path.join(PATHS.cases, suite, `${id}.md`);
  const tmp = file + '.tmp';
  fs.mkdirSync(path.dirname(file), { recursive: true });
  fs.writeFileSync(tmp, markdown.endsWith('\n') ? markdown : markdown + '\n');
  const parsed = parseCaseFile(tmp);
  if ('errors' in parsed) {
    fs.rmSync(tmp);
    throw new ConfigError('Case not saved: it is not a valid case file', parsed.errors);
  }
  fs.renameSync(tmp, file);
  return listCases({ includeRuns: true }).find((c) => c.id === id);
}
