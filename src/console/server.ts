/**
 * Test console: http://localhost:3000
 * Paste test cases + app URL (+ credentials), press Run, watch the live browser.
 */
import http from 'node:http';
import fs from 'node:fs';
import path from 'node:path';
import { ROOT, PATHS } from '../core/paths.js';
import { loadDotenv, loadEnvironmentsFile } from '../core/env-loader.js';
import { startServer as startToolsServer, setHumanWait } from '../mcp/server.js';
import { BrowserServer, ConsoleRun, type RunRequest } from './orchestrator.js';
import { claudeAuthConfigured } from './agent.js';
import { latestRunId } from '../run/run-files.js';
import { buildExcelReport } from '../reporting/excel.js';
import { ConfigError } from '../core/errors.js';
import * as admin from './admin.js';

loadDotenv();
process.env.UTA_MCP_PROJECT_DIR = ROOT; // the browser runs in this container; project is at ROOT
const PORT = Number(process.env.UTA_CONSOLE_PORT ?? 3000);
const browser = new BrowserServer();
let current: ConsoleRun | undefined;

startToolsServer(Number(process.env.UTA_TOOLS_PORT ?? 8932));
setHumanWait(async (a) => {
  if (!current) throw new Error('no console run in progress');
  return current.waitHuman(a);
});

const MIME: Record<string, string> = { '.html': 'text/html; charset=utf-8', '.js': 'text/javascript', '.css': 'text/css', '.png': 'image/png', '.json': 'application/json', '.jpg': 'image/jpeg', '.jpeg': 'image/jpeg' };
const send = (res: http.ServerResponse, code: number, body: unknown) =>
  res.writeHead(code, { 'content-type': 'application/json' }).end(JSON.stringify(body));

function serveFile(res: http.ServerResponse, base: string, rel: string) {
  const file = path.resolve(base, '.' + path.posix.normalize('/' + rel));
  if (!file.startsWith(path.resolve(base)) || !fs.existsSync(file) || fs.statSync(file).isDirectory()) return res.writeHead(404).end();
  res.writeHead(200, { 'content-type': MIME[path.extname(file).toLowerCase()] ?? 'application/octet-stream', 'cache-control': 'no-store' });
  fs.createReadStream(file).pipe(res);
}

async function body(req: http.IncomingMessage): Promise<any> {
  let b = '';
  for await (const c of req) {
    b += String(c);
    if (b.length > 2_000_000) throw new ConfigError('Request too large');
  }
  return b ? JSON.parse(b) : {};
}
const cookie = (req: http.IncomingMessage, name: string) =>
  (req.headers.cookie ?? '').split(/;\s*/).map((c) => c.split('=')).find(([k]) => k === name)?.[1];
const adminToken = (req: http.IncomingMessage) => cookie(req, 'uta_admin');

function status() {
  let envs: { key: string; name: string; baseUrl: string; isProduction: boolean }[] = [];
  try {
    const cfg = loadEnvironmentsFile();
    envs = Object.entries(cfg.environments).filter(([k]) => k !== 'console').map(([key, e]) => ({
      key, name: e.name, baseUrl: e.baseUrl, isProduction: e.isProduction, allowMutations: e.allowMutations,
      roles: e.auth.type === 'none' ? [] : Object.keys(e.auth.users),
    }));
  } catch { /* shown in UI */ }
  const suites = fs.existsSync(PATHS.cases)
    ? fs.readdirSync(PATHS.cases, { withFileTypes: true }).filter((d) => d.isDirectory() && d.name !== 'console').map((d) => `cases/${d.name}`)
    : [];
  return {
    claudeReady: claudeAuthConfigured(),
    envs, suites,
    run: current ? { id: current.id, state: current.state, runId: current.runId } : null,
    lastRunId: latestRunId() ?? null,
    adminConfigured: admin.adminConfigured(),
  };
}

function startRun(res: http.ServerResponse, r: RunRequest) {
  if (current && (current.state === 'running' || current.state === 'waiting-human')) return send(res, 409, { error: 'A run is already in progress' });
  if (!claudeAuthConfigured()) return send(res, 400, { error: 'Claude is not signed in: add CLAUDE_CODE_OAUTH_TOKEN to .env and restart the console (uta console).' });
  current = new ConsoleRun(r, browser);
  void current.start();
  return send(res, 200, { id: current.id });
}

const server = http.createServer(async (req, res) => {
  const url = new URL(req.url ?? '/', 'http://x');
  try {
    if (req.method === 'GET' && (url.pathname === '/' || url.pathname === '/index.html')) return serveFile(res, path.join(ROOT, 'src/console/public'), 'index.html');
    if (req.method === 'GET' && url.pathname.startsWith('/static/')) return serveFile(res, path.join(ROOT, 'src/console/public'), url.pathname.slice(8));
    if (req.method === 'GET' && url.pathname.startsWith('/results/')) return serveFile(res, PATHS.results, decodeURIComponent(url.pathname.slice(9)));
    if (req.method === 'GET' && url.pathname === '/api/status') return send(res, 200, status());

    if (req.method === 'POST' && url.pathname === '/api/run') {
      const r = (await body(req)) as RunRequest;
      delete r.writeOnly;
      delete r.saveSuite;
      return startRun(res, r);
    }
    if (req.method === 'GET' && url.pathname === '/api/cases') return send(res, 200, admin.listCases());
    const rep = url.pathname.match(/^\/api\/report\/([A-Za-z0-9_-]+)\.xlsx$/);
    if (req.method === 'GET' && rep) {
      const file = await buildExcelReport(rep[1]);
      res.writeHead(200, {
        'content-type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        'content-disposition': `attachment; filename="Cognos-TestOps-Report-${rep[1]}.xlsx"`, 'cache-control': 'no-store',
      });
      return fs.createReadStream(file).pipe(res);
    }

    // ---------- admin ----------
    if (url.pathname === '/api/admin/status') return send(res, 200, { configured: admin.adminConfigured(), loggedIn: admin.isAdmin(adminToken(req)) });
    if (req.method === 'POST' && url.pathname === '/api/admin/login') {
      const token = admin.adminLogin((await body(req)).password);
      res.setHeader('set-cookie', `uta_admin=${token}; HttpOnly; SameSite=Strict; Path=/; Max-Age=28800`);
      return send(res, 200, { ok: true });
    }
    if (req.method === 'POST' && url.pathname === '/api/admin/logout') {
      admin.adminLogout(adminToken(req));
      res.setHeader('set-cookie', 'uta_admin=; HttpOnly; SameSite=Strict; Path=/; Max-Age=0');
      return send(res, 200, { ok: true });
    }
    if (url.pathname.startsWith('/api/admin/')) {
      if (!admin.isAdmin(adminToken(req))) return send(res, 401, { error: 'Log in as admin first.' });
      const seg = url.pathname.slice('/api/admin/'.length).split('/').map(decodeURIComponent);
      if (seg[0] === 'envs') {
        if (req.method === 'GET') return send(res, 200, admin.listEnvironments());
        if (req.method === 'POST') return send(res, 200, admin.saveEnvironment(await body(req)));
        if (req.method === 'DELETE' && seg[1]) return send(res, 200, (admin.deleteEnvironment(seg[1]), { ok: true }));
      }
      if (seg[0] === 'cases') {
        if (req.method === 'GET' && !seg[1]) return send(res, 200, admin.listCases());
        if (req.method === 'GET' && seg[1]) return send(res, 200, { markdown: admin.readCase(seg[1]) });
        if (req.method === 'POST' && seg[1] === 'generate') {
          const b = await body(req);
          const suite = String(b.suite || 'saved').toLowerCase().replace(/[^a-z0-9-]+/g, '-').replace(/^-+|-+$/g, '') || 'saved';
          return startRun(res, { casesText: String(b.text ?? ''), caseName: b.name, clientDate: b.clientDate, envKey: b.envKey, role: b.role, writeOnly: true, saveSuite: suite });
        }
        if (req.method === 'POST' && !seg[1]) {
          const b = await body(req);
          return send(res, 200, admin.saveCaseFile(String(b.markdown ?? ''), b.suite ? String(b.suite) : undefined));
        }
        if (req.method === 'DELETE' && seg[1]) return send(res, 200, (admin.deleteCase(seg[1]), { ok: true }));
      }
      return send(res, 404, { error: 'Unknown admin request' });
    }
    if (req.method === 'POST' && url.pathname === '/api/human') {
      const b = await body(req);
      current?.human(!!b.ok);
      return send(res, 200, { ok: true });
    }
    if (req.method === 'POST' && url.pathname === '/api/stop') {
      current?.stop();
      return send(res, 200, { ok: true });
    }
    if (req.method === 'GET' && url.pathname === '/api/events') {
      res.writeHead(200, { 'content-type': 'text/event-stream', 'cache-control': 'no-store', connection: 'keep-alive' });
      const run = current;
      if (!run) {
        res.write(`data: ${JSON.stringify({ type: 'idle' })}\n\n`);
        return;
      }
      for (const e of run.events) res.write(`data: ${JSON.stringify(e)}\n\n`);
      const off = run.on((e) => res.write(`data: ${JSON.stringify(e)}\n\n`));
      const ka = setInterval(() => res.write(': ka\n\n'), 15000);
      req.on('close', () => {
        off();
        clearInterval(ka);
      });
      return;
    }
    res.writeHead(404).end();
  } catch (e) {
    const err = e as ConfigError;
    send(res, e instanceof ConfigError || e instanceof SyntaxError ? 400 : 500, { error: err.message, details: (err as any).details ?? (err as any).issues });
  }
});

server.listen(PORT, '0.0.0.0', () => console.log(`Cognos TestOps on http://localhost:${PORT}`));
for (const sig of ['SIGTERM', 'SIGINT'] as const) process.on(sig, async () => {
  await browser.stop();
  process.exit(0);
});
