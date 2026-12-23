/**
 * Excel report for one run: Summary, Cases, Checks, Needs Input, and Evidence (screenshots
 * embedded). Written to results/<runId>/report.xlsx. Uses only recorded (already masked) results.
 */
import fs from 'node:fs';
import path from 'node:path';
import ExcelJS from 'exceljs';
import { PATHS } from '../core/paths.js';
import { readCaseResults, readJson, runDir, type RunMeta } from '../run/run-files.js';
import { ConfigError } from '../core/errors.js';
import type { CaseResult } from './result-schema.js';

const COLORS: Record<string, string> = {
  PASS: 'FF1A7F37', FAIL: 'FFCF222E', PARTIAL: 'FFB26B00', BLOCKED: 'FF6E40C9',
  NEEDS_CLARIFICATION: 'FF9A6700', ERROR: 'FF8C1D18', NOT_RUN: 'FF6B7280', UNVERIFIED: 'FFB26B00',
};
const ORDER = ['PASS', 'FAIL', 'PARTIAL', 'BLOCKED', 'NEEDS_CLARIFICATION', 'ERROR', 'NOT_RUN'];
const MAX_IMG_W = 640;

function pngSize(buf: Buffer): { w: number; h: number } | undefined {
  if (buf.length > 24 && buf.toString('ascii', 1, 4) === 'PNG') return { w: buf.readUInt32BE(16), h: buf.readUInt32BE(20) };
  for (let i = 2; i < buf.length - 9; ) { // JPEG: find a SOFn marker
    if (buf[i] !== 0xff) return undefined;
    const m = buf[i + 1];
    if (m >= 0xc0 && m <= 0xcf && m !== 0xc4 && m !== 0xc8 && m !== 0xcc) return { h: buf.readUInt16BE(i + 5), w: buf.readUInt16BE(i + 7) };
    i += 2 + buf.readUInt16BE(i + 2);
  }
  return undefined;
}
const statusFill = (s: string): ExcelJS.Fill => ({ type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS[s] ?? 'FF6B7280' } });
const show = (v: unknown) => (v == null ? '' : typeof v === 'string' ? v : JSON.stringify(v));

function header(ws: ExcelJS.Worksheet, cols: { header: string; key: string; width: number }[]) {
  ws.columns = cols;
  const r = ws.getRow(1);
  r.font = { bold: true, color: { argb: 'FFFFFFFF' } };
  r.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1D232B' } };
  r.alignment = { vertical: 'middle' };
  ws.views = [{ state: 'frozen', ySplit: 1 }];
  ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: cols.length } };
}
function colorStatus(cell: ExcelJS.Cell) {
  const s = String(cell.value ?? '');
  if (COLORS[s]) {
    cell.fill = statusFill(s);
    cell.font = { bold: true, color: { argb: 'FFFFFFFF' } };
  }
}

export async function buildExcelReport(runId: string): Promise<string> {
  const dir = runDir(runId);
  if (!fs.existsSync(path.join(dir, 'run.json'))) throw new ConfigError(`Run ${runId} not found`);
  const meta = readJson<RunMeta>(path.join(dir, 'run.json'));
  const cases: CaseResult[] = readCaseResults(runId).sort((a, b) => a.id.localeCompare(b.id));
  const projectDir = path.dirname(PATHS.results);

  const wb = new ExcelJS.Workbook();
  wb.creator = 'Cognos TestOps';
  wb.created = new Date();

  // Summary
  const sum = wb.addWorksheet('Summary');
  sum.columns = [{ width: 24 }, { width: 70 }];
  const info: [string, string][] = [
    ['Run', runId], ['Environment', meta.env], ['Base URL', meta.baseUrl],
    ['Started', meta.startedAt], ['Finished', meta.finishedAt ?? '(not finished)'],
    ['Triggered by', meta.triggeredBy], ['Selection', meta.target ?? ''], ['Cases', String(cases.length)],
  ];
  sum.addRow(['Cognos TestOps · Test Report']).font = { bold: true, size: 16 };
  sum.addRow([]);
  for (const [k, v] of info) {
    const r = sum.addRow([k, v]);
    r.getCell(1).font = { bold: true };
  }
  sum.addRow([]);
  sum.addRow(['Status', 'Count']).font = { bold: true };
  for (const s of ORDER) {
    const n = cases.filter((c) => c.status === s).length;
    if (!n) continue;
    const r = sum.addRow([s, n]);
    colorStatus(r.getCell(1));
    r.getCell(2).alignment = { horizontal: 'left' };
  }

  // Cases
  const cs = wb.addWorksheet('Cases');
  header(cs, [
    { header: 'Case ID', key: 'id', width: 30 }, { header: 'Title', key: 'title', width: 48 }, { header: 'Status', key: 'status', width: 22 },
    { header: 'Suite', key: 'suite', width: 16 }, { header: 'Priority', key: 'priority', width: 10 }, { header: 'Duration (s)', key: 'dur', width: 12 },
    { header: 'Failed / unverified checks', key: 'bad', width: 60 }, { header: 'Failure category', key: 'cat', width: 18 },
    { header: 'Reason', key: 'reason', width: 40 }, { header: 'Notes', key: 'notes', width: 50 }, { header: 'Screenshots', key: 'shots', width: 14 },
  ]);
  // Checks
  const ch = wb.addWorksheet('Checks');
  header(ch, [
    { header: 'Case ID', key: 'id', width: 30 }, { header: 'Check', key: 'check', width: 8 }, { header: 'What is checked', key: 'desc', width: 40 },
    { header: 'Expected', key: 'expected', width: 45 }, { header: 'Actual', key: 'actual', width: 45 }, { header: 'Result', key: 'result', width: 13 },
    { header: 'Note', key: 'note', width: 40 },
  ]);
  // Steps
  const st = wb.addWorksheet('Steps');
  header(st, [
    { header: 'Case ID', key: 'id', width: 30 }, { header: 'Step', key: 'n', width: 6 }, { header: 'Action', key: 'action', width: 60 },
    { header: 'Outcome', key: 'outcome', width: 12 }, { header: 'Duration (ms)', key: 'ms', width: 14 }, { header: 'Note', key: 'note', width: 50 },
  ]);
  // Needs input
  const ni = wb.addWorksheet('Needs Input');
  header(ni, [{ header: 'Case ID', key: 'id', width: 30 }, { header: 'Status', key: 'status', width: 22 }, { header: 'What is needed', key: 'what', width: 100 }]);
  // Evidence
  const ev = wb.addWorksheet('Evidence');
  ev.columns = [{ width: 30 }, { width: 100 }];

  let evRow = 1;
  for (const c of cases) {
    const bad = c.checks.filter((k) => k.result !== 'PASS').map((k) => `${k.id}: expected ${k.expected}; actual ${show(k.actual) || '(not observed)'}`);
    const images = c.evidence.filter((e) => /\.(png|jpe?g)$/i.test(e)).map((e) => path.join(projectDir, e)).filter((f) => fs.existsSync(f));
    const row = cs.addRow({
      id: c.id, title: c.title, status: c.status, suite: c.suite, priority: c.priority, dur: Math.round(c.durationMs / 100) / 10,
      bad: bad.join('\n'), cat: c.failureCategory ?? '', reason: c.categoryReason ?? '', notes: c.notes, shots: images.length ? `${images.length} ▸` : '',
    });
    row.alignment = { vertical: 'top', wrapText: true };
    colorStatus(row.getCell('status'));

    for (const k of c.checks) {
      const r = ch.addRow({ id: c.id, check: k.id, desc: k.description, expected: k.expected, actual: show(k.actual) || '(not observed)', result: k.result, note: k.reason ?? '' });
      r.alignment = { vertical: 'top', wrapText: true };
      colorStatus(r.getCell('result'));
    }
    for (const s of c.steps) st.addRow({ id: c.id, n: s.n, action: s.action ?? '', outcome: s.outcome, ms: s.durationMs ?? '', note: s.note ?? '' }).alignment = { vertical: 'top', wrapText: true };
    const needs = [...c.needsInput.map((n) => (n.field ? `${n.field}: ${n.what}` : n.what)),
      ...c.checks.filter((k) => k.result === 'UNVERIFIED').map((k) => `${k.id} could not be verified: ${k.reason ?? 'no observation'}`)];
    if (['NEEDS_CLARIFICATION', 'BLOCKED', 'PARTIAL'].includes(c.status) || needs.length) {
      const r = ni.addRow({ id: c.id, status: c.status, what: needs.join('\n') || c.notes || c.categoryReason || '' });
      r.alignment = { vertical: 'top', wrapText: true };
      colorStatus(r.getCell('status'));
    }

    if (!images.length) continue;
    const titleRow = ev.getRow(evRow);
    titleRow.getCell(1).value = c.id;
    titleRow.getCell(2).value = `${c.status} · ${c.title}`;
    titleRow.font = { bold: true, size: 12 };
    colorStatus(titleRow.getCell(1));
    titleRow.getCell(1).font = { bold: true, color: { argb: 'FFFFFFFF' } };
    row.getCell('shots').value = { text: `${images.length} ▸`, hyperlink: `#'Evidence'!A${evRow}` };
    row.getCell('shots').font = { color: { argb: 'FF2F5BEA' }, underline: true };
    evRow += 1;
    for (const img of images) {
      const buf = fs.readFileSync(img);
      const size = pngSize(buf) ?? { w: 1366, h: 768 };
      const scale = Math.min(1, MAX_IMG_W / size.w);
      const w = Math.round(size.w * scale), h = Math.round(size.h * scale);
      ev.getRow(evRow).getCell(1).value = path.basename(img);
      const id = wb.addImage({ buffer: buf as never, extension: /\.png$/i.test(img) ? 'png' : 'jpeg' });
      ev.addImage(id, { tl: { col: 1, row: evRow - 1 }, ext: { width: w, height: h } });
      evRow += Math.ceil(h / 20) + 2; // default row height is 20px
    }
    evRow += 1;
  }
  if (evRow === 1) ev.getRow(1).getCell(1).value = 'No screenshots in this run.';

  const out = path.join(dir, 'report.xlsx');
  await wb.xlsx.writeFile(out);
  return out;
}
