/**
 * flow-graph-data.mjs — read the common-services workbook into the graph
 * structure used by generate-service-flow.mjs.
 *
 * Edges come from the `Relies on (client adapters)` row; each edge's meaning
 * comes from the source service's `Ports called on other services` row.
 */
import fs from 'node:fs';
import path from 'node:path';
import { createRequire } from 'node:module';
import { fileURLToPath } from 'node:url';

const require = createRequire(import.meta.url);
const HERE = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.resolve(HERE, '..');
const DEFAULT_WORKBOOKS = [
  '../Common Services (47 Services Complete).xlsx',
  '../Common Services.xlsx',
];
export const WORKBOOK = process.env.WORKBOOK
  ? path.resolve(process.env.WORKBOOK)
  : path.resolve(ROOT, DEFAULT_WORKBOOKS.find((p) => fs.existsSync(path.resolve(ROOT, p))) || DEFAULT_WORKBOOKS[0]);

function loadXlsx() {
  for (const candidate of [
    '/tmp/wk/node_modules/xlsx',
    path.resolve(ROOT, '../ddd-boilerplate/node_modules/xlsx'),
    path.resolve(ROOT, '../../ddd-boilerplate/node_modules/xlsx'),
    'xlsx',
  ]) {
    try { return require(candidate); } catch { /* next */ }
  }
  throw new Error('xlsx not found');
}
const XLSX = loadXlsx();

const clean = (v) => String(v ?? '').replace(/\s+/g, ' ').trim();
const cut = (s, n) => (s.length > n ? s.slice(0, n - 1).replace(/[\s,;:.-]+$/, '') + '…' : s);
const stripRolePrefix = (s) => s.replace(/^Role\s*:\s*/i, '');

const MODES = new Map([
  [41, { kind: 'dual', label: 'DUAL MODE', detail: 'render(input, { mode: auto | sync | async })' }],
  [43, { kind: 'dual', label: 'DUAL MODE', detail: 'request(input, { mode: auto | sync | async })' }],
]);
const ASYNC_ONLY = new Set([23, 25, 28, 29, 30, 31, 32, 33, 34, 35, 36, 42, 45]);
function modeOf(n) {
  if (MODES.has(n)) return MODES.get(n);
  if (ASYNC_ONLY.has(n)) {
    if (n === 42) return { kind: 'async', label: 'ASYNC ONLY', detail: 'staged chunk pipeline' };
    if (n === 45) return { kind: 'async', label: 'ASYNC ONLY', detail: 'sync accept, async delivery/retries' };
    if (n === 30) return { kind: 'async', label: 'ASYNC ONLY', detail: 'durable job runtime' };
    if ([31, 32, 33].includes(n)) return { kind: 'async', label: 'ASYNC ONLY', detail: 'time/schedule driven' };
    if ([28, 29, 23, 25].includes(n)) return { kind: 'async', label: 'ASYNC ONLY', detail: 'event / broker path' };
    return { kind: 'async', label: 'ASYNC ONLY', detail: 'durable workflow' };
  }
  return { kind: 'sync', label: 'SYNC ONLY', detail: 'in-process request/response' };
}

function sectionsOf(rows) {
  const secs = [];
  let cur = null;
  for (let i = 1; i < rows.length; i += 1) {
    const r = rows[i];
    const a = clean(r[0]);
    const b = clean(r[1]);
    const c = clean(r[2]);
    const d = clean(r[3]);
    if (!a && !b && !c && !d) continue;
    if (!b && !c && !d) { cur = { label: a, rows: [] }; secs.push(cur); continue; }
    if (!cur) { cur = { label: a || 'Role', rows: [] }; secs.push(cur); }
    cur.rows.push({ b, c: c || d, d });
  }
  return secs;
}

export function loadFlowData() {
  const wb = XLSX.readFile(WORKBOOK);
  const sheetNames = wb.SheetNames.filter((n) => /^\d+-/.test(n));
  const raw = [];
  for (const sheet of sheetNames) {
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[sheet], { header: 1, defval: '', blankrows: false });
    const title = clean(rows[0]?.[0] ?? sheet);
    const m = /^(\d+)\s*·\s*([^—]+?)(?:\s*—\s*(.*))?$/.exec(title);
    const num = Number(m ? m[1] : sheet.match(/^\d+/)[0]);
    const name = m ? m[2].trim() : sheet.replace(/^\d+-/, '');
    const tagline = m && m[3] ? clean(m[3]) : '';
    const sections = sectionsOf(rows);
    raw.push({ number: num, name, sheet, tagline, sections });
  }
  raw.sort((a, b) => a.number - b.number);
  const byNum = new Map(raw.map((s) => [s.number, s]));
  const secRows = (svc, label) => (svc.sections.find((s) => s.label === label)?.rows || []);

  for (const svc of raw) {
    const roleRows = secRows(svc, 'Role');
    let role = '';
    let owns = '';
    const behaviors = [];
    for (const row of roleRows) {
      const b = row.b;
      const c = row.c;
      const inline = /^Role\s*:\s*(.*)$/i.exec(b);
      if (inline) role = role || stripRolePrefix(inline[0]);
      else if (/^Role\s*:\s*/i.test(c)) role = role || stripRolePrefix(c);
      else if (/^owns$/i.test(b)) owns = owns || c;
      else if (/^does not own$/i.test(b)) { /* skip in diagram */ }
      else if (/^Role$/i.test(b) && c) role = role || stripRolePrefix(c);
      else if (c || b) behaviors.push([b, c].filter(Boolean).join(' — '));
    }
    if (!role) role = owns || svc.tagline;
    svc.role = stripRolePrefix(role);
    svc.owns = owns;
    svc.behaviors = behaviors;

    // public port methods (skip overview prose)
    svc.publicPort = [];
    for (const row of secRows(svc, 'Public port')) {
      if (!row.b) continue;
      if (/^overview$/i.test(row.b)) continue;
      const sig = row.b.split('→')[0].replace(/\s+/g, ' ').trim();
      svc.publicPort.push({ sig, desc: row.c });
    }
    if (!svc.publicPort.length) {
      for (const row of secRows(svc, 'How it works')) {
        if (!row.b || /^overview$/i.test(row.b)) continue;
        svc.publicPort.push({ sig: row.b.split('→')[0].trim(), desc: row.c });
      }
    }

    // tables from Tables section: name row followed by Field/Example header
    svc.tables = [];
    const tr = secRows(svc, 'Tables');
    for (let i = 0; i < tr.length; i += 1) {
      const r = tr[i];
      if (/^[a-z][a-z0-9_]*$/.test(r.b) && tr[i + 1] && /^field$/i.test(tr[i + 1].b)) {
        svc.tables.push({ name: r.b, summary: r.c });
      }
    }

    // dependency descriptions from Ports called on other services
    const portMap = new Map();
    for (const row of secRows(svc, 'Ports called on other services')) {
      const mm = /^(\d{1,2})\s*·\s*([A-Za-z][A-Za-z0-9 ]*?)(?:\s+—.*)?$/.exec(row.b);
      if (!mm) continue;
      const t = Number(mm[1]);
      if (!byNum.has(t) || t === svc.number) continue;
      const prev = portMap.get(t);
      const note = row.c || (row.b.includes('—') ? row.b.split('—').slice(1).join('—').trim() : '');
      portMap.set(t, prev ? `${prev} ${note}` : note);
    }
    svc.portNotes = portMap;

    // Flow / rules for the bottom strip
    svc.flow = [];
    for (const row of secRows(svc, 'Flow')) {
      if (!row.b) continue;
      svc.flow.push({ label: row.b, text: row.c || '' });
    }
    if (!svc.flow.length) {
      for (const row of secRows(svc, 'How it works')) {
        if (row.b && !/^overview$/i.test(row.b)) svc.flow.push({ label: row.b, text: row.c || '' });
      }
    }
    svc.rules = [];
    for (const row of secRows(svc, 'Rules')) {
      if (!row.b) continue;
      svc.rules.push({ label: row.b, text: row.c || '' });
    }
    svc.infra = [];
    for (const row of secRows(svc, 'Infrastructure')) {
      if (!row.b || /^Pattern\b/i.test(row.b)) continue;
      svc.infra.push({ label: row.b, text: row.c || '' });
    }
  }

  // exact dependency graph from "Relies on (client adapters)"
  const deps = new Map(raw.map((s) => [s.number, []]));
  for (const svc of raw) {
    const reliesRow = secRows(svc, 'Files & dependencies').find((r) => /^Relies on \(client adapters\)$/i.test(r.b));
    const found = [];
    if (reliesRow) {
      const re = /(\d{1,2})\s*·\s*([A-Za-z][A-Za-z0-9]*)\s*→\s*adapters\/[^\s·]+/g;
      let m;
      while ((m = re.exec(reliesRow.c))) {
        const t = Number(m[1]);
        if (byNum.has(t) && t !== svc.number && !found.includes(t)) found.push(t);
      }
    }
    if (!found.length) {
      for (const t of svc.portNotes.keys()) if (byNum.has(t) && t !== svc.number) found.push(t);
    }
    deps.set(svc.number, found.sort((a, b) => a - b));
  }

  const incoming = new Map(raw.map((s) => [s.number, []]));
  for (const svc of raw) {
    for (const t of deps.get(svc.number)) {
      const target = byNum.get(t);
      let note = svc.portNotes.get(t) || '';
      note = note
        .replace(/^All outbound HTTP calls.*$/i, 'External HTTP / JWKS fetch')
        .replace(/^Routes tenant-scoped persistence through the tenant isolation router\.?$/i, 'Tenant-scoped persistence routing')
        .replace(/^Reads tenant, user and correlation values from the runtime request context\.?$/i, 'Reads runtime request/tenant context')
        .replace(/^Serialises payloads in canonical form for hashing or envelope output\.?$/i, 'Canonical serialization')
        .replace(/^Allocates sequence or business numbers\.?$/i, 'Allocates business numbers')
        .replace(/^Runs asynchronous work through background jobs\.?$/i, 'Runs async background jobs')
        .replace(/^Writes outbox events inside the business transaction\.?$/i, 'Transactional outbox events')
        .replace(/^Deduplicates inbound messages through the inbox\.?$/i, 'Inbox deduplication')
        .replace(/^Sends notifications through the notification service\.?$/i, 'Sends notifications')
        .replace(/^Stores and retrieves binary objects\.?$/i, 'Stores/retrieves binary objects');
      const noteShort = cut(note || `Calls ${target.name}`, 88);
      incoming.get(t).push({
        from: svc.number,
        fromName: svc.name,
        to: t,
        toName: target.name,
        note: noteShort,
        fullNote: note,
      });
    }
  }
  for (const svc of raw) {
    svc.mode = modeOf(svc.number);
    svc.dependencies = deps.get(svc.number).map((t) => {
      const target = byNum.get(t);
      let note = svc.portNotes.get(t) || '';
      note = note
        .replace(/^All outbound HTTP calls.*$/i, 'External HTTP / JWKS fetch')
        .replace(/^Routes tenant-scoped persistence through the tenant isolation router\.?$/i, 'Tenant-scoped persistence routing')
        .replace(/^Reads tenant, user and correlation values from the runtime request context\.?$/i, 'Reads runtime request/tenant context')
        .replace(/^Serialises payloads in canonical form for hashing or envelope output\.?$/i, 'Canonical serialization')
        .replace(/^Allocates sequence or business numbers\.?$/i, 'Allocates business numbers')
        .replace(/^Runs asynchronous work through background jobs\.?$/i, 'Runs async background jobs')
        .replace(/^Writes outbox events inside the business transaction\.?$/i, 'Transactional outbox events')
        .replace(/^Deduplicates inbound messages through the inbox\.?$/i, 'Inbox deduplication')
        .replace(/^Sends notifications through the notification service\.?$/i, 'Sends notifications')
        .replace(/^Stores and retrieves binary objects\.?$/i, 'Stores/retrieves binary objects');
      return { number: t, name: target.name, note: cut(note || `Uses ${target.name}`, 88), fullNote: note };
    });
    svc.callers = incoming.get(svc.number)
      .map((e) => ({ number: e.from, name: e.fromName, note: e.note, fullNote: e.fullNote }))
      .sort((a, b) => a.number - b.number);
    svc.dependencyCount = svc.dependencies.length;
    svc.callerCount = svc.callers.length;
  }
  return { services: raw, byNum, edges: [...deps.entries()].reduce((n, [, v]) => n + v.length, 0) };
}
