/**
 * generate-common-pages.mjs — build `erp-system/common/*.html` from the workbook.
 *
 * One page per service sheet, nothing else: if a service has no sheet it has no
 * page, because the sheet is where its definition lives. Run from the repo root:
 *
 *   node tools/generate-common-pages.mjs            # write pages + index
 *   node tools/generate-common-pages.mjs --dry-run  # list what would be written
 *
 * The workbook is read from `../Common Services (47 Services Complete).xlsx` (or $WORKBOOK).
 * `tools/shared.css` holds the page stylesheet; an edit there reaches every
 * page on the next run. Never hand-edit a generated page.
 */

import fs from 'node:fs';
import path from 'node:path';
import { createRequire } from 'node:module';
import { fileURLToPath } from 'node:url';

const require = createRequire(import.meta.url);
const HERE = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.resolve(HERE, '..');
const OUT = path.join(ROOT, 'common');

function loadXlsx() {
  for (const candidate of [
    path.resolve(ROOT, '../ddd-boilerplate/node_modules/xlsx'),
    path.resolve(ROOT, '../../ddd-boilerplate/node_modules/xlsx'),
    'xlsx',
  ]) {
    try {
      return require(candidate);
    } catch {
      /* try the next location */
    }
  }
  throw new Error('xlsx not found: install it with `npm i xlsx` in ddd-boilerplate or here');
}

const XLSX = loadXlsx();
const DEFAULT_WORKBOOKS = [
  '../Common Services (47 Services Complete).xlsx',
  '../Common Services.xlsx',
];
const WORKBOOK = process.env.WORKBOOK
  ? path.resolve(process.env.WORKBOOK)
  : path.resolve(
      ROOT,
      DEFAULT_WORKBOOKS.find((p) => fs.existsSync(path.resolve(ROOT, p))) || DEFAULT_WORKBOOKS[0],
    );

/**
 * Category workbooks: `../workbook/*.xlsx`, one file per category, one sheet
 * per service. Every sheet keeps its own sheet name, so merging the files into
 * one virtual workbook is enough — a service sheet is still the unit of truth.
 */
function loadCategoryWorkbooks() {
  const dir = process.env.WORKBOOK_DIR
    ? path.resolve(process.env.WORKBOOK_DIR)
    : path.resolve(ROOT, '../workbook');
  if (!fs.existsSync(dir)) return null;
  const files = fs.readdirSync(dir).filter((f) => f.endsWith('.xlsx')).sort();
  if (!files.length) return null;
  const combined = { SheetNames: [], Sheets: {} };
  for (const f of files) {
    const book = XLSX.readFile(path.join(dir, f));
    for (const n of book.SheetNames) {
      if (combined.Sheets[n]) continue;
      combined.Sheets[n] = book.Sheets[n];
      combined.SheetNames.push(n);
    }
  }
  const key = (n) => {
    const m = /^(\d+)/.exec(n);
    return m ? Number(m[1]) : 1000;
  };
  combined.SheetNames.sort((a, b) => key(a) - key(b) || a.localeCompare(b));
  const cats = files.filter((f) => !path.basename(f).startsWith('00-')).length;
  return { wb: combined, label: `workbook/ — ${cats} category files` };
}

const CATEGORY = process.env.WORKBOOK ? null : loadCategoryWorkbooks();
const wb = CATEGORY ? CATEGORY.wb : XLSX.readFile(WORKBOOK);
const WB_NAME = CATEGORY ? CATEGORY.label : path.basename(WORKBOOK);
const DRY = process.argv.includes('--dry-run');

const esc = (s) =>
  String(s ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');

/** Inline `code` and **emphasis** inside sheet text. */
const rich = (s) =>
  esc(s)
    .replace(/`([^`]+)`/g, '<code>$1</code>')
    .replace(/\*\*([^*]+)\*\*/g, '<b>$1</b>');

const camelToWords = (s) =>
  s
    .replace(/([a-z0-9])([A-Z])/g, '$1 $2')
    .replace(/([A-Z]+)([A-Z][a-z])/g, '$1 $2');

function slugOf(sheetName) {
  const m = /^(\d+[a-z]?)-(.+)$/.exec(sheetName);
  if (!m) return sheetName.toLowerCase();
  const num = m[1].length === 1 ? `0${m[1]}` : m[1];
  const words = camelToWords(m[2]).toLowerCase();
  return `${num}-${words.replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '')}`;
}

// ---------------------------------------------------------------- workbook

const aoa = (name) =>
  XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, defval: '', blankrows: false });
const cell = (r, i) => String(r[i] ?? '').trim();
const isTableName = (s) => /^[a-z][a-z0-9_]*$/.test(s);

const SHEETS = wb.SheetNames.filter((n) => /^\d+[a-z]?-/.test(n));

/** Field-level blocks from the `DB Tables` sheet (fields laid out horizontally). */
function dbTables() {
  if (!wb.SheetNames.includes('DB Tables')) return new Map();
  const blocks = new Map();
  let cur = null;
  for (const r of aoa('DB Tables')) {
    const b = cell(r, 1);
    const rest = r.slice(2).map((x) => String(x ?? '').trim());
    if (b === 'example' && cur) cur.example = rest;
    else if (b === 'definition' && cur) cur.definition = rest;
    else if (b === 'summary' && cur) {
      cur.summary = rest.find(Boolean) || '';
      const m = /Owned by ([^—]+?)\s*—/.exec(cur.summary);
      cur.owner = m ? m[1].trim() : '';
    }
    else if (isTableName(b) && rest.some(Boolean)) {
      cur = {
        table: b,
        fields: rest.filter(Boolean),
        example: [],
        definition: [],
        summary: '',
        owner: '',
      };
      blocks.set(b, cur);
    }
  }
  return blocks;
}

const TABLES = dbTables();

/** service number -> owned table names, from the `Owned by NN · Service` summary. */
function tablesByService() {
  const map = new Map();
  for (const block of TABLES.values()) {
    const m = /(\d{1,2}[a-z]?)\s*·/.exec(block.owner || '');
    if (!m) continue;
    const key = m[1];
    map.set(key, [...(map.get(key) || []), block.table]);
  }
  return map;
}

const OWNED = tablesByService();

// ---------------------------------------------------------------- sections

/** Sheet headings are free text; collapse them onto one canonical card each. */
function canonical(label) {
  const l = label.trim();
  if (/^step\s*\d+/i.test(l)) return 'Flow';
  if (/^r\d+$/i.test(l)) return 'Rules';
  if (/^(rule|rules)$/i.test(l)) return 'Rules';
  if (/^seq\s*\d+\.?$/i.test(l)) return 'Sequence';
  if (/^public port/i.test(l)) return 'Public ports';
  if (/^import ?handler/i.test(l)) return 'Public ports';
  if (/^import management/i.test(l)) return 'HTTP surface';
  if (/^(calls|called by)$/i.test(l)) return 'Ports called on other services';
  if (/^usage/i.test(l)) return 'Usage guideline';
  if (/^tables$/i.test(l)) return 'DB tables';
  if (/^config(uration)?$/i.test(l)) return 'Config';
  if (isTableName(l)) return `DB tables:${l}`;
  return l;
}

const OWNER_LABELS = /^(role|owns|does not own|configuration)$/i;

/**
 * Sheets put the owner label either in A (`Owns`) with the text in B, or in B
 * (`Owns`) with the text in C. Both forms are common, so read the label first.
 */
function ownerEntry(row) {
  const a = cell(row, 0);
  const b = cell(row, 1);
  const c = cell(row, 2);
  const d = cell(row, 3);
  const labelInB = OWNER_LABELS.test(b);
  const key = (labelInB ? b : a).toLowerCase();
  // The text may sit in C (one label column) or D (label in B, prose in the
  // wide explanation column, which is how the normalised sheets are written).
  const text = labelInB
    ? c || d || b
    : [b, c, d].filter(Boolean).join(' — ');
  return { key, text };
}

function readSheet(name) {
  const rows = aoa(name);
  const title = (rows.find((r) => cell(r, 0)) || [])[0] || name;
  const m = /^(\d+[a-z]?)\s*·\s*([^—]+?)(?:\s*—\s*(.*))?$/.exec(title.trim());
  const number = m ? m[1] : '';
  const service = m ? m[2].trim() : camelToWords(name.replace(/^\d+[a-z]?-/, ''));
  const rawTagline = m && m[3] ? m[3].trim() : '';
  const tagline = rawTagline ? rawTagline[0].toUpperCase() + rawTagline.slice(1) : '';

  const owner = { owns: [], notOwn: [], helps: [], role: '' };
  const sections = [];
  let sec = null;

  for (let i = 1; i < rows.length; i += 1) {
    const a = cell(rows[i], 0);
    const b = cell(rows[i], 1);
    const c = cell(rows[i], 2);
    if (!a && !b && !c && !cell(rows[i], 3)) continue;
    // A row with only column A is a section heading: it opens a section and the
    // rows below it (which leave A empty) belong to it.
    if (!b && !c && !cell(rows[i], 3)) {
      sec = { label: canonical(a), rows: [] };
      sections.push(sec);
      continue;
    }

    const d = cell(rows[i], 3);

    // Owner metadata may put the label in B (Owns | text in C) or inline in B
    // ("Owns: ..."). Any other row inside Role is ordinary role prose and is
    // kept on the Role card instead of being swallowed by the owner strip.
    const inline = /^(role|owns|does not own|formula)\s*:\s*(.*)$/i.exec(b);
    if (OWNER_LABELS.test(b)) {
      const key = b.toLowerCase();
      const text = c || d || b;
      if (key === 'role' && !owner.role) owner.role = text.replace(/^Role:\s*/i, '');
      else if (key === 'owns') owner.owns.push(text);
      else if (key === 'does not own') owner.notOwn.push(text);
      else if (key === 'configuration' && !owner.role) owner.role = text;
      continue;
    }
    if (inline && /^(role|owns|does not own)$/i.test(inline[1])) {
      const key = inline[1].toLowerCase();
      const text = inline[2].trim();
      if (key === 'role' && !owner.role) owner.role = text;
      else if (key === 'owns') owner.owns.push(text);
      else if (key === 'does not own') owner.notOwn.push(text);
      else if (text) {
        if (!sec || sec.label !== 'Role') {
          sec = { label: 'Role', rows: [] };
          sections.push(sec);
        }
        sec.rows.push({ b: 'Role', c: text, d: text, table: '' });
      }
      continue;
    }

    const label = canonical(a || (sec ? sec.label : ''));
    if (!sec || sec.label !== label) {
      sec = { label, rows: [] };
      sections.push(sec);
    }
    // A continuation line (B empty, explanation in C/D) belongs to the row above.
    if (!b && (c || d) && sec.rows.length) {
      const prev = sec.rows[sec.rows.length - 1];
      const extra = c || d;
      prev.c = prev.c ? `${prev.c} — ${extra}` : extra;
      prev.d = prev.d ? `${prev.d} — ${extra}` : extra;
      continue;
    }
    // A description may sit in C (label row) or D (single-column row such as a
    // Flow step or a Rule). Fold it into C so every renderer shows it.
    sec.rows.push({
      b,
      c: c || d,
      d,
      table: label.startsWith('DB tables:') ? label.split(':')[1] : '',
    });
  }

  // "Called by" rows double as the neighbour list on the owner strip.
  const called = sections.find((s) => s.label === 'Ports called on other services');
  if (called) owner.helps = called.rows.map((r) => [r.b, r.c].filter(Boolean).join(' — ')).slice(0, 6);

  return { sheet: name, number, service, tagline, owner, sections, file: `${slugOf(name)}.html` };
}

const SERVICES = SHEETS.map(readSheet);

// name aliases for cross-links: "15 · Notification", "04 · Background Jobs"
const ALIASES = new Map();
for (const s of SERVICES) {
  for (const alias of [s.service, camelToWords(s.service), s.service.replace(/([a-z])([A-Z])/g, '$1 $2')]) {
    ALIASES.set(`${s.number} · ${alias}`.toLowerCase(), s.file);
    ALIASES.set(`${Number(s.number)} · ${alias}`.toLowerCase(), s.file);
  }
}

/**
 * A reference to a service that has no sheet is a remark about something that
 * does not exist yet, so it is printed by name only: its future number is not
 * known and must not be invented here.
 */
function linkify(text) {
  return rich(text).replace(
    /\b(\d{1,2}[a-z]?)\s*·\s*([A-Z][A-Za-z/ ]{2,28})/g,
    (whole, num, rest) => {
      const words = rest.trimEnd().split(/\s+/);
      for (let n = words.length; n > 0; n -= 1) {
        const cand = words.slice(0, n).join(' ');
        const file =
          ALIASES.get(`${num} · ${cand}`.toLowerCase()) ||
          ALIASES.get(`${Number(num)} · ${cand}`.toLowerCase());
        if (file) {
          const idx = rest.indexOf(cand);
          const matched = rest.slice(0, idx + cand.length);
          const remainder = rest.slice(matched.length);
          return `<a href='${file}'>${num} · ${matched}</a>${remainder}`;
        }
      }
      return whole;
    },
  );
}

// ---------------------------------------------------------------- render

const CSS = fs.readFileSync(path.join(HERE, 'shared.css'), 'utf8');

const lfile = (name, note) =>
  `<div class='lfile'><span class='fname'>${linkify(name)}</span>${
    note ? `<span class='lnote'>${linkify(note)}</span>` : ''
  }</div>`;

const numbered = (items) =>
  items
    .map(
      (it, i) =>
        `<div class='lfile'><span class='fnum'>${i + 1}</span><span class='ltext'>${linkify(it)}</span></div>`,
    )
    .join('');

function fieldTable(tableName) {
  const block = TABLES.get(tableName);
  if (!block || !block.fields.length) return '';
  const head = `<tr><th>Field</th><th>Example</th><th>Definition</th></tr>`;
  const body = block.fields
    .map((f, i) => {
      const ex = (block.example[i] || '').trim();
      const def = (block.definition[i] || '').trim();
      return `<tr><td><code>${esc(f)}</code></td><td class='an'>${
        ex && ex !== '—' ? `<code>${esc(ex)}</code>` : '—'
      }</td><td>${linkify(def)}</td></tr>`;
    })
    .join('');
  const owner = block.owner
    ? ` <span class='lnote' style='text-transform:none;letter-spacing:0;font-weight:400'>owned by ${linkify(block.owner)}</span>`
    : '';
  return `<div class='lgroup'><div class='lfolder'>${esc(
    tableName,
  )}${owner}</div><div class='tscroll'><table class='rules'>${head}${body}</table></div></div>`;
}

const sectionId = (label) => label.split(':')[0].toLowerCase().replace(/[^a-z0-9]+/g, '-');

function renderSection(sec) {
  const id = sectionId(sec.label);
  let body = '';

  if (sec.label === 'DB tables') {
    // Rows come in groups: a table name (with its purpose), a Field/Example
    // header, then one row per field.
    const groups = [];
    for (let i = 0; i < sec.rows.length; i += 1) {
      const r = sec.rows[i];
      const next = sec.rows[i + 1];
      // a table header is a bare name whose next row is the Field/Example header;
      // anything else with a name is a field row (message_type, created_at, …)
      if (isTableName(r.b) && (TABLES.has(r.b) || (next && /^field$/i.test(next.b)))) {
        groups.push({ table: r.b, purpose: r.c, rows: [] });
      } else if (/^field$/i.test(r.b)) {
        continue;
      } else if (r.b) {
        if (!groups.length) groups.push({ table: '', purpose: '', rows: [] });
        groups[groups.length - 1].rows.push(r);
      }
    }

    body = groups
      .map((g) => {
        if (!g.table) {
          // a note such as "None — this service owns no table"
          return `<div class='lgroup'>${g.rows.map((r) => lfile(r.b, r.c)).join('')}</div>`;
        }
        const own = g.table && TABLES.get(g.table)?.owner ? ` <span class='lnote' style='text-transform:none;letter-spacing:0;font-weight:400'>owned by ${linkify(TABLES.get(g.table).owner)}</span>` : '';
        const head = `<div class='lfolder'>${esc(g.table)}${own}</div>`;
        const intro = g.purpose ? `<p class='intro'>${linkify(g.purpose)}</p>` : '';
        const rows = g.rows
          .map(
            (r) =>
              `<tr><td><code>${esc(r.b)}</code></td><td class='an'>${r.c ? `<code>${esc(r.c)}</code>` : '—'}</td><td>${linkify(r.d || '')}</td></tr>`,
          )
          .join('');
        const table = rows
          ? `<div class='tscroll'><table class='rules'><tr><th>Field</th><th>Example</th><th>Definition</th></tr>${rows}</table></div>`
          : g.table
            ? `<p class='intro'>No field rows recorded in the workbook yet.</p>`
            : '';
        const header = g.table ? head : '';
        return `<div class='lgroup'>${header}${intro}${table}</div>`;
      })
      .join('');
  } else {
    switch (sec.label) {
      case 'Public ports':
      case 'Ports called on other services':
      case 'HTTP surface':
      case 'Layout':
      case 'Config':
      case 'Storage':
      case 'Usage guideline':
        body = sec.rows.map((r) => lfile(r.b, r.c)).join('');
        break;
      case 'Flow':
        body = numbered(sec.rows.map((r) => r.c || r.b));
        break;
      case 'Rules':
        body = numbered(sec.rows.map((r) => [r.b, r.c].filter(Boolean).join(' — ')));
        break;
      case 'Sequence': {
        const parts = sec.rows.filter((r) => /participants/i.test(r.b));
        const steps = sec.rows.filter((r) => /^seq/i.test(r.b));
        const notes = sec.rows.filter((r) => !/participants|^seq/i.test(r.b));
        body =
          (parts.length
            ? `<p class='intro'><b>Participants</b> — ${linkify(
                parts.map((p) => p.c || p.b).join(' · '),
              )}</p>`
            : '') +
          `<div class='lgroup'>${steps
            .map(
              (r) =>
                `<div class='lfile'><span class='fname'>${esc(
                  r.b.replace(/\.$/, ''),
                )}</span><span class='lnote'>${linkify(r.c)}</span></div>`,
            )
            .join('')}</div>` +
          notes.map((r) => `<p class='intro'>${linkify([r.b, r.c].filter(Boolean).join(' — '))}</p>`).join('');
        break;
      }
      default:
        body = sec.rows
          .map((r) => (r.c ? lfile(r.b, r.c) : `<p class='intro'>${linkify(r.b)}</p>`))
          .join('');
    }
  }

  const heading = sec.label.startsWith('DB tables') ? 'DB tables' : sec.label;
  return `<section class='card'><h2 id='${id}'>${esc(heading)}</h2>${body}</section>`;
}

/** Canonical section order, so every page reads the same way. */
const ORDER = [
  'Role',
  'Public ports',
  'HTTP surface',
  'Ports called on other services',
  'Flow',
  'Sequence',
  'DB tables',
  'Storage',
  'Config',
  'Infrastructure',
  'Rules',
  'Layout',
  'Files & dependencies',
  'How it works',
  'Usage guideline',
];

function orderedSections(sections) {
  const tables = sections
    .filter((s) => s.label.startsWith('DB tables'))
    .flatMap((s) => s.rows);
  const merged = sections.filter((s) => !s.label.startsWith('DB tables'));
  if (tables.length) {
    const anchor = sections.findIndex((s) => s.label.startsWith('DB tables'));
    const before = sections.indexOf(merged.filter((m) => sections.indexOf(m) < anchor).pop());
    merged.splice(before + 1, 0, { label: 'DB tables', rows: tables });
  }

  const rank = (label) => {
    const key = label.startsWith('DB tables') ? 'DB tables' : label;
    const i = ORDER.indexOf(key);
    return i === -1 ? ORDER.length : i;
  };
  return merged
    .map((s, i) => ({ s, i }))
    .sort((a, b) => rank(a.s.label) - rank(b.s.label) || a.i - b.i)
    .map((x) => x.s);
}

function ownerBlock(owner) {
  const col = (cls, title, items) =>
    items.length
      ? `<div class='${cls}'><span class='k'>${title}</span><ul>${items
          .map((i) => `<li>${linkify(i)}</li>`)
          .join('')}</ul></div>`
      : '';
  const blocks = [
    col('owns', 'Owns', owner.owns.length ? owner.owns : owner.role ? [owner.role] : []),
    col('notown', 'Does not own', owner.notOwn),
    col('helps', 'Works with (ports only)', owner.helps.slice(0, 4)),
  ].filter(Boolean);
  return blocks.length ? `<div class='owner'>${blocks.join('')}</div>` : '';
}

function renderPage(svc, prev, next) {
  const sections = orderedSections(svc.sections);
  const toc = sections
    .map((s) => {
      const label = s.label.startsWith('DB tables') ? 'DB tables' : s.label;
      return `<a href='#${sectionId(s.label)}'>${esc(label)}</a>`;
    })
    .filter((v, i, a) => a.indexOf(v) === i)
    .join(' · ');
  const nav = [
    prev ? `<a href='${prev.file}'>← ${esc(prev.number)} · ${esc(prev.service)}</a>` : '',
    `<a href='index.html'>Index</a>`,
    next ? `<a href='${next.file}'>${esc(next.number)} · ${esc(next.service)} →</a>` : '',
  ]
    .filter(Boolean)
    .join(' · ');

  return `<!DOCTYPE html><html lang='en'><head><meta charset='utf-8'><meta name='viewport' content='width=device-width,initial-scale=1'><title>${esc(
    svc.number,
  )} · ${esc(
    svc.service,
  )}</title><style>${CSS}</style></head><body><nav class='toc'>${nav}</nav><div class='wrap'><a class='crumb' href='index.html'>← All services</a><h1>${esc(
    svc.number,
  )} · ${esc(svc.service)}</h1>${
    svc.tagline ? `<p class='sub'>${linkify(svc.tagline)}</p>` : ''
  }<p class='sheet'>Workbook sheet: ${esc(
    svc.sheet,
  )}</p><nav class='toc'><b>Contents</b>${toc ? ' · ' + toc : ''}</nav>${ownerBlock(
    svc.owner,
  )}${sections.map(renderSection).join('')}<nav class='toc'>${nav}</nav><div class='foot'>${esc(
    svc.number,
  )} · ${esc(
    svc.service,
  )} — every service is the owner of its own responsibility and works with its neighbours through their public ports only.</div></div></body></html>`;
}

/** Shared narrative used by the overview sheet and the data-flow page. */
const PATHS = [
  [
    'Synchronous request',
    'Browser → controller → use case → repository. 01 · TransactionManager wraps every multi-write unit of work through TransactionManagerPort (@nestjs-cls/transactional with the Prisma adapter); 04 · TenantContext fixes the tenant/company scope before any query; 05 · TenantIsolation keeps every query in scope; 20 · Idempotency dedupes a retried request at the boundary; 19 · DistributedLock wraps only the critical section.',
  ],
  [
    'Internal clients and outbound HTTP',
    'Internal service-to-service calls are in-process client adapters bound by NestJS DI to the target module’s exported port (monolith — no HTTP loopback; use forwardRef only for a module cycle). 03 · HttpRequest is external-only: the single axios adapter registered through @nestjs/axios, with its BaseUrlRegistry, ContextHeaderAdapter, CredentialPort and RetryVerdictPort. Context comes from 02 · RequestContext, credentials from 17 · SecretManagement and retry verdicts from 27 · RetryManagement. Swapping axios for undici or fetch changes only the adapter inside 03.',
  ],
  [
    'Asynchronous work',
    'Anything slower than a request becomes one row in 31 · BackgroundJob. 32 · Scheduler decides when it is due, 33 · JobScheduling registers what may run and keeps the run history, 35 · BatchOperation fans one operation over many records, 34 · Recurring replays a document series.',
  ],
  [
    'Durability',
    '30 · Outbox writes the event row inside the business transaction; 24 · MessageBroker publishes it; 29 · Inbox dedupes at the consumer. 23 · EventBus is best-effort in-process only — 30 · Outbox is the guarantee.',
  ],
  [
    'Files and object references',
    '39 · ObjectStorage keeps the bytes and hands out references; 40 · FileManagement keeps the file ledger; 43 · Import and 44 · Export only carry those references. 17 · SecretManagement resolves credentials per version, 15 · Encryption protects values at rest; XLSX rendering and parsing default to SheetJS xlsx (exceljs stays an alternative adapter).',
  ],
  [
    'Messages and numbers',
    '22 · Numbering allocates gap-safe business numbers; 25 · ResponseMesageResolver resolves message codes to localised text, so no user-facing string is hard-coded; date and calendar maths default to dayjs with a Luxon adapter available.',
  ],
];

const sectionRows = (svc, label) => {
  const sec = svc.sections.find((s) => s.label === label);
  return sec ? sec.rows : [];
};

const purposeOf = (svc) => {
  const cap = (t) => (t ? t[0].toUpperCase() + t.slice(1) : '');
  const tag = cap((svc.tagline || '').replace(/\.$/, ''));
  const role = cap((svc.owner.role || svc.owner.owns[0] || '').replace(/^Role:\s*/i, ''));
  return [tag, role].filter(Boolean).join(' — ');
};

function renderDbFlow() {
  const sections = SERVICES.map((svc) => {
    const tables = OWNED.get(svc.number) || [];
    const ports = sectionRows(svc, 'Public ports')
      .map((r) => r.b.split('(')[0].split(' — ')[0].trim())
      .filter((p) => p && p.length < 40 && !/^(Overview|Example|Role)$/i.test(p))
      .slice(0, 3);
    const seen = new Set();
    const neighbours = (svc.owner.helps || [])
      .map((t) => /^(\d{1,2}[a-z]?)\s*·\s*([^—]+)/.exec(t))
      .filter(Boolean)
      .map((m) => `${m[1]} · ${m[2].trim().split(',')[0].split('(')[0].trim()}`)
      .filter((n) => (seen.has(n.split(' · ')[0]) ? false : seen.add(n.split(' · ')[0])));
    const async =
      neighbours.some((n) => n.startsWith('29 ·')) ||
      ['23', '24', '29', '30', '31', '32', '33', '34', '35', '36', '37', '39', '42', '43', '44', '46'].includes(svc.number);
    return `<section class='card'><h2 id='svc-${esc(svc.number)}'>${esc(svc.number)} · ${esc(
      svc.service,
    )}</h2><p class='intro'>${linkify(purposeOf(svc))}</p><div class='lgroup'>${lfile(
      'State',
      tables.length ? tables.join(' · ') : 'no table (stateless, or Redis only)',
    )}${lfile('Public port', ports.length ? ports.join(', ') : '—')}${lfile(
      'Trigger',
      async ? 'asynchronous — a 31 job or a broker event wakes it' : 'synchronous — inside the request',
    )}${lfile('Neighbours', neighbours.length ? neighbours.join(' · ') : '—')}</div></section>`;
  }).join('');

  return `<!DOCTYPE html><html lang='en'><head><meta charset='utf-8'><meta name='viewport' content='width=device-width,initial-scale=1'><title>Common services — how data moves</title><style>${CSS}</style></head><body><div class='wrap'><a class='crumb' href='index.html'>← All services</a><h1>${SERVICES.length} common services</h1><p class='sub'>One page per service describes it; this page is the wiring between them — what each service owns, what wakes it, and which tables it writes. Generated from <code>${esc(WB_NAME)}</code>.</p><section class='card'><h2 id='paths'>How the pieces fit together</h2><div class='lgroup'>${PATHS.map(
    ([name, text]) => lfile(name, text),
  ).join('')}</div></section>${sections}<div class='foot'>Data flow: every write belongs to exactly one service; every cross-service edge is an in-process client adapter (NestJS DI) or an event, and durable work runs as a 31 · BackgroundJob job. Workbook: <code>${esc(WB_NAME)}</code>.</div></div></body></html>`;
}

function renderIndex() {
  const cards = SERVICES.map(
    (s) =>
      `<a class='svc' href='${s.file}'><b>${esc(s.number)} · ${esc(
        s.service,
      )}</b><br><span class='sub'>${linkify(s.tagline || s.owner.role)}</span></a>`,
  ).join('');
  return `<!DOCTYPE html><html lang='en'><head><meta charset='utf-8'><meta name='viewport' content='width=device-width,initial-scale=1'><title>Platform Common Services</title><style>${CSS}
a.svc{display:block;text-decoration:none;color:inherit}a.svc:hover{background:#f3ecdd}</style></head><body><div class='wrap'><a class='crumb' href='../index.html'>← ERP system</a><h1>Platform Common Services</h1><p class='sub'>${
    SERVICES.length
  } services, one page per workbook sheet. Every page is generated from <code>${esc(WB_NAME)}</code> — a service with no sheet has no page, because the sheet is where its definition lives.</p><div class='grid'>${cards}</div><div class='foot'>Generated by <code>tools/generate-common-pages.mjs</code>.<br>Edit the workbook, re-run the generator, never hand-edit a page.</div></div></body></html>`;
}

/** Pages that live outside `common/` and therefore outside this generator. */
const NON_COMMON_PAGES = 15;

/**
 * `../index.html` carries the site-level service table. Keep it in step with the
 * sheets too, so the front page can never advertise a page that no longer exists.
 */
function patchRootIndex(pages) {
  const file = path.join(ROOT, 'index.html');
  if (!fs.existsSync(file)) return 'no root index';

  const heading = `Common services — ${pages.length} services, one page per workbook sheet`;
  const intro = `<p class='intro'>One page per workbook sheet in <code>${esc(WB_NAME)}</code>: ${pages.length} services, each with public ports, owned tables, config, rules and the flow it runs.</p>`;
  const rows = pages
    .map(
      (s) =>
        `<tr><td class='n'>${esc(s.number)}</td><td class='s'><a href='common/${s.file}'>${esc(
          s.service,
        )}</a></td><td>${esc(shortTagline(s))}</td><td class='w'><span class='wk'>${esc(
          s.sheet,
        )}</span></td></tr>`,
    )
    .join('');
  const table = `<table class='index'><tr><th>#</th><th>Service</th><th>What it does</th><th>Sheet</th></tr>${rows}</table>`;

  let html = fs.readFileSync(file, 'utf8');
  const before = html;

  html = html.replace(
    /<h2>Common services —[^<]*<span id='common'><\/span><\/h2>/,
    `<h2>${heading} <span id='common'></span></h2>`,
  );
  html = html.replace(
    /<h2>Common services[^<]*<span id='common'><\/span><\/h2>[\s\S]*?<table class='index'>[\s\S]*?<\/table>/,
    `<h2>${heading} <span id='common'></span></h2>\n${intro}\n${table}`,
  );
  html = html.replace(/(Platform common services &mdash;) \d+ pages/, `$1 ${pages.length} pages`);
  html = html.replace(/Index of all \d+ services/, `Index of all ${pages.length} services`);
  html = html.replace(
    /the eleven workbook designs at 01&ndash;11, the other platform capabilities at 12&ndash;22/,
    `${pages.length} workbook designs at 01&ndash;${pages.length}, one page per service`,
  );
  html = html.replace(
    /\d+ workbook designs at 01&ndash;\d+, one page per service/,
    `${pages.length} workbook designs at 01&ndash;${pages.length}, one page per service`,
  );
  html = html.replace(/>All \d+ services</, `>All ${pages.length} services<`);
  html = html.replace(
    /<span class='count'>platform &middot; \d+ pages<\/span>/,
    `<span class='count'>platform &middot; ${pages.length} pages</span>`,
  );
  // 15 pages outside `common/` (full, module, transaction, iam, seq) are not ours to count.
  html = html.replace(
    /\d+ pages in 6 sections/,
    `${NON_COMMON_PAGES + pages.length} pages in 6 sections`,
  );
  html = html.replace(
    /\d+ pages &middot; \d+ workbook (?:designs|sheets)/,
    `${NON_COMMON_PAGES + pages.length} pages &middot; ${pages.length} workbook sheets`,
  );

  if (html === before) return 'root index unchanged';
  if (!DRY) fs.writeFileSync(file, html);
  return 'root index updated';
}

const shortTagline = (s) => {
  const t = (s.tagline || s.owner.role || '').replace(/`/g, '').split(/(?<=[.;])\s/)[0];
  return t.length > 96 ? `${t.slice(0, 93).trimEnd()}…` : t;
};

// ---------------------------------------------------------------- write

const files = new Map();
SERVICES.forEach((svc, i) => {
  files.set(svc.file, renderPage(svc, SERVICES[i - 1], SERVICES[i + 1]));
});
files.set('index.html', renderIndex());
files.set('db-flow.html', renderDbFlow());

/** Pages that are not service sheets and must survive a run. */
const KEEP = new Set();

const previous = new Set(fs.readdirSync(OUT).filter((f) => f.endsWith('.html')));
const removed = [...previous].filter((f) => !files.has(f) && !KEEP.has(f));

if (DRY) {
  console.log('would write:', [...files.keys()].join(', '));
  console.log('would remove:', removed.join(', ') || '(none)');
  process.exit(0);
}

for (const [name, html] of files) fs.writeFileSync(path.join(OUT, name), html);
for (const name of removed) fs.unlinkSync(path.join(OUT, name));

console.log(`wrote ${files.size} pages (${SERVICES.length} services), removed ${removed.length}`);
console.log(patchRootIndex(SERVICES));
if (removed.length) console.log('removed:', removed.join(', '));
