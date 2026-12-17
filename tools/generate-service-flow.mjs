/**
 * generate-service-flow.mjs — build the service flow-graph PDF.
 *
 * Outputs:
 *   common/service-flow-graphs.fodt  (source, kept for inspection)
 *   common/service-flow-graphs.pdf   (LibreOffice conversion)
 *
 * Run from the repo root:
 *   NODE_PATH=/tmp/wk/node_modules node tools/generate-service-flow.mjs
 */
import fs from 'node:fs';
import path from 'node:path';
import { execFileSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import { loadFlowData, WORKBOOK } from './flow-graph-data.mjs';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.resolve(HERE, '..');
const OUT_DIR = path.join(ROOT, 'common');
const FODT = path.join(OUT_DIR, 'service-flow-graphs.fodt');
const PDF = path.join(OUT_DIR, 'service-flow-graphs.pdf');

const esc = (s) =>
  String(s ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
const trunc = (s, n) => {
  const t = String(s ?? '').replace(/\s+/g, ' ').trim();
  return t.length > n ? t.slice(0, n - 1).replace(/[\s,;:.-]+$/, '') + '…' : t;
};
const num2 = (n) => String(n).padStart(2, '0');

function p(style, text) {
  if (text === '' || text == null) return `<text:p text:style-name="${style}"/>`;
  return `<text:p text:style-name="${style}">${esc(text)}</text:p>`;
}
function pSpan(style, parts) {
  const inner = parts
    .map((part) => {
      if (typeof part === 'string') return esc(part);
      const cls = part.cls ? ` text:style-name="${part.cls}"` : '';
      return `<text:span${cls}>${esc(part.text)}</text:span>`;
    })
    .join('');
  return `<text:p text:style-name="${style}">${inner}</text:p>`;
}
function cell(style, inner, opts = {}) {
  const spans = opts.cols ? ` table:number-columns-spanned="${opts.cols}"` : '';
  const rows = opts.rows ? ` table:number-rows-spanned="${opts.rows}"` : '';
  return `<table:table-cell table:style-name="${style}"${spans}${rows}>${inner}</table:table-cell>`;
}
function row(cells) {
  return `<table:table-row>${cells.join('')}</table:table-row>`;
}
const covered = () => '<table:covered-table-cell/>';

function table(name, style, colStyles, rows) {
  return (
    `<table:table table:name="${name}" table:style-name="${style}">` +
    colStyles.map((c) => `<table:table-column table:style-name="${c}"/>`).join('') +
    rows.join('') +
    `</table:table>`
  );
}
function pageBreak() {
  return '<text:p text:style-name="P_PgBreak"/>';
}

const STYLES = `
<style:style style:name="P_Standard" style:family="paragraph"><style:paragraph-properties fo:margin-top="0cm" fo:margin-bottom="0.08cm" fo:line-height="112%"/><style:text-properties style:font-name="Liberation Sans" fo:font-size="8pt" fo:color="#211d17"/></style:style>
<style:style style:name="P_PgBreak" style:family="paragraph"><style:paragraph-properties fo:break-before="page" fo:margin-top="0cm" fo:margin-bottom="0cm" fo:line-height="1pt"/><style:text-properties style:font-name="Liberation Sans" fo:font-size="1pt"/></style:style>
<style:style style:name="P_CoverTitle" style:family="paragraph"><style:paragraph-properties fo:margin-top="0cm" fo:margin-bottom="0.25cm"/><style:text-properties style:font-name="Liberation Serif" fo:font-size="30pt" fo:font-weight="bold" fo:color="#211d17"/></style:style>
<style:style style:name="P_CoverSub" style:family="paragraph"><style:paragraph-properties fo:margin-top="0cm" fo:margin-bottom="0.15cm"/><style:text-properties style:font-name="Liberation Sans" fo:font-size="11pt" fo:color="#6c6354"/></style:style>
<style:style style:name="P_CoverSmall" style:family="paragraph"><style:paragraph-properties fo:margin-top="0cm" fo:margin-bottom="0.1cm"/><style:text-properties style:font-name="Liberation Sans" fo:font-size="8pt" fo:color="#6c6354"/></style:style>
<style:style style:name="P_PageTitle" style:family="paragraph"><style:paragraph-properties fo:margin-top="0cm" fo:margin-bottom="0.02cm"/><style:text-properties style:font-name="Liberation Sans" fo:font-size="17pt" fo:font-weight="bold" fo:color="#211d17"/></style:style>
<style:style style:name="P_PageNum" style:family="paragraph"><style:paragraph-properties fo:margin-top="0cm" fo:margin-bottom="0.02cm"/><style:text-properties style:font-name="Liberation Sans" fo:font-size="9pt" fo:font-weight="bold" fo:color="#93391f"/></style:style>
<style:style style:name="P_PageTag" style:family="paragraph"><style:paragraph-properties fo:margin-top="0cm" fo:margin-bottom="0.06cm"/><style:text-properties style:font-name="Liberation Sans" fo:font-size="8.5pt" fo:color="#6c6354"/></style:style>
<style:style style:name="P_Badge" style:family="paragraph"><style:paragraph-properties fo:margin-top="0cm" fo:margin-bottom="0.08cm"/><style:text-properties style:font-name="Liberation Sans" fo:font-size="7.2pt" fo:font-weight="bold" fo:color="#5a5144"/></style:style>
<style:style style:name="P_Rail" style:family="paragraph"><style:paragraph-properties fo:margin-top="0cm" fo:margin-bottom="0.12cm"/><style:text-properties style:font-name="Liberation Sans" fo:font-size="6.8pt" fo:letter-spacing="0.04cm" fo:font-weight="bold" fo:color="#93391f"/></style:style>
<style:style style:name="P_ColHead" style:family="paragraph"><style:paragraph-properties fo:margin-top="0cm" fo:margin-bottom="0.02cm"/><style:text-properties style:font-name="Liberation Sans" fo:font-size="7.2pt" fo:font-weight="bold" fo:letter-spacing="0.04cm" fo:color="#93391f"/></style:style>
<style:style style:name="P_ColSub" style:family="paragraph"><style:paragraph-properties fo:margin-top="0cm" fo:margin-bottom="0.06cm"/><style:text-properties style:font-name="Liberation Sans" fo:font-size="6.2pt" fo:color="#7d7466"/></style:style>
<style:style style:name="P_Card" style:family="paragraph"><style:paragraph-properties fo:margin-top="0cm" fo:margin-bottom="0.06cm" fo:padding="0.07cm" fo:border="0.02cm solid #d8cfbe" fo:background-color="#fffdf8" fo:line-height="108%"/><style:text-properties style:font-name="Liberation Sans" fo:font-size="6.3pt" fo:color="#211d17"/></style:style>
<style:style style:name="P_CardIn" style:family="paragraph"><style:paragraph-properties fo:margin-top="0cm" fo:margin-bottom="0.07cm" fo:padding="0.07cm" fo:border="0.02cm solid #bfd4df" fo:background-color="#f1f6f9" fo:line-height="108%"/><style:text-properties style:font-name="Liberation Sans" fo:font-size="6.3pt" fo:color="#211d17"/></style:style>
<style:style style:name="P_CardOut" style:family="paragraph"><style:paragraph-properties fo:margin-top="0cm" fo:margin-bottom="0.07cm" fo:padding="0.07cm" fo:border="0.02cm solid #e2c9be" fo:background-color="#fbf3ef" fo:line-height="108%"/><style:text-properties style:font-name="Liberation Sans" fo:font-size="6.3pt" fo:color="#211d17"/></style:style>
<style:style style:name="P_Empty" style:family="paragraph"><style:paragraph-properties fo:margin-top="0.05cm" fo:margin-bottom="0.05cm" fo:padding="0.08cm" fo:border="0.02cm dashed #d8cfbe" fo:line-height="110%"/><style:text-properties style:font-name="Liberation Sans" fo:font-size="6.5pt" fo:font-style="italic" fo:color="#7d7466"/></style:style>
<style:style style:name="P_CenterNum" style:family="paragraph"><style:paragraph-properties fo:margin-top="0cm" fo:margin-bottom="0cm"/><style:text-properties style:font-name="Liberation Sans" fo:font-size="9pt" fo:font-weight="bold" fo:color="#93391f"/></style:style>
<style:style style:name="P_CenterName" style:family="paragraph"><style:paragraph-properties fo:margin-top="0cm" fo:margin-bottom="0.08cm"/><style:text-properties style:font-name="Liberation Sans" fo:font-size="15pt" fo:font-weight="bold" fo:color="#211d17"/></style:style>
<style:style style:name="P_CenterMode" style:family="paragraph"><style:paragraph-properties fo:margin-top="0cm" fo:margin-bottom="0.12cm"/><style:text-properties style:font-name="Liberation Sans" fo:font-size="7pt" fo:font-weight="bold" fo:color="#1d5a7a"/></style:style>
<style:style style:name="P_Label" style:family="paragraph"><style:paragraph-properties fo:margin-top="0.1cm" fo:margin-bottom="0.04cm"/><style:text-properties style:font-name="Liberation Sans" fo:font-size="6.4pt" fo:font-weight="bold" fo:letter-spacing="0.04cm" fo:color="#7d7466"/></style:style>
<style:style style:name="P_Role" style:family="paragraph"><style:paragraph-properties fo:margin-top="0cm" fo:margin-bottom="0.08cm" fo:line-height="112%"/><style:text-properties style:font-name="Liberation Sans" fo:font-size="7.3pt" fo:color="#211d17"/></style:style>
<style:style style:name="P_Method" style:family="paragraph"><style:paragraph-properties fo:margin-top="0cm" fo:margin-bottom="0.025cm" fo:line-height="108%"/><style:text-properties style:font-name="Liberation Mono" fo:font-size="6.4pt" fo:color="#23324a"/></style:style>
<style:style style:name="P_Chips" style:family="paragraph"><style:paragraph-properties fo:margin-top="0cm" fo:margin-bottom="0.03cm" fo:line-height="108%"/><style:text-properties style:font-name="Liberation Sans" fo:font-size="6.5pt" fo:color="#2e6e4e"/></style:style>
<style:style style:name="P_Muted" style:family="paragraph"><style:paragraph-properties fo:margin-top="0cm" fo:margin-bottom="0.03cm"/><style:text-properties style:font-name="Liberation Sans" fo:font-size="6.4pt" fo:color="#7d7466"/></style:style>
<style:style style:name="P_BottomHead" style:family="paragraph"><style:paragraph-properties fo:margin-top="0cm" fo:margin-bottom="0.04cm"/><style:text-properties style:font-name="Liberation Sans" fo:font-size="6.8pt" fo:font-weight="bold" fo:letter-spacing="0.04cm" fo:color="#93391f"/></style:style>
<style:style style:name="P_Bullet" style:family="paragraph"><style:paragraph-properties fo:margin-top="0cm" fo:margin-bottom="0.03cm" fo:line-height="108%"/><style:text-properties style:font-name="Liberation Sans" fo:font-size="6.3pt" fo:color="#211d17"/></style:style>
<style:style style:name="P_IndexHead" style:family="paragraph"><style:paragraph-properties fo:margin-top="0cm" fo:margin-bottom="0.08cm"/><style:text-properties style:font-name="Liberation Sans" fo:font-size="15pt" fo:font-weight="bold" fo:color="#211d17"/></style:style>
<style:style style:name="P_IndexCell" style:family="paragraph"><style:paragraph-properties fo:margin-top="0cm" fo:margin-bottom="0cm" fo:line-height="104%"/><style:text-properties style:font-name="Liberation Sans" fo:font-size="7pt" fo:color="#211d17"/></style:style>
<style:style style:name="P_IndexHeadCell" style:family="paragraph"><style:paragraph-properties fo:margin-top="0cm" fo:margin-bottom="0cm"/><style:text-properties style:font-name="Liberation Sans" fo:font-size="6.5pt" fo:font-weight="bold" fo:color="#7d7466"/></style:style>
<style:style style:name="P_Foot" style:family="paragraph"><style:paragraph-properties fo:margin-top="0.12cm" fo:margin-bottom="0cm"/><style:text-properties style:font-name="Liberation Sans" fo:font-size="6.2pt" fo:color="#8d8474"/></style:style>
<style:style style:name="T_Bold" style:family="text"><style:text-properties fo:font-weight="bold"/></style:style>
<style:style style:name="T_Accent" style:family="text"><style:text-properties fo:font-weight="bold" fo:color="#93391f"/></style:style>
<style:style style:name="T_Name" style:family="text"><style:text-properties fo:font-weight="bold" fo:font-size="6.6pt" fo:color="#211d17"/></style:style>
<style:style style:name="T_Note" style:family="text"><style:text-properties fo:font-size="6pt" fo:color="#6c6354"/></style:style>
<style:style style:name="T_ModeDual" style:family="text"><style:text-properties fo:font-weight="bold" fo:color="#7a4a12"/></style:style>
<style:style style:name="T_ModeAsync" style:family="text"><style:text-properties fo:font-weight="bold" fo:color="#7a2e22"/></style:style>
<style:style style:name="T_ModeSync" style:family="text"><style:text-properties fo:font-weight="bold" fo:color="#2e6e4e"/></style:style>
`;

const TABLE_STYLES = `
<style:style style:name="TblLayout" style:family="table"><style:table-properties style:width="27.2cm" table:align="left" fo:margin-top="0cm" fo:margin-bottom="0cm"/></style:style>
<style:style style:name="TblBottom" style:family="table"><style:table-properties style:width="27.2cm" table:align="left" fo:margin-top="0.12cm" fo:margin-bottom="0cm"/></style:style>
<style:style style:name="TblIndex" style:family="table"><style:table-properties style:width="13.4cm" table:align="left" fo:margin-top="0cm" fo:margin-bottom="0cm"/></style:style>
<style:style style:name="TblCover" style:family="table"><style:table-properties style:width="27.2cm" table:align="left" fo:margin-top="0.15cm" fo:margin-bottom="0cm"/></style:style>
<style:style style:name="ColSideA" style:family="table-column"><style:table-column-properties style:column-width="4.25cm"/></style:style>
<style:style style:name="ColSideB" style:family="table-column"><style:table-column-properties style:column-width="4.25cm"/></style:style>
<style:style style:name="ColCenter" style:family="table-column"><style:table-column-properties style:column-width="10.2cm"/></style:style>
<style:style style:name="ColHalf" style:family="table-column"><style:table-column-properties style:column-width="13.6cm"/></style:style>
<style:style style:name="ColIdxNum" style:family="table-column"><style:table-column-properties style:column-width="0.75cm"/></style:style>
<style:style style:name="ColIdxName" style:family="table-column"><style:table-column-properties style:column-width="4.1cm"/></style:style>
<style:style style:name="ColIdxMode" style:family="table-column"><style:table-column-properties style:column-width="3.0cm"/></style:style>
<style:style style:name="ColIdxMid" style:family="table-column"><style:table-column-properties style:column-width="0.75cm"/></style:style>
<style:style style:name="ColIdxName2" style:family="table-column"><style:table-column-properties style:column-width="4.1cm"/></style:style>
<style:style style:name="ColIdxMode2" style:family="table-column"><style:table-column-properties style:column-width="3.0cm"/></style:style>
<style:style style:name="ColIdxCount" style:family="table-column"><style:table-column-properties style:column-width="1.65cm"/></style:style>
<style:style style:name="CellBase" style:family="table-cell"><style:table-cell-properties fo:padding="0.1cm" fo:border="0.02cm solid #d8cfbe" fo:background-color="#fffdf8" style:vertical-align="top"/></style:style>
<style:style style:name="CellHead" style:family="table-cell"><style:table-cell-properties fo:padding="0.09cm" fo:border="0.02cm solid #d8cfbe" fo:background-color="#f1eadb" style:vertical-align="top"/></style:style>
<style:style style:name="CellIn" style:family="table-cell"><style:table-cell-properties fo:padding="0.09cm" fo:border="0.02cm solid #d8cfbe" fo:background-color="#f7fafb" style:vertical-align="top"/></style:style>
<style:style style:name="CellCenter" style:family="table-cell"><style:table-cell-properties fo:padding="0.14cm" fo:border="0.03cm solid #bfae91" fo:background-color="#fbf8f1" style:vertical-align="top"/></style:style>
<style:style style:name="CellOut" style:family="table-cell"><style:table-cell-properties fo:padding="0.09cm" fo:border="0.02cm solid #d8cfbe" fo:background-color="#fdf8f5" style:vertical-align="top"/></style:style>
<style:style style:name="CellBottom" style:family="table-cell"><style:table-cell-properties fo:padding="0.11cm" fo:border="0.02cm solid #d8cfbe" fo:background-color="#faf8f3" style:vertical-align="top"/></style:style>
<style:style style:name="CellIndex" style:family="table-cell"><style:table-cell-properties fo:padding="0.04cm" fo:border-bottom="0.015cm solid #e4dccb" style:vertical-align="top"/></style:style>
<style:style style:name="CellCover" style:family="table-cell"><style:table-cell-properties fo:padding="0.16cm" fo:border="0.02cm solid #d8cfbe" fo:background-color="#faf8f3" style:vertical-align="top"/></style:style>
`;

const PAGE_STYLE = `
<style:page-layout style:name="pmLandscape"><style:page-layout-properties fo:page-width="29.7cm" fo:page-height="21cm" style:print-orientation="landscape" fo:margin-top="0.65cm" fo:margin-bottom="0.65cm" fo:margin-left="0.7cm" fo:margin-right="0.7cm"/></style:page-layout>
`;

const EXTRA_STYLES = `
<style:style style:name="ColI1" style:family="table-column"><style:table-column-properties style:column-width="0.65cm"/></style:style>
<style:style style:name="ColI2" style:family="table-column"><style:table-column-properties style:column-width="6.0cm"/></style:style>
<style:style style:name="ColI3" style:family="table-column"><style:table-column-properties style:column-width="2.5cm"/></style:style>
<style:style style:name="ColI4" style:family="table-column"><style:table-column-properties style:column-width="1.15cm"/></style:style>
<style:style style:name="ColSpacer" style:family="table-column"><style:table-column-properties style:column-width="0.55cm"/></style:style>
<style:style style:name="ColCover" style:family="table-column"><style:table-column-properties style:column-width="9.0cm"/></style:style>
<style:style style:name="TblIndexBook" style:family="table"><style:table-properties style:width="25.9cm" table:align="left" fo:margin-top="0cm" fo:margin-bottom="0cm"/></style:style>
<style:style style:name="CellSpacer" style:family="table-cell"><style:table-cell-properties fo:padding="0cm" fo:border="none" fo:background-color="transparent"/></style:style>
`;

function modeSpan(mode) {
  const cls = mode.kind === 'dual' ? 'T_ModeDual' : mode.kind === 'async' ? 'T_ModeAsync' : 'T_ModeSync';
  return { cls, text: `${mode.label} · ${mode.detail}` };
}

function edgeCard(e, side, maxNote) {
  const arrow = side === 'out' ? '→ ' : '';
  const style = side === 'in' ? 'P_CardIn' : 'P_CardOut';
  return (
    `<text:p text:style-name="${style}">` +
    `<text:span text:style-name="T_Name">${esc(arrow + num2(e.number) + ' · ' + e.name)}</text:span>` +
    `<text:line-break/><text:span text:style-name="T_Note">${esc(trunc(e.note, maxNote))}</text:span>` +
    `</text:p>`
  );
}

function splitCols(items) {
  if (!items.length) return [[], []];
  const half = Math.ceil(items.length / 2);
  return [items.slice(0, half), items.slice(half)];
}

function compactEdge(e, side) {
  const arrow = side === 'out' ? '→ ' : '';
  return `<text:p text:style-name="${side === 'in' ? 'P_CardIn' : 'P_CardOut'}"><text:span text:style-name="T_Name">${esc(arrow + num2(e.number) + ' · ' + e.name)}</text:span></text:p>`;
}

function sideCells(items, side, emptyText) {
  const maxNote = items.length > 22 ? 42 : items.length > 14 ? 78 : items.length > 8 ? 140 : 230;
  const compact = items.length > 36;
  const [a, b] = splitCols(items);
  const draw = (col) => {
    if (!col.length) return '';
    return col.map((e) => (compact ? compactEdge(e, side) : edgeCard(e, side, maxNote))).join('');
  };
  const left = a.length ? draw(a) : p('P_Empty', items.length ? '' : emptyText);
  const right = b.length ? draw(b) : (items.length ? p('P_Muted', '') : p('P_Muted', ''));
  return [cell(side === 'in' ? 'CellIn' : 'CellOut', left), cell(side === 'in' ? 'CellIn' : 'CellOut', right)];
}

function centerCell(svc, count) {
  const methods = svc.publicPort.slice(0, 6).map((m) => trunc(m.sig, 56));
  const more = svc.publicPort.length - methods.length;
  let inner = '';
  inner += p('P_CenterNum', `${num2(svc.number)} / ${count}`);
  inner += p('P_CenterName', svc.name);
  inner += pSpan('P_CenterMode', [modeSpan(svc.mode)]);
  inner += p('P_Label', 'WHAT IT DOES');
  inner += p('P_Role', trunc(svc.role || svc.tagline || '—', 560));
  inner += p('P_Label', `PUBLIC PORT${svc.publicPort.length ? ` (${svc.publicPort.length})` : ''}`);
  if (methods.length) {
    inner += methods.map((m) => p('P_Method', m)).join('');
    if (more > 0) inner += p('P_Muted', `+ ${more} more method${more > 1 ? 's' : ''} in the service sheet`);
  } else {
    inner += p('P_Muted', 'No method signatures recorded.');
  }
  const tables = svc.tables;
  inner += p('P_Label', `OWNS / TABLES (${tables.length})`);
  if (tables.length) {
    inner += p('P_Chips', tables.map((t) => t.name).join(' · '));
    if (tables[0].summary) inner += p('P_Muted', `Example: ${tables[0].name} — ${trunc(tables[0].summary, 150)}`);
  } else {
    inner += p('P_Muted', 'None — no owned table (stateless or external store).');
  }
  return cell('CellCenter', inner);
}

function bottomTable(svc) {
  const flow = svc.flow.slice(0, 4).map((f, i) => {
    const label = f.label && /^Step\s+\d+/i.test(f.label) ? f.label : `Step ${i + 1}`;
    return `${label}: ${trunc(f.text || f.label, 220)}`;
  });
  const rules = svc.rules.slice(0, 4).map((r) => {
    const head = r.label && r.label[0].toUpperCase() + r.label.slice(1);
    return `${trunc(head, 55)}: ${trunc(r.text, 180)}`;
  });
  const left =
    p('P_BottomHead', 'FLOW — WHAT HAPPENS') +
    (flow.length ? flow.map((f) => p('P_Bullet', '• ' + f)).join('') : p('P_Muted', 'No flow rows recorded.'));
  let right;
  if (rules.length) {
    right = p('P_BottomHead', 'RULES & GUARANTEES') + rules.map((r) => p('P_Bullet', '• ' + r)).join('');
  } else {
    const infra = (svc.infra || []).slice(0, 4).map((it) => `${trunc(it.label, 48)}: ${trunc(it.text, 150)}`);
    right =
      p('P_BottomHead', 'DEFAULT INFRASTRUCTURE / ADAPTERS') +
      (infra.length ? infra.map((it) => p('P_Bullet', '• ' + it)).join('') : p('P_Muted', 'No rules or infrastructure rows recorded.'));
  }
  return table('Bottom' + svc.number, 'TblBottom', ['ColHalf', 'ColHalf'], [
    row([cell('CellBottom', left), cell('CellBottom', right)]),
  ]);
}

function servicePage(svc, total) {
  const header =
    p('P_PageTitle', `${num2(svc.number)} · ${svc.name}`) +
    (svc.tagline ? p('P_PageTag', svc.tagline) : '') +
    pSpan('P_Badge', [
      modeSpan(svc.mode),
      '   •   ',
      `${svc.tables.length} TABLE${svc.tables.length === 1 ? '' : 'S'}`,
      '   •   ',
      `${svc.callerCount} INCOMING CALLER${svc.callerCount === 1 ? '' : 'S'}`,
      '   •   ',
      `${svc.dependencyCount} OUTGOING DEPENDENC${svc.dependencyCount === 1 ? 'Y' : 'IES'}`,
    ]) +
    p('P_Rail', 'WHO CALLS IT / SUPPORTS IT  →  THIS SERVICE  →  WHERE IT GOES / GETS SUPPORT FROM');

  const h1 = cell('CellHead', p('P_ColHead', 'WHO CALLS / SUPPORTS IT') + p('P_ColSub', 'incoming port calls → this service (it supports them)'), { cols: 2 });
  const h2 = cell('CellHead', p('P_ColHead', 'SERVICE') + p('P_ColSub', 'what it does · public port · owned tables'));
  const h3 = cell('CellHead', p('P_ColHead', 'WHERE IT GOES / GETS SUPPORT FROM') + p('P_ColSub', 'this service → outgoing calls (services it relies on)'), { cols: 2 });

  const inEmpty = 'No platform service calls it directly — invoked by business modules, HTTP clients or external events.';
  const outEmpty = 'Calls no other platform service — self-contained capability.';
  const main = table('Main' + svc.number, 'TblLayout', ['ColSideA', 'ColSideB', 'ColCenter', 'ColSideA', 'ColSideB'], [
    row([h1, covered(), h2, h3, covered()]),
    row([
      ...sideCells(svc.callers, 'in', inEmpty),
      centerCell(svc, total),
      ...sideCells(svc.dependencies, 'out', outEmpty),
    ]),
  ]);

  const foot = p(
    'P_Foot',
    `Source: ${path.basename(WORKBOOK)}  ·  service ${num2(svc.number)} of ${total}  ·  incoming = services that depend on this service; outgoing = services this service depends on.`,
  );
  return header + main + bottomTable(svc) + foot;
}

function coverPage(data) {
  const { services, edges } = data;
  const tables = services.reduce((n, s) => n + s.tables.length, 0);
  const dual = services.filter((s) => s.mode.kind === 'dual').length;
  const asyncOnly = services.filter((s) => s.mode.kind === 'async').length;
  const syncOnly = services.filter((s) => s.mode.kind === 'sync').length;

  const col = (title, lines) =>
    cell(
      'CellCover',
      p('P_ColHead', title) + lines.map((ln) => p('P_Bullet', '• ' + ln)).join(''),
    );
  const legend = table('CoverLegend', 'TblCover', ['ColCover', 'ColCover', 'ColCover'], [
    row([
      col('HOW TO READ A SERVICE PAGE', [
        'Header: service number, name, tagline, mode, owned-table count and edge counts.',
        'Left column — WHO CALLS / SUPPORTS IT: incoming services that depend on this service, with what they use it for.',
        'Centre — the service itself: what it does, its public port methods and the tables it owns.',
        'Right column — WHERE IT GOES / GETS SUPPORT FROM: outgoing dependencies this service calls, with the reason.',
        'Bottom strip — the first flow steps (what happens) and key rules/guarantees.',
      ]),
      col('WHO GIVES SUPPORT TO WHOM', [
        'LEFT → CENTRE: another service calls this service. That caller relies on this service for support.',
        'CENTRE → RIGHT: this service calls another service. That target gives support to this service.',
        'All internal service-to-service edges are in-process NestJS DI port calls (monolith), not HTTP.',
        '03 · HttpRequest is only for external endpoints (e.g. 04 TenantContext fetching external JWKS keys).',
        'Every edge shown here exists in the workbook Relies on / Ports called rows.',
      ]),
      col('INTERACTION MODES', [
        `SYNC ONLY (${syncOnly}): completes inside the caller's call via await port.method().`,
        `ASYNC ONLY (${asyncOnly}): durable job, event, schedule or staged pipeline; returns reference/status.`,
        `DUAL MODE (${dual}): one method with { mode: auto | sync | async } — 42 DocumentGeneration, 44 Export.`,
        'auto = sync within bounds, async fallback; sync = force sync or SYNC_LIMIT_EXCEEDED; async = always queue.',
        'No service uses a boolean sync flag; dual-mode services use the mode parameter.',
      ]),
    ]),
  ]);

  const stats = table('CoverStats', 'TblCover', ['ColCover', 'ColCover', 'ColCover'], [
    row([
      cell('CellCover', p('P_ColHead', 'THIS BOOK') + p('P_Role', `${services.length} services · ${edges} service-to-service edges · ${tables} owned tables. Every service has one flow-graph page after the index.`) +
        p('P_Muted', 'Generated from the workbook by tools/generate-service-flow.mjs.')),
      cell('CellCover', p('P_ColHead', 'WHAT EACH PAGE ANSWERS') + p('P_Role', '1. What does this service do?  2. Who calls it / who does it support?  3. Where does it go / who gives it support?  4. What data does it own?  5. What is its sync/async contract?')),
      cell('CellCover', p('P_ColHead', 'ORDER OF PAGES') + p('P_Role', `Cover → Index of ${services.length} services → Service 01 … ${services.length} in layered reading order: runtime & tenant → reference data → data/security → runtime primitives → messaging → execution → content/storage → notification.`)),
    ]),
  ]);

  const topIn = [...services].sort((a, b) => b.callerCount - a.callerCount || a.number - b.number).slice(0, 8);
  const topOut = [...services].sort((a, b) => b.dependencyCount - a.dependencyCount || a.number - b.number).slice(0, 8);
  const listLines = (arr, key, suffix) =>
    arr.map((s, i) => `${String(i + 1).padStart(2, ' ')}. ${num2(s.number)} · ${s.name} — ${s[key]} ${suffix}`).join('\n');
  const hubs = table('CoverHubs', 'TblCover', ['ColHalf', 'ColHalf'], [
    row([
      cell('CellCover', p('P_ColHead', 'MOST RELIED-ON SERVICES — GIVE SUPPORT TO MANY') +
        listLines(topIn, 'callerCount', 'incoming callers').split('\n').map((ln) => p('P_Bullet', ln)).join('')),
      cell('CellCover', p('P_ColHead', 'SERVICES NEEDING MOST SUPPORT — MOST OUTGOING CALLS') +
        listLines(topOut, 'dependencyCount', 'outgoing dependencies').split('\n').map((ln) => p('P_Bullet', ln)).join('')),
    ]),
  ]);
  const layerGroups = [
    ['01–05 Runtime & tenant', 'TransactionManager, RequestContext, HttpRequest, TenantContext, TenantIsolation'],
    ['06–12 Reference & finance', 'Timezone, Calendar, FiscalCalendar, Currency, ExchangeRate, Geography, UnitOfMeasurement'],
    ['13–17 Data & security', 'DataValidation, DataSerialization, Encryption, KeyManagement, SecretManagement'],
    ['18–22 Runtime primitives', 'Cache, DistributedLock, Idempotency, DuplicateDetection, Numbering'],
    ['23–30 Messaging & reliability', 'EventBus, MessageBroker, ResponseMesageResolver, MessageConsumer, RetryManagement, DeadLetterQueue, Inbox, Outbox'],
    ['31–37 Execution & orchestration', 'BackgroundJob, Scheduler, JobScheduling, Recurring, BatchOperation, EventTrigger, Saga'],
    ['38–41 Content & storage', 'Template, ObjectStorage, FileManagement, Document'],
    ['42–50 Rendering, files & notification', 'DocumentGeneration, Import, Export, NotificationPreference, Notification, Email, SMS, Push, InAppNotification'],
  ];
  const layers = table('CoverLayers', 'TblCover', ['ColCover', 'ColCover', 'ColCover'], [
    row([
      cell('CellCover', p('P_ColHead', `${services.length} SERVICES BY LAYER (READING ORDER)`) +
        layerGroups.slice(0, 4).map(([k, v]) => p('P_Bullet', `${k}: ${v}`)).join('')),
      cell('CellCover', p('P_ColHead', 'LAYERS — CONTINUED') +
        layerGroups.slice(4).map(([k, v]) => p('P_Bullet', `${k}: ${v}`)).join('')),
      cell('CellCover', p('P_ColHead', 'TRACE A PATH — EXAMPLES') +
        p('P_Bullet', 'Sync request: TransactionManager wraps multi-write persistence; TenantContext → RequestContext + Cache; TenantIsolation → TenantContext + RequestContext + Cache.') +
        p('P_Bullet', 'Document render: Document → DocumentGeneration (mode: sync) → Template + DataValidation + ObjectStorage.') +
        p('P_Bullet', 'Async export: Export → DocumentGeneration (mode: async) → BackgroundJob → ObjectStorage → Inbox event.') +
        p('P_Bullet', 'Event path: Saga → Outbox → MessageBroker → MessageConsumer → Inbox.') +
        p('P_Bullet', 'Notification: Notification → Template + Preference + channel (Email/SMS/Push/InApp) + Outbox.')),
    ]),
  ]);
  return (
    p('P_CoverTitle', 'Common Services — Flow Graph Book') +
    p('P_CoverSub', `${services.length} services · what each service does, who calls it, where it goes, and who gives support`) +
    p('P_CoverSmall', `Workbook: ${path.basename(WORKBOOK)}  ·  ${edges} dependency edges  ·  ${tables} owned tables  ·  filename retained; workbook holds ${services.length} service sheets`) +
    legend +
    stats +
    hubs +
    layers
  );
}

function indexPage(data) {
  const { services } = data;
  const halfAt = Math.ceil(services.length / 2);
  const left = services.slice(0, halfAt);
  const right = services.slice(halfAt);
  const cellIndex = (inner) => cell('CellIndex', typeof inner === 'string' ? inner : inner.join(''));
  const head = (n) => [
    cellIndex(p('P_IndexHeadCell', '#'), 'P_IndexHeadCell'),
    cellIndex(p('P_IndexHeadCell', n), 'P_IndexHeadCell'),
    cellIndex(p('P_IndexHeadCell', 'Mode'), 'P_IndexHeadCell'),
    cellIndex(p('P_IndexHeadCell', 'Calls in'), 'P_IndexHeadCell'),
    cellIndex(p('P_IndexHeadCell', 'Calls out'), 'P_IndexHeadCell'),
    cellIndex(p('P_IndexHeadCell', 'Tables'), 'P_IndexHeadCell'),
  ];
  const svcCells = (s) => [
    cellIndex(p('P_IndexCell', num2(s.number))),
    cellIndex(p('P_IndexCell', s.name)),
    cellIndex(p('P_IndexCell', s.mode.label.replace(' ONLY', ''))),
    cellIndex(p('P_IndexCell', String(s.callerCount))),
    cellIndex(p('P_IndexCell', String(s.dependencyCount))),
    cellIndex(p('P_IndexCell', String(s.tables.length))),
  ];
  const rows = [row([...head('Service'), cell('CellSpacer', ''), ...head('Service')])];
  for (let i = 0; i < halfAt; i += 1) {
    const l = left[i];
    const r = right[i];
    rows.push(row([
      ...svcCells(l),
      cell('CellSpacer', ''),
      ...(r ? svcCells(r) : Array.from({ length: 6 }, () => cell('CellSpacer', ''))),
    ]));
  }
  const cols = ['ColI1', 'ColI2', 'ColI3', 'ColI4', 'ColI4', 'ColI4', 'ColSpacer', 'ColI1', 'ColI2', 'ColI3', 'ColI4', 'ColI4', 'ColI4'];
  return (
    p('P_IndexHead', `Index — ${services.length} services`) +
    p('P_CoverSmall', 'Counts: Calls in = platform services that depend on this service; Calls out = services this service depends on; Tables = owned tables in DB Tables.') +
    table('ServiceIndex', 'TblIndexBook', cols, rows)
  );
}

function buildDocument(data) {
  const pages = [];
  pages.push(coverPage(data));
  pages.push(pageBreak() + indexPage(data));
  for (const svc of data.services) {
    pages.push(pageBreak() + servicePage(svc, data.services.length));
  }
  return `<?xml version="1.0" encoding="UTF-8"?>
<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:xlink="http://www.w3.org/1999/xlink" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0" office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.text">
<office:font-face-decls>
<style:font-face style:name="Liberation Sans" svg:font-family="'Liberation Sans'"/>
<style:font-face style:name="Liberation Serif" svg:font-family="'Liberation Serif'"/>
<style:font-face style:name="Liberation Mono" svg:font-family="'Liberation Mono'"/>
</office:font-face-decls>
<office:styles>${STYLES}</office:styles>
<office:automatic-styles>${PAGE_STYLE}${TABLE_STYLES}${EXTRA_STYLES}</office:automatic-styles>
<office:master-styles><style:master-page style:name="Standard" style:page-layout-name="pmLandscape"/></office:master-styles>
<office:body><office:text>${pages.join('')}</office:text></office:body>
</office:document>`;
}

function main() {
  const data = loadFlowData();
  if (data.services.length !== 50) throw new Error(`expected 50 services, got ${data.services.length}`);
  const xml = buildDocument(data);
  fs.mkdirSync(OUT_DIR, { recursive: true });
  fs.writeFileSync(FODT, xml, 'utf8');
  const profile = process.env.LO_PROFILE || 'file:///tmp/wk/lo_profile';
  execFileSync('libreoffice', [
    '--headless', '--norestore', `-env:UserInstallation=${profile}`,
    '--convert-to', 'pdf', '--outdir', OUT_DIR, FODT,
  ], { stdio: 'pipe' });
  console.log(`wrote ${path.relative(ROOT, FODT)} and ${path.relative(ROOT, PDF)}`);
  console.log(`services ${data.services.length}, edges ${data.edges}`);
}

main();
