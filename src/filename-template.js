import {normalizeEmailRecord} from './email-metadata.js';
import { parsePrepFilename } from './manifest-engine.js';
import { indexDateKey } from './build-reconciliation.js';

const pad = n => String(n).padStart(2, '0');
const yy = n => String(n).slice(-2);

// Convert index display dates to the exact prefixes recognized by prepIndex.
// Return null for unsupported/invalid dates rather than guessing the century,
// rolling invalid dates forward, or inventing missing month/day information.
export function filenameDatePrefix(value) {
  const raw = String(value ?? '').trim();
  if (!raw) return '';
  const normalized = raw.replace(/[\u2010-\u2015\u2212]/g, '-');
  const already = parsePrepFilename(`${normalized} Record.pdf`);
  // Accepted input prefixes may not be canonical (e.g. 26.4.8 or 2026-2027).
  // Convert their display date back to the standardized prefix below.
  const display = already.type !== 'Review' && already.prefix === normalized ? already.display : normalized;
  // Legacy MM-DD-YYYY strings are unambiguous with the four-digit year last.
  const legacy = normalized.match(/^(\d{1,2})[-.](\d{1,2})[-.](\d{4})$/);
  const key = indexDateKey(legacy ? `${legacy[1]}/${legacy[2]}/${legacy[3]}` : display);
  if (!key) return null;
  if (key === 'undated') return '[undated]';
  const [kind, parts] = key.split(':');
  const [y, m, d] = parts.split('-').map(Number);
  if (kind === 'year') return String(y);
  // The existing two-digit filename parser assumes 2000–2099.
  if (y < 2000 || y > 2099) return null;
  if (kind === 'day') return `${yy(y)}.${pad(m)}.${pad(d)}`;
  if (kind === 'month') return `${yy(y)}.${pad(m)}`;
  if (kind === 'range' && m === y + 1) return `${yy(y)}-${yy(m)}`;
  return null;
}

export function renderFilenameTemplateRaw(template, rawContext) {
  const context=normalizeEmailRecord(rawContext);
  const source = String(template || '').trim() || '{order:02} - {description}.pdf';
  let rendered = source.replace(/\{([^}]+)\}/g, (_, tokenText) => {
    const [token, format] = String(tokenText).split(':');
    const key = token.trim();
    let value = context[key] ?? '';
    if (key === 'date') value = filenameDatePrefix(value) ?? value;
    if (key === 'order' && format && /^0?\d+$/.test(format)) {
      const width = Number(format.replace(/^0/, '')) || Number(format);
      value = String(value).padStart(width, '0');
    }
    return String(value);
  });
  rendered = rendered.replace(/\s+/g, ' ').trim();
  if (!rendered.toLowerCase().endsWith('.pdf')) rendered += '.pdf';
  return rendered;
}

export const SAFE_FILENAME_MAX_LENGTH = 120;
export const WINDOWS_RESERVED_BASENAMES = /^(?:CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])$/i;
export const RECORD_FILENAME_TEMPLATE = '{date} {description}.pdf';

export function sanitizePdfFilename(value, maxLength = SAFE_FILENAME_MAX_LENGTH) {
  let raw = String(value || 'section.pdf').normalize('NFC');
  raw = raw.replace(/\.pdf$/i, '');

  let base = raw
    .replace(/(\d):(?=\d)/g, '$1-')
    .replace(/(\d)\/(?=\d)/g, '$1-')
    .replace(/[:/\\]/g, ' - ')
    .replace(/[<>|*\x00-\x1F]/g, '-')
    .replace(/["?]/g, '')
    .replace(/-{2,}/g, '-')
    .replace(/\s+/g, ' ')
    .replace(/\s+-\s+/g, ' - ')
    .trim()
    .replace(/[. -]+$/g, '');

  if (!base || base === '.' || base === '..') base = 'section';
  if (WINDOWS_RESERVED_BASENAMES.test(base)) base = `_${base}`;

  const extension = '.pdf';
  const maxBaseLength = Math.max(1, maxLength - extension.length);
  if ([...base].length > maxBaseLength) {
    const chars = [...base].slice(0, maxBaseLength).join('');
    const lastSpace = chars.lastIndexOf(' ');
    base = lastSpace >= Math.floor(maxBaseLength * 0.72) ? chars.slice(0, lastSpace) : chars;
    base = base.trim().replace(/[. -]+$/g, '');
  }

  if (!base) base = 'section';
  if (WINDOWS_RESERVED_BASENAMES.test(base)) base = `_${base}`;
  return `${base}${extension}`;
}

// Encode index punctuation reversibly before applying the ordinary safety rules.
// Keep this scoped to extracted records, not binder or volume output names.
export function sanitizeRecordFilename(value, maxLength = SAFE_FILENAME_MAX_LENGTH) {
  return sanitizePdfFilename(String(value ?? '').replace(/\//g, '_').replace(/:/g, '^'), maxLength);
}

export const RECORD_FILENAME_LIMITS = [120, 160, 200];
export function recordFilenameLimit(value) {
  return RECORD_FILENAME_LIMITS.includes(Number(value)) ? Number(value) : SAFE_FILENAME_MAX_LENGTH;
}
export function recordFilenameDetails(raw, maxLength = SAFE_FILENAME_MAX_LENGTH) {
  const limit=recordFilenameLimit(maxLength);
  const full=sanitizeRecordFilename(raw,Infinity);
  const filename=sanitizeRecordFilename(raw,limit);
  return {filename,limit,truncated:[...full].length>limit,fullLength:[...full].length};
}
export function renderRecordFilenameDetails(template,context,maxLength=SAFE_FILENAME_MAX_LENGTH){
  return recordFilenameDetails(renderFilenameTemplateRaw(template,context),maxLength);
}
export function renderRecordFilename(template, context, maxLength = SAFE_FILENAME_MAX_LENGTH) {
  return renderRecordFilenameDetails(template,context,maxLength).filename;
}

// An index-derived placeholder is not an original source filename. Let the
// template generate it, and keep subsequent metadata edits live.
export function splitRecoveryFilenameFields(record) {
  return record.recovered || !record.filename
    ? {filename: undefined, filenameLocked: false}
    : {filename: record.filename, filenameLocked: true};
}
