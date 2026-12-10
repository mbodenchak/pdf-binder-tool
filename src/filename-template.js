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
  if (already.type !== 'Review' && already.prefix === normalized) return already.type === 'Undated' ? '[undated]' : already.prefix;
  // Legacy MM-DD-YYYY strings are unambiguous with the four-digit year last.
  const legacy = normalized.match(/^(\d{1,2})[-.](\d{1,2})[-.](\d{4})$/);
  const key = indexDateKey(legacy ? `${legacy[1]}/${legacy[2]}/${legacy[3]}` : normalized);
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

export function renderFilenameTemplateRaw(template, context) {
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
