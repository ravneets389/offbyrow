// Show a value roughly the way its cell does. Not a full Excel formatter: currency, percent, decimals, grouping, dates, durations.
export function formatValue(v, fmt = null) {
  if (v === null || v === undefined || v === '') return 'blank';
  if (typeof v === 'object') return v.error ?? String(v);
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  if (typeof v !== 'number') return String(v);
  const f = String(fmt ?? '').split(';')[0];
  // "bare" is the pattern alone: no quoted text, escapes, colours, conditions or locale tags.
  const bare = f.replace(/"[^"]*"|\\.|_.|\*.|\[(?!h+\]|m+\]|s+\])[^\]]*\]/gi, '');
  const neg = v < 0 ? '−' : '', abs = Math.abs(v);
  if (/\[(h+|m+|s+)\]/i.test(bare)) return neg + duration(abs, bare);
  if (/[ymdhs]/i.test(bare) && !/[#0?]/.test(bare)) return date(v, bare);
  const d = decimals(bare);
  if (bare.includes('%')) return `${neg}${(abs * 100).toLocaleString('en-US', { maximumFractionDigits: Math.max(d ?? 1, 0) })}%`;
  const digits = Math.min(d ?? (abs >= 1000 || Number.isInteger(v) ? 0 : abs >= 1 ? 2 : 4), 6);
  const { before, after } = affixes(f);
  const indian = /[₹₨]|\bINR\b|\bRs\b/.test(before + after) || /##\\?,##\\?,##/.test(f);
  // A rounded value must not look like zero, or like no change, when it is neither.
  const body = abs.toLocaleString(indian ? 'en-IN' : 'en-US', { minimumFractionDigits: Math.min(d ?? 0, 6), maximumFractionDigits: digits });
  return neg + before + body + after;
}
/** Currency or unit text printed before and after the digits. */
function affixes(f) {
  const text = (s) => {
    let out = '';
    for (const m of s.matchAll(/"([^"]*)"|\[\$([^\]-]*)(?:-[^\]]*)?\]|\\(.)|([$€£¥₹₨₦৳₱₫₩฿ ])/gu)) out += m[1] ?? m[2] ?? m[3] ?? m[4] ?? '';
    return out.replace(/\s+/g, ' ');
  };
  // Blank out brackets and quoted text (same length) so digits inside them are not taken for the number itself.
  const mask = f.replace(/"[^"]*"|\[[^\]]*\]|\\./g, (m) => ' '.repeat(m.length));
  const i = mask.search(/[#0?]/), j = Math.max(mask.lastIndexOf('0'), mask.lastIndexOf('#'), mask.lastIndexOf('?'));
  if (i < 0) return { before: '', after: '' };
  let before = text(f.slice(0, i)).trimStart(), after = text(f.slice(j + 1)).trimEnd();
  if (/^[A-Za-z]{2,}$/.test(before)) before += ' ';
  if (/^[A-Za-z]{3,}$/.test(after)) after = ' ' + after;
  return { before: before.length > 8 ? '' : before, after: after.length > 12 ? '' : after };
}
const decimals = (f) => { const m = /[0#?]\.([0#?]+)/.exec(f); return m ? m[1].length : /[0#]/.test(f) ? 0 : null; };
const two = (n) => String(n).padStart(2, '0');
function duration(days, bare) {
  const s = Math.round(days * 86400);
  if (/\[h/i.test(bare)) return `${Math.floor(s / 3600)}:${two(Math.floor(s / 60) % 60)}${/s/i.test(bare) ? ':' + two(s % 60) : ''}`;
  if (/\[m/i.test(bare)) return `${Math.floor(s / 60)}:${two(s % 60)}`;
  return `${s} s`;
}
function date(serial, bare) {
  const s = Math.round((serial - Math.floor(serial)) * 86400), clock = `${Math.floor(s / 3600)}:${two(Math.floor(s / 60) % 60)}`;
  if (!/[yd]/i.test(bare) && /[hs]/i.test(bare)) return clock;
  const t = new Date(Date.UTC(1899, 11, 30) + Math.floor(serial) * 864e5);
  if (Number.isNaN(t.getTime()) || serial < 1) return String(serial);
  const day = t.toLocaleDateString('en-GB', { day: 'numeric', month: 'short', year: 'numeric', timeZone: 'UTC' });
  return /h/i.test(bare) ? `${day} ${clock}` : day;
}
export function formatPct(p) {
  if (p === null || !Number.isFinite(p)) return '';
  const x = Math.abs(p * 100);
  return `${p < 0 ? '−' : '+'}${x >= 100 ? Math.round(x).toLocaleString('en-US') : x >= 10 ? x.toFixed(0) : x >= 0.1 ? x.toFixed(1) : x > 0 ? '<0.1' : '0'}%`;
}
