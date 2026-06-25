/**
 * Texas LPC Hours Log — Weekly Summary builder
 * -------------------------------------------------------------------------
 * Reads the "Log" tab, groups entries into Sun–Sat weeks, and writes one
 * signable block per week into a single "Weekly Summary" tab:
 *
 *   [styled header row]
 *   [that week's daily rows]
 *   [ "Weekly Total ..." label row ]
 *   [ subtotal value row  =SUM(INDIRECT("D{firstDataRow}:D"&(ROW()-2))) ]
 *   [ Supervisor Signature(s) block: line, labels, printed name auto-filled ]
 *
 * Freeze behaviour (append-only):
 *   - Blocks up to & including the latest SIGNED week are never touched.
 *   - Everything after the latest signed week (most-recent-unsigned + new
 *     weeks) is deleted and regenerated each run, so it stays current until
 *     it is signed.
 *   - "Signed" = the signature OR date cell in a block is non-empty.
 *
 * SETUP: Extensions ▸ Apps Script ▸ paste this file ▸ Save ▸ reload the sheet.
 * Then use the "LPC Tools ▸ Rebuild Weekly Summary" menu.
 * -------------------------------------------------------------------------
 */

const CONFIG = {
  LOG_SHEET_NAME: 'Log',
  SUMMARY_SHEET_NAME: 'Weekly Summary',

  WEEK_START_DAY: 0,            // 0 = Sunday ... 6 = Saturday
  HEADER_LABEL: 'Date',        // text in column A of the Log header row

  // 1-based columns (same layout in Log and Summary): A..G
  COL: { DATE: 1, AGENCY: 2, ACTIVITY: 3, EXP: 4, DCCC: 5, INDSUP: 6, GRPSUP: 7 },

  // Where the supervisor fills things in, in the signature block:
  PRINTED_NAME_COL: 1,         // A
  SIG_COL: 3,                  // C  (Supervisor Signature)
  DATE_COL: 6,                 // F  (Date)

  SPACER_ROWS: 2,              // blank rows between week blocks

  COLORS: {
    HEADER_BG: '#4472C4', HEADER_FG: '#FFFFFF',
    BAND_A: '#D9E1F2', BAND_B: '#FFFFFF',
    SUBTOTAL_BG: '#DDEBF7'
  }
};

const HEADERS = [
  'Date', 'Agency/Supervisor Name', 'Activities',
  'Experience Hours', 'Direct Client Counseling Hours',
  'Individual Supervision Hours', 'Group Supervision Hours'
];

const SUBTOTAL_LABELS = [
  'Weekly Total Experience Hours',
  'Weekly Total Direct Client Counseling Hours',
  'Weekly Total Individual Supervision Hours',
  'Weekly Total Group Supervision Hours'
];

const TITLE_TEXT = 'Supervisor Signature(s)';
const PRINTED_NAME_LABEL = 'Supervisor Printed Name';

/* --------------------------------------------------------------------- */
/* Menu                                                                  */
/* --------------------------------------------------------------------- */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('LPC Tools')
    .addItem('Rebuild Weekly Summary', 'buildWeeklySummary')
    .addItem('Find Unreadable Dates', 'listUnreadableDates')
    .addToUi();
}

/* --------------------------------------------------------------------- */
/* Main                                                                  */
/* --------------------------------------------------------------------- */
function buildWeeklySummary() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone();
  const ui = SpreadsheetApp.getUi();

  const logSheet = ss.getSheetByName(CONFIG.LOG_SHEET_NAME);
  if (!logSheet) {
    ui.alert('Could not find a tab named "' + CONFIG.LOG_SHEET_NAME + '".');
    return;
  }

  // 1. Read & group the Log.
  let grouped;
  try {
    grouped = readLog(logSheet, tz);
  } catch (e) {
    ui.alert(String(e.message || e));
    return;
  }
  const weeks = [...grouped.weeks.values()].sort((a, b) => a.start - b.start);
  if (weeks.length === 0) {
    ui.alert('No dated rows found in "' + CONFIG.LOG_SHEET_NAME + '".');
    return;
  }

  // 2. Find / create the Summary tab.
  let sum = ss.getSheetByName(CONFIG.SUMMARY_SHEET_NAME);
  if (!sum) sum = ss.insertSheet(CONFIG.SUMMARY_SHEET_NAME);

  // 3. Scan existing blocks for signed status.
  const existing = scanBlocks(sum);
  let lastSigned = null;
  existing.forEach(b => {
    if (b.signed && b.weekStart) {
      if (!lastSigned || b.weekStart > lastSigned) lastSigned = b.weekStart;
    }
  });

  // 4. Decide what to keep vs regenerate.
  let appendStart;
  let frozenCount = 0;
  if (!lastSigned) {
    sum.clear();
    try { sum.getRange(1, 1, Math.max(sum.getMaxRows(), 1), 7).breakApart(); } catch (e) {}
    appendStart = 1;
  } else {
    const kept = existing.filter(b => b.weekStart && b.weekStart.getTime() <= lastSigned.getTime());
    frozenCount = kept.length;
    const keepUntil = kept.reduce((m, b) => Math.max(m, b.endRow), 0);
    const lastRow = sum.getLastRow();
    if (lastRow > keepUntil) sum.deleteRows(keepUntil + 1, lastRow - keepUntil);
    appendStart = keepUntil + 1;
  }

  // Weeks needing a (re)write = those strictly after the last signed week (or all).
  const toWrite = weeks.filter(w => !lastSigned || w.start.getTime() > lastSigned.getTime());

  // 5. Build all output rows, write once, then format.
  const out = [];
  const blocks = [];
  let row = appendStart;
  toWrite.forEach(w => {
    const built = buildBlock(w, row);
    built.values.forEach(r => out.push(r));
    blocks.push({ start: row, k: w.entries.length });
    row += built.values.length;
  });

  if (out.length) {
    sum.getRange(appendStart, 1, out.length, 7).setValues(out);
    blocks.forEach(b => formatBlock(sum, b.start, b.k));
    layoutColumns(sum);
  }

  // 6. Report.
  ss.toast(
    'Weeks written/refreshed: ' + toWrite.length +
    '   •   Frozen (signed region): ' + frozenCount +
    (grouped.skipped ? '   •   Rows skipped (unreadable date): ' + grouped.skipped : ''),
    'Weekly Summary', 8);
}

/* --------------------------------------------------------------------- */
/* Read & group the Log                                                  */
/* --------------------------------------------------------------------- */
function readLog(sheet, tz) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 1) return { weeks: new Map(), skipped: 0 };
  const vals = sheet.getRange(1, 1, lastRow, 7).getValues();

  let h = -1;
  for (let i = 0; i < vals.length; i++) {
    if (String(vals[i][0]).trim() === CONFIG.HEADER_LABEL) { h = i; break; }
  }
  if (h < 0) {
    throw new Error('Header row (column A = "' + CONFIG.HEADER_LABEL +
      '") not found in the "' + CONFIG.LOG_SHEET_NAME + '" tab.');
  }

  // Ignore everything below the last real dated row (footer notes / signature block).
  let lastDateIdx = h;
  for (let i = h + 1; i < vals.length; i++) {
    if (asDate(vals[i][0])) lastDateIdx = i;
  }

  const weeks = new Map();
  let skipped = 0;

  for (let i = h + 1; i <= lastDateIdx; i++) {
    const v = vals[i];
    const d = asDate(v[0]);
    if (!d) {
      if (String(v[0]).trim() !== '') skipped++;
      continue;
    }
    const ws = weekStart(d);
    const key = Utilities.formatDate(ws, tz, 'yyyy-MM-dd');
    if (!weeks.has(key)) weeks.set(key, { start: ws, entries: [] });
    weeks.get(key).entries.push({
      date: d,
      agency: v[1],
      activity: v[2],
      exp: numOrBlank(v[3]),
      dccc: numOrBlank(v[4]),
      indsup: numOrBlank(v[5]),
      grpsup: numOrBlank(v[6])
    });
  }

  weeks.forEach(w => w.entries.sort((a, b) => a.date - b.date));
  return { weeks, skipped };
}

/* --------------------------------------------------------------------- */
/* Build one week's block of rows                                        */
/* --------------------------------------------------------------------- */
function buildBlock(week, startRow) {
  const rows = [];

  // header
  rows.push(HEADERS.slice());

  // daily rows
  week.entries.forEach(e => rows.push([
    e.date, e.agency, e.activity, e.exp, e.dccc, e.indsup, e.grpsup
  ]));

  // subtotal label row (D..G)
  rows.push(['', '', '', SUBTOTAL_LABELS[0], SUBTOTAL_LABELS[1], SUBTOTAL_LABELS[2], SUBTOTAL_LABELS[3]]);

  // subtotal value row — first data row is startRow + 1
  const fdr = startRow + 1;
  const f = (col) => '=SUM(INDIRECT("' + col + fdr + ':' + col + '"&(ROW()-2)))';
  rows.push(['', '', '', f('D'), f('E'), f('F'), f('G')]);

  // signature block
  rows.push(blank());                                   // blank
  rows.push([TITLE_TEXT, '', '', '', '', '', '']);      // title
  rows.push(blank());                                   // blank
  rows.push(blank());                                   // signing line (border added in formatBlock)

  const lbl = blank();                                  // labels
  lbl[CONFIG.PRINTED_NAME_COL - 1] = PRINTED_NAME_LABEL;
  lbl[CONFIG.SIG_COL - 1] = 'Supervisor Signature';
  lbl[CONFIG.DATE_COL - 1] = 'Date';
  rows.push(lbl);

  rows.push(blank());                                   // printed name / signature / date all blank

  for (let s = 0; s < CONFIG.SPACER_ROWS; s++) rows.push(blank());

  return { values: rows };
}

function blank() { return ['', '', '', '', '', '', '']; }

/* --------------------------------------------------------------------- */
/* Scan existing Summary blocks                                          */
/* --------------------------------------------------------------------- */
function scanBlocks(sheet) {
  const lr = sheet.getLastRow();
  if (lr < 1) return [];
  const vals = sheet.getRange(1, 1, lr, 7).getValues();

  const blocks = [];
  let i = 0;
  while (i < vals.length) {
    if (String(vals[i][0]).trim() === CONFIG.HEADER_LABEL) {
      const headerRow = i + 1;                          // 1-based
      const fd = asDate(vals[i + 1] ? vals[i + 1][0] : null);

      let j = i + 1;
      while (j < vals.length && String(vals[j][0]).trim() !== CONFIG.HEADER_LABEL) j++;
      const endRow = j;                                 // 1-based last row of this block

      let signed = false;
      for (let r = i + 1; r < j; r++) {
        if (String(vals[r][0]).trim() === PRINTED_NAME_LABEL) {
          const vr = r + 1;
          if (vr < vals.length) {
            const sig = vals[vr][CONFIG.SIG_COL - 1];
            const dt = vals[vr][CONFIG.DATE_COL - 1];
            const sigEmpty = (sig === '' || sig === null || String(sig).trim() === '');
            const dtEmpty = (dt === '' || dt === null || String(dt).trim() === '');
            signed = !(sigEmpty && dtEmpty);
          }
          break;
        }
      }

      blocks.push({ headerRow, endRow, weekStart: fd ? weekStart(fd) : null, signed });
      i = j;
    } else {
      i++;
    }
  }
  return blocks;
}

/* --------------------------------------------------------------------- */
/* Formatting                                                            */
/* --------------------------------------------------------------------- */
function formatBlock(sheet, S, k) {
  const C = CONFIG.COLORS;

  // header
  const hdr = sheet.getRange(S, 1, 1, 7);
  hdr.setBackground(C.HEADER_BG).setFontColor(C.HEADER_FG).setFontWeight('bold')
     .setWrap(true).setVerticalAlignment('middle').setHorizontalAlignment('center')
     .setBorder(true, true, true, true, true, true);

  // daily rows
  if (k > 0) {
    const data = sheet.getRange(S + 1, 1, k, 7);
    data.setBorder(true, true, true, true, true, true, '#BFBFBF', SpreadsheetApp.BorderStyle.SOLID);
    for (let r = 0; r < k; r++) {
      sheet.getRange(S + 1 + r, 1, 1, 7).setBackground(r % 2 ? C.BAND_B : C.BAND_A);
    }
    sheet.getRange(S + 1, CONFIG.COL.DATE, k, 1).setNumberFormat('M/d/yyyy');
    sheet.getRange(S + 1, 4, k, 4).setHorizontalAlignment('center');
  }

  // subtotal label + value (D..G)
  const subLabel = S + k + 1;
  const subVal = S + k + 2;
  sheet.getRange(subLabel, 4, 1, 4)
       .setBackground(C.SUBTOTAL_BG).setFontWeight('bold').setWrap(true)
       .setHorizontalAlignment('center').setVerticalAlignment('middle')
       .setBorder(true, true, true, true, true, true);
  sheet.getRange(subVal, 4, 1, 4)
       .setFontWeight('bold').setHorizontalAlignment('center')
       .setBorder(true, true, true, true, true, true);

  // signature block
  const title = S + k + 4;
  sheet.getRange(title, 1, 1, 7).merge();
  sheet.getRange(title, 1).setFontWeight('bold').setHorizontalAlignment('center').setFontSize(11);

  const line = S + k + 6;
  sheet.getRange(line, 1, 1, 7)
       .setBorder(null, null, true, null, null, null, '#000000', SpreadsheetApp.BorderStyle.SOLID);

  const labels = S + k + 7;
  sheet.getRange(labels, 1, 1, 7).setFontWeight('bold').setFontColor('#555555').setFontSize(9);

  const sigVal = S + k + 8;
  sheet.getRange(sigVal, 1, 1, 7).setFontStyle('italic');
}

function layoutColumns(sheet) {
  const widths = [110, 300, 300, 90, 120, 120, 120];
  widths.forEach((w, i) => sheet.setColumnWidth(i + 1, w));
}

/* --------------------------------------------------------------------- */
/* Helpers                                                               */
/* --------------------------------------------------------------------- */
function asDate(v) {
  if (v instanceof Date && !isNaN(v.getTime())) return v;
  if (typeof v === 'string' && v.trim() !== '') {
    const d = new Date(v);
    if (!isNaN(d.getTime())) return d;
  }
  return null;
}

function weekStart(d) {
  const x = new Date(d.getFullYear(), d.getMonth(), d.getDate());
  const diff = (x.getDay() - CONFIG.WEEK_START_DAY + 7) % 7;
  x.setDate(x.getDate() - diff);
  return x;
}

function numOrBlank(v) {
  if (v === '' || v === null || v === undefined) return '';
  const n = Number(v);
  return isNaN(n) ? v : n;
}

/* --------------------------------------------------------------------- */
/* Diagnostic: list Log rows whose column-A date can't be read           */
/* --------------------------------------------------------------------- */
function listUnreadableDates() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  const sheet = ss.getSheetByName(CONFIG.LOG_SHEET_NAME);
  if (!sheet) { ui.alert('No tab named "' + CONFIG.LOG_SHEET_NAME + '".'); return; }

  const lastRow = sheet.getLastRow();
  const vals = sheet.getRange(1, 1, lastRow, 7).getValues();

  let h = -1;
  for (let i = 0; i < vals.length; i++) {
    if (String(vals[i][0]).trim() === CONFIG.HEADER_LABEL) { h = i; break; }
  }
  if (h < 0) { ui.alert('Header row not found in "' + CONFIG.LOG_SHEET_NAME + '".'); return; }

  const hits = [];
  for (let i = h + 1; i < vals.length; i++) {
    const a = vals[i][0];
    if (String(a).trim() === '') continue;   // truly blank → not counted
    if (asDate(a)) continue;                  // reads as a date → fine
    const activity = String(vals[i][2] || '').slice(0, 40);
    hits.push('Row ' + (i + 1) + ':  A="' + String(a) + '"   (' + activity + ')');
  }

  if (hits.length === 0) { ui.alert('No unreadable dates found.'); return; }
  Logger.log(hits.join('\n'));
  ui.alert('Unreadable dates (' + hits.length + '):\n\n' + hits.join('\n'));
}
