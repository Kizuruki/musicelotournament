// Cloudflare Pages Function: POST /api/sheet
//
// Writes the current rankings live to a Google Sheet, authenticated as a
// Google service account (a "bot" identity you share the sheet with as an
// Editor — see README.md for full setup steps). No user OAuth flow needed.

function checkAuth(request, env) {
  const expected = env.AUTH_TOKEN;
  if (!expected) return true;
  const header = request.headers.get('Authorization') || '';
  const token = header.startsWith('Bearer ') ? header.slice(7) : '';
  return token === expected;
}

function b64url(bytes) {
  let str;
  if (typeof bytes === 'string') str = btoa(bytes);
  else str = btoa(String.fromCharCode(...new Uint8Array(bytes)));
  return str.replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
}

async function getAccessToken(env) {
  const now = Math.floor(Date.now() / 1000);
  const header = { alg: 'RS256', typ: 'JWT' };
  const claim = {
    iss: env.GOOGLE_SERVICE_ACCOUNT_EMAIL,
    scope: 'https://www.googleapis.com/auth/spreadsheets',
    aud: 'https://oauth2.googleapis.com/token',
    exp: now + 3600,
    iat: now
  };
  const enc = (obj) => b64url(JSON.stringify(obj));
  const unsigned = `${enc(header)}.${enc(claim)}`;

  // The private key comes from the downloaded service-account JSON's
  // "private_key" field. Cloudflare env vars are single-line, so paste it
  // with literal \n sequences (as the JSON file already has them) — this
  // code converts those back into real newlines before parsing.
  const pemKey = env.GOOGLE_PRIVATE_KEY.replace(/\\n/g, '\n');
  const pemBody = pemKey
    .replace('-----BEGIN PRIVATE KEY-----', '')
    .replace('-----END PRIVATE KEY-----', '')
    .replace(/\s/g, '');
  const binaryDer = Uint8Array.from(atob(pemBody), c => c.charCodeAt(0));

  const key = await crypto.subtle.importKey(
    'pkcs8',
    binaryDer.buffer,
    { name: 'RSASSA-PKCS1-v1_5', hash: 'SHA-256' },
    false,
    ['sign']
  );

  const sigBuf = await crypto.subtle.sign(
    'RSASSA-PKCS1-v1_5',
    key,
    new TextEncoder().encode(unsigned)
  );
  const jwt = `${unsigned}.${b64url(sigBuf)}`;

  const res = await fetch('https://oauth2.googleapis.com/token', {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: `grant_type=${encodeURIComponent('urn:ietf:params:oauth:grant-type:jwt-bearer')}&assertion=${jwt}`
  });
  const data = await res.json();
  if (!data.access_token) throw new Error('Google token exchange failed: ' + JSON.stringify(data));
  return data.access_token;
}

export async function onRequestPost({ request, env }) {
  if (!checkAuth(request, env)) {
    return new Response('Unauthorized', { status: 401 });
  }
  if (!env.GOOGLE_SERVICE_ACCOUNT_EMAIL || !env.GOOGLE_PRIVATE_KEY || !env.GOOGLE_SHEET_ID) {
    return new Response('Google Sheets not configured', { status: 404 });
  }

  let body;
  try { body = await request.json(); } catch (e) { return new Response('Invalid JSON body', { status: 400 }); }
  const rows = body.rows;
  if (!Array.isArray(rows)) return new Response('Missing rows array', { status: 400 });

  let accessToken;
  try {
    accessToken = await getAccessToken(env);
  } catch (e) {
    return new Response('Auth error: ' + e.message, { status: 502 });
  }

  const sheetName = env.GOOGLE_SHEET_NAME || 'Sheet1';
  const api = `https://sheets.googleapis.com/v4/spreadsheets/${env.GOOGLE_SHEET_ID}`;
  const authHeaders = { 'Authorization': `Bearer ${accessToken}`, 'Content-Type': 'application/json' };

  // 1. Look up the tab's numeric id, size and existing conditional formats
  const metaRes = await fetch(
    `${api}?fields=${encodeURIComponent('sheets(properties(sheetId,title,gridProperties(rowCount,columnCount)),conditionalFormats)')}`,
    { headers: authHeaders }
  );
  if (!metaRes.ok) return new Response('Sheets API error: ' + await metaRes.text(), { status: 502 });
  const meta = await metaRes.json();
  const tab = (meta.sheets || []).find(s => s.properties.title === sheetName);
  if (!tab) return new Response(`No tab named "${sheetName}" in the sheet`, { status: 502 });

  // 2. Write the header + one row per song (USER_ENTERED so IMAGE/HYPERLINK work)
  const lastRow = rows.length + 1; // +1 for header row
  const values = [SHEET_HEADER, ...rows.map(songRow)];
  const writeRes = await fetch(
    `${api}/values/${encodeURIComponent(`${sheetName}!A1:I${lastRow}`)}?valueInputOption=USER_ENTERED`,
    { method: 'PUT', headers: authHeaders, body: JSON.stringify({ values }) }
  );
  if (!writeRes.ok) return new Response('Sheets API error: ' + await writeRes.text(), { status: 502 });

  // 3. Apply the layout. If this fails the data is still saved, so report it but don't error.
  const formatRes = await fetch(`${api}:batchUpdate`, {
    method: 'POST',
    headers: authHeaders,
    body: JSON.stringify({ requests: formatRequests(tab, lastRow) })
  });
  const formatError = formatRes.ok ? null : await formatRes.text();

  // 4. Rebuild the "Top Artists" tab. Like the layout, a failure here doesn't lose the song data.
  let artistsError = null;
  try { artistsError = await syncArtistsTab(api, authHeaders, meta, rows); }
  catch (e) { artistsError = String(e && e.message || e); }

  // 5. Rebuild the "Stats" tab the same way.
  let statsError = null;
  try { statsError = await syncStatsTab(api, authHeaders, meta, rows); }
  catch (e) { statsError = String(e && e.message || e); }

  return new Response(JSON.stringify({ ok: true, rows: rows.length, formatError, artistsError, statsError }), {
    headers: { 'Content-Type': 'application/json' }
  });
}

// ─────────────────────────────────────────────────────────────────────────────
// SHEET LAYOUT
// ─────────────────────────────────────────────────────────────────────────────
// Row height in pixels. 42 ≈ 22 songs per laptop screen.
// 48 = roomier, bigger thumbnails (~19 songs); 36 = compact (~26 songs).
const ROW_HEIGHT = 42;

const SHEET_HEADER = ['#', '', 'Title', 'Artist', 'Elo', '±RD', 'MP', 'Status', 'Video ID'];

// Column widths in pixels, A..I. The thumbnail column is 16:9 to the row height.
const COLUMN_WIDTHS = [44, Math.round(ROW_HEIGHT * 16 / 9) + 6, 320, 170, 62, 52, 44, 112, 100];

const rgb = (hex) => ({
  red: parseInt(hex.slice(1, 3), 16) / 255,
  green: parseInt(hex.slice(3, 5), 16) / 255,
  blue: parseInt(hex.slice(5, 7), 16) / 255
});

// Text that starts with = + - @ would be read as a formula; a leading ' keeps it as text.
const asText = (v) => {
  const s = String(v ?? '');
  return /^[=+\-@]/.test(s) ? "'" + s : s;
};
// Inside a formula string, a " has to be written as ""
const q = (v) => String(v ?? '').replace(/"/g, '""');

function statusText(r) {
  if (r.prelim && !r.eliminated) return 'Prelim';
  if (!r.eliminated) return 'Alive';
  if (r.eliminatedStage === 0) return 'Out – Prelims';
  if (typeof r.eliminatedStage === 'number') return 'Out – Stage ' + r.eliminatedStage;
  return 'Out';
}

function songRow(r) {
  const id = /^[A-Za-z0-9_-]{6,20}$/.test(r.id || '') ? r.id : '';
  const url = r.url || (id ? `https://www.youtube.com/watch?v=${id}` : '');
  const thumb = id ? `=IMAGE("https://i.ytimg.com/vi/${id}/mqdefault.jpg", 1)` : '';
  const title = url ? `=HYPERLINK("${q(url)}", "${q(r.title)}")` : asText(r.title);
  return [r.rank, thumb, title, asText(r.channel), r.elo, r.rd, r.matchesPlayed, statusText(r), asText(r.id)];
}

function formatRequests(tab, lastRow) {
  const sheetId = tab.properties.sheetId;
  const rowCount = tab.properties.gridProperties.rowCount;
  const col = (c, extra = {}) => ({ sheetId, startRowIndex: 1, startColumnIndex: c, endColumnIndex: c + 1, ...extra });
  const body = { sheetId, startRowIndex: 1, startColumnIndex: 0, endColumnIndex: 9 };
  const cell = (range, fmt, fields) => ({ repeatCell: { range, cell: { userEnteredFormat: fmt }, fields } });

  const base = { verticalAlignment: 'MIDDLE', wrapStrategy: 'CLIP', textFormat: { fontFamily: 'Roboto', fontSize: 10, foregroundColor: rgb('#1f2937') } };
  const center = { ...base, horizontalAlignment: 'CENTER' };

  const requests = [
    // Freeze the header and the rank + thumbnail columns; hide gridlines for a cleaner look
    { updateSheetProperties: {
        properties: { sheetId, gridProperties: { frozenRowCount: 1, frozenColumnCount: 2, hideGridlines: true } },
        fields: 'gridProperties(frozenRowCount,frozenColumnCount,hideGridlines)' } },

    // Column widths, and hide the raw Video ID column
    ...COLUMN_WIDTHS.map((px, i) => ({ updateDimensionProperties: {
        range: { sheetId, dimension: 'COLUMNS', startIndex: i, endIndex: i + 1 },
        properties: { pixelSize: px, hiddenByUser: i === 8 }, fields: 'pixelSize,hiddenByUser' } })),

    // Row heights
    { updateDimensionProperties: { range: { sheetId, dimension: 'ROWS', startIndex: 0, endIndex: 1 },
        properties: { pixelSize: 34 }, fields: 'pixelSize' } },
    { updateDimensionProperties: { range: { sheetId, dimension: 'ROWS', startIndex: 1, endIndex: Math.max(rowCount, lastRow) },
        properties: { pixelSize: ROW_HEIGHT }, fields: 'pixelSize' } },

    // Header row: dark bar, white bold text
    cell({ sheetId, startRowIndex: 0, endRowIndex: 1, startColumnIndex: 0, endColumnIndex: 9 }, {
      backgroundColor: rgb('#111827'), verticalAlignment: 'MIDDLE', horizontalAlignment: 'CENTER',
      textFormat: { fontFamily: 'Roboto', fontSize: 10, bold: true, foregroundColor: rgb('#ffffff') }
    }, 'userEnteredFormat(backgroundColor,verticalAlignment,horizontalAlignment,textFormat)'),

    // Body defaults, then per-column styles
    cell(body, { ...base, backgroundColor: rgb('#ffffff') }, 'userEnteredFormat(backgroundColor,verticalAlignment,wrapStrategy,textFormat,horizontalAlignment,numberFormat)'),
    cell(col(0), { ...center, textFormat: { ...base.textFormat, bold: true, foregroundColor: rgb('#6b7280') } }, 'userEnteredFormat(horizontalAlignment,textFormat)'),
    cell(col(1), center, 'userEnteredFormat(horizontalAlignment)'),
    cell(col(2), { textFormat: { ...base.textFormat, fontSize: 11, bold: true, foregroundColor: rgb('#111827'), underline: false } }, 'userEnteredFormat.textFormat'),
    cell(col(3), { textFormat: { ...base.textFormat, foregroundColor: rgb('#6b7280') } }, 'userEnteredFormat.textFormat'),
    cell(col(4), { ...center, numberFormat: { type: 'NUMBER', pattern: '0.0' }, textFormat: { ...base.textFormat, bold: true } }, 'userEnteredFormat(horizontalAlignment,numberFormat,textFormat)'),
    cell(col(5), { ...center, numberFormat: { type: 'NUMBER', pattern: '"±"0' }, textFormat: { ...base.textFormat, foregroundColor: rgb('#6b7280') } }, 'userEnteredFormat(horizontalAlignment,numberFormat,textFormat)'),
    cell(col(6), { ...center, numberFormat: { type: 'NUMBER', pattern: '0' }, textFormat: { ...base.textFormat, foregroundColor: rgb('#6b7280') } }, 'userEnteredFormat(horizontalAlignment,numberFormat,textFormat)'),
    cell(col(7), { ...center, textFormat: { ...base.textFormat, fontSize: 9 } }, 'userEnteredFormat(horizontalAlignment,textFormat)'),
  ];

  // Clear leftover rows if the list got shorter
  if (rowCount > lastRow) {
    requests.push({ updateCells: { range: { sheetId, startRowIndex: lastRow, endRowIndex: rowCount, startColumnIndex: 0, endColumnIndex: 9 }, fields: 'userEnteredValue' } });
  }

  // Replace this tab's conditional formats (delete highest index first so indexes stay valid)
  const oldRules = (tab.conditionalFormats || []).length;
  for (let i = oldRules - 1; i >= 0; i--) requests.push({ deleteConditionalFormatRule: { sheetId, index: i } });

  const rule = (ranges, formula, format) => ({ ranges, booleanRule: {
    condition: { type: 'CUSTOM_FORMULA', values: [{ userEnteredValue: formula }] }, format } });
  const medal = (n, bg, fg) => rule([col(0)], `=$A2=${n}`, { backgroundColor: rgb(bg), textFormat: { bold: true, foregroundColor: rgb(fg) } });

  // Earlier rules win when two match the same cell
  const rules = [
    medal(1, '#fde68a', '#92400e'),   // gold
    medal(2, '#e5e7eb', '#374151'),   // silver
    medal(3, '#fed7aa', '#9a3412'),   // bronze
    // Status pill colours
    rule([col(7)], '=$H2="Alive"',  { backgroundColor: rgb('#dcfce7'), textFormat: { bold: true, foregroundColor: rgb('#166534') } }),
    rule([col(7)], '=$H2="Prelim"', { backgroundColor: rgb('#dbeafe'), textFormat: { bold: true, foregroundColor: rgb('#1e40af') } }),
    // Eliminated songs: greyed out across the row
    rule([body], '=LEFT($H2,3)="Out"', { backgroundColor: rgb('#f9fafb'), textFormat: { foregroundColor: rgb('#9ca3af') } }),
    // Elo heat: red (low) → white → green (high)
    { ranges: [col(4)], gradientRule: {
        minpoint: { type: 'MIN', color: rgb('#fecaca') },
        midpoint: { type: 'PERCENTILE', value: '50', color: rgb('#ffffff') },
        maxpoint: { type: 'MAX', color: rgb('#bbf7d0') } } },
    // Soft zebra stripes on the rest
    rule([body], '=ISEVEN(ROW())', { backgroundColor: rgb('#f5f7fa') }),
  ];
  rules.forEach((r, index) => requests.push({ addConditionalFormatRule: { rule: r, index } }));

  return requests;
}

// ─────────────────────────────────────────────────────────────────────────────
// TOP ARTISTS TAB
// ─────────────────────────────────────────────────────────────────────────────
const ARTIST_TAB = 'Top Artists';
const ARTIST_HEADER = ['#', '', 'Artist', 'Songs', 'Alive', 'Avg Elo', 'Best Elo', 'Score', 'Best song'];
const ARTIST_WIDTHS = [44, Math.round(ROW_HEIGHT * 16 / 9) + 6, 220, 58, 52, 70, 70, 70, 300];

// How each song adds to its artists' score:
//   - Elo is measured against your whole list: z = (Elo − median) / spread, where
//     spread is how many Elo points separate the middle half of your songs.
//     When Elo is tightly packed, a few points is a big z; when it's spread out,
//     the same points count for less. So the weighting adapts to your list.
//   - Each song then adds points on a curve that is never negative, so another
//     song can only ever help. Weak songs add almost nothing, a median song adds
//     1 point, and above that each step up in Elo adds steadily more. With a
//     median of 1002 and spread of 18: 970 = 0.04, 1000 = 0.9, 1020 = 3.1, 1040 = 6.2.
//   - Average Elo is not part of the score, so having lots of songs is never a penalty.
// Raise SCORE_STEEPNESS to favour a few great songs; lower it to favour having many.
const SCORE_STEEPNESS = 2;
const songPoints = (elo, median, spread) =>
  Math.log1p(Math.exp(((elo - median) / spread) * SCORE_STEEPNESS)) / Math.LN2;

function quantile(sorted, p) {
  if (!sorted.length) return 0;
  const i = (sorted.length - 1) * p, lo = Math.floor(i), hi = Math.ceil(i);
  return sorted[lo] + (sorted[hi] - sorted[lo]) * (i - lo);
}

function artistStats(rows) {
  const elos = rows.map(r => Number(r.elo)).filter(Number.isFinite).sort((a, b) => a - b);
  const median = quantile(elos, 0.5);
  let spread = (quantile(elos, 0.75) - quantile(elos, 0.25)) / 1.349; // ≈ one standard deviation
  if (!(spread > 0)) spread = 1;

  const byKey = new Map();
  for (const r of rows) {
    const elo = Number(r.elo);
    if (!Number.isFinite(elo)) continue;
    const names = [...new Set(String(r.channel || '').split(',').map(s => s.trim()).filter(Boolean))];
    const points = songPoints(elo, median, spread);
    for (const name of names) {
      const key = name.toLowerCase();
      let a = byKey.get(key);
      if (!a) { a = { name, songs: 0, alive: 0, eloSum: 0, score: 0, best: null, worst: null }; byKey.set(key, a); }
      a.songs++;
      if (!r.eliminated) a.alive++;
      a.eloSum += elo;
      a.score += points;
      if (!a.best || elo > Number(a.best.elo)) a.best = r;
      if (!a.worst || elo < Number(a.worst.elo)) a.worst = r;
    }
  }
  return [...byKey.values()].sort((a, b) =>
    b.score - a.score || b.songs - a.songs || a.name.localeCompare(b.name));
}

function artistRow(a, i) {
  const best = a.best || {};
  const id = /^[A-Za-z0-9_-]{6,20}$/.test(best.id || '') ? best.id : '';
  const thumb = id ? `=IMAGE("https://i.ytimg.com/vi/${id}/mqdefault.jpg", 1)` : '';
  return [i + 1, thumb, asText(a.name), a.songs, a.alive,
    round1(a.eloSum / a.songs), Number(best.elo), round1(a.score), songLink(best)];
}

const round1 = (n) => Math.round(n * 10) / 10;
function songLink(r) {
  const id = /^[A-Za-z0-9_-]{6,20}$/.test(r.id || '') ? r.id : '';
  const url = r.url || (id ? `https://www.youtube.com/watch?v=${id}` : '');
  return url ? `=HYPERLINK("${q(url)}", "${q(r.title)}")` : asText(r.title);
}

// Find a tab, or create it, and make sure it has enough rows and columns.
// Returns { tab } or { error }.
async function ensureTab(api, headers, meta, title, rowsNeeded, colsNeeded) {
  let tab = (meta.sheets || []).find(s => s.properties.title === title);
  const requests = [];
  if (!tab) {
    requests.push({ addSheet: { properties: { title, gridProperties: { rowCount: rowsNeeded + 50, columnCount: colsNeeded } } } });
  } else {
    const { sheetId, gridProperties: g } = tab.properties;
    if (g.rowCount < rowsNeeded) {
      requests.push({ appendDimension: { sheetId, dimension: 'ROWS', length: rowsNeeded - g.rowCount + 50 } });
      g.rowCount = rowsNeeded + 50;
    }
    if (g.columnCount < colsNeeded) {
      requests.push({ appendDimension: { sheetId, dimension: 'COLUMNS', length: colsNeeded - g.columnCount } });
      g.columnCount = colsNeeded;
    }
  }
  if (requests.length) {
    const r = await fetch(`${api}:batchUpdate`, { method: 'POST', headers, body: JSON.stringify({ requests }) });
    if (!r.ok) return { error: `Could not create/resize ${title} tab: ` + await r.text() };
    if (!tab) tab = { properties: (await r.json()).replies[0].addSheet.properties, conditionalFormats: [] };
  }
  return { tab };
}

async function syncArtistsTab(api, headers, meta, rows) {
  const artists = artistStats(rows);
  const lastRow = artists.length + 1;

  const { tab, error } = await ensureTab(api, headers, meta, ARTIST_TAB, lastRow, ARTIST_HEADER.length);
  if (error) return error;

  const values = [ARTIST_HEADER, ...artists.map(artistRow)];
  const range = `'${ARTIST_TAB}'!A1:I${lastRow}`;
  const w = await fetch(`${api}/values/${encodeURIComponent(range)}?valueInputOption=USER_ENTERED`,
    { method: 'PUT', headers, body: JSON.stringify({ values }) });
  if (!w.ok) return 'Could not write Top Artists: ' + await w.text();

  const f = await fetch(`${api}:batchUpdate`, { method: 'POST', headers,
    body: JSON.stringify({ requests: artistFormatRequests(tab, lastRow) }) });
  return f.ok ? null : 'Top Artists layout failed: ' + await f.text();
}

function artistFormatRequests(tab, lastRow) {
  const sheetId = tab.properties.sheetId;
  const rowCount = tab.properties.gridProperties.rowCount;
  const col = (c) => ({ sheetId, startRowIndex: 1, startColumnIndex: c, endColumnIndex: c + 1 });
  const body = { sheetId, startRowIndex: 1, startColumnIndex: 0, endColumnIndex: 9 };
  const cell = (range, fmt, fields) => ({ repeatCell: { range, cell: { userEnteredFormat: fmt }, fields } });
  const text = { fontFamily: 'Roboto', fontSize: 10, foregroundColor: rgb('#1f2937') };
  const base = { verticalAlignment: 'MIDDLE', wrapStrategy: 'CLIP', textFormat: text };
  const center = { ...base, horizontalAlignment: 'CENTER' };
  const grey = { ...text, foregroundColor: rgb('#6b7280') };

  const requests = [
    { updateSheetProperties: {
        properties: { sheetId, gridProperties: { frozenRowCount: 1, frozenColumnCount: 3, hideGridlines: true } },
        fields: 'gridProperties(frozenRowCount,frozenColumnCount,hideGridlines)' } },
    ...ARTIST_WIDTHS.map((px, i) => ({ updateDimensionProperties: {
        range: { sheetId, dimension: 'COLUMNS', startIndex: i, endIndex: i + 1 },
        properties: { pixelSize: px }, fields: 'pixelSize' } })),
    { updateDimensionProperties: { range: { sheetId, dimension: 'ROWS', startIndex: 0, endIndex: 1 },
        properties: { pixelSize: 34 }, fields: 'pixelSize' } },
    { updateDimensionProperties: { range: { sheetId, dimension: 'ROWS', startIndex: 1, endIndex: Math.max(rowCount, lastRow) },
        properties: { pixelSize: ROW_HEIGHT }, fields: 'pixelSize' } },
    cell({ sheetId, startRowIndex: 0, endRowIndex: 1, startColumnIndex: 0, endColumnIndex: 9 }, {
      backgroundColor: rgb('#111827'), verticalAlignment: 'MIDDLE', horizontalAlignment: 'CENTER',
      textFormat: { ...text, bold: true, foregroundColor: rgb('#ffffff') }
    }, 'userEnteredFormat(backgroundColor,verticalAlignment,horizontalAlignment,textFormat)'),
    cell(body, { ...base, backgroundColor: rgb('#ffffff') }, 'userEnteredFormat(backgroundColor,verticalAlignment,wrapStrategy,textFormat,horizontalAlignment,numberFormat)'),
    cell(col(0), { ...center, textFormat: { ...grey, bold: true } }, 'userEnteredFormat(horizontalAlignment,textFormat)'),
    cell(col(1), center, 'userEnteredFormat(horizontalAlignment)'),
    cell(col(2), { textFormat: { ...text, fontSize: 11, bold: true, foregroundColor: rgb('#111827') } }, 'userEnteredFormat.textFormat'),
    cell(col(3), { ...center, numberFormat: { type: 'NUMBER', pattern: '0' }, textFormat: { ...text, bold: true } }, 'userEnteredFormat(horizontalAlignment,numberFormat,textFormat)'),
    cell(col(4), { ...center, numberFormat: { type: 'NUMBER', pattern: '0' }, textFormat: grey }, 'userEnteredFormat(horizontalAlignment,numberFormat,textFormat)'),
    cell(col(5), { ...center, numberFormat: { type: 'NUMBER', pattern: '0.0' } }, 'userEnteredFormat(horizontalAlignment,numberFormat)'),
    cell(col(6), { ...center, numberFormat: { type: 'NUMBER', pattern: '0.0' } }, 'userEnteredFormat(horizontalAlignment,numberFormat)'),
    cell(col(7), { ...center, numberFormat: { type: 'NUMBER', pattern: '0.0' }, textFormat: { ...text, bold: true } }, 'userEnteredFormat(horizontalAlignment,numberFormat,textFormat)'),
    cell(col(8), { textFormat: { ...grey, underline: false } }, 'userEnteredFormat.textFormat'),
    // Explain the score on hover
    { updateCells: { range: { sheetId, startRowIndex: 0, endRowIndex: 1, startColumnIndex: 6, endColumnIndex: 8 },
        rows: [{ values: [{ note: '' }, { note: 'Every song adds points to each artist credited on it, and never takes any away. A song at your median Elo = 1 point, a weak song adds almost nothing, and a great song adds several. Elo is compared against how spread out your whole list is, so the points adjust as your Elos change.' }] }],
        fields: 'note' } },
  ];

  if (rowCount > lastRow) {
    requests.push({ updateCells: { range: { sheetId, startRowIndex: lastRow, endRowIndex: rowCount, startColumnIndex: 0, endColumnIndex: 9 }, fields: 'userEnteredValue' } });
  }

  const oldRules = (tab.conditionalFormats || []).length;
  for (let i = oldRules - 1; i >= 0; i--) requests.push({ deleteConditionalFormatRule: { sheetId, index: i } });

  const rule = (ranges, formula, format) => ({ ranges, booleanRule: {
    condition: { type: 'CUSTOM_FORMULA', values: [{ userEnteredValue: formula }] }, format } });
  const medal = (n, bg, fg) => rule([col(0)], `=$A2=${n}`, { backgroundColor: rgb(bg), textFormat: { bold: true, foregroundColor: rgb(fg) } });
  const rules = [
    medal(1, '#fde68a', '#92400e'),
    medal(2, '#e5e7eb', '#374151'),
    medal(3, '#fed7aa', '#9a3412'),
    // Artists with nothing left alive are greyed out
    rule([body], '=AND($A2<>"",$E2=0)', { backgroundColor: rgb('#f9fafb'), textFormat: { foregroundColor: rgb('#9ca3af') } }),
    { ranges: [col(7)], gradientRule: {
        minpoint: { type: 'MIN', color: rgb('#ffffff') },
        maxpoint: { type: 'MAX', color: rgb('#bbf7d0') } } },
    // Separate rules so each column is coloured against its own range
    ...[5, 6].map(c => ({ ranges: [col(c)], gradientRule: {
        minpoint: { type: 'MIN', color: rgb('#fecaca') },
        midpoint: { type: 'PERCENTILE', value: '50', color: rgb('#ffffff') },
        maxpoint: { type: 'MAX', color: rgb('#bbf7d0') } } })),
    rule([body], '=ISEVEN(ROW())', { backgroundColor: rgb('#f5f7fa') }),
  ];
  rules.forEach((r, index) => requests.push({ addConditionalFormatRule: { rule: r, index } }));
  return requests;
}

// ─────────────────────────────────────────────────────────────────────────────
// STATS TAB
// ─────────────────────────────────────────────────────────────────────────────
const STATS_TAB = 'Stats';
const STATS_WIDTHS = [44, 240, 80, 60, 340];
const STATS_LIST_SIZE = 15;
// An artist needs this many songs to be in the "best lowest song" list. Otherwise
// it would just be artists with one song, whose lowest song is also their best.
const STATS_MIN_SONGS = 3;

function statsLayout(rows) {
  const elos = rows.map(r => Number(r.elo)).filter(Number.isFinite);
  const artists = artistStats(rows);
  const mean = (list) => list.length ? round1(list.reduce((a, b) => a + b, 0) / list.length) : 0;
  const top = (list, pick) => list
    .sort((a, b) => Number(pick(b).elo) - Number(pick(a).elo) || b.score - a.score)
    .slice(0, STATS_LIST_SIZE)
    .map((a, i) => [i + 1, asText(a.name), Number(pick(a).elo), a.songs, songLink(pick(a))]);

  const values = [], titles = [], headers = [], lists = [];
  const title = (t) => { titles.push(values.length); values.push([t, '', '', '', '']); };
  const list = (t, songHeader, body) => {
    values.push(['', '', '', '', '']);
    title(t);
    headers.push(values.length);
    values.push(['#', 'Artist', 'Elo', 'Songs', songHeader]);
    lists.push([values.length, values.length + body.length]);
    values.push(...body);
  };

  title('Playlist');
  const summary = [values.length, values.length + 4];
  values.push(
    ['', 'Songs', elos.length, '', ''],
    ['', 'Artists', artists.length, '', ''],
    ['', 'Average song Elo', mean(elos), '', ''],
    ['', 'Average artist Elo', mean(artists.map(a => a.eloSum / a.songs)), '', '']
  );
  list('Highest-rated best song', 'Best song', top([...artists], a => a.best));
  list(`Highest-rated lowest song (artists with ${STATS_MIN_SONGS}+ songs)`, 'Lowest song',
    top(artists.filter(a => a.songs >= STATS_MIN_SONGS), a => a.worst));
  return { values, titles, headers, lists, summary };
}

async function syncStatsTab(api, headers, meta, rows) {
  const layout = statsLayout(rows);
  const lastRow = layout.values.length;
  const { tab, error } = await ensureTab(api, headers, meta, STATS_TAB, lastRow, STATS_WIDTHS.length);
  if (error) return error;

  const range = `'${STATS_TAB}'!A1:E${lastRow}`;
  const w = await fetch(`${api}/values/${encodeURIComponent(range)}?valueInputOption=USER_ENTERED`,
    { method: 'PUT', headers, body: JSON.stringify({ values: layout.values }) });
  if (!w.ok) return 'Could not write Stats: ' + await w.text();

  const f = await fetch(`${api}:batchUpdate`, { method: 'POST', headers,
    body: JSON.stringify({ requests: statsFormatRequests(tab, layout) }) });
  return f.ok ? null : 'Stats layout failed: ' + await f.text();
}

function statsFormatRequests(tab, { values, titles, headers, lists, summary }) {
  const sheetId = tab.properties.sheetId;
  const rowCount = tab.properties.gridProperties.rowCount;
  const area = (r0, r1, c0 = 0, c1 = 5) => ({ sheetId, startRowIndex: r0, endRowIndex: r1, startColumnIndex: c0, endColumnIndex: c1 });
  const text = { fontFamily: 'Roboto', fontSize: 10, foregroundColor: rgb('#1f2937'), bold: false, underline: false };
  const grey = { ...text, foregroundColor: rgb('#6b7280') };
  const fmt = (range, format) => ({ repeatCell: { range,
    cell: { userEnteredFormat: { verticalAlignment: 'MIDDLE', wrapStrategy: 'CLIP', backgroundColor: rgb('#ffffff'), textFormat: text, ...format } },
    fields: 'userEnteredFormat(backgroundColor,verticalAlignment,wrapStrategy,textFormat,horizontalAlignment,numberFormat)' } });
  const elo = { type: 'NUMBER', pattern: '0.0' }, whole = { type: 'NUMBER', pattern: '0' };

  const requests = [
    { updateSheetProperties: { properties: { sheetId, gridProperties: { hideGridlines: true } }, fields: 'gridProperties(hideGridlines)' } },
    ...STATS_WIDTHS.map((px, i) => ({ updateDimensionProperties: {
        range: { sheetId, dimension: 'COLUMNS', startIndex: i, endIndex: i + 1 }, properties: { pixelSize: px }, fields: 'pixelSize' } })),
    { updateDimensionProperties: { range: { sheetId, dimension: 'ROWS', startIndex: 0, endIndex: values.length }, properties: { pixelSize: 28 }, fields: 'pixelSize' } },
    fmt(area(0, rowCount), {}),
    // Summary numbers
    fmt(area(...summary, 1, 2), { textFormat: grey }),
    fmt(area(summary[0], summary[0] + 2, 2, 3), { horizontalAlignment: 'CENTER', numberFormat: whole, textFormat: { ...text, fontSize: 12, bold: true } }),
    fmt(area(summary[0] + 2, summary[1], 2, 3), { horizontalAlignment: 'CENTER', numberFormat: elo, textFormat: { ...text, fontSize: 12, bold: true } }),
    // The title sits in the narrow first column, so let it run across the row
    ...titles.map(r => fmt(area(r, r + 1), { wrapStrategy: 'OVERFLOW_CELL', backgroundColor: rgb('#111827'), textFormat: { ...text, fontSize: 11, bold: true, foregroundColor: rgb('#ffffff') } })),
    ...headers.flatMap(r => [
      fmt(area(r, r + 1), { backgroundColor: rgb('#e5e7eb'), textFormat: { ...grey, bold: true } }),
      fmt(area(r, r + 1, 2, 4), { backgroundColor: rgb('#e5e7eb'), horizontalAlignment: 'CENTER', textFormat: { ...grey, bold: true } }),
    ]),
    ...lists.filter(([a, b]) => b > a).flatMap(([a, b]) => [
      fmt(area(a, b, 0, 1), { horizontalAlignment: 'CENTER', textFormat: { ...grey, bold: true } }),
      fmt(area(a, b, 1, 2), { textFormat: { ...text, bold: true } }),
      fmt(area(a, b, 2, 3), { horizontalAlignment: 'CENTER', numberFormat: elo, textFormat: { ...text, bold: true } }),
      fmt(area(a, b, 3, 4), { horizontalAlignment: 'CENTER', numberFormat: whole, textFormat: grey }),
      fmt(area(a, b, 4, 5), { textFormat: grey }),
    ]),
  ];
  if (rowCount > values.length) {
    requests.push({ updateCells: { range: area(values.length, rowCount), fields: 'userEnteredValue' } });
  }
  return requests;
}
