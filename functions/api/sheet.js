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
    `${api}?fields=${encodeURIComponent('sheets(properties(sheetId,title,gridProperties(rowCount)),conditionalFormats)')}`,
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

  return new Response(JSON.stringify({ ok: true, rows: rows.length, formatError, artistsError }), {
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
const ARTIST_HEADER = ['#', '', 'Artist', 'Songs', 'Alive', 'Avg Elo', 'Score', 'Best song'];
const ARTIST_WIDTHS = [44, Math.round(ROW_HEIGHT * 16 / 9) + 6, 220, 58, 52, 70, 70, 300];

// How each song adds to its artists' score:
//   - Elo is measured against your whole list: z = (Elo − median) / spread, where
//     spread is how many Elo points separate the middle half of your songs.
//     When Elo is tightly packed, a few points is a big z; when it's spread out,
//     the same points count for less. So the weighting adapts to your list.
//   - Each song is worth e^(z × SCORE_STEEPNESS) points. A song at the median
//     Elo is worth 1 point; a much better song is worth a few points; a weak
//     song still adds a little, so more songs never lowers a score.
// Raise SCORE_STEEPNESS to favour a few great songs; lower it to favour having many.
const SCORE_STEEPNESS = 0.75;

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
    const points = Math.exp(((elo - median) / spread) * SCORE_STEEPNESS);
    for (const name of names) {
      const key = name.toLowerCase();
      let a = byKey.get(key);
      if (!a) { a = { name, songs: 0, alive: 0, eloSum: 0, score: 0, best: null }; byKey.set(key, a); }
      a.songs++;
      if (!r.eliminated) a.alive++;
      a.eloSum += elo;
      a.score += points;
      if (!a.best || elo > Number(a.best.elo)) a.best = r;
    }
  }
  return [...byKey.values()].sort((a, b) =>
    b.score - a.score || b.songs - a.songs || a.name.localeCompare(b.name));
}

function artistRow(a, i) {
  const best = a.best || {};
  const id = /^[A-Za-z0-9_-]{6,20}$/.test(best.id || '') ? best.id : '';
  const url = best.url || (id ? `https://www.youtube.com/watch?v=${id}` : '');
  const thumb = id ? `=IMAGE("https://i.ytimg.com/vi/${id}/mqdefault.jpg", 1)` : '';
  const title = url ? `=HYPERLINK("${q(url)}", "${q(best.title)}")` : asText(best.title);
  return [i + 1, thumb, asText(a.name), a.songs, a.alive,
    Math.round(a.eloSum / a.songs * 10) / 10, Math.round(a.score * 10) / 10, title];
}

async function syncArtistsTab(api, headers, meta, rows) {
  const artists = artistStats(rows);
  const lastRow = artists.length + 1;

  let tab = (meta.sheets || []).find(s => s.properties.title === ARTIST_TAB);
  const pre = [];
  if (!tab) {
    pre.push({ addSheet: { properties: { title: ARTIST_TAB, gridProperties: { rowCount: Math.max(1000, lastRow + 50), columnCount: 8 } } } });
  } else if (tab.properties.gridProperties.rowCount < lastRow) {
    pre.push({ appendDimension: { sheetId: tab.properties.sheetId, dimension: 'ROWS', length: lastRow - tab.properties.gridProperties.rowCount + 50 } });
  }
  if (pre.length) {
    const r = await fetch(`${api}:batchUpdate`, { method: 'POST', headers, body: JSON.stringify({ requests: pre }) });
    if (!r.ok) return 'Could not create/resize Top Artists tab: ' + await r.text();
    const j = await r.json();
    if (!tab) tab = { properties: j.replies[0].addSheet.properties, conditionalFormats: [] };
    else tab.properties.gridProperties.rowCount += pre[0].appendDimension.length;
  }

  const values = [ARTIST_HEADER, ...artists.map(artistRow)];
  const range = `'${ARTIST_TAB}'!A1:H${lastRow}`;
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
  const body = { sheetId, startRowIndex: 1, startColumnIndex: 0, endColumnIndex: 8 };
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
    cell({ sheetId, startRowIndex: 0, endRowIndex: 1, startColumnIndex: 0, endColumnIndex: 8 }, {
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
    cell(col(6), { ...center, numberFormat: { type: 'NUMBER', pattern: '0.0' }, textFormat: { ...text, bold: true } }, 'userEnteredFormat(horizontalAlignment,numberFormat,textFormat)'),
    cell(col(7), { textFormat: { ...grey, underline: false } }, 'userEnteredFormat.textFormat'),
    // Explain the score on hover
    { updateCells: { range: { sheetId, startRowIndex: 0, endRowIndex: 1, startColumnIndex: 6, endColumnIndex: 7 },
        rows: [{ values: [{ note: 'Each song adds points to every artist credited on it. A song at your median Elo = 1 point; higher-Elo songs are worth more, lower ones less (but always something). Elo is compared against how spread out your whole list is, so a few points matter more when your songs are tightly packed.' }] }],
        fields: 'note' } },
  ];

  if (rowCount > lastRow) {
    requests.push({ updateCells: { range: { sheetId, startRowIndex: lastRow, endRowIndex: rowCount, startColumnIndex: 0, endColumnIndex: 8 }, fields: 'userEnteredValue' } });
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
    { ranges: [col(6)], gradientRule: {
        minpoint: { type: 'MIN', color: rgb('#ffffff') },
        maxpoint: { type: 'MAX', color: rgb('#bbf7d0') } } },
    { ranges: [col(5)], gradientRule: {
        minpoint: { type: 'MIN', color: rgb('#fecaca') },
        midpoint: { type: 'PERCENTILE', value: '50', color: rgb('#ffffff') },
        maxpoint: { type: 'MAX', color: rgb('#bbf7d0') } } },
    rule([body], '=ISEVEN(ROW())', { backgroundColor: rgb('#f5f7fa') }),
  ];
  rules.forEach((r, index) => requests.push({ addConditionalFormatRule: { rule: r, index } }));
  return requests;
}
