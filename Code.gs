/**
 * Client Timer — Google Apps Script backend.
 *
 * Setup:
 * 1. Create a Google Sheet with two tabs:
 *    - "Clients"  — column A, list of client names starting in A2 (A1 = header "Client")
 *    - "TimeLog"  — leave empty, headers get written automatically
 * 2. Extensions > Apps Script, paste this file in as Code.gs, save.
 * 3. Deploy > New deployment > Web app.
 *    - Execute as: Me
 *    - Who has access: Anyone (or "Anyone with Google account" if you want a login gate)
 * 4. Copy the deployment URL into index.html's SCRIPT_URL constant.
 */

const CLIENTS_SHEET = 'Clients';
const LOG_SHEET = 'TimeLog';
const HEADERS = ['Client', 'Start Time', 'End Time', 'Duration (hrs)', 'Date'];

function doGet(e) {
  const action = e.parameter.action;
  if (action === 'clients') {
    return jsonResponse({ clients: getClients() });
  }
  if (action === 'design') {
    return jsonResponse(getDesign(e.parameter.force === '1'));
  }
  return jsonResponse({ error: 'Unknown action' });
}

function doPost(e) {
  const body = JSON.parse(e.postData.contents);
  const action = body.action;

  if (action === 'start') {
    startEntry(body.client, body.startTime);
    return jsonResponse({ ok: true });
  }

  if (action === 'stop') {
    stopEntry(body.client, body.startTime, body.endTime);
    return jsonResponse({ ok: true });
  }

  return jsonResponse({ error: 'Unknown action' });
}

function getClients() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CLIENTS_SHEET);
  if (!sheet) return [];
  const values = sheet.getRange(2, 1, Math.max(sheet.getLastRow() - 1, 0), 1).getValues();
  return values.map(r => r[0]).filter(String);
}

function getLogSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(LOG_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(LOG_SHEET);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
  }
  return sheet;
}

function startEntry(client, startTimeIso) {
  const sheet = getLogSheet();
  const start = new Date(startTimeIso);
  sheet.appendRow([client, start, '', '', Utilities.formatDate(start, Session.getScriptTimeZone(), 'yyyy-MM-dd')]);
}

function stopEntry(client, startTimeIso, endTimeIso) {
  const sheet = getLogSheet();
  const start = new Date(startTimeIso);
  const end = new Date(endTimeIso);
  const data = sheet.getDataRange().getValues();

  // Find the matching open row (same client, same start time, empty end time), searching from the bottom.
  for (let i = data.length - 1; i >= 1; i--) {
    const row = data[i];
    const rowClient = row[0];
    const rowStart = row[1] instanceof Date ? row[1].getTime() : NaN;
    const rowEnd = row[2];
    if (rowClient === client && rowStart === start.getTime() && !rowEnd) {
      const hours = (end.getTime() - start.getTime()) / (1000 * 60 * 60);
      sheet.getRange(i + 1, 3).setValue(end);
      sheet.getRange(i + 1, 4).setValue(Math.round(hours * 100) / 100);
      return;
    }
  }
  // Fallback: no matching open row found, just log a completed entry.
  const hours = (end.getTime() - start.getTime()) / (1000 * 60 * 60);
  sheet.appendRow([client, start, end, Math.round(hours * 100) / 100, Utilities.formatDate(start, Session.getScriptTimeZone(), 'yyyy-MM-dd')]);
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/**
 * Daily/on-demand design picker.
 * Pulls a real site's palette + type from styles.refero.design's public API
 * and deterministically maps it onto our design tokens — no AI calls, so it
 * can never break the layout, only reskin colors/fonts/radius.
 */
const REFERO_LIST_CACHE_KEY = 'refero_styles_v1';
const REFERO_USED_KEY = 'refero_used_ids';
const REFERO_CURRENT_KEY = 'refero_current';
const DESIGN_TTL_MS = 24 * 60 * 60 * 1000;

const FONT_PAIRINGS = [
  { display: "'Alfa Slab One', ui-sans-serif, system-ui, sans-serif", body: "'Manrope', ui-sans-serif, system-ui, sans-serif" },
  { display: "'Fraunces', ui-serif, Georgia, serif", body: "'Inter', ui-sans-serif, system-ui, sans-serif" },
  { display: "'Space Grotesk', ui-sans-serif, system-ui, sans-serif", body: "'Space Grotesk', ui-sans-serif, system-ui, sans-serif" },
  { display: "'Playfair Display', ui-serif, Georgia, serif", body: "'Work Sans', ui-sans-serif, system-ui, sans-serif" },
  { display: "'Bricolage Grotesque', ui-sans-serif, system-ui, sans-serif", body: "'Manrope', ui-sans-serif, system-ui, sans-serif" },
];

const RADIUS_MOODS = [
  { pill: '47px', card: '40px' },
  { pill: '32px', card: '24px' },
  { pill: '14px', card: '14px' },
  { pill: '24px', card: '16px' },
];

function getDesign(forceNew) {
  const props = PropertiesService.getScriptProperties();

  if (!forceNew) {
    const currentRaw = props.getProperty(REFERO_CURRENT_KEY);
    if (currentRaw) {
      const current = JSON.parse(currentRaw);
      if (Date.now() - current.pickedAt < DESIGN_TTL_MS) return current.design;
    }
  }

  const styles = getStylePool();
  if (!styles.length) return { error: 'No styles available' };

  const usedIds = JSON.parse(props.getProperty(REFERO_USED_KEY) || '[]');
  let available = styles.filter(s => usedIds.indexOf(s.id) === -1);
  if (!available.length) {
    available = styles;
    props.setProperty(REFERO_USED_KEY, '[]');
  }
  const pick = available[Math.floor(Math.random() * available.length)];

  const newUsed = JSON.parse(props.getProperty(REFERO_USED_KEY) || '[]');
  newUsed.push(pick.id);
  props.setProperty(REFERO_USED_KEY, JSON.stringify(newUsed));

  const design = buildDesign(pick);
  props.setProperty(REFERO_CURRENT_KEY, JSON.stringify({ pickedAt: Date.now(), design }));
  return design;
}

function getStylePool() {
  const cache = CacheService.getScriptCache();
  const cached = cache.get(REFERO_LIST_CACHE_KEY);
  if (cached) return JSON.parse(cached);

  const res = UrlFetchApp.fetch('https://styles.refero.design/api/styles?sort=popular&limit=60', { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) return [];
  const data = JSON.parse(res.getContentText());
  const styles = data.styles || [];
  cache.put(REFERO_LIST_CACHE_KEY, JSON.stringify(styles), 21600); // 6h
  return styles;
}

function buildDesign(style) {
  const colors = (style.colors || []).map(c => c.hex).filter(Boolean);
  const scheme = style.colorScheme === 'dark' ? 'dark' : 'light';

  const withLum = colors.map(hex => ({ hex, lum: hexLuminance(hex) })).sort((a, b) => a.lum - b.lum);
  const darkest = withLum.length ? withLum[0].hex : '#000000';
  const lightest = withLum.length ? withLum[withLum.length - 1].hex : '#ffffff';
  const bg = scheme === 'dark' ? darkest : lightest;
  let ink = scheme === 'dark' ? lightest : darkest;
  // Guard against low-contrast palettes (e.g. all-dark-gray sites) — force pure black/white if too weak.
  if (contrastRatio(bg, ink) < 4.5) ink = scheme === 'dark' ? '#ffffff' : '#000000';
  const snow = scheme === 'dark' ? shadeHex(bg, 18) : '#ffffff';

  const remaining = colors.filter(c => c !== bg && c !== ink);
  const accents = [];
  for (let i = 0; i < 6; i++) {
    accents.push(remaining.length ? remaining[i % remaining.length] : ink);
  }

  const idx = hashString(style.id);
  const font = FONT_PAIRINGS[idx % FONT_PAIRINGS.length];
  const radius = RADIUS_MOODS[Math.floor(idx / FONT_PAIRINGS.length) % RADIUS_MOODS.length];
  const mood = deriveMood(style.id, idx);

  return {
    siteName: style.siteName || style.url,
    sourceUrl: style.url,
    refereoUrl: 'https://styles.refero.design/style/' + style.id,
    northStar: style.northStar || '',
    tokens: {
      bg: bg,
      ink: ink,
      snow: snow,
      accents: accents,
      fontDisplay: font.display,
      fontBody: font.body,
      radiusPill: radius.pill,
      radiusCard: radius.card,
      shadow: mood.shadow,
      uppercase: mood.uppercase,
      doodleSet: mood.doodleSet,
      bgMode: mood.bgMode,
    },
  };
}

/**
 * Pull the full design-system writeup for a style (shadows/flat, imagery
 * motifs, uppercase conventions) and translate it into layout-safe mood
 * flags via keyword matching. No AI call — regex only, so it can only ever
 * pick between pre-built, hand-checked CSS variants, never invent markup.
 */
function deriveMood(styleId, fallbackIdx) {
  const fallback = {
    shadow: fallbackIdx % 2 === 0 ? false : false,
    uppercase: false,
    doodleSet: ['storybook', 'geometric', 'dots'][fallbackIdx % 3],
    bgMode: ['solid', 'glow', 'split'][Math.floor(fallbackIdx / 3) % 3],
  };
  try {
    const res = UrlFetchApp.fetch('https://styles.refero.design/api/styles/' + styleId + '?includeSimilar=0', { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) return fallback;
    const data = JSON.parse(res.getContentText());
    const ds = data.style && data.style.fullResult && data.style.fullResult.designSystem;
    if (!ds) return fallback;
    const text = [ds.elevationPhilosophy, ds.imagery, JSON.stringify(ds.components || []), JSON.stringify(ds.typography || [])]
      .filter(Boolean).join(' ').toLowerCase();

    const shadow = /shadow|elevat/.test(text) && !/no shadow|flat design|without shadow|no elevation|zero shadow/.test(text);
    const uppercase = /uppercase/.test(text);

    let doodleSet = 'storybook';
    if (/triangle|geometric|angular|polygon|hexagon/.test(text)) doodleSet = 'geometric';
    else if (/particle|dot grid|dotted|constellation/.test(text)) doodleSet = 'dots';

    let bgMode = 'solid';
    if (/gradient|glow|radial|aurora|blur/.test(text)) bgMode = 'glow';
    else if (/diagonal|full-bleed band|vertical band|stripe|split screen/.test(text)) bgMode = 'split';

    return { shadow, uppercase, doodleSet, bgMode };
  } catch (err) {
    return fallback;
  }
}

function contrastRatio(hexA, hexB) {
  const l1 = hexLuminance(hexA), l2 = hexLuminance(hexB);
  const lighter = Math.max(l1, l2), darker = Math.min(l1, l2);
  return (lighter + 0.05) / (darker + 0.05);
}

function hexLuminance(hex) {
  const c = hex.replace('#', '');
  const r = parseInt(c.substring(0, 2), 16) / 255;
  const g = parseInt(c.substring(2, 4), 16) / 255;
  const b = parseInt(c.substring(4, 6), 16) / 255;
  return 0.2126 * r + 0.7152 * g + 0.0722 * b;
}

function shadeHex(hex, amt) {
  const c = hex.replace('#', '');
  const clamp = v => Math.max(0, Math.min(255, v));
  const r = clamp(parseInt(c.substring(0, 2), 16) + amt);
  const g = clamp(parseInt(c.substring(2, 4), 16) + amt);
  const b = clamp(parseInt(c.substring(4, 6), 16) + amt);
  return '#' + [r, g, b].map(v => v.toString(16).padStart(2, '0')).join('');
}

function hashString(str) {
  let h = 0;
  for (let i = 0; i < str.length; i++) h = (h * 31 + str.charCodeAt(i)) | 0;
  return Math.abs(h);
}
