import { chromium } from 'playwright';
import { google } from 'googleapis';
import XLSX from 'xlsx';
import fs from 'fs';

process.env.TZ = 'Asia/Amman';

const {
  ISTEP_LOGIN_URL,
  ISTEP_REPORT_URL,
  ISTEP_FILES_URL,
  ISTEP_USERNAME,
  ISTEP_PASSWORD,
  GOOGLE_SHEET_ID,
  GOOGLE_SERVICE_ACCOUNT_JSON
} = process.env;

const RAW_SHEET_NAME = 'Raw_iStep';
const SUMMARY_SHEET_NAME = 'Summary';

const fromDrive = process.argv.includes('--from-drive');
const { ISTEP_DRIVE_FILE_ID } = process.env;
for (const [key, value] of Object.entries({
  ...(fromDrive ? { ISTEP_DRIVE_FILE_ID } : {
    ISTEP_LOGIN_URL, ISTEP_REPORT_URL, ISTEP_FILES_URL, ISTEP_USERNAME, ISTEP_PASSWORD
  }),
  GOOGLE_SHEET_ID,
  GOOGLE_SERVICE_ACCOUNT_JSON
})) {
  if (!value) throw new Error(`Missing required secret/env: ${key}`);
}

function clean(value) {
  return String(value ?? '')
    .replace(/\s+/g, ' ')
    .replace(/\u00a0/g, ' ')
    .trim();
}

function pad2(n) {
  return String(n).padStart(2, '0');
}

function scoreToNumber(value) {
  const n = Number(clean(value).replace('%', ''));
  return Number.isFinite(n) ? n : '';
}

function parseDate(value) {
  const s = clean(value);
  if (!s || s === '-') return null;

  if (/^\d+(\.\d+)?$/.test(s)) {
    const excelEpoch = new Date(Date.UTC(1899, 11, 30));
    const d = new Date(excelEpoch.getTime() + Number(s) * 24 * 60 * 60 * 1000);
    return Number.isNaN(d.getTime()) ? null : d;
  }

  const d = new Date(s.replace(' ', 'T'));
  return Number.isNaN(d.getTime()) ? null : d;
}

function parseIstepFileTime(rowText) {
  const match = clean(rowText).match(/(\d{4}-\d{2}-\d{2})\s+(\d{2}:\d{2}:\d{2})/);

  if (!match) return null;

  const d = new Date(`${match[1]}T${match[2]}`);
  return Number.isNaN(d.getTime()) ? null : d;
}

function isExcludedSubject(subject) {
  const s = clean(subject).toLowerCase();

  return (
    s.includes('new brand setup (shops)') ||
    s.includes('new outlet for existing brand (shops)') ||
    s.includes('outlet catalogue update request- shops') ||
    s.includes('outlet catalogue update request - shops')
  );
}

function detectType(subject) {
  const s = clean(subject).toLowerCase();

  if (isExcludedSubject(subject)) return 'Excluded';

  if (
    s.includes('new brand setup') ||
    s.includes('new brand') ||
    s.includes('brand setup')
  ) {
    return 'Build';
  }

  if (
    s.includes('outlet catalogue update request') ||
    s.includes('catalogue update') ||
    s.includes('catalog update') ||
    s.includes('replace menu') ||
    s.includes('menu replace') ||
    s.includes('add new item') ||
    s.includes('add new items') ||
    s.includes('move item') ||
    s.includes('move items') ||
    s.includes('location update') ||
    s.includes('remove items')
  ) {
    return 'Update';
  }

  return 'Other';
}

function normalizeMarket(value) {
  const s = clean(value).toLowerCase();

  if (
    s.includes('uae') ||
    s.includes('dubai') ||
    s.includes('abu dhabi') ||
    s.includes('sharjah') ||
    s.includes('al ain')
  ) {
    return 'UAE';
  }

  if (
    s.includes('jor') ||
    s.includes('jordan') ||
    s.includes('amman') ||
    s.includes('irbid') ||
    s.includes('zarqa')
  ) {
    return 'JOR';
  }

  return clean(value);
}

function avg(values) {
  const nums = values.filter(v => typeof v === 'number' && !Number.isNaN(v));
  if (!nums.length) return null;
  return nums.reduce((a, b) => a + b, 0) / nums.length;
}

function fmtPct(value) {
  if (value === null || value === undefined || Number.isNaN(value)) return '-';
  return `${Number(value).toFixed(2).replace(/\.00$/, '')}%`;
}

function uniqueTickets(rows) {
  const map = new Map();

  for (const row of rows) {
    if (!row.reference) continue;

    if (!map.has(row.reference)) {
      map.set(row.reference, { ...row });
    } else {
      const existing = map.get(row.reference);

      existing.sentBack = existing.sentBack || row.sentBack ? 1 : 0;

      if (!existing.date && row.date) existing.date = row.date;
      if (!existing.dateObj && row.dateObj) existing.dateObj = row.dateObj;
      if (!existing.ticketScore && row.ticketScore) existing.ticketScore = row.ticketScore;
      if (!existing.market && row.market) existing.market = row.market;
      if (!existing.city && row.city) existing.city = row.city;

      map.set(row.reference, existing);
    }
  }

  return [...map.values()];
}

async function clickFirstAvailable(page, selectors, label) {
  for (const selector of selectors) {
    const locator = page.locator(selector).first();

    if (await locator.count()) {
      try {
        if (await locator.isVisible().catch(() => false)) {
          await locator.click({ force: true });
          console.log(`Clicked ${label} using selector: ${selector}`);
          return true;
        }
      } catch (err) {
        console.log(`Could not click ${label} using selector ${selector}: ${err.message}`);
      }
    }
  }

  return false;
}

function getMtdRangeForIstep() {
  const now = new Date();
  const from = new Date(now.getFullYear(), now.getMonth(), 1);
  const to = now;

  const fromDateValue = `${from.getFullYear()}-${pad2(from.getMonth() + 1)}-${pad2(from.getDate())}`;
  const toDateValue = `${to.getFullYear()}-${pad2(to.getMonth() + 1)}-${pad2(to.getDate())}`;

  const fromText = `${pad2(from.getMonth() + 1)}/${pad2(from.getDate())}/${from.getFullYear()}`;
  const toText = `${pad2(to.getMonth() + 1)}/${pad2(to.getDate())}/${to.getFullYear()}`;

  const fromFileText = `${pad2(from.getDate())}-${pad2(from.getMonth() + 1)}-${from.getFullYear()}`;
  const toFileText = `${pad2(to.getDate())}-${pad2(to.getMonth() + 1)}-${to.getFullYear()}`;

  const expectedExportName = `Overall_Evaluation_Tickets_From-${fromFileText}_To-${toFileText}.xlsx`;

  return {
    fromDateValue,
    toDateValue,
    fromText,
    toText,
    expectedExportName
  };
}

// Observe access challenges. Never interact with the verification widget or replay a POST.
class VerificationRequired extends Error {
  constructor(stage, ray) {
    super(`Cloudflare verification blocked ${stage}.${ray ? ' Ray ID ' + ray + '.' : ''} No Google Sheets changes were made. Ask the iStep administrator for approved automated report access.`);
  }
}

const verification = new WeakMap();

function monitorVerification(page) {
  const origins = new Set([ISTEP_LOGIN_URL, ISTEP_REPORT_URL, ISTEP_FILES_URL]
    .filter(Boolean).map(url => new URL(url).origin));
  const state = { documentBlocked: false, requestBlocked: false, ray: '' };
  verification.set(page, state);
  page.on('response', response => {
    const request = response.request();
    const type = request.resourceType();
    if (!['document', 'xhr', 'fetch'].includes(type)) return;
    if (request.serviceWorker()) return;
    // Some navigation requests arrive before the browser attaches a frame.
    try {
      if (request.frame() !== page.mainFrame()) return;
    } catch {
      return;
    }
    const headers = response.headers();
    const challenged = headers['cf-mitigated'] === 'challenge';
    if (type === 'document') {
      if (response.status() >= 300 && response.status() < 400) return;
      state.documentBlocked = challenged;
    } else {
      if (!challenged || !origins.has(new URL(response.url()).origin)) return;
      // A challenged API response means the action may not have completed.
      state.requestBlocked = true;
    }
    if (challenged) state.ray = (headers['cf-ray'] || '').match(/^[0-9a-f]{12,32}/i)?.[0] || '';
  });
}

async function waitForAccess(page, stage, timeout = 60000) {
  const state = verification.get(page);
  const deadline = Date.now() + timeout;
  let waiting = false;
  while (true) {
    if (state.requestBlocked) throw new VerificationRequired(stage, state.ray);
    if (page.isClosed()) throw new Error(`Browser closed during ${stage}.`);
    const text = await page.locator('body').innerText({ timeout: 1500 }).catch(() => null);
    const blocked = state.documentBlocked ||
      /performing security verification|verifies you are not a bot|verify (?:that )?you are human|checking your browser before accessing/i.test(text?.slice(0, 1200) || '');
    if (text !== null && !blocked && !state.requestBlocked) {
      if (waiting) console.log('Verification cleared. Continuing.');
      return;
    }
    if (Date.now() >= deadline || state.requestBlocked) {
      if (!blocked && !waiting && !state.requestBlocked) throw new Error(`Page unavailable during ${stage}.`);
      throw new VerificationRequired(stage, state.ray);
    }
    if (blocked && !waiting) {
      waiting = true;
      console.log(`Verification detected during ${stage}. Waiting up to ${timeout / 1000}s for access.`);
    }
    await page.waitForTimeout(1000);
  }
}

async function openIstep(page, url, stage) {
  const options = { waitUntil: 'domcontentloaded', timeout: 60000 };
  if (url) await page.goto(url, options);
  else await page.reload(options);
  await waitForAccess(page, stage);
  await page.waitForLoadState('networkidle', { timeout: 10000 }).catch(() => {});
  await waitForAccess(page, stage);
}

async function login(page) {
  console.log('Opening iStep login page...');
  await openIstep(page, ISTEP_LOGIN_URL, 'login');

  await page.locator('input[type="password"]:visible, input[name="password"]:visible')
    .first().waitFor({ state: 'visible', timeout: 20000 });
  await waitForAccess(page, 'login form');
  console.log('Filling login form...');

  const usernameSelectors = [
    'input[name="email"]',
    'input[name="username"]',
    'input[type="email"]',
    'input[type="text"]'
  ];

  const passwordSelectors = [
    'input[name="password"]',
    'input[type="password"]'
  ];

  let filledUser = false;

  for (const selector of usernameSelectors) {
    const input = page.locator(selector).first();

    if (await input.count()) {
      await input.fill(ISTEP_USERNAME);
      filledUser = true;
      break;
    }
  }

  if (!filledUser) throw new Error('Could not find username input.');

  let filledPass = false;

  for (const selector of passwordSelectors) {
    const input = page.locator(selector).first();

    if (await input.count()) {
      await input.fill(ISTEP_PASSWORD);
      filledPass = true;
      break;
    }
  }

  if (!filledPass) throw new Error('Could not find password input.');

  const clickedLogin = await clickFirstAvailable(
    page,
    [
      'button[type="submit"]',
      'input[type="submit"]',
      'button:has-text("Login")',
      'button:has-text("Log in")',
      'button:has-text("Sign in")'
    ],
    'login'
  );

  if (!clickedLogin) await page.keyboard.press('Enter');

  await page.waitForTimeout(5000);
  await page.waitForLoadState('networkidle').catch(() => {});

  await waitForAccess(page, 'login submission');
  if (await page.locator('input[type="password"]:visible').count()) {
    throw new Error('iStep still shows the login form after submission.');
  }
  console.log('Login completed.');
}

async function setMtdDateRange(page) {
  const { fromDateValue, toDateValue, fromText, toText } = getMtdRangeForIstep();

  console.log(`Setting iStep date range to MTD: ${fromText} → ${toText}`);
  console.log(`HTML date values: ${fromDateValue} → ${toDateValue}`);

  let customSelected = false;

  const selects = page.locator('select');
  const selectCount = await selects.count();

  for (let i = 0; i < selectCount; i++) {
    const select = selects.nth(i);

    const options = await select.locator('option').evaluateAll(opts =>
      opts.map(o => ({
        label: (o.textContent || '').trim(),
        value: o.getAttribute('value') || ''
      }))
    ).catch(() => []);

    const hasLast24 = options.some(o => o.label.toLowerCase().includes('last 24 hours'));
    const customOption = options.find(o =>
      o.label.toLowerCase().includes('custom')
    );

    if (hasLast24 && customOption) {
      console.log(`Selecting date range option: ${customOption.label}`);

      try {
        await select.selectOption(customOption.value);
      } catch {
        await select.selectOption({ label: customOption.label });
      }

      await select.dispatchEvent('input').catch(() => {});
      await select.dispatchEvent('change').catch(() => {});

      customSelected = true;
      break;
    }
  }

  if (!customSelected) {
    console.log('Could not select Custom Date from native select. Trying visible custom option...');

    customSelected = await clickFirstAvailable(
      page,
      [
        'button:has-text("Custom Date")',
        'button:has-text("Custom")',
        'a:has-text("Custom Date")',
        'a:has-text("Custom")',
        'text=Custom Date',
        'text=Custom'
      ],
      'Custom Date'
    );
  }

  if (!customSelected) {
    throw new Error('Could not select Custom Date range.');
  }

  await page.waitForTimeout(2000);

  const startInput = page.locator('input[type="date"][wire\\:model="startDate"]').first();
  const endInput = page.locator('input[type="date"][wire\\:model="endDate"]').first();

  if (!(await startInput.count()) || !(await endInput.count())) {
    throw new Error('Could not find startDate/endDate inputs.');
  }

  console.log('Filling MTD startDate/endDate inputs...');

  await startInput.fill(fromDateValue);
  await startInput.dispatchEvent('input').catch(() => {});
  await startInput.dispatchEvent('change').catch(() => {});

  await endInput.fill(toDateValue);
  await endInput.dispatchEvent('input').catch(() => {});
  await endInput.dispatchEvent('change').catch(() => {});

  await page.waitForTimeout(1000);

  const submitted = await clickFirstAvailable(
    page,
    [
      '.modal-content button:has-text("Submit")',
      'button[wire\\:click="submitDateTime()"]',
      'button:has-text("Submit")',
      'input[value="Submit"]',
      'text=Submit'
    ],
    'date Submit'
  );

  if (!submitted) {
    throw new Error('Could not click Submit on custom date modal.');
  }

  await page.waitForTimeout(4000);
}

async function selectReportAndExport(page) {
  console.log('Opening report page...');
  await openIstep(page, ISTEP_REPORT_URL, 'report');
  await page.waitForTimeout(4000);

  await waitForAccess(page, 'report selection');
  console.log('Selecting Evaluation...');

  const evaluationRadio = page.locator('input[type="radio"]').first();

  if (await evaluationRadio.count()) {
    await evaluationRadio.check({ force: true }).catch(async () => {
      await evaluationRadio.click({ force: true });
    });
  } else {
    const evaluationText = page.locator('text=Evaluation').first();

    if (await evaluationText.count()) {
      await evaluationText.click({ force: true });
    }
  }

  await page.waitForTimeout(1200);

  console.log('Selecting Overall Evaluation Tickets...');

  let selected = false;
  const selects = page.locator('select');
  const selectCount = await selects.count();

  for (let i = 0; i < selectCount; i++) {
    const select = selects.nth(i);
    const options = await select.locator('option').allTextContents().catch(() => []);

    if (options.some(option => clean(option).includes('Overall Evaluation Tickets'))) {
      await select.selectOption({ label: 'Overall Evaluation Tickets' });
      selected = true;
      console.log('Selected Overall Evaluation Tickets using normal select.');
      break;
    }
  }

  if (!selected) {
    const dropdownSelectors = [
      'text=--Select--',
      '.select2-selection',
      '.form-select',
      '.form-control'
    ];

    for (const selector of dropdownSelectors) {
      const dropdown = page.locator(selector).first();

      if (await dropdown.count()) {
        await dropdown.click({ force: true }).catch(() => {});
        await page.waitForTimeout(1000);

        const option = page.locator('text=Overall Evaluation Tickets').first();

        if (await option.count()) {
          await option.click({ force: true });
          selected = true;
          console.log('Selected Overall Evaluation Tickets using dropdown click.');
          break;
        }
      }
    }
  }

  if (!selected) {
    await waitForAccess(page, 'report selection');
    console.log('Could not auto-select Overall Evaluation Tickets. Continuing anyway...');
  }

  await page.waitForTimeout(1500);

  await waitForAccess(page, 'report configuration');
  await setMtdDateRange(page);

  await waitForAccess(page, 'date selection');
  console.log('Clicking Apply...');

  const clickedApply = await clickFirstAvailable(
    page,
    [
      'button:has-text("Apply")',
      'input[value="Apply"]',
      'text=Apply'
    ],
    'Apply'
  );

  if (!clickedApply) throw new Error('Apply button not found.');

  console.log('Waiting for report table/export button...');
  await page.waitForTimeout(10000);
  await page.waitForLoadState('networkidle').catch(() => {});

  await waitForAccess(page, 'report generation');
  console.log('Clicking Export...');

  const exportClickedAt = new Date();

  const clickedExport = await clickFirstAvailable(
    page,
    [
      'button:has-text("Export")',
      'a:has-text("Export")',
      'text=Export'
    ],
    'Export'
  );

  if (!clickedExport) throw new Error('Export button not found.');

  console.log(`Export clicked at ${exportClickedAt.toISOString()}. Waiting for file to generate...`);
  await page.waitForTimeout(20000);

  await waitForAccess(page, 'export request');
  return exportClickedAt;
}

async function downloadLatestExport(page, expectedExportName, exportClickedAt) {
  console.log('Opening File Management...');
  await openIstep(page, ISTEP_FILES_URL, 'file management');

  console.log(`Waiting for exact export file: ${expectedExportName}`);

  const maxAttempts = 30;

  for (let attempt = 1; attempt <= maxAttempts; attempt++) {
    console.log(`Checking export file attempt ${attempt}/${maxAttempts}...`);

    await page.waitForTimeout(4000);

    await waitForAccess(page, 'file listing');
    const rows = page.locator('table tbody tr');
    const count = await rows.count();

    let bestMatch = null;
    let bestMatchTime = null;

    for (let i = 0; i < count; i++) {
      const row = rows.nth(i);
      const rowText = clean(await row.innerText().catch(() => ''));

      if (!rowText.includes(expectedExportName)) {
        continue;
      }

      const fileTime = parseIstepFileTime(rowText);

      console.log('Found a matching export name.');
      console.log(`Parsed file time: ${fileTime ? fileTime.toISOString() : 'unknown'}`);

      const bufferMs = 2 * 60 * 1000;

      const isNewEnough =
        !fileTime ||
        fileTime.getTime() >= exportClickedAt.getTime() - bufferMs;

      if (!isNewEnough) {
        console.log('Skipping matching file because it looks older than this export run.');
        continue;
      }

      if (!bestMatch || (fileTime && (!bestMatchTime || fileTime > bestMatchTime))) {
        bestMatch = row;
        bestMatchTime = fileTime;
      }
    }

    if (bestMatch) {
      console.log(`Downloading matched export: ${expectedExportName}`);

      const downloadCandidates = [
        bestMatch.locator('a').last(),
        bestMatch.locator('button').last(),
        bestMatch.locator('i').last()
      ];

      for (const candidate of downloadCandidates) {
        if (await candidate.count()) {
          const [download] = await Promise.all([
            page.waitForEvent('download', { timeout: 60000 }),
            candidate.click({ force: true })
          ]);
          const path = './istep-export.xlsx';

          await download.saveAs(path);

          console.log(`Downloaded export to ${path}`);
          return path;
        }
      }

      throw new Error('Found matching export row but could not click download icon.');
    }

    console.log('Correct export is not ready yet. Refreshing File Management...');
    await openIstep(page, null, 'file refresh');
    await page.waitForTimeout(16000);
  }

  throw new Error(`Correct export did not appear after waiting: ${expectedExportName}`);
}

function parseExportFile(filePath) {
  console.log('Parsing Excel export...');

  if (!fs.existsSync(filePath)) {
    throw new Error(`Export file not found: ${filePath}`);
  }

  const fileBuffer = fs.readFileSync(filePath);
  if (fileBuffer.length < 4 || fileBuffer.readUInt32LE(0) !== 0x04034b50) {
    throw new Error('Expected an XLSX workbook. The download may be an HTML error page.');
  }
  const workbook = XLSX.read(fileBuffer, { type: 'buffer', cellDates: false });
  const firstSheetName = workbook.SheetNames[0];
  const sheet = workbook.Sheets[firstSheetName];

  const matrix = XLSX.utils.sheet_to_json(sheet, {
    header: 1,
    defval: '',
    raw: false
  });

  if (!matrix.length) throw new Error('Excel file is empty.');

  const headerRowIndex = matrix.findIndex(row => {
    const cleaned = row.map(clean);
    return (
      cleaned.includes('Reference ID') &&
      cleaned.includes('Subject') &&
      cleaned.includes('Ticket Score')
    );
  });

  if (headerRowIndex === -1) {
    throw new Error('Could not find header row in Excel export.');
  }

  const headers = matrix[headerRowIndex].map(clean);
  const dataRows = matrix.slice(headerRowIndex + 1);

  const idx = name => headers.findIndex(h => h.toLowerCase() === name.toLowerCase());

  const indexes = {
    reference: idx('Reference ID'),
    subject: idx('Subject'),
    ticketScore: idx('Ticket Score'),

    catName: idx('Catalogue Name'),
    catUserId: idx('Catalogue User Id'),
    catSentBack: idx('Catalogue Sent Back To Catalog'),
    catCity: idx('Catalogue City'),
    catMarket: idx('Catalogue Market'),
    catScore: idx('Catalogue Score'),
    catDate: idx('Catalogue Date & Time'),

    studioName: idx('Studio Name'),
    studioUserId: idx('Studio User Id'),
    studioSentBack: idx('Studio Sent Back To Catalog'),
    studioCity: idx('Studio City'),
    studioMarket: idx('Studio Market'),
    studioScore: idx('Studio Score'),
    studioFormName: idx('Studio Form Name'),
    studioDate: idx('Studio Date & Time')
  };

  if (indexes.reference === -1 || indexes.subject === -1 || indexes.ticketScore === -1) {
    console.log('Headers found:', headers.slice(0, 40));
    throw new Error('Required export columns missing.');
  }

  let lastReference = '';
  let lastSubject = '';
  let lastTicketScore = '';

  const get = (row, index) => {
    if (index < 0) return '';
    return clean(row[index]);
  };

  const rows = [];

  for (const row of dataRows) {
    let reference = get(row, indexes.reference);
    let subject = get(row, indexes.subject);
    let ticketScoreRaw = get(row, indexes.ticketScore);

    if (!reference && lastReference) reference = lastReference;
    if (!subject && lastSubject) subject = lastSubject;
    if (!ticketScoreRaw && lastTicketScore) ticketScoreRaw = lastTicketScore;

    if (!reference || !reference.startsWith('TH-')) continue;

    lastReference = reference;
    lastSubject = subject;
    lastTicketScore = ticketScoreRaw;

    if (isExcludedSubject(subject)) continue;

    const catMarket = get(row, indexes.catMarket);
    const studioMarket = get(row, indexes.studioMarket);
    const catCity = get(row, indexes.catCity);
    const studioCity = get(row, indexes.studioCity);

    const catSentBack = Number(get(row, indexes.catSentBack) || 0) || 0;
    const studioSentBack = Number(get(row, indexes.studioSentBack) || 0) || 0;

    const catDate = get(row, indexes.catDate);
    const studioDate = get(row, indexes.studioDate);

    const date = catDate || studioDate;

    rows.push({
      reference,
      subject,
      ticketScore: scoreToNumber(ticketScoreRaw),
      type: detectType(subject),
      market: normalizeMarket(catMarket || studioMarket || subject),
      city: catCity || studioCity,
      date,
      dateObj: parseDate(date),
      sentBack: catSentBack > 0 || studioSentBack > 0 ? 1 : 0,

      catName: get(row, indexes.catName),
      catUserId: get(row, indexes.catUserId),
      catSentBack,
      catCity,
      catMarket,
      catScore: scoreToNumber(get(row, indexes.catScore)),
      catDate,

      studioName: get(row, indexes.studioName),
      studioUserId: get(row, indexes.studioUserId),
      studioSentBack,
      studioCity,
      studioMarket,
      studioScore: scoreToNumber(get(row, indexes.studioScore)),
      studioFormName: get(row, indexes.studioFormName),
      studioDate
    });
  }

  const unique = uniqueTickets(rows);

  console.log(`Parsed ${rows.length} rows, ${unique.length} unique tickets after exclusions.`);

  return unique;
}

function buildSummary(rows) {
  const now = new Date();

  const today = new Date(now.getFullYear(), now.getMonth(), now.getDate());

  const weekStart = new Date(today);
  weekStart.setDate(today.getDate() - today.getDay());

  const mtdStart = new Date(today.getFullYear(), today.getMonth(), 1);
  const end = new Date(today.getFullYear(), today.getMonth(), today.getDate(), 23, 59, 59);

  console.log(`Summary WTD range: ${weekStart.toISOString()} → ${end.toISOString()}`);
  console.log(`Summary MTD range: ${mtdStart.toISOString()} → ${end.toISOString()}`);

  const inRange = (row, start, finish) => {
    const d = row.dateObj || parseDate(row.date);
    return d && d >= start && d <= finish;
  };

  const weekRows = rows.filter(row => inRange(row, weekStart, end));
  const mtdRows = rows.filter(row => inRange(row, mtdStart, end));

  const metrics = periodRows => {
    const total = periodRows.length;
    const sentBack = periodRows.filter(row => row.sentBack).length;

    return {
      total,
      sentBack,
      sentBackRate: total ? sentBack / total * 100 : null,
      totalScore: avg(periodRows.map(row => row.ticketScore)),

      buildOverall: avg(periodRows.filter(row => row.type === 'Build').map(row => row.ticketScore)),
      buildUAE: avg(periodRows.filter(row => row.type === 'Build' && row.market === 'UAE').map(row => row.ticketScore)),
      buildJOR: avg(periodRows.filter(row => row.type === 'Build' && row.market === 'JOR').map(row => row.ticketScore)),

      updateOverall: avg(periodRows.filter(row => row.type === 'Update').map(row => row.ticketScore)),
      updateUAE: avg(periodRows.filter(row => row.type === 'Update' && row.market === 'UAE').map(row => row.ticketScore)),
      updateJOR: avg(periodRows.filter(row => row.type === 'Update' && row.market === 'JOR').map(row => row.ticketScore))
    };
  };

  const week = metrics(weekRows);
  const mtd = metrics(mtdRows);

  return [
    ['Sent back to catalog', `${mtd.sentBack} Tickets - ${fmtPct(mtd.sentBackRate)}`],
    ['Quality score for Week to date', fmtPct(week.totalScore)],
    ['MTD Total Score', fmtPct(mtd.totalScore)],
    ['MTD Build Score', `Overall: ${fmtPct(mtd.buildOverall)} | UAE: ${fmtPct(mtd.buildUAE)} | JOR: ${fmtPct(mtd.buildJOR)}`],
    ['MTD Update Score', `Overall: ${fmtPct(mtd.updateOverall)} | UAE: ${fmtPct(mtd.updateUAE)} | JOR: ${fmtPct(mtd.updateJOR)}`]
  ];
}

function getGoogleAuth(scope) {
  let credentialsText = GOOGLE_SERVICE_ACCOUNT_JSON;

  if (!credentialsText.trim().startsWith('{')) {
    credentialsText = Buffer.from(credentialsText, 'base64').toString('utf8');
  }

  const credentials = JSON.parse(credentialsText);

  return new google.auth.GoogleAuth({ credentials, scopes: [scope] });
}

// Optional manual workflow input. Only use an approved, private iStep export.
async function downloadDriveExport() {
  const auth = getGoogleAuth('https://www.googleapis.com/auth/drive.readonly');
  const drive = google.drive({ version: 'v3', auth });
  const params = { fileId: ISTEP_DRIVE_FILE_ID, supportsAllDrives: true };
  const expected = getMtdRangeForIstep().expectedExportName;
  const { data: file } = await drive.files.get({ ...params, fields: 'name,trashed,version' });
  if (file.trashed || file.name !== expected) {
    throw new Error(`Select today's month-to-date Excel export named ${expected}`);
  }
  const { data } = await drive.files.get({ ...params, alt: 'media' }, { responseType: 'arraybuffer' });
  const { data: check } = await drive.files.get({ ...params, fields: 'version' });
  if (file.version !== check.version) throw new Error('Drive file changed during download. Try again.');
  const path = './istep-export.xlsx';
  fs.writeFileSync(path, Buffer.from(data), { mode: 0o600 });
  return path;
}

async function getSheetsClient() {
  const auth = getGoogleAuth('https://www.googleapis.com/auth/spreadsheets');

  return google.sheets({ version: 'v4', auth });
}

async function updateGoogleSheet(rows) {
  console.log('Updating Google Sheet...');

  const sheets = await getSheetsClient();
  const updatedAt = new Date().toISOString();

  const rawHeaders = [
    'Reference ID',
    'Subject',
    'Ticket Score',
    'Type',
    'Market',
    'City',
    'Date',
    'Sent Back',
    'Catalogue Name',
    'Catalogue User Id',
    'Catalogue Sent Back To Catalog',
    'Catalogue City',
    'Catalogue Market',
    'Catalogue Score',
    'Catalogue Date & Time',
    'Studio Name',
    'Studio User Id',
    'Studio Sent Back To Catalog',
    'Studio City',
    'Studio Market',
    'Studio Score',
    'Studio Form Name',
    'Studio Date & Time',
    'Updated At'
  ];

  const rawValues = [
    rawHeaders,
    ...rows.map(row => [
      row.reference,
      row.subject,
      row.ticketScore,
      row.type,
      row.market,
      row.city,
      row.date,
      row.sentBack,
      row.catName,
      row.catUserId,
      row.catSentBack,
      row.catCity,
      row.catMarket,
      row.catScore,
      row.catDate,
      row.studioName,
      row.studioUserId,
      row.studioSentBack,
      row.studioCity,
      row.studioMarket,
      row.studioScore,
      row.studioFormName,
      row.studioDate,
      updatedAt
    ])
  ];

  const summaryValues = buildSummary(rows);

  await sheets.spreadsheets.values.clear({
    spreadsheetId: GOOGLE_SHEET_ID,
    range: `${RAW_SHEET_NAME}!A:Z`
  });

  await sheets.spreadsheets.values.update({
    spreadsheetId: GOOGLE_SHEET_ID,
    range: `${RAW_SHEET_NAME}!A1`,
    valueInputOption: 'USER_ENTERED',
    requestBody: { values: rawValues.map(row => row.map(value =>
      typeof value === 'string' && value.startsWith('=') ? "'" + value : value
    )) }
  });

  await sheets.spreadsheets.values.clear({
    spreadsheetId: GOOGLE_SHEET_ID,
    range: `${SUMMARY_SHEET_NAME}!A:B`
  });

  await sheets.spreadsheets.values.update({
    spreadsheetId: GOOGLE_SHEET_ID,
    range: `${SUMMARY_SHEET_NAME}!A1`,
    valueInputOption: 'USER_ENTERED',
    requestBody: { values: summaryValues }
  });

  console.log(`Updated Raw_iStep and Summary with ${rows.length} tickets.`);
}

async function downloadFromIstep() {
  const browser = await chromium.launch({
    headless: true
  });

  const page = await browser.newPage({
    viewport: {
      width: 1600,
      height: 1000
    },
    acceptDownloads: true
  });

  try {
    monitorVerification(page);
    await login(page);

    const exportClickedAt = await selectReportAndExport(page);
    const { expectedExportName } = getMtdRangeForIstep();

    console.log(`Expected export name for this run: ${expectedExportName}`);

    const filePath = await downloadLatestExport(page, expectedExportName, exportClickedAt);
    await waitForAccess(page, 'download');
    return filePath;
  } catch (error) {
    // Surface a challenge even when Playwright timed out waiting for a selector/download.
    if (!(error instanceof VerificationRequired) && verification.has(page) && !page.isClosed()) {
      await waitForAccess(page, 'iStep request', 0).catch(reason => {
        if (reason instanceof VerificationRequired) throw reason;
      });
    }
    throw error;
  } finally {
    await browser.close();
  }
}

async function main() {
  const filePath = fromDrive ? await downloadDriveExport() : await downloadFromIstep();
  const rows = parseExportFile(filePath);
  if (!rows.length) throw new Error('No rows after parsing export.');
  if (fromDrive) {
    const now = new Date();
    const inMonth = rows.some(({ dateObj: date }) => date &&
      date.getFullYear() === now.getFullYear() && date.getMonth() === now.getMonth() &&
      date.getDate() <= now.getDate());
    if (!inMonth) throw new Error('No current month tickets found in the Drive export.');
  }
  await updateGoogleSheet(rows);
}

main().catch(error => {
  if (error instanceof VerificationRequired) {
    console.error('::error title=iStep verification required::' + error.message);
    if (process.env.GITHUB_STEP_SUMMARY) {
      fs.appendFileSync(process.env.GITHUB_STEP_SUMMARY,
        '### iStep refresh blocked\n' + error.message +
        '\n\nFor a manual refresh, use the Drive option with today’s approved Excel export.\n');
    }
  } else {
    console.error('Bot failed:', error.message);
  }
  process.exitCode = 1;
});
