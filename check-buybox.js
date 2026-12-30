const cheerio = require('cheerio');
const { google } = require('googleapis');

const DELAY_MS = 4500;
const JITTER_MS = 2000;
const ASIN_TAB = 'ASINs'; // Tab containing ASINs in Column A

const HEADERS = [
  'ASIN',
  'Buy Box Status',
  'Buy Box Seller',
  'Price',
  'Availability',
  'Title',
  'URL',
  'Checked At',
];

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
const clean = (t) => (t || '').replace(/\s+/g, ' ').trim();

function pick($, selectors) {
  for (const s of selectors) {
    const text = clean($(s).first().text());
    if (text) return text;
  }
  return '';
}

function getTodayTabName() {
  // Returns YYYY-MM-DD in IST (e.g., 2026-12-30)
  return new Date().toLocaleDateString('en-CA', { timeZone: 'Asia/Kolkata' });
}

function getSheetsClient() {
  const credentials = JSON.parse(process.env.GOOGLE_SERVICE_ACCOUNT_KEY);
  const auth = new google.auth.GoogleAuth({
    credentials,
    scopes: ['https://www.googleapis.com/auth/spreadsheets'],
  });
  return google.sheets({ version: 'v4', auth });
}

async function fetchAsinsFromSheet(sheets) {
  const res = await sheets.spreadsheets.values.get({
    spreadsheetId: process.env.SPREADSHEET_ID,
    range: `${ASIN_TAB}!A:A`,
  });

  const rows = res.data.values || [];
  const rawValues = rows.flat().map((v) => String(v || '').toUpperCase().trim());

  // Automatically skips headers like "ASIN", blank rows, and invalid entries
  return [...new Set(rawValues.filter((a) => /^[A-Z0-9]{10}$/.test(a)))];
}

async function ensureDateTabExists(sheets, tabName) {
  const spreadsheetId = process.env.SPREADSHEET_ID;
  const meta = await sheets.spreadsheets.get({
    spreadsheetId,
    fields: 'sheets.properties(title,index)',
  });

  const allSheets = meta.data.sheets || [];
  const exists = allSheets.some(
    (s) => s.properties && s.properties.title === tabName
  );

  if (!exists) {
    // Find the 'ASINs' tab position and place the new date tab right after it
    const asinSheet = allSheets.find(
      (s) => s.properties && s.properties.title === ASIN_TAB
    );
    const targetIndex = asinSheet ? asinSheet.properties.index + 1 : 0;

    await sheets.spreadsheets.batchUpdate({
      spreadsheetId,
      requestBody: {
        requests: [
          {
            addSheet: {
              properties: {
                title: tabName,
                index: targetIndex,
              },
            },
          },
        ],
      },
    });
    console.log(`Created new sheet tab: "${tabName}" at position ${targetIndex}`);
  } else {
    console.log(`Tab "${tabName}" already exists. Will refresh its data.`);
  }
}

async function writeRefreshedDataToTab(sheets, tabName, rows) {
  const spreadsheetId = process.env.SPREADSHEET_ID;

  // Clear previous data in case the workflow runs more than once today
  await sheets.spreadsheets.values.clear({
    spreadsheetId,
    range: `'${tabName}'!A:H`,
  });

  // Write headers + refreshed results
  await sheets.spreadsheets.values.update({
    spreadsheetId,
    range: `'${tabName}'!A1`,
    valueInputOption: 'USER_ENTERED',
    requestBody: {
      values: [HEADERS, ...rows],
    },
  });
}

async function checkAsin(asin) {
  const url = `https://www.amazon.in/dp/${asin}`;
  const now = new Date().toLocaleString('en-IN', { timeZone: 'Asia/Kolkata' });
  let html;

  try {
    const res = await fetch(url, {
      headers: {
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36',
        'Accept-Language': 'en-IN,en;q=0.9',
        'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8',
      },
    });
    if (res.status === 404) return [asin, 'Page not found', '', '', '', '', url, now];
    html = await res.text();
  } catch (e) {
    return [asin, 'Error loading page', '', '', '', '', url, now];
  }

  const $ = cheerio.load(html);
  const titleText = $('title').text();

  if ($('form[action*="validateCaptcha"]').length > 0 || /captcha/i.test(titleText)) {
    return { captcha: true, asin };
  }

  const title = pick($, ['#productTitle']);
  if (!title) {
    return [asin, 'Listing not live / not found', '', '', '', '', url, now];
  }

  const hasCart = $('#add-to-cart-button, #buy-now-button, input[name="submit.add-to-cart"]').length > 0;
  const seeAllOptions = $('#buybox-see-all-buying-choices, #unqualifiedBuyBox').length > 0;
  const availability = pick($, ['#availability span', '#availability']);

  const seller = pick($, [
    '#sellerProfileTriggerId',
    '#merchantInfoFeature_feature_div .offer-display-feature-text-message',
    '[tabular-attribute-name="Sold by"] .tabular-buybox-text-message',
    '#merchant-info a',
    '#merchant-info',
  ]);

  const price = pick($, [
    '#corePrice_feature_div .a-price .a-offscreen',
    '#corePriceDisplay_desktop_feature_div .a-price .a-offscreen',
    '#apex_desktop .a-price .a-offscreen',
    '#priceblock_ourprice',
    '#priceblock_dealprice',
  ]);

  let status = 'No Buy Box';
  if (hasCart) status = 'Buy Box available';
  else if (seeAllOptions) status = 'No Buy Box (See all buying options)';
  else if (/unavailable/i.test(availability)) status = 'No Buy Box (Currently unavailable)';

  return [asin, status, seller, price, availability, title, url, now];
}

async function main() {
  const sheets = getSheetsClient();
  const asins = await fetchAsinsFromSheet(sheets);

  if (!asins.length) {
    console.log(`No valid ASINs found in tab "${ASIN_TAB}" (Column A).`);
    return;
  }

  const todayTab = getTodayTabName();
  console.log(`Loaded ${asins.length} unique ASIN(s) from "${ASIN_TAB}". Target tab: "${todayTab}".`);

  const results = [];
  for (let i = 0; i < asins.length; i++) {
    console.log(`Checking ${i + 1}/${asins.length}: ${asins[i]}`);
    const row = await checkAsin(asins[i]);

    if (row.captcha) {
      console.error(`CAPTCHA hit on ${row.asin}! Stopping early and saving partial results.`);
      results.push([
        row.asin,
        'CAPTCHA BLOCKED',
        '',
        '',
        '',
        '',
        `https://www.amazon.in/dp/${row.asin}`,
        new Date().toLocaleString('en-IN', { timeZone: 'Asia/Kolkata' }),
      ]);
      break;
    }

    results.push(row);
    if (i < asins.length - 1) {
      await sleep(DELAY_MS + Math.random() * JITTER_MS);
    }
  }

  if (results.length > 0) {
    await ensureDateTabExists(sheets, todayTab);
    await writeRefreshedDataToTab(sheets, todayTab, results);
    console.log(`Saved ${results.length} rows to tab "${todayTab}".`);
  }
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
