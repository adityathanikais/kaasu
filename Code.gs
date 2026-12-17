/**
 * Kaasu — a WhatsApp spend tracker that lives in one Google Sheet.
 *
 * Bank SMS (via iPhone Shortcut, Android forwarder, or simply pasted into WhatsApp) → this script →
 * row in the Sheet → instant WhatsApp alert to everyone in the household, with today's running total by category.
 * Reply to an alert with one word to categorise it; the bot remembers the payee for next time.
 * 9 pm digest: today + this week by category, who spent what, and a monthly running total.
 *
 * Setup: see README.md. Config lives in the Sheet (Config tab); nothing secret is in this file.
 */

// Your Google Sheet's ID (the long string in its URL). Set once: Project Settings → Script properties → SHEET_ID,
// or run setSheetId() after pasting the ID into the line below.
const SHEET_ID = PropertiesService.getScriptProperties().getProperty('SHEET_ID') || '';
function setSheetId() { PropertiesService.getScriptProperties().setProperty('SHEET_ID', 'PASTE_YOUR_SHEET_ID_HERE'); }
const T = { TX: 'Transactions', RULES: 'Rules', CONFIG: 'Config', DAILY: 'Daily', DASH: 'Dashboard', LOG: 'Unparsed', CATS: 'Categories' };
const TZ = 'Asia/Kolkata';

// Email senders to parse (comma-separated, editable in Config → SENDERS)

// Watchlist (optional): spends you want called out in red. Set both in the Config tab; empty by default.
//   WATCH_MERCHANTS  payee names, regex, case-insensitive               e.g.  some merchant|another one
//   WATCH_BANDS      INR amount ranges for person-to-person UPI payments  e.g.  600-720, 2100-2300
let _watch = null;
function watchlist() {
  if (_watch) return _watch;
  let merchants = null; const m = String(cfg('WATCH_MERCHANTS', '') || '').trim();
  if (m) { try { merchants = new RegExp(m, 'i'); } catch (e) { merchants = null; } }
  const bands = String(cfg('WATCH_BANDS', '') || '').split(',').map(b => b.split('-').map(n => Number(String(n).replace(/[^\d.]/g, ''))))
    .filter(b => b.length === 2 && b[0] > 0 && b[1] >= b[0]);
  return (_watch = { merchants, bands });
}

// ---------- helpers ----------
const ss = () => SpreadsheetApp.openById(SHEET_ID);
const sh = (name) => ss().getSheetByName(name);
const SECRET_KEYS = ['WA_TOKEN', 'WEBHOOK_SECRET', 'WA_PIN', 'SHEET_ID'];
function cfg(key, dflt) {
  if (SECRET_KEYS.includes(key)) { const p = PropertiesService.getScriptProperties().getProperty(key); if (p) return p; }
  const v = sh(T.CONFIG).getRange('A2:B50').getValues().find(r => r[0] === key);
  return v && v[1] !== '' ? v[1] : dflt;
}
// One-time: move WA_TOKEN (and any other secret) out of the Sheet into Script Properties, and blank the cell.
// Anyone who can view the Sheet can otherwise read the token and send messages as you.
function migrateSecrets() {
  const c = sh(T.CONFIG); const rows = c.getRange('A2:B50').getValues(); const props = PropertiesService.getScriptProperties();
  rows.forEach((r, i) => { if (SECRET_KEYS.includes(r[0]) && r[1] !== '') { props.setProperty(r[0], String(r[1])); c.getRange(i + 2, 2).setValue(''); c.getRange(i + 2, 3).setValue('moved to Script properties'); } });
  if (!props.getProperty('WEBHOOK_SECRET')) props.setProperty('WEBHOOK_SECRET', Utilities.getUuid().replace(/-/g, ''));
  Logger.log('Secrets now in Project Settings → Script properties. WEBHOOK_SECRET = ' + props.getProperty('WEBHOOK_SECRET') + '\nAdd ?k=<that> to the web app URL in Meta (callback URL) and in every Shortcut.');
  return props.getProperty('WEBHOOK_SECRET');
}
function setCfg(key, val) {
  const s = sh(T.CONFIG); const rows = s.getRange('A2:A50').getValues().flat();
  const i = rows.indexOf(key);
  if (i >= 0) s.getRange(i + 2, 2).setValue(val); else s.appendRow([key, val, '']);
}
const fmtINR = (n) => '₹' + Math.round(n).toLocaleString('en-IN');
const today = () => Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
function getOrCreate(name) { return ss().getSheetByName(name) || ss().insertSheet(name); }

// ---------- SETUP ----------
function setup() {
  const s = ss();
  const tx = getOrCreate(T.TX);
  if (tx.getLastRow() === 0) {
    tx.appendRow(['Date', 'Time', 'Amount INR', 'Currency', 'Orig Amount', 'Payee', 'Category', 'Spend', 'Source', 'Flag', 'Note', 'Id', 'Who']);
    tx.setFrozenRows(1); tx.getRange('A:A').setNumberFormat('yyyy-mm-dd');
  }
  const rules = getOrCreate(T.RULES);
  if (rules.getLastRow() === 0) {
    rules.appendRow(['Regex (case-insensitive)', 'Category', 'Spend Y/N']);
    [
      ['imps/mrt|impsopm|outward rem', 'Transfer / card payment', 'N'],
      ['zerodha|indstocks|bse limited|iccl zer|coin', 'Investment', 'N'],
      ['int\\.pd|interest credit|salary', 'Income', 'N'],
      ['tangedco', 'Electricity', 'Y'],
      ['airtel|jio', 'Telecom', 'Y'],
      ['zomato|swiggy|popeyes|nando|coffee|cafe|restaurant|cake', 'Food & dining', 'Y'],
      ['blinkit|zepto|instamart|amazon pay groc|apollo|pharm', 'Groceries & pharmacy', 'Y'],
      ['amazon|hennes|hamley|inditex|zara|lego|myntra|sephora', 'Shopping', 'Y'],
      ['netflix|spotify|youtube|canva|wix|anthropic|godaddy|apple\\.com|google', 'Subscriptions', 'Y'],
      ['indigo|irctc|agoda|hotel|oberoi|fairmont|hyatt|itc grand|uber ind|uber\\b|ola', 'Travel', 'Y'],
      ['bharat petrol|hp petrol|indian oil|toll|parking', 'Car', 'Y'],
      ['funcity|timezone|bookmy|pvr|big tree', 'Kids & entertainment', 'Y'],
      ['tanishq|jewel', 'Gold / jewellery', 'N'],
      ['urban co|salon|spa', 'Grooming', 'Y'],
    ].forEach(r => rules.appendRow(r));
    rules.setFrozenRows(1);
  }
  const c = getOrCreate(T.CONFIG);
  if (c.getLastRow() === 0) {
    c.appendRow(['Key', 'Value', 'Notes']);
    [
      ['LIVING_CAP_INR', 50000, 'Monthly cap for consumption spend'],
      ['USD_INR', 99, 'Rate used to convert USD entries'],
      ['DIGEST_HOUR', 21, 'Hour (IST) for the daily WhatsApp digest'],
      ['START_DATE', today(), 'First day of the Daily tab'],
      ['WEBAPP_URL', '', 'Paste the Web app URL after Deploy (reference only)'],
      ['WA_TOKEN', '', 'Leave blank here — put the permanent token in Project Settings → Script properties (run migrateSecrets)'],
      ['WA_PHONE_ID', '', 'WhatsApp: Phone number ID from the app dashboard (test number is fine)'],
      ['WA_RECIPIENTS', '', 'WhatsApp: numbers with country code, no +, comma-separated'],
      ['WA_TEMPLATE', 'spend_alert', 'WhatsApp: approved utility template name with one {{1}} body parameter'],
      ['WA_LANG', 'en', 'WhatsApp: template language code'],
      ['WEEK_START', 'Sun', 'Week totals start on Sun or Mon'],
      ['WA_NAMES', '', 'Who is who, e.g. 91XXXXXXXXXX=Me,91YYYYYYYYYY=Partner. Used to split totals by person'],
      ['WA_VERIFY_TOKEN', 'kaasu-verify', 'WhatsApp webhook: any word; must match what you type in Meta > WhatsApp > Configuration'],
      ['WATCH_MERCHANTS', '', 'Optional watchlist: payee names to call out in red, separated by | (e.g. merchant one|merchant two)'],
      ['WATCH_BANDS', '', 'Optional watchlist: INR amount ranges for person-to-person UPI payments, e.g. 600-720, 2100-2300 (no commas inside a number)'],
    ].forEach(r => c.appendRow(r));
    c.setFrozenRows(1);
  }
  const log = getOrCreate(T.LOG);
  if (log.getLastRow() === 0) { log.appendRow(['When', 'Source', 'Text']); log.setFrozenRows(1); }
  ensureCategories();

  buildDaily();
  buildDashboard();

  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('dailyDigest').timeBased().atHour(Number(cfg('DIGEST_HOUR', 21))).everyDays(1).inTimezone(TZ).create();
  Logger.log('Setup done. Fill Config (WA_* rows), put WA_TOKEN in Script properties, run migrateSecrets(), then testWhatsApp().');
}

// ---------- DAILY + DASHBOARD (formula-driven, live) ----------
function buildDaily() {
  const d = getOrCreate(T.DAILY); d.clear();
  d.appendRow(['Date', 'Spend', 'Flagged #', 'Flagged ₹', 'Month to date', 'Cap remaining', 'Transfers/payments']);
  const start = new Date(cfg('START_DATE', today()));
  const rows = [];
  for (let i = 0; i < 400; i++) {
    const r = i + 2;
    rows.push([
      new Date(start.getTime() + i * 86400000),
      `=SUMIFS(${T.TX}!$C:$C,${T.TX}!$A:$A,A${r},${T.TX}!$H:$H,"Y")`,
      `=COUNTIFS(${T.TX}!$A:$A,A${r},${T.TX}!$J:$J,"<>")`,
      `=SUMIFS(${T.TX}!$C:$C,${T.TX}!$A:$A,A${r},${T.TX}!$J:$J,"<>")`,
      `=SUMIFS(${T.TX}!$C:$C,${T.TX}!$A:$A,">="&EOMONTH(A${r},-1)+1,${T.TX}!$A:$A,"<="&A${r},${T.TX}!$H:$H,"Y")`,
      `=IFERROR(VLOOKUP("LIVING_CAP_INR",${T.CONFIG}!$A:$B,2,FALSE),0)-E${r}`,
      `=SUMIFS(${T.TX}!$C:$C,${T.TX}!$A:$A,A${r},${T.TX}!$H:$H,"N",${T.TX}!$G:$G,"<>Income")`,
    ]);
  }
  d.getRange(2, 1, rows.length, 7).setValues(rows);
  d.getRange('A:A').setNumberFormat('yyyy-mm-dd'); d.getRange('B:G').setNumberFormat('#,##0');
  d.setFrozenRows(1);
}

function buildDashboard() {
  const d = getOrCreate(T.DASH); d.clear(); d.getCharts().forEach(c => d.removeChart(c));
  const TX = T.TX, C = T.CONFIG, D = T.DAILY;
  const mtd = (crit) => `SUMIFS(${TX}!$C:$C,${TX}!$A:$A,">="&EOMONTH(TODAY(),-1)+1,${TX}!$A:$A,"<="&TODAY()${crit})`;
  const v = [
    ['SPEND', '', '', 'WATCHLIST', ''],
    ['Today', `=SUMIFS(${TX}!$C:$C,${TX}!$A:$A,TODAY(),${TX}!$H:$H,"Y")`, '', 'This month — count', `=COUNTIFS(${TX}!$A:$A,">="&EOMONTH(TODAY(),-1)+1,${TX}!$J:$J,"<>")`],
    ['Month to date', `=${mtd(',' + TX + '!$H:$H,"Y"')}`, '', 'This month — amount', `=${mtd(',' + TX + '!$J:$J,"<>"')}`],
    ['Monthly cap', `=IFERROR(VLOOKUP("LIVING_CAP_INR",${C}!$A:$B,2,FALSE),0)`, '', 'Last 30 days — count', `=COUNTIFS(${TX}!$A:$A,">="&TODAY()-30,${TX}!$J:$J,"<>")`],
    ['Remaining', '=B4-B3', '', 'All time — amount', `=SUMIFS(${TX}!$C:$C,${TX}!$J:$J,"<>")`],
    ['Days left in month', '=EOMONTH(TODAY(),0)-TODAY()', '', '', ''],
    ['Safe per day', '=IF(B6>0,B5/B6,B5)', '', 'TOP PAYEES — this month', ''],
    ['Pace (MTD ÷ days so far × days in month)', '=B3/DAY(TODAY())*DAY(EOMONTH(TODAY(),0))', '', `=IFERROR(QUERY(${TX}!A:H,"select F, sum(C) where H='Y' and A >= date '"&TEXT(EOMONTH(TODAY(),-1)+1,"yyyy-mm-dd")&"' group by F order by sum(C) desc limit 10 label sum(C) ''",0),"no spend yet")`, ''],
    ['', '', '', '', ''],
    ['BY CATEGORY — this month', '', '', '', ''],
    [`=IFERROR(QUERY(${TX}!A:H,"select G, sum(C) where H='Y' and A >= date '"&TEXT(EOMONTH(TODAY(),-1)+1,"yyyy-mm-dd")&"' group by G order by sum(C) desc label sum(C) ''",0),"no spend yet")`, '', '', '', ''],
  ];
  d.getRange(1, 1, v.length, 5).setValues(v);
  d.getRange('A24').setValue('LAST 14 DAYS');
  d.getRange('A25').setFormula(`=QUERY(${D}!A:D,"select A,B,C,D where A <= date '"&TEXT(TODAY(),"yyyy-mm-dd")&"' and A > date '"&TEXT(TODAY()-14,"yyyy-mm-dd")&"' order by A desc",1)`);
  d.getRange('B2:B8').setNumberFormat('#,##0'); d.getRange('E2:E20').setNumberFormat('#,##0'); d.getRange('B11:B22').setNumberFormat('#,##0');
  ['A1', 'D1', 'A10', 'D7', 'A24'].forEach(a => d.getRange(a).setFontWeight('bold'));
  d.setColumnWidth(1, 260); d.setColumnWidth(4, 260); d.setFrozenRows(1);
  // charts
  const line = d.newChart().setChartType(Charts.ChartType.LINE).addRange(sh(D).getRange('A2:B400'))
    .setOption('title', 'Daily spend').setPosition(1, 7, 0, 0).setOption('width', 520).setOption('height', 240).build();
  d.insertChart(line);
  const bar = d.newChart().setChartType(Charts.ChartType.BAR).addRange(d.getRange('A11:B22'))
    .setOption('title', 'By category — this month').setPosition(14, 7, 0, 0).setOption('width', 520).setOption('height', 240).build();
  d.insertChart(bar);
}

// ---------- CATEGORISE + FLAG + APPEND ----------
// ---------- CATEGORIES (fixed list; edit the Categories tab to change names, emoji or aliases) ----------
const DEFAULT_CATEGORIES = [
  // Category,        Emoji, Spend, Aliases people may type when tagging (comma-separated)
  ['Food & dining',   '🍔', 'Y', 'food, dining, lunch, dinner, breakfast, brunch, coffee, tea, snacks, restaurant, cafe, eat, eating out, zomato, swiggy, biryani, juice'],
  ['Groceries',       '🛒', 'Y', 'groceries, grocery, veg, vegetables, fruits, milk, supermarket, blinkit, zepto, instamart, provisions'],
  ['Shopping',        '🛍️', 'Y', 'shopping, shop, clothes, dress, shoes, amazon, myntra, electronics, furniture'],
  ['Transport',       '🚗', 'Y', 'transport, cab, taxi, uber, ola, auto, rapido, petrol, diesel, fuel, parking, toll, car, car wash, metro, bus, fastag'],
  ['Travel',          '✈️', 'Y', 'travel, hotel, hotels, stay, flight, flights, trip, vacation, holiday, train, resort, airbnb'],
  ['Home & bills',    '🏠', 'Y', 'home, bills, bill, electricity, eb, water, gas, internet, wifi, broadband, phone, recharge, mobile, maintenance, rent, plumber, electrician'],
  ['Health',          '💊', 'Y', 'health, medical, medicine, medicines, pharmacy, chemist, doctor, hospital, clinic, lab, dentist, gym, apollo'],
  ['Kids',            '👶', 'Y', 'kids, kid, baby, children, school, toys, daycare, montessori, diapers'],
  ['Fun',             '🎬', 'Y', 'fun, entertainment, movie, movies, cinema, games, outing, party, concert, books'],
  ['Personal care',   '🧴', 'Y', 'personal care, care, salon, spa, haircut, grooming, beauty, barber, cosmetics'],
  ['Help & staff',    '🧑‍🔧', 'Y', 'help, staff, driver, maid, cook, nanny, helper, watchman, ironing'],
  ['Subscriptions',   '💳', 'Y', 'subscription, subscriptions, subs, netflix, spotify, apple, google, app, software'],
  ['Gifts & giving',  '🎁', 'Y', 'gift, gifts, giving, donation, temple, church, wedding, charity, function'],
  ['Watchlist',       '🔴', 'Y', 'watchlist, watch'],
  ['Other',           '📦', 'Y', 'other, misc, miscellaneous'],
  ['Untagged',        '👤', 'Y', ''],
  ['Transfer',        '↔️', 'N', 'transfer, self, moved, family, mom, dad, amma, appa, card payment, credit card, cc, bill payment, loan, emi, not spend, notspend, skip, ignore'],
  ['Investment',      '📈', 'N', 'invest, investment, sip, mf, mutual fund, stocks, shares, zerodha, gold, jewellery, jewelry, fd, ppf, nps'],
  ['Income',          '💰', 'N', 'income, salary, refund, cashback, reimbursement'],
  ['Cash withdrawal', '🏧', 'N', 'atm, cash, withdrawal, withdrew'],
];
// Old names that may still be in Rules/Transactions → new names.
const CATEGORY_RENAMES = { 'Food': 'Food & dining', 'Driver': 'Help & staff', 'Car wash': 'Transport', 'Car': 'Transport',
  'Electricity': 'Home & bills', 'Telecom': 'Home & bills', 'Groceries & pharmacy': 'Groceries', 'Kids & entertainment': 'Kids',
  'Gold / jewellery': 'Investment', 'Grooming': 'Personal care', 'Transfer / card payment': 'Transfer', 'Person · untagged': 'Untagged', 'Uncategorised': 'Untagged' };

// Fixed = committed, recurring money (rent, bills, subscriptions, staff, EMIs). Variable = everything you decide day to day.
const DEFAULT_FIXED = ['Home & bills', 'Subscriptions', 'Help & staff'];
function ensureCategories() {
  const c = getOrCreate(T.CATS);
  if (c.getLastRow() === 0) {
    c.appendRow(['Category', 'Emoji', 'Spend Y/N', 'Aliases (comma-separated words people can reply with)', 'Fixed Y/N']);
    DEFAULT_CATEGORIES.forEach(r => c.appendRow([...r, DEFAULT_FIXED.includes(r[0]) ? 'Y' : 'N']));
    c.setFrozenRows(1); c.setColumnWidth(4, 600);
  } else if (String(c.getRange(1, 5).getValue() || '') === '') {
    // Older sheet: add the Fixed column with sensible defaults (edit the Y/N cells, or say "fixed kids" / "variable kids" in chat).
    c.getRange(1, 5).setValue('Fixed Y/N');
    const names = c.getRange(2, 1, Math.max(c.getLastRow() - 1, 1), 1).getValues().map(r => String(r[0]).trim());
    c.getRange(2, 5, names.length, 1).setValues(names.map(n => [DEFAULT_FIXED.includes(n) ? 'Y' : 'N']));
  }
  return c;
}
let _cats = null;
function getCategories() {
  if (_cats) return _cats;
  const c = ensureCategories();
  const rows = c.getLastRow() < 2 ? [] : c.getRange(2, 1, c.getLastRow() - 1, 5).getValues();
  _cats = rows.filter(r => r[0]).map(r => ({ name: String(r[0]).trim(), emoji: String(r[1] || '').trim(), spend: String(r[2] || 'Y').toUpperCase().startsWith('N') ? 'N' : 'Y',
    aliases: String(r[3] || '').toLowerCase().split(',').map(a => a.trim()).filter(Boolean), fixed: String(r[4] || 'N').toUpperCase().startsWith('Y') }));
  return _cats;
}
const isFixed = (cat) => { const c = catByName(cat); return !!(c && c.fixed); };
// "fixed kids" / "variable subscriptions" — flip a category.
function setFixed(name, fixed) {
  const c = ensureCategories(); const cat = matchCategory(name) || catByName(name); if (!cat) return null;
  const names = c.getRange(2, 1, Math.max(c.getLastRow() - 1, 1), 1).getValues().map(r => String(r[0]).trim());
  const i = names.indexOf(cat.name); if (i < 0) return null;
  c.getRange(i + 2, 5).setValue(fixed ? 'Y' : 'N'); _cats = null; return catByName(cat.name);
}
const catByName = (name) => getCategories().find(c => c.name.toLowerCase() === String(name || '').toLowerCase());
const catEmoji = (name) => { const c = catByName(name); return c ? c.emoji : '•'; };
const normaliseCategory = (name) => { const n = CATEGORY_RENAMES[name] || name; return catByName(n) ? catByName(n).name : null; };
// Map what a person typed ("hotel", "cab", "Food & dining") to a category, or null if it isn't one.
function matchCategory(text) {
  const t = String(text || '').toLowerCase().replace(/[^a-z0-9&/ ]/g, ' ').replace(/\s+/g, ' ').trim();
  if (!t) return null;
  const cats = getCategories();
  let hit = cats.find(c => c.name.toLowerCase() === t) || cats.find(c => c.aliases.includes(t));
  if (hit) return hit;
  const words = t.split(' ');
  if (words.length > 3) return null; // sentences are conversation, not tags
  for (const w of words) { hit = cats.find(c => c.aliases.includes(w) || c.name.toLowerCase() === w); if (hit) return hit; }
  return null;
}
function matchCategoryExact(text) { const t = String(text || '').toLowerCase().trim(); return getCategories().find(c => c.name.toLowerCase() === t || c.aliases.includes(t)) || null; }
// "amazon now groceries" → { needle: "amazon now", cat: Groceries }. Category is matched from the end (1 or 2 words).
function splitNeedleCategory(text) {
  const w = String(text).trim().split(/\s+/).filter(Boolean);
  for (const n of [2, 1]) {
    if (w.length <= n) continue;
    const cat = matchCategoryExact(w.slice(-n).join(' '));
    if (cat) return { needle: w.slice(0, -n).join(' '), cat };
  }
  return null;
}
function categoryMenu() { // short reply-with-one-of list
  return getCategories().filter(c => c.name !== 'Untagged' && c.name !== 'Watchlist' && c.name !== 'Income')
    .map(c => `${c.emoji} ${(c.aliases[0] || c.name.toLowerCase())}`).join(' · ');
}

function categorise(payee) {
  const rules = sh(T.RULES).getRange(2, 1, Math.max(sh(T.RULES).getLastRow() - 1, 1), 3).getValues();
  for (const [rx, cat, spend] of rules) {
    if (!rx) continue;
    try { if (new RegExp(rx, 'i').test(payee)) { const name = normaliseCategory(cat) || 'Other'; const c = catByName(name); return { cat: name, spend: c ? c.spend : ((spend || 'Y').toString().toUpperCase()) }; } } catch (e) {}
  }
  // No rule matched. A person's name (2–4 words, letters only, no business words) → Untagged so you can reply with who/what it was.
  const p = String(payee || '').trim();
  const words = p.split(/\s+/);
  const looksLikePerson = words.length >= 2 && words.length <= 4 && /^[A-Za-z .'-]+$/.test(p)
    && !/\b(ltd|llp|pvt|private|limited|store|stores|mart|shop|enterprises?|traders?|agenc|services?|solutions?|tech|foods?|cafe|hotel|restaurant|bazaar|supermarket|pharma|medical|clinic|hospital|school|academy|online|india|retail|co\b|mall|developm|builders?|constructions?|motors?|auto|fuel|petrol|textiles?|jewel|silks?|sweets?|bakery|dairy|farms?)/i.test(p);
  return { cat: looksLikePerson ? 'Untagged' : 'Other', spend: 'Y' };
}

// ---------- REPAIR: re-categorise everything against the clean list and drop junk rules. Safe to run any time. ----------
function repairData() {
  _cats = null; ensureCategories();
  if (String(sh(T.TX).getRange(1, 13).getValue()) !== 'Who') sh(T.TX).getRange(1, 13).setValue('Who');
  const valid = new Set(getCategories().map(c => c.name));
  // 1. Rules: rename old categories, delete rows whose category is not a real one (e.g. learned from a stray reply).
  const rules = sh(T.RULES); let removed = 0, renamed = 0;
  if (rules.getLastRow() >= 2) {
    const rows = rules.getRange(2, 1, rules.getLastRow() - 1, 3).getValues();
    for (let i = rows.length - 1; i >= 0; i--) {
      const [rx, cat] = rows[i]; const n = normaliseCategory(cat);
      if (!rx) continue;
      if (!n) { rules.deleteRow(i + 2); removed++; continue; }
      if (n !== cat) { rules.getRange(i + 2, 2, 1, 2).setValues([[n, catByName(n).spend]]); renamed++; }
    }
    // Split the old mixed rules so pharmacies → Health and cabs → Transport.
    const all = rules.getRange(2, 1, rules.getLastRow() - 1, 1).getValues().flat().map(String);
    const hasHealth = all.some(r => /apollo\|pharm/i.test(r) && !/blinkit/i.test(r));
    const hasCabs = all.some(r => /^uber\|ola/i.test(r));
    const fixes = [];
    if (!hasHealth) fixes.push(['apollo|pharm|medplus|netmeds|1mg|practo|diagnos|hospital|clinic', 'Health', 'Y']);
    if (!hasCabs) fixes.push(['uber|ola\\b|rapido|fastag|metro', 'Transport', 'Y']);
    if (fixes.length) { rules.insertRowsAfter(1, fixes.length); rules.getRange(2, 1, fixes.length, 3).setValues(fixes); }
  }
  // 2. Transactions: any row whose category is not in the list gets re-categorised from the rules.
  const tx = sh(T.TX); let fixed = 0;
  if (tx.getLastRow() >= 2) {
    const rows = tx.getRange(2, 1, tx.getLastRow() - 1, 12).getValues();
    rows.forEach((r, i) => {
      const cur = String(r[6]); const n = normaliseCategory(cur);
      if (n && n !== 'Untagged' && valid.has(n)) { if (n !== cur) { tx.getRange(i + 2, 7, 1, 2).setValues([[n, catByName(n).spend]]); fixed++; } return; }
      const { cat, spend } = categorise(String(r[5]));
      if (cat !== cur || spend !== r[7]) { tx.getRange(i + 2, 7, 1, 2).setValues([[cat, spend]]); fixed++; }
    });
  }
  try { buildDashboard(); } catch (e) {}
  const msg = `🧹 Repaired: ${fixed} transactions re-categorised, ${renamed} rules renamed, ${removed} junk rules removed.`;
  Logger.log(msg); return msg;
}
function flagFor(amountInr, payee, source) {
  const w = watchlist(); if (w.merchants && w.merchants.test(payee)) return 'watchlist';
  const upiP2P = /sms/i.test(source) && !/zomato|swiggy|blinkit|zepto|amazon|apollo|airtel|uber|agoda|indigo/i.test(payee);
  if (upiP2P && w.bands.some(([lo, hi]) => amountInr >= lo && amountInr <= hi)) return 'amount-band';
  return '';
}
function addTx({ amountInr, currency = 'INR', orig = null, payee, source, id = '', note = '', who = '', date = '', category = null }) {
  who = whoName(who);
  const txDate = /^\d{4}-\d{2}-\d{2}$/.test(date) ? date : Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  const tx = sh(T.TX);
  if (id) {
    const ids = tx.getRange(2, 12, Math.max(tx.getLastRow() - 1, 1), 1).getValues().flat();
    if (ids.includes(id)) return null;
  }
  const { cat, spend } = category ? { cat: category.name, spend: category.spend } : categorise(payee);
  const flag = flagFor(amountInr, payee, source);
  const now = new Date();
  tx.appendRow([txDate, Utilities.formatDate(now, TZ, 'HH:mm'), Math.round(amountInr * 100) / 100,
    currency, orig ?? amountInr, payee, cat, spend, source, flag, note, id, who]);
  const rowNum = tx.getLastRow();
  const row = { amountInr, currency, orig, payee, cat, spend, source, flag, rowNum, who, date: txDate };
  const results = pingTx(row) || []; // every rupee out pings; transfers show as 'not counted'
  // Remember the WhatsApp message ids of this ping so a reply to it can be matched back to this row.
  try {
    const ids = results.map(r => { try { return JSON.parse(r.getContentText()).messages[0].id; } catch (e) { return null; } }).filter(Boolean);
    if (ids.length) tx.getRange(rowNum, 11).setValue([note, ...ids].filter(Boolean).join(' '));
  } catch (e) {}
  return row;
}

function send(text) {
  return String(cfg('WA_RECIPIENTS', '')).split(',').map(x => x.replace(/\D/g, '')).filter(x => x.length >= 10).map(num => sendWhatsApp(num, text));
}
// ---------- WHATSAPP (Meta Cloud API) ----------
// Config: WA_TOKEN (permanent system-user token), WA_PHONE_ID (phone number ID from the Meta app dashboard),
// WA_RECIPIENTS (comma-separated, country code no +, e.g. 91XXXXXXXXXX,91YYYYYYYYYY), WA_TEMPLATE (approved utility template with one {{1}} body param), WA_LANG (en).
// Sends free text if the recipient messaged the number in the last 24h; otherwise falls back to the template.
function sendWhatsApp(to, html) {
  const token = cfg('WA_TOKEN'), phoneId = cfg('WA_PHONE_ID'); if (!token || !phoneId) return;
  const text = html.replace(/<[^>]+>/g, '');
  if (windowOpen(to) === false) return sendWhatsAppTemplate(to, text); // we know this person hasn't messaged in 24h: template straight away
  // Free text keeps the line breaks and monospace tables. It only delivers if this person has messaged us in the last 24h;
  // if not, Meta sends a 'failed' status to the webhook and handleWhatsAppWebhook resends the same content as a template.
  const r = waPost({ messaging_product: 'whatsapp', to, type: 'text', text: { body: text } });
  if (r.getResponseCode() < 300) {
    try { const id = JSON.parse(r.getContentText()).messages[0].id; CacheService.getScriptCache().put('wa:' + id, text.slice(0, 1000), 21600); } catch (e) {}
    return r;
  }
  logUnparsed('WhatsApp text', r.getContentText());
  return sendWhatsAppTemplate(to, text);
}
// WhatsApp only delivers free text to someone who has messaged the bot in the last 24h. For everyone else, only a template
// delivers. `kaasu_alert` is a real alert, not a one-liner: bold payment line, category, today / week / month, top categories,
// and a "Got it" button — tapping it counts as messaging the bot, which lets that person reply (tag, delete, details) for 24h.
const TEMPLATE_V2 = 'kaasu_alert';
// Remember when each person last messaged us, so out-of-window alerts go straight to the template (no failed text first).
function noteInbound(from) { try { PropertiesService.getScriptProperties().setProperty('win:' + from, String(Date.now())); } catch (e) {} }
function windowOpen(to) { const t = Number(PropertiesService.getScriptProperties().getProperty('win:' + to) || 0); return t ? (Date.now() - t) < 23.5 * 3600 * 1000 : null; }
const flatLine = (x) => String(x).replace(/```/g, '').replace(/[*_]/g, '').replace(/\s*\n+\s*/g, ' · ').replace(/\s{2,}/g, ' ').trim().replace(/^(?:· )+|(?: ·)+$/g, '').replace(/^·$/, '').trim();
function templateParams(text) {
  const lines = String(text).replace(/```/g, '').split('\n');
  const a = flatLine(lines[0]).slice(0, 120) || 'Kaasu';
  // Everything after the first line, minus the today/week blocks (params 3–5 carry those) and the tagging prompt.
  const b = flatLine(lines.slice(1).join('\n').replace(/\*Today[\s\S]*$/, '').replace(/_What was this\?[\s\S]*$/, '')).slice(0, 400) || 'Daily summary';
  const cats = byCategory(r => dateStr(r[0]) === today()).slice(0, 4).map(([c, v]) => `${catEmoji(c)} ${c} ${Math.round(v).toLocaleString('en-IN')}`).join(' · ') || 'nothing yet';
  return [a, b, fmtINR(todaySpend()), `Week ${fmtINR(weekSpend())} · Month ${fmtINR(monthToDate())}`, cats.slice(0, 300)];
}
function sendWhatsAppTemplate(to, text) {
  const lang = { code: cfg('WA_LANG', 'en') }; const cache = CacheService.getScriptCache();
  if (cfg('WA_TEMPLATE_V2', 'on') !== 'off' && !cache.get('tpl2:down')) {
    const r = waPost({ messaging_product: 'whatsapp', to, type: 'template', template: { name: TEMPLATE_V2, language: lang,
      components: [{ type: 'body', parameters: templateParams(text).map(t => ({ type: 'text', text: t })) },
                   { type: 'button', sub_type: 'quick_reply', index: '0', parameters: [{ type: 'payload', payload: 'KAASU_OPEN' }] }] } });
    if (r.getResponseCode() < 300) return r;
    logUnparsed('WhatsApp template v2', r.getContentText());
    cache.put('tpl2:down', '1', 1800); // not approved yet / paused: use the old template for the next 30 min instead of failing every alert
  }
  const flat = flatLine(text).slice(0, 1000);
  const r = waPost({ messaging_product: 'whatsapp', to, type: 'template', template: { name: cfg('WA_TEMPLATE', 'spend_alert'), language: lang,
    components: [{ type: 'body', parameters: [{ type: 'text', text: flat }] }] } });
  if (r.getResponseCode() >= 300) logUnparsed('WhatsApp template', r.getContentText());
  return r;
}
const graphGet = (path) => { try { return JSON.parse(UrlFetchApp.fetch('https://graph.facebook.com/v21.0/' + path, { headers: { Authorization: 'Bearer ' + cfg('WA_TOKEN') }, muteHttpExceptions: true }).getContentText()); } catch (e) { return {}; } };
// WhatsApp Business Account ID: Config WA_WABA_ID if set, otherwise discovered from the token and remembered.
function wabaId() {
  let id = String(cfg('WA_WABA_ID', '')).replace(/\D/g, ''); if (id) return id;
  const phone = String(cfg('WA_PHONE_ID', '')); const cands = [];
  ((graphGet('debug_token?input_token=' + cfg('WA_TOKEN')).data || {}).granular_scopes || []).forEach(sc => (sc.target_ids || []).forEach(t => cands.push(String(t))));
  if (!cands.length) (graphGet('me/businesses').data || []).forEach(b => ['owned_whatsapp_business_accounts', 'client_whatsapp_business_accounts'].forEach(k => (graphGet(b.id + '/' + k).data || []).forEach(w => cands.push(String(w.id)))));
  for (const c of [...new Set(cands)]) { if ((graphGet(c + '/phone_numbers').data || []).some(n => String(n.id) === phone)) { setCfg('WA_WABA_ID', c); return c; } }
  return '';
}
// Creates the kaasu_alert template (admin: "setup template" in chat, or run createTemplateV2 in the editor).
function createTemplateV2() { const out = createTemplateV2_(); Logger.log(out); return out; }
function createTemplateV2_() {
  const waba = wabaId(); if (!waba) return 'I could not find your WhatsApp Business Account ID. Put it in the Config tab as WA_WABA_ID, or send: setup template 1234567890';
  const payload = { name: TEMPLATE_V2, language: 'en', category: 'UTILITY', components: [
    { type: 'BODY', text: 'Kaasu · *{{1}}*\n{{2}}\n\n*Today {{3}}* · {{4}}\n{{5}}\n\nTap *Got it* to reply here for 24 hours: tag a payment, delete one, or ask for details.',
      example: { body_text: [['💸 ₹620 · Zomato', '🍔 Food & dining · 13:05 · IDFC · Asha', '₹1,840', 'Week ₹6,210 · Month ₹24,900', '🍔 Food & dining 1,220 · 🛒 Groceries 620']] } },
    { type: 'BUTTONS', buttons: [{ type: 'QUICK_REPLY', text: 'Got it' }] }] };
  const r = UrlFetchApp.fetch(`https://graph.facebook.com/v21.0/${waba}/message_templates`, { method: 'post', contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + cfg('WA_TOKEN') }, payload: JSON.stringify(payload), muteHttpExceptions: true });
  let j = {}; try { j = JSON.parse(r.getContentText()); } catch (e) {}
  if (r.getResponseCode() < 300) { CacheService.getScriptCache().remove('tpl2:down'); return `✅ Template ${TEMPLATE_V2} submitted (status ${j.status || 'PENDING'}). Send *template status* in a few minutes; once APPROVED, out-of-window alerts switch to it automatically.`; }
  if (j.error && /already exists/i.test(j.error.error_user_msg || j.error.message || '')) return templateStatus();
  return `❌ Meta said: ${(j.error && (j.error.error_user_msg || j.error.message)) || r.getContentText().slice(0, 300)}`;
}
function templateStatus() { const out = templateStatus_(); Logger.log(out); return out; }
function templateStatus_() {
  const waba = wabaId(); if (!waba) return 'I could not find your WhatsApp Business Account ID — put it in the Config tab as WA_WABA_ID.';
  const j = graphGet(`${waba}/message_templates?fields=name,status,category,rejected_reason,quality_score&limit=50`);
  if (j.error) return `❌ ${j.error.message}`;
  const all = j.data || []; const t = all.find(x => x.name === TEMPLATE_V2);
  if (t && t.status === 'APPROVED') CacheService.getScriptCache().remove('tpl2:down');
  // Category matters: Meta frequency-caps MARKETING templates per user (error 131049) and may recategorise a template on review.
  const lines = all.map(x => `• ${x.name}: *${x.status}* · ${x.category}` + (x.rejected_reason && x.rejected_reason !== 'NONE' ? ` (${x.rejected_reason})` : '') + (x.quality_score && x.quality_score.score ? ` · quality ${x.quality_score.score}` : ''));
  return (t ? `${TEMPLATE_V2} is ${t.status === 'APPROVED' ? 'in use for anyone outside the 24h window' : t.status}.` : `${TEMPLATE_V2} doesn't exist yet — send *setup template*.`) + `\n\n` + lines.join('\n') +
    (all.some(x => x.category === 'MARKETING') ? `\n\n⚠️ A MARKETING template gets throttled per person by Meta (error 131049). Alerts must be UTILITY.` : '');
}
function waPost(payload) {
  return UrlFetchApp.fetch(`https://graph.facebook.com/v21.0/${cfg('WA_PHONE_ID')}/messages`, { method: 'post', contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + cfg('WA_TOKEN') }, payload: JSON.stringify(payload), muteHttpExceptions: true });
}
// Connectivity test using Meta's pre-approved hello_world template (works before spend_alert is approved).
// After it arrives, REPLY to it from each phone: that opens a 24-hour window in which plain-text alerts deliver.
function testHelloWorld() {
  const token = cfg('WA_TOKEN'), phoneId = cfg('WA_PHONE_ID');
  String(cfg('WA_RECIPIENTS', '')).split(',').map(x => x.replace(/\D/g, '')).filter(x => x.length >= 10).forEach(to => {
    const r = UrlFetchApp.fetch(`https://graph.facebook.com/v21.0/${phoneId}/messages`, { method: 'post', contentType: 'application/json', headers: { Authorization: 'Bearer ' + token },
      payload: JSON.stringify({ messaging_product: 'whatsapp', to, type: 'template', template: { name: 'hello_world', language: { code: 'en_US' } } }), muteHttpExceptions: true });
    Logger.log(to + ' → ' + r.getResponseCode() + ' ' + r.getContentText());
  });
}
// One-time: registers the phone number with the Cloud API (fixes error 133010 "Account not registered").
// Put a 6-digit PIN of your choice in Script properties as WA_PIN first, then run once.
function registerNumber() {
  const token = cfg('WA_TOKEN'), phoneId = cfg('WA_PHONE_ID');
  const r = UrlFetchApp.fetch(`https://graph.facebook.com/v21.0/${phoneId}/register`, { method: 'post', contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + token }, payload: JSON.stringify({ messaging_product: 'whatsapp', pin: String(cfg('WA_PIN', '')) }), muteHttpExceptions: true });
  Logger.log(r.getResponseCode() + ' ' + r.getContentText());
}
function testWhatsApp() { String(cfg('WA_RECIPIENTS', '')).split(',').map(x => x.replace(/\D/g, '')).filter(x => x.length >= 10).forEach(n => Logger.log(sendWhatsApp(n, '✅ Spend tracker connected.').getContentText())); }

function pingTx(r) {
  const amt = (r.currency === 'USD' ? `$${Math.abs(r.orig)} (${fmtINR(Math.abs(r.amountInr))})` : fmtINR(Math.abs(r.amountInr))) + (r.amountInr < 0 ? ' refund' : '');
  const refund = r.amountInr < 0;
  const icon = refund ? '↩️' : r.flag ? '🔴' : r.spend === 'Y' ? '💸' : '↔️';
  const when = Utilities.formatDate(new Date(), TZ, 'HH:mm');
  const src = String(r.source || '').replace(/ SMS$/i, '');
  const who = niceName(r.payee);
  const tag = refund ? `${catEmoji(r.cat)} ${r.cat} · back in the account, total reduced` : r.spend === 'Y' ? `${catEmoji(r.cat)} ${r.cat}` : `${catEmoji(r.cat)} ${r.cat} · moved, not spent`;
  const stamp = r.date && r.date !== today() ? Utilities.formatDate(parseDate(r.date), TZ, 'EEE d MMM') : when;
  let msg = `${icon} *${amt}* · ${who}\n${tag} · ${stamp} · ${src}` + (names().length > 1 ? ` · ${r.who}` : '') + `\n\n` + todayBlock();
  if (r.flag) { const n = flaggedMonth(); msg += `\n\n⚠️ ${r.flag === 'watchlist' ? 'Watchlist merchant' : 'Watchlist amount range'} — ${n.count} this month, ${fmtINR(n.amount)}.`; }
  if (!refund && (r.cat === 'Untagged' || r.cat === 'Other')) msg += `\n\n_What was this? Reply to this message with one word:_ ${shortMenu()}`;
  return send(msg);
}
const niceName = (p) => { const s = String(p || '').trim(); return /[a-z]/.test(s) ? s : titleCase(s); };
function shortMenu() { return 'food · groceries · shopping · cab · travel · bills · health · kids · fun · help · gift · transfer'; }
// Aligned table: "🍔 Food & dining      1,439". WhatsApp renders ``` blocks in monospace.
function catTable(list, limit) {
  const rows = list.slice(0, limit);
  if (!rows.length) return '```\n  nothing yet\n```';
  const w = Math.max(...rows.map(([c]) => c.length), 8);
  return '```\n' + rows.map(([c, v]) => `${catEmoji(c)} ${c.padEnd(w)} ${Math.round(v).toLocaleString('en-IN').padStart(8)}`).join('\n') + '\n```';
}
function catLines(list, limit) { return catTable(list, limit); }
function names() { return [...new Set(String(cfg('WA_NAMES', '')).split(',').map(p => (p.split('=')[1] || '').trim()).filter(Boolean))]; }
// "Ravi 1,849 · Asha 620" — only when more than one person is set up.
function whoLine(rows) {
  if (names().length < 2) return '';
  const m = {}; rows.filter(r => r[7] === 'Y').forEach(r => { const w = r[12] || names()[0]; m[w] = (m[w] || 0) + Number(r[2]); });
  const parts = names().map(n => `${n} ${fmtINR(m[n] || 0)}`);
  return `\n👥 ${parts.join(' · ')}`;
}
// "Not counted" block: transfers / investments / card payments, grouped by who they went to.
function nonSpendTable(rows) {
  const m = {}; rows.filter(r => r[7] !== 'Y' && r[6] !== 'Income').forEach(r => { const k = `${r[6]}|${shortName(r[5])}`; m[k] = (m[k] || 0) + Number(r[2]); });
  const list = Object.entries(m).sort((a, b) => b[1] - a[1]).slice(0, 6);
  if (!list.length) return '';
  const total = list.reduce((a, [, v]) => a + v, 0);
  const w = Math.max(...list.map(([k]) => k.split('|')[1].length), 8);
  return `\n_Not counted ${fmtINR(total)}_ (moved, not spent)\n\`\`\`\n` + list.map(([k, v]) => { const [cat, who] = k.split('|'); return `${catEmoji(cat)} ${who.padEnd(w)} ${Math.round(v).toLocaleString('en-IN').padStart(8)}`; }).join('\n') + '\n```';
}
const shortName = (p) => { const n = niceName(p).replace(/\b(Mr|Mrs|Ms|Dr)\.?\s+/i, ''); const parts = n.split(/\s+/); return (parts.length > 2 ? parts.slice(0, 2).join(' ') : n).slice(0, 16); };
function todayBlock() {
  const t = today(); const rows = txRows().filter(r => dateStr(r[0]) === t); const cats = byCategory(r => dateStr(r[0]) === t);
  return `*Today ${fmtINR(todaySpend())}*` + whoLine(rows) + `\n${catTable(cats, 8)}` + nonSpendTable(rows);
}
function weekBlock() { const [a, b] = weekRange(0); return periodBlock(`This week (${rangeLabel(a, b)})`, a, b); }
function monthBlock() { const [a, b] = monthRange(0); return periodBlock(`${Utilities.formatDate(parseDate(a), TZ, 'MMMM')} so far`, a, b, true); }
function yesterdayBlock() { const d = addDays(today(), -1); return periodBlock(`Yesterday (${Utilities.formatDate(parseDate(d), TZ, 'EEE d MMM')})`, d, d); }
function lastWeekBlock() { const [a, b] = weekRange(-1); return periodBlock(`Last week (${rangeLabel(a, b)})`, a, b); }
function lastMonthBlock() { const [a, b] = monthRange(-1); return periodBlock(Utilities.formatDate(parseDate(a), TZ, 'MMMM'), a, b, true); }
// One block for any date range: total, per-day, fixed/variable split (month views), table by category, transfers line.
function periodBlock(label, from, to, perDay) {
  const rows = txRows().filter(r => { const d = dateStr(r[0]); return d >= from && d <= to; });
  const spend = rows.filter(r => r[7] === 'Y').reduce((a, r) => a + Number(r[2]), 0);
  const m = {}; rows.filter(r => r[7] === 'Y').forEach(r => { m[r[6]] = (m[r[6]] || 0) + Number(r[2]); });
  const cats = Object.entries(m).sort((a, b) => b[1] - a[1]);
  const days = Math.max(1, Math.round((parseDate(to > today() ? today() : to) - parseDate(from)) / 86400000) + 1);
  return `*${label} ${fmtINR(spend)}*` + (perDay ? ` · ${fmtINR(spend / days)}/day` : '') + whoLine(rows) + (perDay ? fixedLine(rows) : '') + `\n${catTable(cats, 12)}` + nonSpendTable(rows);
}
// ---------- FIXED vs VARIABLE ----------
function splitFixed(rows) {
  let f = 0, v = 0; rows.filter(r => r[7] === 'Y').forEach(r => { if (isFixed(r[6])) f += Number(r[2]); else v += Number(r[2]); });
  return { fixed: f, variable: v, total: f + v };
}
// "🔒 Fixed ₹18,400 (42%) · 🎯 Variable ₹25,700"
function fixedLine(rows) {
  const s = splitFixed(rows); if (!s.total) return '';
  return `\n${FIXED_SQ} Fixed ${fmtINR(s.fixed)} (${Math.round(100 * s.fixed / s.total)}%) · ${VAR_SQ} Variable ${fmtINR(s.variable)}`;
}
function fixedBlock() {
  const [a, b] = monthRange(0); const rows = txRows().filter(r => { const d = dateStr(r[0]); return d >= a && d <= b; });
  const s = splitFixed(rows); const fixedCats = getCategories().filter(c => c.fixed && c.spend === 'Y').map(c => `${c.emoji} ${c.name}`);
  const m = {}; rows.filter(r => r[7] === 'Y' && isFixed(r[6])).forEach(r => { m[r[6]] = (m[r[6]] || 0) + Number(r[2]); });
  return `*${Utilities.formatDate(parseDate(a), TZ, 'MMMM')} — fixed vs variable*\n` + barChart([{ emoji: FIXED_SQ, name: 'Fixed', value: s.fixed, fixed: true }, { emoji: VAR_SQ, name: 'Variable', value: s.variable }]) +
    `\n\nFixed = committed, recurring money: ${fixedCats.join(', ') || 'nothing yet'}.\n` + (Object.keys(m).length ? catTable(Object.entries(m).sort((x, y) => y[1] - x[1]), 8) + '\n' : '') +
    `_Change it with *fixed kids* or *variable subscriptions*. Everything else is variable — the part you can actually steer._`;
}
// ---------- CHARTS (monospace bars: WhatsApp can't draw, but ``` keeps every row aligned) ----------
// rows: [{ emoji, name, value, fixed }]. 🟩 = fixed, 🟦 = variable. One square = ₹1,000 (Config CHART_UNIT), a small
// square = half. Bars sit on their own line under the label so a big month wraps the squares, not the numbers.
const FIXED_SQ = '🟩', VAR_SQ = '🟦', HALF_SQ = '◽';
function chartUnit() { const u = Number(cfg('CHART_UNIT', 1000)); return u > 0 ? u : 1000; }
function squares(value, fixed) {
  const unit = chartUnit(); const v = Math.abs(value); let n = Math.floor(v / unit); const half = v - n * unit >= unit / 2;
  if (!n && !half) return v > 0 ? '▫️' : '';
  return (fixed ? FIXED_SQ : VAR_SQ).repeat(Math.min(n, 40)) + (n > 40 ? '…' : half ? HALF_SQ : '');
}
function barChart(rows) {
  const w = Math.min(Math.max(...rows.map(r => r.name.length), 4), 14);
  return '```\n' + rows.map(r => { const sq = squares(r.value, r.fixed); return `${r.emoji || '•'} ${r.name.slice(0, 14).padEnd(w)} ${Math.round(r.value).toLocaleString('en-IN').padStart(7)}` + (sq ? '\n' + sq : ''); }).join('\n') + '\n```';
}
const unitNote = () => `_${VAR_SQ} = ${fmtINR(chartUnit())} variable · ${FIXED_SQ} = ${fmtINR(chartUnit())} fixed · ${HALF_SQ} = half_`;
// chart · chart week · chart today · chart last month · chart fixed · chart daily · chart who · chart food
function chartBlock(q) {
  q = String(q || '').toLowerCase().trim();
  if (/\b(fixed|variable)\b/.test(q)) return fixedBlock();
  if (/\b(daily|days|day by day|trend)\b/.test(q)) {
    const all = txRows(); const list = [];
    for (let i = 13; i >= 0; i--) { const d = addDays(today(), -i); list.push([Utilities.formatDate(parseDate(d), TZ, 'EEE d'), all.filter(r => dateStr(r[0]) === d && r[7] === 'Y').reduce((a, r) => a + Number(r[2]), 0)]); }
    const tot = list.reduce((a, [, v]) => a + v, 0);
    return `*Last 14 days — ${fmtINR(tot)} · ${fmtINR(tot / 14)}/day*\n` + barChart(list.map(([d, v]) => ({ emoji: '📅', name: d, value: v }))) + `\n${unitNote()}`;
  }
  let label, a, b;
  if (/last\s+month/.test(q)) { [a, b] = monthRange(-1); label = Utilities.formatDate(parseDate(a), TZ, 'MMMM'); }
  else if (/last\s+week/.test(q)) { [a, b] = weekRange(-1); label = 'Last week'; }
  else if (/\bweek\b/.test(q)) { [a, b] = weekRange(0); label = 'This week'; }
  else if (/\b(today|day)\b/.test(q)) { a = b = today(); label = 'Today'; }
  else if (/\byesterday\b/.test(q)) { a = b = addDays(today(), -1); label = 'Yesterday'; }
  else { [a, b] = monthRange(0); label = Utilities.formatDate(parseDate(a), TZ, 'MMMM') + ' so far'; }
  const rows = txRows().filter(r => { const d = dateStr(r[0]); return d >= a && d <= b && r[7] === 'Y'; });
  const total = rows.reduce((x, r) => x + Number(r[2]), 0);
  if (/\b(who|people|person|each|split)\b/.test(q) && names().length > 1) {
    const m = {}; rows.forEach(r => { const w = r[12] || names()[0]; m[w] = (m[w] || 0) + Number(r[2]); });
    return `*${label} ${fmtINR(total)} — by person*\n` + barChart(names().map(n => ({ emoji: '👤', name: n, value: m[n] || 0 })));
  }
  const want = q.replace(/\b(chart|graph|bars?|plot|this|last|month|week|today|day|yesterday|so far|by|of|for)\b/g, ' ').trim();
  const cat = want ? (matchCategoryExact(want) || matchCategory(want)) : null;
  if (cat) {
    const m = {}; rows.filter(r => r[6] === cat.name).forEach(r => { const k = shortName(r[5]); m[k] = (m[k] || 0) + Number(r[2]); });
    const list = Object.entries(m).sort((x, y) => y[1] - x[1]).slice(0, 10); const ct = list.reduce((x, [, v]) => x + v, 0);
    return `*${label} — ${cat.emoji} ${cat.name} ${fmtINR(ct)}*\n` + (list.length ? barChart(list.map(([n, v]) => ({ emoji: cat.emoji, name: n, value: v, fixed: cat.fixed }))) : '```\n  nothing yet\n```');
  }
  const m = {}; rows.forEach(r => { m[r[6]] = (m[r[6]] || 0) + Number(r[2]); });
  const list = Object.entries(m).sort((x, y) => y[1] - x[1]).map(([c, v]) => ({ emoji: catEmoji(c), name: c, value: v, fixed: isFixed(c) }));
  if (!list.length) return `*${label} ${fmtINR(total)}*\n\`\`\`\n  nothing yet\n\`\`\``;
  // Two groups, same scale: what you're committed to, then what you chose. Bars are scaled to the biggest category overall.
  const sp = splitFixed(rows);
  const group = (rows, title, amt) => rows.length ? `\n${title} *${fmtINR(amt)}*\n` + barChart(rows) : '';
  return `*${label} ${fmtINR(total)}*` + group(list.filter(r => !r.fixed).slice(0, 8), `${VAR_SQ} Variable`, sp.variable) + group(list.filter(r => r.fixed).slice(0, 6), `${FIXED_SQ} Fixed`, sp.fixed) +
    `\n${unitNote()}\n_Also: *chart fixed* · *chart daily* · *chart who* · *chart food week*_`;
}
const parseDate = (s) => new Date(s + 'T00:00:00+05:30');
// "yesterday" | "5 dec" | "05/12" → yyyy-MM-dd (this year, or last year if that date is in the future). Empty → today.
function parseWhen(w) {
  if (!w) return today(); w = w.toLowerCase().trim();
  if (w === 'today') return today(); if (w === 'yesterday') return addDays(today(), -1);
  const months = ['jan','feb','mar','apr','may','jun','jul','aug','sep','oct','nov','dec'];
  let d, mo; let m = w.match(/^(\d{1,2})\s*([a-z]{3})/); if (m) { d = +m[1]; mo = months.indexOf(m[2]); }
  m = m || w.match(/^(\d{1,2})[\/-](\d{1,2})$/); if (!mo && mo !== 0 && m) { d = +m[1]; mo = +m[2] - 1; }
  if (d === undefined || mo < 0) return today();
  const y = Number(today().slice(0, 4)); let cand = `${y}-${String(mo + 1).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
  if (cand > today()) cand = `${y - 1}-${cand.slice(5)}`;
  return cand;
}
const addDays = (s, n) => { const d = parseDate(s); d.setDate(d.getDate() + n); return Utilities.formatDate(d, TZ, 'yyyy-MM-dd'); };
const rangeLabel = (a, b) => { const e = b > today() ? today() : b; return a === e ? `from ${Utilities.formatDate(parseDate(a), TZ, 'EEE d MMM')}` : `${Utilities.formatDate(parseDate(a), TZ, 'EEE d')}–${Utilities.formatDate(parseDate(e), TZ, 'EEE d MMM')}`; };
// Week starts on Config → WEEK_START (Sun or Mon). offset 0 = this week, -1 = last week.
function weekRange(offset) {
  const startDow = /^mon/i.test(String(cfg('WEEK_START', 'Sun'))) ? 1 : 0;
  const t = parseDate(today()); const back = (t.getDay() - startDow + 7) % 7;
  const a = addDays(today(), -back + 7 * offset); return [a, addDays(a, 6)];
}
function monthRange(offset) {
  const t = parseDate(today()); const d = new Date(t.getFullYear(), t.getMonth() + offset, 1);
  const a = Utilities.formatDate(d, TZ, 'yyyy-MM-dd'); const e = new Date(d.getFullYear(), d.getMonth() + 1, 0);
  return [a, Utilities.formatDate(e, TZ, 'yyyy-MM-dd')];
}
function weekStart() { return weekRange(0)[0]; }
// Every payment, one per line, for a category and/or period. q: "food week", "month", "", "travel last month", "asha today"
function detailsBlock(q) {
  let words = String(q || '').toLowerCase().replace(/\b(for|of|in|this|the|my)\b/g, ' ').replace(/\s+/g, ' ').trim();
  let from = today(), to = today(), label = 'Today'; let explicitPeriod = false;
  const per = [[/\blast week\b/, () => { const [a, b] = weekRange(-1); return [a, b, 'Last week']; }],
               [/\blast month\b/, () => { const [a, b] = monthRange(-1); return [a, b, Utilities.formatDate(parseDate(a), TZ, 'MMMM')]; }],
               [/\byesterday\b/, () => { const d = addDays(today(), -1); return [d, d, 'Yesterday']; }],
               [/\bweek(ly)?\b/, () => { const [a, b] = weekRange(0); return [a, b, 'This week']; }],
               [/\bmonth(ly)?\b/, () => { const [a, b] = monthRange(0); return [a, b, Utilities.formatDate(parseDate(a), TZ, 'MMMM')]; }],
               [/\btoday\b/, () => [today(), today(), 'Today']]];
  for (const [rx, fn] of per) { if (rx.test(words)) { [from, to, label] = fn(); explicitPeriod = true; words = words.replace(rx, ' ').trim(); break; } }
  let who = null; for (const n of names()) { const rx = new RegExp('\\b' + n.toLowerCase() + '\\b'); if (rx.test(words)) { who = n; words = words.replace(rx, ' ').trim(); } }
  let cat = null; if (words && !/^(all|everything|spend|spent)$/.test(words)) { cat = matchCategory(words); if (!cat) return `I don't know a category called "${words}". Try: ${shortMenu()}`; }
  // "details kids" / "details swetha" with no period → the whole month, with month → week → today totals on top.
  if (!explicitPeriod && (cat || who)) { [from, to] = monthRange(0); label = Utilities.formatDate(parseDate(from), TZ, 'MMMM'); }
  const pick = (a, b) => { let rs = txRows().filter(r => { const d = dateStr(r[0]); return d >= a && d <= b; });
    if (cat) rs = rs.filter(r => r[6] === cat.name); if (who) rs = rs.filter(r => (r[12] || names()[0]) === who);
    if (!cat) rs = rs.filter(r => r[7] === 'Y'); return rs; }; // "everything" means spend; transfers show in the totals' not-counted block
  const sum = (rs) => rs.reduce((a, r) => a + Number(r[2]), 0);
  let rows = pick(from, to);
  rows.sort((a, b) => (dateStr(b[0]) + String(b[1])).localeCompare(dateStr(a[0]) + String(a[1])));
  const total = sum(rows);
  const scope = `${cat ? cat.emoji + ' ' + cat.name : 'All spend'}${who ? ' · ' + who : ''}`;
  const [ma, mb] = monthRange(0), [wa, wb] = weekRange(0);
  const head = `*${scope}*\n` + `${Utilities.formatDate(parseDate(ma), TZ, 'MMMM')} *${fmtINR(sum(pick(ma, mb)))}* · Week *${fmtINR(sum(pick(wa, wb)))}* · Today *${fmtINR(sum(pick(today(), today())))}*` +
    `\n\n_${label}: ${rows.length} payment${rows.length === 1 ? '' : 's'}_`;
  if (!rows.length) return head;
  const multi = names().length > 1 && !who;
  const lines = rows.slice(0, 30).map((r, i) => {
    const d = dateStr(r[0]); const when = (d === today() ? 'Today' : Utilities.formatDate(parseDate(d), TZ, 'EEE d MMM')) + ' ' + String(r[1]).slice(0, 5);
    const amt = Number(r[2]) < 0 ? `↩️ ${fmtINR(Math.abs(Number(r[2])))} refund` : fmtINR(Number(r[2]));
    return `${i + 1}. *${niceName(r[5])}* — ${when} · ${amt}${multi ? ' · ' + (r[12] || names()[0]) : ''}${cat ? '' : ' · ' + catEmoji(r[6]) + ' ' + r[6]}`;
  });
  return head + '\n' + lines.join('\n') + (rows.length > 30 ? `\n…and ${rows.length - 30} more. Narrow it down with a category or *week*.` : '');
}
function weekSpend() { const ws = weekStart(), t = today(); return txRows().filter(r => dateStr(r[0]) >= ws && dateStr(r[0]) <= t && r[7] === 'Y').reduce((a, r) => a + Number(r[2]), 0); }
function dailyDigest() {
  const f = flaggedMonth(); const day = Number(today().slice(8, 10)); const mtd = monthToDate();
  const untagged = txRows().filter(r => dateStr(r[0]).startsWith(today().slice(0, 7)) && r[6] === 'Untagged').length;
  const msg = `📊 *${Utilities.formatDate(new Date(), TZ, 'EEEE d MMM')}*\n\n` + todayBlock() + `\n\n` + weekBlock() + `\n\n` +
    `Month so far ${fmtINR(mtd)} · ${fmtINR(mtd / day)}/day` + fixedLine(txRows().filter(r => dateStr(r[0]).startsWith(today().slice(0, 7)))) +
    (f.count ? `\n⚠️ Watchlist: ${f.count} this month (${fmtINR(f.amount)})` : '') +
    (untagged ? `\n👤 ${untagged} untagged this month — reply to those alerts to sort them` : '');
  send(msg);
}
function byCategory(filterFn) {
  const m = {}; txRows().filter(r => r[7] === 'Y' && filterFn(r)).forEach(r => { m[r[6]] = (m[r[6]] || 0) + Number(r[2]); });
  return Object.entries(m).sort((a, b) => b[1] - a[1]);
}

// ---------- AGGREGATES ----------
function txRows() { const s = sh(T.TX); return s.getLastRow() < 2 ? [] : s.getRange(2, 1, s.getLastRow() - 1, 13).getValues(); }
const dateStr = (d) => d instanceof Date ? Utilities.formatDate(d, TZ, 'yyyy-MM-dd') : String(d);
function todaySpend() { const t = today(); return txRows().filter(r => dateStr(r[0]) === t && r[7] === 'Y').reduce((a, r) => a + Number(r[2]), 0); }
function todayTransfers() { const t = today(); return txRows().filter(r => dateStr(r[0]) === t && r[7] !== 'Y' && r[6] !== 'Income').reduce((a, r) => a + Number(r[2]), 0); }
function weekTransfers() { const ws = weekStart(), t = today(); return txRows().filter(r => dateStr(r[0]) >= ws && dateStr(r[0]) <= t && r[7] !== 'Y' && r[6] !== 'Income').reduce((a, r) => a + Number(r[2]), 0); }
function monthToDate() { const m = today().slice(0, 7); return txRows().filter(r => dateStr(r[0]).startsWith(m) && r[7] === 'Y').reduce((a, r) => a + Number(r[2]), 0); }
function flaggedMonth() { const m = today().slice(0, 7); const rows = txRows().filter(r => dateStr(r[0]).startsWith(m) && r[9]); return { count: rows.length, amount: rows.reduce((a, r) => a + Number(r[2]), 0) }; }

// ---------- INBOUND: SMS (Shortcut / forwarder / paste) + WHATSAPP WEBHOOK ----------
// Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone). Use that URL for both.
// Meta webhook verification (GET). Set Callback URL = web app URL, Verify token = Config WA_VERIFY_TOKEN.
// Shared secret: once WEBHOOK_SECRET is set (migrateSecrets() creates one), every request must carry ?k=<secret>
// in the URL (Meta callback URL and the Shortcuts), or "key" in the JSON body. Without it, anyone who finds the URL
// could inject fake payments or send commands as you.
function authorised(e, body) {
  const secret = cfg('WEBHOOK_SECRET', ''); if (!secret) return true; // not configured yet → open (first-run convenience)
  const p = (e && e.parameter) || {};
  return p.k === secret || (body && (body.key === secret || body.k === secret));
}
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (!authorised(e)) return ContentService.createTextOutput('forbidden');
  if (p['hub.mode'] === 'subscribe' && p['hub.verify_token'] === String(cfg('WA_VERIFY_TOKEN', 'kaasu-verify'))) {
    return ContentService.createTextOutput(p['hub.challenge']);
  }
  return ContentService.createTextOutput('Kaasu Lite is running.');
}
function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents || '{}');
    if (!authorised(e, body)) { logUnparsed('doPost', 'rejected: missing/wrong secret'); return ContentService.createTextOutput('forbidden'); }
    if (body.object === 'whatsapp_business_account') { handleWhatsAppWebhook(body); return ContentService.createTextOutput('ok'); }
    // Take the SMS from whatever key the Shortcut used: text/Text, or else the first string field that looks like a bank alert.
    let smsText = body.text || body.Text || body.TEXT;
    if (!smsText) { const v = Object.values(body).find(x => typeof x === 'string' && /debit|credit|rs\.?\s?\d|inr\s?\d|upi/i.test(x)); if (v) smsText = v; }
    const smsSrc = body.source || body.Source || 'SMS'; const smsWho = body.who || body.Who || '';
    if (smsText) { const r = parseSms(String(smsText), smsSrc, smsWho); if (r === null) logUnparsed(smsSrc, String(smsText)); return ContentService.createTextOutput('ok'); }
    logUnparsed('doPost', 'no text field: ' + (e.postData.contents || '').slice(0, 300));
  } catch (err) { logUnparsed('doPost', String(err)); }
  return ContentService.createTextOutput('ok');
}
function parseSms(text, source, who, note) {
  text = String(text).replace(/\s+/g, ' ').trim();
  const bank = /idfc/i.test(text) ? 'IDFC SMS' : /kotak/i.test(text) ? 'Kotak SMS' : /hdfc bank|from hdfc|hdfcbk/i.test(text) ? 'HDFC SMS' : /icici bank|icicib/i.test(text) ? 'ICICI SMS' : /\bsbi\b/i.test(text) ? 'SBI SMS' : /axis bank|\baxis\b(?!bank)/i.test(text.replace(/@\S+/g, '')) ? 'Axis SMS' : (source || 'SMS');
  // Ignore pure credits / OTPs / promos. Debits say "debited", "Spent", or "Payment of ... made".
  if (/\bOTP\b/i.test(text)) return false;
  const isCredit = /\b(received|credited|refund|reversal|reversed|cashback)\b/i.test(text) && !/debited|spent|\bsent\b|\bpaid\b|withdrawn/i.test(text);
  if (isCredit) return parseRefund(text, bank, who, note);
  if (!/debited|spent|paid|\bsent\b|payment of|purchase|withdrawn/i.test(text)) return false;

  // Amount: the figure attached to the action word, never the available balance.
  const m = text.match(/(?:debited|spent|paid|sent|withdrawn)\s*(?:by|of)?\s*(?:Rs\.?|INR|₹)\s*([\d,]+(?:\.\d+)?)/i)
         || text.match(/(?:Rs\.?|INR|₹)\s*([\d,]+(?:\.\d+)?)\s*(?:has been\s*|is\s*)?(?:debited|spent|paid|sent|withdrawn)/i)
         || text.match(/(?:payment|purchase) of\s*(?:Rs\.?|INR|₹)\s*([\d,]+(?:\.\d+)?)/i)
         || text.match(/(?:Rs\.?|INR|₹)\s*([\d,]+(?:\.\d+)?)/i);
  if (!m) return null;
  const amount = parseFloat(m[1].replace(/,/g, ''));

  // Payee, by format:
  //  IDFC UPI      "...; ASHA KUMAR credited."
  //  IDFC card     "Spent Rs.228.78 from A/C XX1234 at UBER INDIA SYSTE PVT L on 06/12/26."
  //  Axis UPI      "UPI/P2M/123456789012/Ravi Stores"
  //  Axis card     "...at SPOTIFY INDIA PVT LTD for INR 229.00 on ..." / "INR 229 spent on Card XX1234 at SPOTIFY on ..."
  let payee = (text.match(/;\s*([^;.]+?)\s+credited/i) || [])[1]
           || (text.match(/UPI\/P2[AM]\/\d+\/([^\/]+?)(?:\s+Not you|\s+Axis|\s*$)/i) || [])[1]
           || (text.match(/\bat\s+(.+?)\s+(?:for\s+(?:Rs\.?|INR|₹)|on\s+\d{1,2}[-\/]\d{1,2})/i) || [])[1]
           || (text.match(/\bto\s+(?:VPA\s+)?([A-Za-z0-9][A-Za-z0-9 .&'@_-]{2,60}?)(?:\s+on\s+\d|\s+via|\s*\.\s*UPI|\.|$)/i) || [])[1]
           || (text.match(/\d{2}:\d{2}(?::\d{2})?\s+([A-Za-z][^.]*?)\s+(?:Avl|Not you|SMS BLOCK|Axis Bank)/i) || [])[1]
           || 'Unknown';
  payee = payee.replace(/\s+/g, ' ').trim();
  if (/@/.test(payee)) { const local = payee.split('@')[0]; payee = (local.length > 18 ? local.slice(0, 18) : local).replace(/[._-]+/g, ' ').trim() + ' (UPI)'; }

  const id = (text.match(/RRN\s*(\d{8,})/i) || text.match(/UPI\/P2[AM]\/(\d{9,})/i) || text.match(/Ref(?:erence)?\s*(?:No\.?|#|:)?\s*(\w{6,})/i) || [])[1]
          || `${bank}-${today()}-${amount}-${payee.slice(0, 12)}-${new Date().getHours()}`;
  // Date in the SMS ("on 05-12-26", "05/12/26", "04-12-26, 15:54") → the payment's real date, so pasted/old messages file correctly.
  let date = '';
  const dm = text.match(/\b(\d{1,2})[-\/](\d{1,2})[-\/](\d{2}|\d{4})\b/);
  if (dm) { const y = dm[3].length === 2 ? '20' + dm[3] : dm[3]; const cand = `${y}-${dm[2].padStart(2, '0')}-${dm[1].padStart(2, '0')}`; if (cand <= today() && cand >= addDays(today(), -60)) date = cand; }
  return addTx({ amountInr: amount, payee, source: bank, id, who, date, note: note || '' }) || false; // false = duplicate
}
// A credit is logged as a refund (negative spend, same category) only when it is clearly one:
// the SMS says refund/reversal/cashback, or the sender is a merchant we already have a spend rule for.
// Salary, transfers from people, interest etc. are ignored (they are not spend coming back).
function parseRefund(text, bank, who, note) {
  const m = text.match(/(?:Rs\.?|INR|₹)\s*([\d,]+(?:\.\d+)?)/i); if (!m) return false;
  const amount = parseFloat(m[1].replace(/,/g, ''));
  let payee = (text.match(/\b(?:from|by)\s+(?:VPA\s+)?([A-Za-z0-9][A-Za-z0-9 .&'@_-]{2,60}?)(?:\s+on\s+\d|\s*\.\s*UPI|\s+credited|\s*\.|\s+via|\s+Ref|$)/i) || [])[1]
           || 'Refund';
  payee = payee.replace(/\s+/g, ' ').trim();
  if (/@/.test(payee)) { const local = payee.split('@')[0]; payee = (local.length > 18 ? local.slice(0, 18) : local).replace(/[._-]+/g, ' ').trim() + ' (UPI)'; }
  const explicit = /\b(refund|reversal|reversed|cashback)\b/i.test(text);
  const { cat, spend } = categorise(payee);
  if (/\b(salary|interest|dividend|payroll|maturity|redemption)\b/i.test(text)) return false;
  if (!explicit) {
    if (spend !== 'Y' || cat === 'Untagged' || cat === 'Other') return false; // a person or unknown sender paying you: not a refund
    // Only a merchant you actually paid recently (≥ this amount) can be refunding you.
    const key = payee.toLowerCase().split(/\s+/)[0]; const since = addDays(today(), -60);
    const paid = txRows().some(r => Number(r[2]) >= amount && dateStr(r[0]) >= since && String(r[5]).toLowerCase().split(/\s+/)[0] === key);
    if (!paid) return false;
  }
  const id = (text.match(/RRN\s*(\d{8,})/i) || text.match(/UPI\/P2[AM]\/(\d{9,})/i) || text.match(/Ref(?:erence)?\s*(?:No\.?|#|:)?\s*(\w{6,})/i) || [])[1]
          || `${bank}-refund-${today()}-${amount}-${payee.slice(0, 12)}`;
  let date = ''; const dm = text.match(/\b(\d{1,2})[-\/](\d{1,2})[-\/](\d{2}|\d{4})\b/);
  if (dm) { const y = dm[3].length === 2 ? '20' + dm[3] : dm[3]; const cand = `${y}-${dm[2].padStart(2, '0')}-${dm[1].padStart(2, '0')}`; if (cand <= today() && cand >= addDays(today(), -60)) date = cand; }
  return addTx({ amountInr: -amount, payee, source: bank, id, who, date, note: note || '', category: catByName(cat) }) || false;
}
// ---------- WHATSAPP INBOUND: tag by replying ----------
function handleWhatsAppWebhook(body) {
  const allowed = String(cfg('WA_RECIPIENTS', '')).split(',').map(x => x.replace(/\D/g, '')).filter(Boolean);
  (body.entry || []).forEach(en => (en.changes || []).forEach(ch => {
    const v = ch.value || {};
    // Delivery statuses: if a free-text message could not be delivered (recipient outside the 24h window), resend it as a template.
    (v.statuses || []).forEach(st => {
      if (st.status !== 'failed') return;
      const code = ((st.errors || [])[0] || {}).code;
      const to = String(st.recipient_id || '').replace(/\D/g, '');
      if (!to || !allowed.includes(to)) return;
      const cached = CacheService.getScriptCache().get('wa:' + st.id);
      if (code === 131047 || code === 131026 || cached) sendWhatsAppTemplate(to, cached || 'New spend alerts are waiting. Reply "today" to see them.');
      else logUnparsed('WhatsApp status', JSON.stringify(st).slice(0, 400));
    });
    (v.messages || []).forEach(m => {
      if (m.type !== 'text' && m.type !== 'button' && m.type !== 'interactive') return;
      const from = String(m.from || '').replace(/\D/g, '');
      if (!allowed.includes(from)) return;
      noteInbound(from);
      const text = (m.text && m.text.body) || (m.button && m.button.text) || (m.interactive && m.interactive.button_reply && m.interactive.button_reply.title) || '';
      // "Got it" on a template: the tap itself reopened this person's 24h window, so confirm with a proper formatted summary.
      if ((m.button && m.button.payload === 'KAASU_OPEN') || /^got it$/i.test(text.trim())) { sendWhatsApp(from, `✅ You can reply here for the next 24 hours — and alerts come with the full breakdown.\n\n` + todayBlock()); return; }
      const repliedTo = m.context && m.context.id;
      handleUserText(text.trim(), from, repliedTo, m.id);
    });
  }));
}
function helpText() {
  return `👋 *Kaasu — how it works*

Every payment from the bank account pings here automatically. You only ever need to do two things:

*1. Check totals* — type one word:
• *today*
• *week* (Sunday to now)
• *month*
• *yesterday* · *last week* · *last month*
• *summary* (all of the above)
• *details* — every payment today, one per line · *details kids* (whole month, with month → week → today totals) · *details food week* · *details asha*
• *chart* — bar chart by category this month · *chart week* · *chart daily* (last 14 days) · *chart who* · *chart food*
• *fixed* — fixed vs variable this month (fixed = bills, subscriptions, staff; change with *fixed kids* / *variable kids*)

*2. Name a payment the bot didn't recognise* — swipe-reply on that alert and type one word:
food · groceries · shopping · cab · travel · bills · health · kids · fun · help · gift · transfer

*3. Add a payment the bot missed* — copy the bank SMS and paste it here. Done.

Extras:
• *450 coffee* — add a cash spend · *refund 500 food @ zomato* — money back · *yesterday 1311 food @ Corner Cafe for Asha* — back-dated, for someone
• *tag ramesh help* — name a payment by the person's name\n• *rule amazon now groceries* — teach a permanent rule\n• swipe-reply *delete* on a wrong alert to remove it
• *categories* — the full list
• *add category Pets 🐶* — new category

Anything else you type is ignored, so chatting here is safe.`;
}
function sendHelpToAll() { send(helpText()); } // also runnable from the editor
// Who spent it: by phone number (WhatsApp sender / shortcut "who" field) → name from Config WA_NAMES.
function whoName(numOrName) {
  const map = {}; String(cfg('WA_NAMES', '')).split(',').forEach(p => { const [k, v] = p.split('='); if (k && v) map[k.replace(/\D/g, '')] = v.trim(); });
  const key = String(numOrName || '').replace(/\D/g, '');
  if (key && map[key]) return map[key];
  if (numOrName && !/^\d+$/.test(String(numOrName))) return String(numOrName).trim(); // already a name
  const first = Object.values(map)[0]; return first || 'Me';
}
function isAdmin(num) { const first = String(cfg('WA_RECIPIENTS', '')).split(',')[0].replace(/\D/g, ''); return num === first; }
function handleUserText(t, replyTo, repliedTo, msgId) {
  const reply = (txt) => sendWhatsApp(replyTo, txt);
  if (!t) return;
  let m;
  _cats = null;
  // Several commands in one message, one per line → handle each.
  if (/\n/.test(t)) { t.split(/\n+/).map(x => x.trim()).filter(Boolean).forEach(line => handleUserText(line, replyTo, repliedTo, msgId)); return; }
  // A bank SMS pasted or forwarded into the chat → log it like the Shortcut would.
  if (/\b(debited|spent|credited|sent|received|paid|withdrawn|purchase)\b/i.test(t) && /(a\/c|\bac\b|account|card|rs\.?\s?\d|inr\s?\d|upi|rrn|bank)/i.test(t) && t.length > 40) {
    const r = parseSms(t, 'Forwarded SMS', replyTo, msgId);
    if (r === null) return reply(`Looks like a bank SMS but I couldn't read it — I've saved it so it can be fixed.`) && logUnparsed('Forwarded SMS', t);
    if (r === undefined || r === false) return; // duplicate (already logged), or not a debit
    return; // addTx already pinged everyone
  }
  // Line items: "details" (today, everything) · "details food" · "details travel week" · "list month" · "food details"
  m = t.match(/^\/?(?:(?:details?|list|items|breakdown|lines?|show)\s*(.*)|(.+?)\s+(?:details?|list|items|breakdown|lines?))$/i);
  if (m) return reply(detailsBlock((m[1] || m[2] || '').trim()));
  // Charts: "chart", "chart week", "chart fixed", "chart daily", "chart who", "chart food month", "graph"
  m = t.match(/^\/?(?:chart|graph|bars?|plot)\b\s*(.*)$/i);
  if (m) return reply(chartBlock(m[1]));
  // Fixed vs variable: "fixed" shows the split · "fixed kids" / "variable kids" moves a category
  m = t.match(/^\/?(fixed|variable)(?:\s+(.+))?$/i);
  if (m) {
    if (!m[2]) return reply(fixedBlock());
    const c = setFixed(m[2], /^fixed$/i.test(m[1]));
    return reply(c ? `${c.emoji} ${c.name} now counts as *${/^fixed$/i.test(m[1]) ? 'fixed' : 'variable'}*.\n\n` + fixedBlock() : `I don't know a category called "${m[2]}". Send *categories* for the list.`);
  }
  // A person's name in a question ("what did asha spend this month", "asha week") → her line items.
  if (names().some(n => new RegExp('\\b' + n.toLowerCase() + '\\b', 'i').test(t)) && t.split(/\s+/).length <= 8 && !/\d/.test(t) && !/^\/?(tag|rule|add|new)\b/i.test(t))
    return reply(detailsBlock(t.toLowerCase().replace(/\b(what|did|does|do|has|how much|spend|spent|spending|show|me|details?|list)\b/g, ' ')));
  // Totals, asked any way you like: "today", "/ask total month", "how much this week", "spend yesterday", "last month"
  const q = t.toLowerCase().replace(/^\/?(ask|total|totals|spend|spent|show|what|how much|did i spend)\s*/g, '').trim();
  if (t.split(/\s+/).length <= 6 && !/\d/.test(t) && !matchCategoryExact(t)) {
    if (/\byesterday\b/.test(q)) return reply(yesterdayBlock());
    if (/\blast\s+week\b/.test(q)) return reply(lastWeekBlock());
    if (/\blast\s+month\b/.test(q)) return reply(lastMonthBlock());
    if (/\b(today|day|daily)\b/.test(q) || q === '') return reply(todayBlock());
    if (/\bweek(ly)?\b/.test(q)) return reply(weekBlock());
    if (/\bmonth(ly)?\b/.test(q)) return reply(monthBlock());
    if (/\b(all|everything|summary|report)\b/.test(q)) return reply(todayBlock() + '\n\n' + weekBlock() + '\n\n' + monthBlock());
  }
  if (/^\/?(help|\?|hi|hello|hey|start|menu|commands)$/i.test(t)) return reply(helpText());
  if (/^\/?(categories|cats|list)$/i.test(t)) return reply('*Categories*\n' + getCategories().map(c => `${c.emoji} ${c.name}${c.spend === 'N' ? ' (not counted)' : ''}`).join('\n'));
  if (/^\/?repair$/i.test(t)) return reply(isAdmin(replyTo) ? repairData() : 'Only the admin number can run repair.');
  m = t.match(/^\/?(?:setup|create)\s+template(?:\s+(\d{8,}))?$/i);
  if (m) { if (!isAdmin(replyTo)) return reply('Only the admin number can do that.'); if (m[1]) setCfg('WA_WABA_ID', m[1]); return reply(createTemplateV2()); }
  if (/^\/?template\s+status$/i.test(t)) return reply(isAdmin(replyTo) ? templateStatus() : 'Only the admin number can do that.');
  if (/^\/?(intro|welcome|broadcast help)$/i.test(t)) { if (!isAdmin(replyTo)) return reply('Only the admin number can do that.'); send(helpText()); return; }
  // "add category Pets 🐶" / "new category Pets" / "add category Pets 🐶 not counted"
  m = t.match(/^\/?(?:add|new)\s+category\s+(.+?)(?:\s+(not counted|no))?$/i);
  if (m) {
    const parts = m[1].trim().split(/\s+/); const emoji = /\p{Extended_Pictographic}/u.test(parts[parts.length - 1]) ? parts.pop() : '🏷️';
    const name = titleCase(parts.join(' ')).slice(0, 30); const spend = m[2] ? 'N' : 'Y';
    if (catByName(name)) return reply(`${catEmoji(name)} ${name} already exists.`);
    sh(T.CATS).appendRow([name, emoji, spend, name.toLowerCase()]); _cats = null;
    return reply(`Added ${emoji} ${name}${spend === 'N' ? ' (not counted as spend)' : ''}. Reply "${name.toLowerCase()}" to any alert to use it.\nTo add more words for it, edit the Categories tab.`);
  }
  // "rule amazon now groceries" → any payee containing "amazon now" is Groceries from now on (and fixes past rows)
  m = t.match(/^\/?rule\s+(.+)$/i);
  if (m) {
    const sp = splitNeedleCategory(m[1].replace(/\s+(?:=|->|→|is|as)\s+/i, ' '));
    if (!sp) return reply(`Say it as *rule NAME CATEGORY*, e.g. *rule amazon now groceries*. Categories: ${shortMenu()}`);
    const { needle, cat } = sp;
    const key = needle.toLowerCase().replace(/[.*+?^${}()|[\]\\]/g, '\\$&').replace(/\s+/g, ' ?');
    const rules = sh(T.RULES);
    const existing = rules.getLastRow() < 2 ? [] : rules.getRange(2, 1, rules.getLastRow() - 1, 1).getValues().flat().map(String);
    const at = existing.indexOf(key);
    if (at >= 0) rules.getRange(at + 2, 2, 1, 2).setValues([[cat.name, cat.spend]]);
    else { rules.insertRowsAfter(1, 1); rules.getRange(2, 1, 1, 3).setValues([[key, cat.name, cat.spend]]); }
    // Re-file past payments that match, so totals are right immediately.
    const tx = sh(T.TX); let fixed = 0;
    if (tx.getLastRow() >= 2) { const rows = tx.getRange(2, 6, tx.getLastRow() - 1, 3).getValues(); const rx = new RegExp(key, 'i');
      rows.forEach((r, i) => { if (rx.test(String(r[0])) && r[1] !== cat.name) { tx.getRange(i + 2, 7, 1, 2).setValues([[cat.name, cat.spend]]); fixed++; } }); }
    return reply(`📌 Rule added: anything with "${needle}" → ${cat.emoji} ${cat.name}.` + (fixed ? ` Re-filed ${fixed} past payment${fixed > 1 ? 's' : ''}.` : ''));
  }
  // "tag starbucks food" → tag the latest payment whose payee contains "starbucks"
  m = t.match(/^\/?tag\s+(.+)$/i);
  if (m) {
    const sp = splitNeedleCategory(m[1]);
    if (!sp) return reply(`Say it as *tag NAME CATEGORY*, e.g. *tag ramesh help*. Categories: ${shortMenu()}`);
    const { needle, cat } = sp;
    const tx = sh(T.TX); const rows = tx.getLastRow() < 2 ? [] : tx.getRange(2, 6, tx.getLastRow() - 1, 1).getValues().flat();
    let idx = -1; for (let i = rows.length - 1; i >= 0; i--) if (String(rows[i]).toLowerCase().includes(needle.toLowerCase())) { idx = i; break; }
    if (idx < 0) return reply(`No payment found with "${needle}" in the name.`);
    return applyTag(idx + 2, cat, reply, '');
  }
  // Manual refund: "refund 500 food @ zomato" · "-500 food" · "yesterday refund 300 cab @ uber"
  let isRefund = false;
  if (/^\/?(?:(?:yesterday|today|\d{1,2}\s*[a-z]{3}[a-z]*|\d{1,2}[\/-]\d{1,2})\s+)?(?:refund|reversal|-\s*\d)/i.test(t)) { isRefund = true; t = t.replace(/\b(refund|reversal)\b\s*/i, '').replace(/(^|\s)-\s*(?=\d)/, '$1').trim(); }
  // Manual entry: "450 coffee" · "450 coffee @ Chai Kings" · "yesterday 1311 food @ Corner Cafe for Asha" · "5 dec 200 cab"
  m = t.match(/^(?:(yesterday|today|\d{1,2}\s*(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*|\d{1,2}[\/-]\d{1,2})\s+)?\$?\s*([\d.,]+)\s+(.+?)(?:\s*@\s*(.+?))?(?:\s+for\s+([A-Za-z]+))?$/i);
  if (m && /^\$?\s*[\d.,]+/.test(m[2]) && /\d/.test(m[2])) {
    const usd = /\$/.test(t.split(/\s+/).slice(0, 2).join(' ')); const orig = parseFloat(m[2].replace(/,/g, '')); const rate = Number(cfg('USD_INR', 99));
    if (!isNaN(orig) && orig > 0) {
      const cat = matchCategory(m[3]); const payee = m[4] ? m[4].trim() : (cat ? `Cash · ${cat.name}` : m[3].trim());
      const who = m[5] ? (names().find(n => n.toLowerCase() === m[5].toLowerCase()) || replyTo) : replyTo;
      const sign = isRefund ? -1 : 1;
      addTx({ amountInr: sign * (usd ? orig * rate : orig), currency: usd ? 'USD' : 'INR', orig: sign * orig, payee: isRefund && !m[4] && cat ? `Refund · ${cat.name}` : payee, source: 'Manual', id: `manual-${Date.now()}`, who, date: parseWhen(m[1]), category: cat, note: msgId || '' });
      return;
    }
  }
  // "delete" as a reply to an alert → remove that payment. Bare "undo" → remove the latest manual entry you added.
  if (/^\/?(delete|remove|undo|oops)$/i.test(t)) {
    const tx = sh(T.TX); const last = tx.getLastRow(); if (last < 2) return reply('Nothing to delete.');
    let rowNum = -1;
    if (repliedTo) { const notes = tx.getRange(2, 11, last - 1, 1).getValues().flat(); const i = notes.findIndex(n => String(n).includes(repliedTo)); if (i >= 0) rowNum = i + 2; }
    else { const rows = tx.getRange(2, 1, last - 1, 13).getValues(); for (let i = rows.length - 1; i >= 0; i--) if (rows[i][8] === 'Manual' && (rows[i][12] === whoName(replyTo) || !rows[i][12])) { rowNum = i + 2; break; } }
    if (rowNum < 0) return reply(repliedTo ? `I can't find that one any more — delete it in the sheet.` : `Swipe-reply *delete* on the alert you want removed (bare *undo* only removes your own manual entries).`);
    const r = tx.getRange(rowNum, 1, 1, 13).getValues()[0];
    tx.deleteRow(rowNum);
    return reply(`🗑️ Removed ${fmtINR(Number(r[2]))} · ${niceName(r[5])} (${dateStr(r[0])}${r[12] ? ' · ' + r[12] : ''}).\n\n` + todayBlock());
  }
  // A category word (or alias) → tag the alert it replies to, else the latest payment.
  const cat = matchCategory(t);
  if (cat) return tagTransaction(cat, repliedTo, reply);
  // Not a command, not a category. If it was a reply to an alert, or a short word, help; otherwise it's conversation — stay quiet.
  if (repliedTo || t.split(/\s+/).length <= 2) return reply(`I didn't recognise "${t}" as a category. Reply to the alert with one of:\n${categoryMenu()}`);
}
function tagTransaction(cat, repliedTo, reply) {
  const tx = sh(T.TX); const last = tx.getLastRow(); if (last < 2) return reply('Nothing to tag yet.');
  let rowNum = last, note = '';
  if (!repliedTo) { // a loose word in the chat: don't guess which payment — ask.
    const r = tx.getRange(last, 1, 1, 12).getValues()[0];
    const word = cat.aliases[0] || cat.name.toLowerCase();
    const name = String(r[5]).split(/\s+/).filter(w => w.length > 2 && !/^(mr|mrs|ms|dr)$/i.test(w))[0] || String(r[5]).split(/\s+/)[0];
    return reply(`Which payment? Swipe-reply on the alert and send *${word}*, or type *tag ${name.toLowerCase()} ${word}* for the latest one (${fmtINR(Number(r[2]))} · ${niceName(r[5])}).`);
  }
  const notes = tx.getRange(2, 11, last - 1, 1).getValues().flat();
  const i = notes.findIndex(n => String(n).includes(repliedTo));
  if (i < 0) return reply(`That alert is older than my memory of it. Use *tag NAME ${cat.aliases[0] || cat.name.toLowerCase()}* instead.`);
  return applyTag(i + 2, cat, reply, note);
}
function applyTag(rowNum, cat, reply, note) {
  const tx = sh(T.TX);
  const r = tx.getRange(rowNum, 1, 1, 12).getValues()[0];
  const payee = String(r[5]); const amount = Number(r[2]);
  tx.getRange(rowNum, 7, 1, 2).setValues([[cat.name, cat.spend]]);
  // Teach the rule for this payee (update if we taught one before).
  let learned = false;
  if (payee && payee !== 'Unknown' && !/^Cash · /.test(payee)) {
    const rules = sh(T.RULES); const key = payee.toLowerCase().replace(/[.*+?^${}()|[\]\\]/g, '\\$&').replace(/\s+/g, ' ?');
    const existing = rules.getRange(2, 1, Math.max(rules.getLastRow() - 1, 1), 1).getValues().flat().map(String);
    const i = existing.indexOf(key);
    if (i >= 0) rules.getRange(i + 2, 2, 1, 2).setValues([[cat.name, cat.spend]]); else rules.appendRow([key, cat.name, cat.spend]);
    learned = true;
  }
  reply(`✅ ${fmtINR(amount)} · ${niceName(payee)} → ${cat.emoji} ${cat.name}${cat.spend === 'N' ? ' (not counted)' : ''}` + (learned ? `\nNext time ${niceName(payee)} will be ${cat.name} automatically.` : '') + note + `\n\n` + todayBlock());
}
function titleCase(s) { return s.toLowerCase().replace(/(^|[\s/&-])\w/g, c => c.toUpperCase()); }

function logUnparsed(src, text) { sh(T.LOG).appendRow([new Date(), src, String(text).slice(0, 500)]); }

// ---------- BACKFILL (optional): paste a CSV of Date,Amount,Payee,Source rows into a tab named Import and run importRows() ----------
function importRows() {
  const s = sh('Import'); if (!s) return; const rows = s.getRange(2, 1, s.getLastRow() - 1, 4).getValues();
  rows.forEach(([d, amt, payee, src]) => { if (d && amt) { const { cat, spend } = categorise(payee); const flag = flagFor(Number(amt), payee, src || 'Import');
    sh(T.TX).appendRow([dateStr(new Date(d)), '', Number(amt), 'INR', Number(amt), payee, cat, spend, src || 'Import', flag, '', `import-${dateStr(new Date(d))}-${amt}-${String(payee).slice(0, 8)}`]); } });
}
