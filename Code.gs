/**
 * @OnlyCurrentDoc  Limits permissions to this one spreadsheet. The script never touches your other files.
 */
/****************************************************************************************
 *  LIFE PLANNER — Google Sheets builder
 *
 *  HOW TO INSTALL (on a computer, once):
 *    1. Create a new, empty Google Sheet (sheets.new).
 *    2. Extensions ▸ Apps Script. Delete what is there, paste this whole file, click Save.
 *    3. Check the box next to "Run" says "setup" (not onOpen), click Run. Allow the permissions.
 *    4. Wait 2–4 minutes. If a message says "Run setup again", just run it again — it continues.
 *    5. Go back to the sheet and reload the page. You will see a "Planner" menu.
 *
 *  After it is built the planner works with formulas only, so it works in the
 *  Google Sheets app on phones and tablets too. The script is only needed for the
 *  optional "Planner" menu on a computer.
 ****************************************************************************************/

const CONFIG = {
  NAME: 'friend',            // first name used in the greeting (can be changed later on Start Here)
  YEAR: 2027,                // planner year; null = this year (or next year when built in Nov/Dec)
  CURRENCY: 'TShs',          // currency symbol, e.g. 'TShs', '$', '£', '€', 'KSh'
  EXAMPLE_SCALE: 1000,       // example amounts are multiplied by this so they look realistic in TShs (use 1 for $/£/€)
  WEEK_START: 'Monday',      // 'Monday' or 'Sunday'
  CLOCK_24H: true,           // true = 13:30, false = 1:30 pm
  FONT: 'Inter',             // any Google Font available in Sheets
  INCLUDE_EXAMPLES: true,    // a few example entries so you can see how everything connects
};

/* ───────────────────────────── Theme ───────────────────────────── */

const C = {
  bg: '#F6F5F2', card: '#FFFFFF', line: '#E7E4DE', ink: '#22211F', muted: '#8E8A83',
  faint: '#B9B5AE', soft: '#EFEDE8', dark: '#22211F', white: '#FFFFFF',
  auto: '#FAF9F6', autoInk: '#6E6A63', red: '#C2575A', redT: '#F8E1E1', green: '#4E8A4B',
};
const P = {
  sage: { t: '#E8F1E5', s: '#8DBA89' }, sky: { t: '#E5EEF8', s: '#86AEDC' },
  peach: { t: '#FCECDF', s: '#EFA877' }, lav: { t: '#EEE9F8', s: '#A291D8' },
  rose: { t: '#FAE7EB', s: '#E29AAA' }, butter: { t: '#FBF4DC', s: '#E2C25E' },
};
const CYCLE = ['rose', 'peach', 'butter', 'sage', 'sky', 'lav'];
const GROUP = {
  core: { tab: '#22211F', tint: 'lav' }, plan: { tab: P.sage.s, tint: 'sage' },
  goals: { tab: P.lav.s, tint: 'lav' }, money: { tab: P.butter.s, tint: 'butter' },
  habits: { tab: P.rose.s, tint: 'rose' }, more: { tab: P.sky.s, tint: 'sky' },
  system: { tab: '#BDB9B2', tint: 'sky' },
};
const MABBR = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const MFULL = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];

const FMT = {
  date: 'd mmm yyyy', dshort: 'd mmm', dday: 'ddd d mmm', pct: '0%',
  time: CONFIG.CLOCK_24H ? 'h:mm' : 'h:mm am/pm',
  hour: CONFIG.CLOCK_24H ? 'h:mm' : 'h am/pm',
  ttext: CONFIG.CLOCK_24H ? 'h:mm' : 'h:mm am/pm',   // format used inside TEXT() formulas
  // TShs and other multi-letter currencies show whole amounts; $, £, € show cents
  money: () => { const p = curPfx_(CONFIG.CURRENCY), n = p.length > 1 ? '#,##0' : '#,##0.00'; return `"${p}"${n};-"${p}"${n}`; },
  money0: () => `"${curPfx_(CONFIG.CURRENCY)}"#,##0;-"${curPfx_(CONFIG.CURRENCY)}"#,##0`,
  num0: '#,##0',   // dense month-by-month grids: plain numbers so large TShs amounts fit
};

/** Currency prefix as shown in front of amounts: 'TShs ' (with a space) or '$' (no space). */
function curPfx_(sym) { sym = String(sym || '').trim(); return sym.length > 1 ? sym + ' ' : sym; }

/** Scales an example amount for the chosen currency. */
function m_(x) { return Math.round(x * (CONFIG.EXAMPLE_SCALE || 1)); }

/* ───────────────────────────── Sheets ───────────────────────────── */

const SHEETS = [
  { n: 'Start Here', g: 'core', d: 'Settings, instructions and a guide to every section.' },
  { n: 'Dashboard', g: 'core', d: 'Your life at a glance: today, priorities, goals, habits and money.' },
  { n: 'Calendar', g: 'plan', d: 'Monthly calendar that fills itself in from Tasks and Dates.' },
  { n: 'Year', g: 'plan', d: 'Annual life planner: themes, plans and key dates for each month.' },
  { n: 'Month', g: 'plan', d: 'Monthly planning pages: priorities, intentions, key dates and stats.' },
  { n: 'Week', g: 'plan', d: 'Week at a glance: tasks, dates, meals, habits and wellness by day.' },
  { n: 'Day', g: 'plan', d: 'Daily planner with an hour-by-hour, time-blocked schedule.' },
  { n: 'Tasks', g: 'plan', d: 'Your master to-do list. Everything here appears across the planner.' },
  { n: 'Dates', g: 'plan', d: 'Birthdays, appointments, deadlines and reminders.' },
  { n: 'Projects', g: 'plan', d: 'Projects and milestones with automatic progress.' },
  { n: 'Goals', g: 'goals', d: 'Up to 10 SMART goals with action steps and progress bars.' },
  { n: 'Vision', g: 'goals', d: 'Vision board: word of the year and an image for each life area.' },
  { n: 'Reviews', g: 'goals', d: 'Monthly reviews, your year in numbers and the annual review.' },
  { n: 'Learning', g: 'goals', d: 'Personal development and learning tracker.' },
  { n: 'Budget', g: 'money', d: 'Monthly budget: plan versus actual by category, with charts.' },
  { n: 'Bills', g: 'money', d: 'Regular bills with a “paid” checkbox for every month.' },
  { n: 'Transactions', g: 'money', d: 'Income and expense log. Feeds every money report.' },
  { n: 'Savings', g: 'money', d: 'Savings goals, sinking funds and financial goals.' },
  { n: 'Debt', g: 'money', d: 'Debt repayment tracker with payoff estimates.' },
  { n: 'Net Worth', g: 'money', d: 'Assets and liabilities, month by month.' },
  { n: 'Money Year', g: 'money', d: 'Monthly financial summaries and yearly charts.' },
].concat(MABBR.map((m, i) => ({ n: 'Habits ' + m, g: 'habits', d: 'Habit tracker for ' + MFULL[i] + '.', habit: i + 1 }))).concat([
  { n: 'Routines', g: 'habits', d: 'Morning and evening routines and a self-care planner.' },
  { n: 'Wellness', g: 'habits', d: 'Daily log: sleep, water, exercise, mood, energy and self-care.' },
  { n: 'Journal', g: 'habits', d: 'Gratitude and reflection journal with a prompt for every day.' },
  { n: 'Books', g: 'more', d: 'Reading tracker with a yearly reading goal.' },
  { n: 'Meals', g: 'more', d: 'Meal plan for every day of the year, grocery list and recipes.' },
  { n: 'Travel', g: 'more', d: 'Trips, travel budgets, packing list and itinerary.' },
  { n: 'Events', g: 'more', d: 'Event planner: checklist, budget and guest list.' },
  { n: 'Notes', g: 'more', d: 'Notes and ideas, tagged and pinnable.' },
  { n: 'Home', g: 'more', d: 'Household chores, home maintenance and supplies.' },
  { n: 'Contacts', g: 'more', d: 'Important contacts, key information and upcoming birthdays.' },
  { n: 'Lists', g: 'system', d: 'The options in every dropdown. Edit them to customise the planner.' },
  { n: 'Calc', g: 'system', d: 'Hidden helper values.' },
]);

/* Shared data ranges (the single source of truth for every report). */
const T = {
  done: 'Tasks!$B$7:$B$1006', date: 'Tasks!$C$7:$C$1006', from: 'Tasks!$D$7:$D$1006', to: 'Tasks!$E$7:$E$1006',
  task: 'Tasks!$F$7:$F$1006', pri: 'Tasks!$G$7:$G$1006', cat: 'Tasks!$H$7:$H$1006', proj: 'Tasks!$I$7:$I$1006',
};
const DT = {
  date: 'Dates!$B$7:$B$306', what: 'Dates!$C$7:$C$306', type: 'Dates!$D$7:$D$306',
  py: 'Dates!$H$7:$H$306', next: 'Dates!$I$7:$I$306', days: 'Dates!$J$7:$J$306',
};
const X = {
  date: 'Transactions!$B$7:$B$1506', type: 'Transactions!$C$7:$C$1506',
  cat: 'Transactions!$D$7:$D$1506', amt: 'Transactions!$F$7:$F$1506',
};
const WL = {
  date: 'Wellness!$B$7:$B$372', sleep: 'Wellness!$C$7:$C$372', water: 'Wellness!$E$7:$E$372',
  min: 'Wellness!$G$7:$G$372', self: 'Wellness!$L$7:$L$372', table: 'Wellness!$B$7:$L$372',
};

/* Dropdown lists (sheet "Lists"). Each becomes a named range. */
const LISTS = [
  ['L_TASKCAT', 'Task categories', ['Work', 'Personal', 'Health', 'Home', 'Money', 'Learning', 'Family', 'Social', 'Errands']],
  ['L_PRI', 'Priorities', ['High', 'Medium', 'Low']],
  ['L_STATUS', 'Statuses', ['Not started', 'In progress', 'Waiting', 'Done', 'On hold']],
  ['L_INCCAT', 'Income categories', ['Salary', 'Business', 'Freelance', 'Investments', 'Rental', 'Gifts', 'Refunds', 'Other income']],
  ['L_MONEYCAT', 'All money categories (automatic)', null],
  ['L_ACCOUNTS', 'Accounts', ['Current account', 'Savings account', 'Credit card', 'Cash', 'Mobile wallet']],
  ['L_AREAS', 'Life areas', ['Health', 'Career', 'Finances', 'Relationships', 'Personal growth', 'Home', 'Fun & travel', 'Spirituality']],
  ['L_DATETYPES', 'Date types', ['Birthday', 'Anniversary', 'Appointment', 'Deadline', 'Bill', 'Event', 'Holiday', 'Reminder']],
  ['L_MOODS', 'Moods', ['Great', 'Good', 'Okay', 'Low', 'Rough']],
  ['L_HABITS', 'Habits (used by every month)', ['Wake up by 6:30', 'Drink 8 glasses of water', 'Move for 30 minutes', 'Morning routine',
    'Take vitamins', 'Read 20 pages', 'No phone after 9 pm', 'Journal & gratitude', 'Skincare', 'Evening routine',
    '10-minute tidy', 'In bed by 10:30'], 12],
  ['L_HORIZON', 'Goal types', ['Short-term', 'Long-term']],
  ['L_BOOKSTATUS', 'Book statuses', ['To read', 'Reading', 'Finished', 'Paused', 'Abandoned']],
  ['L_RATING', 'Ratings', ['★★★★★', '★★★★', '★★★', '★★', '★']],
  ['L_GROCERY', 'Grocery aisles', ['Produce', 'Dairy & eggs', 'Meat & fish', 'Bakery', 'Pantry', 'Frozen', 'Drinks', 'Snacks', 'Household', 'Personal care', 'Other']],
  ['L_FREQ', 'Chore frequency', ['Daily', 'Weekly', 'Fortnightly', 'Monthly', 'Quarterly', 'Twice a year', 'Yearly']],
  ['L_FREQDAYS', 'Days between', [1, 7, 14, 30, 91, 182, 365]],
  ['L_RSVP', 'RSVP', ['Invited', 'Yes', 'No', 'Maybe']],
  ['L_TRIP', 'Trip status', ['Dreaming', 'Planning', 'Booked', 'Travelling', 'Done']],
  ['L_LEARN', 'Learning types', ['Book', 'Online course', 'Class', 'Podcast', 'Workshop', 'Certification', 'Skill practice', 'Mentoring']],
  ['L_NOTETAG', 'Note tags', ['Idea', 'Personal', 'Work', 'Recipe', 'Quote', 'To research', 'Gift idea']],
  ['L_EXERCISE', 'Exercise types', ['Walk', 'Run', 'Gym', 'Yoga', 'Pilates', 'Cycling', 'Swim', 'Dance', 'Sport', 'Stretching', 'HIIT']],
  ['L_MONTHS', 'Months', MFULL, 12],
  ['L_PROMPTS', 'Journal prompts', [
    'What made me smile today?', 'What am I looking forward to?', 'What did I learn today?', 'Who made my day better, and how?',
    'What is one thing I did well today?', 'What drained my energy, and what restored it?', 'What would make tomorrow great?',
    'What am I proud of this week?', 'What can I let go of today?', 'Where did I feel most like myself?',
    'What small comfort am I grateful for?', 'What challenge helped me grow?', 'How did I take care of my body today?',
    'What is something beautiful I noticed?', 'What boundary did I keep, or need?', 'What would I tell a friend in my shoes?',
    'What progress did I make on a goal?', 'What am I curious about right now?', 'Which habit felt easiest today?',
    'What made me laugh?', 'What do I need more of this week?', 'What do I need less of?', 'Who could I thank, and for what?',
    'What does my ideal evening look like?', 'What did I do today just for me?', 'What fear can I face, gently?',
    'What is going right in my life?', 'What did I say yes to, and no to?', 'How did I show kindness today?',
    'What is one thing I want to remember about today?', 'How have I changed this year?'], 31],
  ['L_TXTYPE', 'Transaction types', ['Income', 'Expense']],
  ['L_FUNDTYPE', 'Savings types', ['Savings goal', 'Sinking fund', 'Emergency fund', 'Investment', 'Financial goal']],
  ['L_CONTACTCAT', 'Contact groups', ['Family', 'Friend', 'Work', 'Medical', 'Services', 'Emergency', 'Neighbour', 'Other']],
  ['L_SCALE', '1–5 scale', [1, 2, 3, 4, 5]],
  ['L_TEN', '1–10 scale', [1, 2, 3, 4, 5, 6, 7, 8, 9, 10]],
  ['L_FORMAT', 'Book formats', ['Paper', 'E-book', 'Audiobook']],
  ['L_DEBTTYPE', 'Debt types', ['Credit card', 'Personal loan', 'Car loan', 'Student loan', 'Mortgage', 'Store card', 'Buy now pay later', 'Other']],
  ['L_SELFCARE', 'Self-care types', ['Body', 'Mind', 'Soul', 'Social', 'Rest']],
  ['L_WEEKSTART', 'Week starts', ['Monday', 'Sunday']],
  ['L_PACK', 'Packing categories', ['Documents', 'Tech', 'Clothes', 'Toiletries', 'Health', 'Other']],
];
const LIST_ROWS = 80;  // rows available in each list column (rows 2..81)

/* Fixed named cells. */
const CALC_NAMES = ['DASH_M', 'DASH_START', 'DASH_END', 'WSTYPE', 'HSHEET', 'TODAY_HSHEET', 'DASH_INC', 'DASH_EXP'];

/* ───────────────────────────── Menu & entry points ───────────────────────────── */

/** Run this one. (It is the first function, so the Run box picks it by default.) */
function setup() {
  const props = PropertiesService.getDocumentProperties();
  if (props.getProperty('PLANNER_BUILT') === 'yes') {
    notify_('Your planner is already built. (To rebuild it from scratch, which erases everything, run "rebuildPlanner".)', true);
    return;
  }
  // Google stops any run at 6 minutes. Pause well before that: stop when the time used plus
  // twice the slowest part so far would pass 5 minutes, and never start a part after 4 minutes.
  const started = Date.now();
  const steps = buildSteps_();
  let i = Number(props.getProperty('BUILD_STEP') || 0);
  let slowest = 0;
  while (i < steps.length) {
    const used = Date.now() - started;
    if (used > 240000 || used + 2 * slowest > 300000) {
      props.setProperty('BUILD_STEP', String(i));
      notify_('Built ' + i + ' of ' + steps.length + ' parts so far. Please run "setup" again to finish.', true);
      return;
    }
    const t0 = Date.now();
    steps[i][1]();
    SpreadsheetApp.flush();
    const took = Date.now() - t0;
    slowest = Math.max(slowest, took);
    Logger.log('Part ' + (i + 1) + ' of ' + steps.length + ' (' + steps[i][0] + '): ' + Math.round(took / 1000) + ' s');
    i++;
    props.setProperty('BUILD_STEP', String(i));
  }
  props.setProperty('PLANNER_BUILT', 'yes');
  props.deleteProperty('BUILD_STEP');
  const ss = SS_();
  ss.setActiveSheet(ss.getSheetByName('Start Here'));
  notify_('Your Life Planner is ready! Reload the page to see the Planner menu. Start with the "Start Here" tab.', true);
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Planner')
    .addItem('Go to Dashboard', 'goDashboard')
    .addItem('Go to today (Day)', 'goDay')
    .addItem('Go to this month’s habits', 'goHabits')
    .addSeparator()
    .addItem('Apply currency from Start Here', 'applyCurrency')
    .addItem('Untick morning & evening routines', 'resetRoutines')
    .addItem('Remove ticked groceries', 'clearGroceries')
    .addItem('Clear example data', 'clearExamples')
    .addSeparator()
    .addItem('Build / finish building the planner', 'setup')
    .addToUi();
}

function rebuildPlanner() {
  const props = PropertiesService.getDocumentProperties();
  props.deleteProperty('PLANNER_BUILT');
  props.deleteProperty('BUILD_STEP');
  props.deleteProperty('EXAMPLES');
  setup();
}

function buildSteps_() {
  const steps = [['prepare', bPrepare_], ['Lists', bLists_], ['Start Here', bStart_], ['Calc', bCalc_],
    ['Tasks', bTasks_], ['Dates', bDates_], ['Projects', bProjects_], ['Transactions', bTransactions_],
    ['Budget', bBudget_], ['Bills', bBills_], ['Savings', bSavings_], ['Debt', bDebt_], ['Net Worth', bNetWorth_],
    ['Money Year', bMoneyYear_], ['Goals', bGoals_], ['Vision', bVision_], ['Learning', bLearning_],
    ['Wellness', bWellness_], ['Journal', bJournal_], ['Routines', bRoutines_], ['Books', bBooks_],
    ['Meals', bMeals_], ['Travel', bTravel_], ['Events', bEvents_], ['Notes', bNotes_], ['Home', bHome_],
    ['Contacts', bContacts_]];
  for (let m = 1; m <= 12; m++) steps.push(['Habits ' + MABBR[m - 1], () => bHabits_(m)]);
  steps.push(['Reviews', bReviews_], ['Year', bYear_], ['Month', bMonth_], ['Week', bWeek_], ['Day', bDay_],
    ['Calendar', bCalendar_], ['Dashboard', bDashboard_], ['finish', bFinish_]);
  return steps;
}

function goDashboard() { SS_().setActiveSheet(SS_().getSheetByName('Dashboard')); }
function goDay() { const sh = SS_().getSheetByName('Day'); SS_().setActiveSheet(sh); sh.getRange('C6').setFormula('=TODAY()'); }
function goHabits() {
  const ss = SS_();
  const name = ss.getRangeByName('HSHEET').getValue();
  ss.setActiveSheet(ss.getSheetByName(name) || ss.getSheetByName('Habits Jan'));
}

function applyCurrency() {
  const ss = SS_();
  const props = PropertiesService.getDocumentProperties();
  const sym = String(ss.getRangeByName('CFG_CUR').getValue()).trim().replace(/"/g, '') || '$';
  const old = props.getProperty('CUR_APPLIED') || CONFIG.CURRENCY;
  if (sym === old) { notify_('Money is already shown in ' + sym + '.'); return; }
  const from = '"' + curPfx_(old) + '"', to = '"' + curPfx_(sym) + '"';
  ss.getSheets().forEach(sh => {
    const rg = sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns());
    const f = rg.getNumberFormats();
    let changed = false;
    for (let r = 0; r < f.length; r++) for (let c = 0; c < f[r].length; c++) {
      if (f[r][c].indexOf(from) >= 0) { f[r][c] = f[r][c].split(from).join(to); changed = true; }
    }
    if (changed) rg.setNumberFormats(f);
  });
  props.setProperty('CUR_APPLIED', sym);
  notify_('Done: money now shows in ' + sym + '.');
}

function resetRoutines() {
  const sh = SS_().getSheetByName('Routines');
  sh.getRange('B8:B19').setValue(false);
  sh.getRange('G8:G19').setValue(false);
}

function clearGroceries() {
  const sh = SS_().getSheetByName('Meals');
  const rg = sh.getRange('I7:L106');
  const v = rg.getValues();
  const keep = v.filter(r => r[0] !== true && r[1] !== '');
  while (keep.length < v.length) keep.push([false, '', '', '']);
  rg.setValues(keep);
}

function clearExamples() {
  const ss = SS_();
  const list = JSON.parse(PropertiesService.getDocumentProperties().getProperty('EXAMPLES') || '[]');
  list.forEach(a1 => { try { ss.getRange(a1).clearContent(); } catch (e) { } });
  PropertiesService.getDocumentProperties().setProperty('EXAMPLES', '[]');
  notify_('Example data cleared. The planner is all yours!');
}

/* ───────────────────────────── Helpers ───────────────────────────── */

function SS_() { return SpreadsheetApp.getActiveSpreadsheet(); }
function L_(n) { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }
function A_(r, c) { return L_(c) + r; }
function gid_(name) { return SS_().getSheetByName(name).getSheetId(); }
function link_(name, label) { return `=HYPERLINK("#gid=${gid_(name)}","${label}")`; }
function abbrExpr_(n) { return `CHOOSE(${n},${MABBR.map(m => `"${m}"`).join(',')})`; }
/* quiet = true: a small pop-up in the corner of the spreadsheet (toast) instead of a dialog.
   Used by setup, which runs from the Apps Script editor: a dialog would make the script wait
   until someone clicks OK in the spreadsheet tab. */
function notify_(msg, quiet) {
  Logger.log(msg);   // always shown in the Apps Script execution log
  if (!quiet) {
    try { SpreadsheetApp.getUi().alert('Life Planner', msg, SpreadsheetApp.getUi().ButtonSet.OK); return; } catch (e) { }
  }
  SS_().toast(msg, 'Life Planner', 30);
}

function serial_(y, m, d) { return (Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000; }
function todayParts_() {
  return Utilities.formatDate(new Date(), SS_().getSpreadsheetTimeZone(), 'yyyy-MM-dd').split('-').map(Number);
}
function todaySerial_() { const t = todayParts_(); return serial_(t[0], t[1], t[2]); }
function planYear_() {
  try { const v = Number(SS_().getRangeByName('CFG_YEAR').getValue()); if (v > 1999) return v; } catch (e) { }
  if (CONFIG.YEAR) return CONFIG.YEAR;
  const t = todayParts_();
  return t[1] >= 11 ? t[0] + 1 : t[0];
}
function dashMonth_() { const t = todayParts_(); return t[0] === planYear_() ? t[1] : 1; }

function setGrid_(sh, rows, cols) {
  const mr = sh.getMaxRows(), mc = sh.getMaxColumns();
  if (mr < rows) sh.insertRowsAfter(mr, rows - mr); else if (mr > rows) sh.deleteRows(rows + 1, mr - rows);
  if (mc < cols) sh.insertColumnsAfter(mc, cols - mc); else if (mc > cols) sh.deleteColumns(cols + 1, mc - cols);
}

const CF_ = {};
function prep_(name, rows, widths) {
  const sh = SS_().getSheetByName(name);
  const cols = widths.length + 1;
  sh.getCharts().forEach(c => sh.removeChart(c));
  sh.getProtections(SpreadsheetApp.ProtectionType.RANGE).forEach(p => p.remove());
  sh.clearConditionalFormatRules();
  sh.showColumns(1, sh.getMaxColumns());
  sh.setFrozenRows(0);
  sh.setFrozenColumns(0);
  setGrid_(sh, rows, cols);
  const all = sh.getRange(1, 1, rows, cols);
  all.breakApart();
  all.clear();
  all.clearDataValidations();
  all.clearNote();
  all.setBackground(C.bg).setFontFamily(CONFIG.FONT).setFontSize(10).setFontColor(C.ink)
    .setVerticalAlignment('middle');
  sh.setHiddenGridlines(true);
  sh.setColumnWidth(1, 20);
  widths.forEach((w, i) => sh.setColumnWidth(i + 2, w));
  sh.setRowHeights(1, rows, 26);
  const meta = SHEETS.filter(s => s.n === name)[0];
  if (meta) sh.setTabColor(GROUP[meta.g].tab);
  CF_[name] = [];
  return sh;
}

const NAV = ['Dashboard', 'Calendar', 'Day', 'Week', 'Month', 'Tasks', 'Goals', 'Budget', 'Transactions', 'HABITS', 'Wellness', 'Start Here'];
function header_(sh, title, sub, lastCol, navStart) {
  navStart = navStart || 2;
  sh.setRowHeight(1, 10); sh.setRowHeight(2, 42); sh.setRowHeight(3, 20); sh.setRowHeight(4, 30); sh.setRowHeight(5, 12);
  sh.getRange(2, navStart).setValue(title).setFontSize(20).setFontWeight('bold').setFontColor(C.ink);
  sh.getRange(3, navStart).setValue(sub).setFontSize(10).setFontColor(C.muted);
  const here = sh.getName();
  const habitsNow = 'Habits ' + MABBR[dashMonth_() - 1];
  let text = '', runs = [];
  NAV.forEach((n, i) => {
    const target = n === 'HABITS' ? habitsNow : n;
    const label = n === 'HABITS' ? 'Habits' : n;
    if (i) text += '   ·   ';
    runs.push([text.length, text.length + label.length, target, target === here || (n === 'HABITS' && /^Habits /.test(here))]);
    text += label;
  });
  const b = SpreadsheetApp.newRichTextValue().setText(text);
  b.setTextStyle(0, text.length, SpreadsheetApp.newTextStyle().setForegroundColor(C.faint).setFontSize(9).build());
  runs.forEach(r => {
    b.setLinkUrl(r[0], r[1], '#gid=' + gid_(r[2]));
    b.setTextStyle(r[0], r[1], SpreadsheetApp.newTextStyle().setForegroundColor(r[3] ? C.ink : C.muted)
      .setBold(!!r[3]).setUnderline(false).setFontSize(9).build());
  });
  sh.getRange(4, navStart, 1, lastCol - navStart + 1).merge().setRichTextValue(b.build()).setWrap(true).setVerticalAlignment('middle');
}

function card_(sh, r, c, nr, nc, title, tint) {
  const rg = sh.getRange(r, c, nr, nc);
  rg.setBackground(C.card).setBorder(true, true, true, true, null, null, C.line, SpreadsheetApp.BorderStyle.SOLID);
  if (title !== undefined && title !== null) {
    const t = sh.getRange(r, c, 1, nc);
    if (nc > 1) t.merge();
    if (String(title).charAt(0) === '=') t.setFormula(title); else t.setValue(title);
    t.setFontWeight('bold').setFontSize(11).setBackground(tint ? P[tint].t : C.card)
      .setHorizontalAlignment('left').setFontColor(C.ink);
  }
  return rg;
}

function th_(sh, r, c, labels, tint) {
  const rg = sh.getRange(r, c, 1, labels.length);
  rg.setValues([labels]).setBackground(tint ? P[tint].t : C.soft).setFontColor(C.ink).setFontWeight('bold')
    .setFontSize(9).setWrap(true).setVerticalAlignment('middle')
    .setBorder(null, null, true, null, null, null, C.line, SpreadsheetApp.BorderStyle.SOLID);
  sh.setRowHeight(r, 32);
  return rg;
}

function body_(sh, r, c, nr, nc) {
  return sh.getRange(r, c, nr, nc).setBackground(C.card)
    .setBorder(null, null, true, null, null, true, C.line, SpreadsheetApp.BorderStyle.SOLID);
}

function clip_(sh, a1s) { a1s.forEach(a => sh.getRange(a).setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP)); }

function auto_(rg, protect) {
  rg.setBackground(C.auto).setFontColor(C.autoInk);
  if (protect !== false) rg.protect().setDescription('Automatic: filled in by the planner').setWarningOnly(true);
  return rg;
}

function label_(rg, text) { rg.setValue(text).setFontColor(C.muted).setFontSize(9); return rg; }

function fdown_(sh, r, c, n, fn) {
  const a = [];
  for (let i = 0; i < n; i++) a.push([fn(r + i, i)]);
  sh.getRange(r, c, n, 1).setFormulas(a);
}

function bar_(ref, color) {
  return `IF(${ref}="","",SPARKLINE(MAX(0,MIN(1,N(${ref}))),{"charttype","bar";"max",1;"color1","${color || P.sage.s}"}))`;
}
function barCells_(sh, r, c, n, refFn, color) {
  fdown_(sh, r, c, n, (row, i) => '=' + bar_(refFn(row, i), color));
  sh.getRange(r, c, n, 1).setBackground(C.soft);
}

function dvList_(rg, arr) {
  rg.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(arr, true).setAllowInvalid(true).build());
}
function dvRange_(rg, named) {
  rg.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInRange(SS_().getRangeByName(named), true).setAllowInvalid(true).build());
}
function dvDate_(rg) {
  rg.setDataValidation(SpreadsheetApp.newDataValidation().requireDate().setAllowInvalid(true).build());
}
function dvNum_(rg, lo, hi) {
  rg.setDataValidation(SpreadsheetApp.newDataValidation().requireNumberBetween(lo, hi).setAllowInvalid(true).build());
}

function cf_(sh, ranges, formula, s) {
  const b = SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied(formula)
    .setRanges([].concat(ranges).map(x => typeof x === 'string' ? sh.getRange(x) : x));
  if (s.bg) b.setBackground(s.bg);
  if (s.color) b.setFontColor(s.color);
  if (s.strike) b.setStrikethrough(true);
  if (s.bold) b.setBold(true);
  if (s.italic) b.setItalic(true);
  CF_[sh.getName()].push(b.build());
}
function cfScale_(sh, a1, maxColor) {
  CF_[sh.getName()].push(SpreadsheetApp.newConditionalFormatRule().setGradientMinpoint('#FFFFFF')
    .setGradientMaxpoint(maxColor).setRanges([sh.getRange(a1)]).build());
}
function applyCF_(sh) { sh.setConditionalFormatRules(CF_[sh.getName()] || []); }

function chart_(sh, type, ranges, row, col, w, h, opts) {
  // SHOW_BOTH: charts keep working when their helper columns are hidden
  let b = sh.newChart().setChartType(type).setHiddenDimensionStrategy(Charts.ChartHiddenDimensionStrategy.SHOW_BOTH);
  ranges.forEach(a1 => { b = b.addRange(sh.getRange(a1)); });
  b = b.setPosition(row, col, 0, 0)
    .setOption('width', w).setOption('height', h)
    .setOption('backgroundColor', C.card)
    .setOption('fontName', CONFIG.FONT)
    .setOption('titleTextStyle', { color: C.ink, fontSize: 12, bold: true })
    .setOption('legend', { position: 'none' });
  Object.keys(opts || {}).forEach(k => { b = b.setOption(k, opts[k]); });
  sh.insertChart(b.build());
}

/* Example data: written once, remembered so "Clear example data" can remove it. */
function ex_(sh, r, c, values) {
  if (!CONFIG.INCLUDE_EXAMPLES) return;
  const rg = sh.getRange(r, c, values.length, values[0].length);
  rg.setValues(values);
  const props = PropertiesService.getDocumentProperties();
  const list = JSON.parse(props.getProperty('EXAMPLES') || '[]');
  list.push("'" + sh.getName() + "'!" + rg.getA1Notation());
  props.setProperty('EXAMPLES', JSON.stringify(list));
}

/* ───────────────────────────── Build steps ───────────────────────────── */

function bPrepare_() {
  const ss = SS_();
  SHEETS.forEach((s, i) => { if (!ss.getSheetByName(s.n)) ss.insertSheet(s.n, i); });
  SHEETS.forEach((s, i) => { ss.setActiveSheet(ss.getSheetByName(s.n)); ss.moveActiveSheet(i + 1); });
  const names = SHEETS.map(s => s.n);
  ss.getSheets().forEach(sh => {
    if (names.indexOf(sh.getName()) < 0 && sh.getLastRow() === 0 && sh.getLastColumn() === 0) ss.deleteSheet(sh);
  });
  setGrid_(ss.getSheetByName('Lists'), LIST_ROWS + 2, LISTS.length + 2);
  const named = [];
  ['CFG_NAME', 'CFG_YEAR', 'CFG_CUR', 'CFG_WEEKSTART'].forEach((n, i) => named.push([n, "'Start Here'!$D$" + (11 + i)]));
  CALC_NAMES.forEach((n, i) => named.push([n, 'Calc!$B$' + (2 + i)]));
  LISTS.forEach((l, i) => {
    const col = L_(i + 2);
    named.push([l[0], `Lists!$${col}$2:$${col}$${1 + (l[3] || LIST_ROWS)}`]);
  });
  const fi = LISTS.map(l => l[0]).indexOf('L_FREQ');
  named.push(['L_FREQTABLE', `Lists!$${L_(fi + 2)}$2:$${L_(fi + 3)}$${1 + LIST_ROWS}`]);
  named.push(['L_EXPCAT', 'Budget!$B$40:$B$59'], ['PROJ_NAMES', 'Projects!$B$8:$B$27'],
    ['EVENT_NAMES', 'Events!$B$7:$B$21'], ['TRIP_NAMES', 'Travel!$B$7:$B$21']);
  // Only remove names that exist: Apps Script reports a failed removeNamedRange later, outside any try/catch.
  const existing = ss.getNamedRanges().map(r => r.getName());
  named.forEach(n => {
    if (existing.indexOf(n[0]) >= 0) ss.removeNamedRange(n[0]);
    ss.setNamedRange(n[0], ss.getRange(n[1]));
  });
  PropertiesService.getDocumentProperties().setProperty('CUR_APPLIED', CONFIG.CURRENCY);
  PropertiesService.getDocumentProperties().setProperty('EXAMPLES', '[]');
}

function bLists_() {
  const widths = LISTS.map(() => 150).concat([20]);
  const sh = prep_('Lists', LIST_ROWS + 2, widths);
  sh.setRowHeights(1, LIST_ROWS + 2, 22);
  LISTS.forEach((l, i) => {
    const c = i + 2;
    sh.getRange(1, c).setValue(l[1]).setFontWeight('bold').setFontSize(9).setBackground(P[CYCLE[i % 6]].t).setWrap(true);
    if (l[2]) sh.getRange(2, c, l[2].length, 1).setValues(l[2].map(v => [v]));
    sh.getRange(2, c, l[3] || LIST_ROWS, 1).setBackground(C.card)
      .setBorder(null, null, true, null, null, true, C.line, SpreadsheetApp.BorderStyle.SOLID);
  });
  sh.setRowHeight(1, 44);
  const mc = LISTS.map(l => l[0]).indexOf('L_MONEYCAT') + 2;
  sh.getRange(2, mc).setFormula('={FILTER(L_INCCAT,L_INCCAT<>"");FILTER(L_EXPCAT,L_EXPCAT<>"")}');
  auto_(sh.getRange(2, mc, LIST_ROWS, 1));
  sh.getRange(1, LISTS.length + 2).setValue('Tip: add, rename or remove options in any column. Expense categories live on the Budget tab (Budget plan).')
    .setFontColor(C.muted).setFontSize(9);
  sh.setFrozenRows(1);
}

function bStart_() {
  const sh = prep_('Start Here', 86, [32, 230, 440, 20]);
  header_(sh, 'Life Planner', 'Start here. Setting up takes two minutes.', 4);
  sh.getRange('B6:D7').merge().setValue('Welcome! Everything in this planner is connected. Add a task, a date, some spending or a habit tick ' +
    'once, and the Dashboard, Calendar, Day, Week and Month pages fill themselves in.')
    .setWrap(true).setFontSize(11).setVerticalAlignment('top').setBackground(C.card);
  sh.setRowHeights(6, 2, 30);

  const section = (r, text, tint) => {
    sh.getRange(r, 2, 1, 3).merge().setValue(text).setFontWeight('bold').setFontSize(12).setBackground(P[tint].t);
    sh.setRowHeight(r, 34);
  };
  section(9, '1   Make it yours', 'lav');
  label_(sh.getRange('C10'), 'Type in the white boxes.');
  const ty = planYear_();
  const settings = [['Your first name', CONFIG.NAME], ['Planner year', ty], ['Currency symbol', CONFIG.CURRENCY], ['Week starts on', CONFIG.WEEK_START]];
  sh.getRange('C11:D14').setValues(settings);
  sh.getRange('C11:C14').setFontColor(C.muted);
  sh.getRange('D11:D14').setBackground(C.card).setFontWeight('bold').setFontSize(12)
    .setBorder(true, true, true, true, null, true, C.line, SpreadsheetApp.BorderStyle.SOLID).setHorizontalAlignment('left');
  sh.getRange('D12').setNumberFormat('0');
  dvNum_(sh.getRange('D12'), 2000, 2100);
  dvRange_(sh.getRange('D14'), 'L_WEEKSTART');
  sh.getRange('C15:D15').merge().setValue('Changed the currency? On a computer, open the Planner menu and choose “Apply currency from Start Here”.')
    .setFontColor(C.muted).setFontSize(9).setWrap(true);
  sh.setRowHeight(15, 34);

  section(17, '2   How it works', 'sage');
  const steps = [
    'Fill in your name, the year, your currency and the first day of your week above.',
    'Add to-dos in Tasks with a date (and a time if you like). They appear on the Day, Week, Month and Calendar pages and on the Dashboard.',
    'Add birthdays, appointments and deadlines in Dates. Tick “Every year” for birthdays and anniversaries.',
    'Money: set your monthly amounts once in Budget (scroll down to “Budget plan”), list regular Bills, then log income and spending in Transactions.',
    'Habits: every month has its own tab (Habits Jan … Habits Dec). Tick the boxes as you go. Change habit names once in Lists ▸ Habits.',
    'Wellness, Journal and Meals already have a row for every day of the year. Use the “Jump to today” link at the top.',
    'Goals: write up to 10 SMART goals, break each into action steps and tick them off. Progress bars fill in by themselves.',
    'Once a month, fill in Reviews. At the end of the year, do the Annual review.',
  ];
  steps.forEach((s, i) => {
    const r = 18 + i;
    sh.getRange(r, 2).setValue(i + 1).setFontWeight('bold').setHorizontalAlignment('center').setFontColor(P.sage.s);
    sh.getRange(r, 3, 1, 2).merge().setValue(s).setWrap(true);
    sh.setRowHeight(r, 40);
  });
  sh.getRange('B18:D25').setBackground(C.card);

  section(27, '3   Colours & cells', 'butter');
  const legend = [
    [C.card, 'White cells are for you to type in.'],
    [C.auto, 'Light grey cells with grey text are automatic. If you try to type over one, Google Sheets warns you first.'],
    [P.sage.t, 'Pastel colours group the sections: green = planning, purple = goals, yellow = money, pink = habits & wellness, blue = everything else.'],
    [C.dark, 'A dark box marks today.'],
  ];
  legend.forEach((l, i) => {
    const r = 28 + i;
    sh.getRange(r, 2).setBackground(l[0]).setBorder(true, true, true, true, null, null, C.line, SpreadsheetApp.BorderStyle.SOLID);
    sh.getRange(r, 3, 1, 2).merge().setValue(l[1]).setWrap(true);
    sh.setRowHeight(r, 36);
  });

  section(33, '4   On your phone & tablet', 'rose');
  const tips = [
    'Install the free Google Sheets app (iPhone, iPad or Android) and open this file from it. Everything works there.',
    'Move around with the tabs along the bottom, or tap a link, then tap the link that pops up.',
    'Tap a checkbox to tick it. To use a dropdown, tap the cell, then the small arrow.',
    'Type dates like 14 Mar 2027. On a computer you can double-click a date cell to pick from a calendar.',
    'Turn your phone sideways for wide pages such as Habits and Budget.',
    'The Planner menu (currency and tidy-up tools) appears only on a computer. Everything else works everywhere.',
  ];
  tips.forEach((s, i) => {
    const r = 34 + i;
    sh.getRange(r, 2).setValue('•').setHorizontalAlignment('center').setFontColor(P.rose.s);
    sh.getRange(r, 3, 1, 2).merge().setValue(s).setWrap(true);
    sh.setRowHeight(r, 36);
  });
  sh.getRange('B34:D39').setBackground(C.card);

  section(41, '5   Example entries', 'peach');
  sh.getRange('B42:D42').merge().setValue('The planner comes with a few example entries (tasks, dates, money, a goal, a project) so you can see how it all connects. ' +
    'When you are ready, type over them, or on a computer choose Planner ▸ Clear example data.').setWrap(true).setBackground(C.card);
  sh.setRowHeight(42, 52);

  section(44, '6   Every section', 'sky');
  let r = 45;
  SHEETS.forEach(s => {
    if (s.g === 'system' && s.n === 'Calc') return;
    if (s.habit && s.habit > 1) return;
    const label = s.habit ? 'Habits (Jan–Dec)' : s.n;
    const desc = s.habit ? 'One habit tracker for every month, with daily and monthly percentages and charts.' : s.d;
    sh.getRange(r, 2).setBackground(P[GROUP[s.g].tint].t);
    sh.getRange(r, 3).setFormula(link_(s.n, label)).setFontWeight('bold');
    sh.getRange(r, 4).setValue(desc).setFontColor(C.muted).setWrap(true);
    r++;
  });
  body_(sh, 45, 3, r - 45, 2);
  sh.setRowHeights(45, r - 45, 30);
  applyCF_(sh);
}

function bCalc_() {
  const sh = prep_('Calc', 20, [160, 160]);
  const f = [
    ['Dashboard month #', '=IF(YEAR(TODAY())=CFG_YEAR,MONTH(TODAY()),1)'],
    ['Dashboard month start', '=DATE(CFG_YEAR,DASH_M,1)'],
    ['Dashboard month end', '=EOMONTH(DASH_START,0)'],
    ['Week type (1=Sun, 2=Mon)', '=IF(CFG_WEEKSTART="Sunday",1,2)'],
    ['Habit sheet (dashboard month)', '="Habits "&' + abbrExpr_('DASH_M')],
    ['Habit sheet (today)', '=IF(YEAR(TODAY())=CFG_YEAR,"Habits "&' + abbrExpr_('MONTH(TODAY())') + ',"")'],
    ['Income (dashboard month)', `=SUMIFS(${X.amt},${X.type},"Income",${X.date},">="&DASH_START,${X.date},"<="&DASH_END)`],
    ['Spent (dashboard month)', `=SUMIFS(${X.amt},${X.type},"Expense",${X.date},">="&DASH_START,${X.date},"<="&DASH_END)`],
  ];
  sh.getRange('A1:B1').setValues([['Helper', 'Value']]).setFontWeight('bold');
  sh.getRange(2, 1, f.length, 1).setValues(f.map(x => [x[0]]));
  sh.getRange(2, 2, f.length, 1).setFormulas(f.map(x => [x[1]]));
  sh.hideSheet();
}

/* ───────── Planning ───────── */

function bTasks_() {
  const N = 1000, R0 = 7;
  const sh = prep_('Tasks', R0 + N - 1, [36, 105, 80, 80, 300, 90, 110, 150, 220, 100]);
  header_(sh, 'Tasks', 'Your master to-do list. Add a date (and a time) and it appears on Day, Week, Month, Calendar and the Dashboard.', 11);
  th_(sh, 6, 2, ['Done', 'Date', 'From', 'To', 'Task', 'Priority', 'Category', 'Project', 'Notes', 'Status'], 'sage');
  body_(sh, R0, 2, N, 10);
  sh.getRange(R0, 2, N, 1).insertCheckboxes().setHorizontalAlignment('center').setFontColor(P.sage.s);
  sh.getRange(R0, 3, N, 1).setNumberFormat(FMT.date);
  dvDate_(sh.getRange(R0, 3, N, 1));
  sh.getRange(R0, 4, N, 2).setNumberFormat(FMT.time);
  dvRange_(sh.getRange(R0, 7, N, 1), 'L_PRI');
  dvRange_(sh.getRange(R0, 8, N, 1), 'L_TASKCAT');
  dvRange_(sh.getRange(R0, 9, N, 1), 'PROJ_NAMES');
  fdown_(sh, R0, 11, N, r => `=IF(F${r}="","",IF(B${r}=TRUE,"Done",IF(C${r}="","No date",IF(C${r}<TODAY(),"Overdue",IF(C${r}=TODAY(),"Today",IF(C${r}<=TODAY()+7,"This week","Later"))))))`);
  auto_(sh.getRange(R0, 11, N, 1));
  const rows = `C${R0}:J${R0 + N - 1}`;
  cf_(sh, rows, `=$B${R0}=TRUE`, { color: C.faint, strike: true });
  cf_(sh, `G${R0}:G${R0 + N - 1}`, `=G${R0}="High"`, { bg: P.rose.t });
  cf_(sh, `G${R0}:G${R0 + N - 1}`, `=G${R0}="Medium"`, { bg: P.butter.t });
  cf_(sh, `G${R0}:G${R0 + N - 1}`, `=G${R0}="Low"`, { bg: P.sage.t });
  cf_(sh, `K${R0}:K${R0 + N - 1}`, `=K${R0}="Overdue"`, { color: C.red, bold: true });
  cf_(sh, `K${R0}:K${R0 + N - 1}`, `=K${R0}="Today"`, { bg: C.dark, color: C.white, bold: true });
  cf_(sh, `K${R0}:K${R0 + N - 1}`, `=K${R0}="This week"`, { bg: P.sky.t });
  applyCF_(sh);
  sh.setFrozenRows(6);
  const t = todaySerial_(), h = x => x / 24;
  ex_(sh, R0, 2, [
    [true, t, h(7), h(7.5), 'Morning walk', 'Medium', 'Health', '', ''],
    [false, t, h(9), h(11), 'Deep work: finish the proposal', 'High', 'Work', '', 'Phone on silent'],
    [false, t, h(13), h(13.5), 'Call the bank about a savings account', 'Medium', 'Money', '', ''],
    [false, t, h(18.5), h(19.5), 'Yoga class', 'Low', 'Health', '', ''],
    [false, t, '', '', 'Reply to emails', 'Medium', 'Work', '', ''],
    [false, t + 1, h(10), h(11), 'Dentist appointment', 'High', 'Health', '', ''],
    [false, t + 2, '', '', 'Plan meals for next week', 'Low', 'Home', '', ''],
    [false, t + 3, h(15), h(16), 'Pick up paint samples', 'Medium', 'Home', 'Spring home refresh', ''],
    [false, t - 1, '', '', 'Pay the electricity bill', 'High', 'Money', '', ''],
  ]);
}

function bDates_() {
  const N = 300, R0 = 7;
  const sh = prep_('Dates', R0 + N - 1, [105, 250, 115, 75, 90, 220, 105, 105, 80, 110]);
  header_(sh, 'Important dates', 'Birthdays, appointments, deadlines and reminders. Tick “Every year” for things that repeat.', 11);
  th_(sh, 6, 2, ['Date', 'What', 'Type', 'Every year', 'Remind me (days before)', 'Notes', 'This year', 'Next date', 'Days away', 'Status'], 'sage');
  body_(sh, R0, 2, N, 10);
  sh.getRange(R0, 2, N, 1).setNumberFormat(FMT.date);
  dvDate_(sh.getRange(R0, 2, N, 1));
  dvRange_(sh.getRange(R0, 4, N, 1), 'L_DATETYPES');
  sh.getRange(R0, 5, N, 1).insertCheckboxes().setHorizontalAlignment('center').setFontColor(P.sage.s);
  sh.getRange(R0, 6, N, 1).setHorizontalAlignment('center');
  fdown_(sh, R0, 8, N, r => `=IF(B${r}="","",IF(E${r}=TRUE,DATE(CFG_YEAR,MONTH(B${r}),DAY(B${r})),B${r}))`);
  fdown_(sh, R0, 9, N, r => `=IF(B${r}="","",IF(E${r}=TRUE,IF(DATE(YEAR(TODAY()),MONTH(B${r}),DAY(B${r}))>=TODAY(),DATE(YEAR(TODAY()),MONTH(B${r}),DAY(B${r})),DATE(YEAR(TODAY())+1,MONTH(B${r}),DAY(B${r}))),B${r}))`);
  fdown_(sh, R0, 10, N, r => `=IF(I${r}="","",I${r}-TODAY())`);
  fdown_(sh, R0, 11, N, r => `=IF(I${r}="","",IF(J${r}<0,"Past",IF(J${r}=0,"Today",IF(J${r}<=IF(F${r}="",7,F${r}),"Coming up",""))))`);
  sh.getRange(R0, 8, N, 2).setNumberFormat(FMT.date);
  sh.getRange(R0, 10, N, 1).setNumberFormat('0').setHorizontalAlignment('center');
  auto_(sh.getRange(R0, 8, N, 4));
  cf_(sh, `K${R0}:K${R0 + N - 1}`, `=K${R0}="Today"`, { bg: C.dark, color: C.white, bold: true });
  cf_(sh, `K${R0}:K${R0 + N - 1}`, `=K${R0}="Coming up"`, { bg: P.butter.t, bold: true });
  cf_(sh, `B${R0}:G${R0 + N - 1}`, `=$K${R0}="Past"`, { color: C.faint });
  applyCF_(sh);
  sh.setFrozenRows(6);
  const t = todaySerial_(), y = planYear_(), p = d => { const dt = new Date(Date.UTC(1899, 11, 30) + d * 86400000); return [dt.getUTCMonth() + 1, dt.getUTCDate()]; };
  const bd = p(t + 5);
  ex_(sh, R0, 2, [
    [serial_(1965, bd[0], bd[1]), 'Mum’s birthday', 'Birthday', true, 7, 'Gift idea: a silk scarf'],
    [t + 1, 'Dentist, 10:00', 'Appointment', false, 1, ''],
    [serial_(y, 1, 1), 'New Year’s Day', 'Holiday', true, '', ''],
    [t + 12, 'Car insurance renewal', 'Deadline', false, 14, 'Compare quotes first'],
    [serial_(y, 2, 14), 'Valentine’s Day', 'Holiday', true, '', ''],
    [t + 20, 'Friend’s wedding', 'Event', false, 10, ''],
  ]);
}

function bProjects_() {
  const sh = prep_('Projects', 207, [200, 115, 100, 100, 110, 65, 120, 20, 36, 180, 240, 100, 170]);
  header_(sh, 'Projects & milestones', 'List a project on the left, its milestones on the right. Ticking milestones moves the progress bar.', 14);
  sh.getRange('B6:H6').merge().setValue('Projects').setFontWeight('bold').setFontSize(11);
  sh.getRange('J6:N6').merge().setValue('Milestones').setFontWeight('bold').setFontSize(11);
  th_(sh, 7, 2, ['Project', 'Life area', 'Start', 'Due', 'Status', 'Done', 'Progress'], 'sage');
  th_(sh, 7, 10, ['✓', 'Project', 'Milestone', 'Due', 'Notes'], 'sage');
  body_(sh, 8, 2, 20, 7);
  body_(sh, 8, 10, 200, 5);
  dvRange_(sh.getRange('C8:C27'), 'L_AREAS');
  dvDate_(sh.getRange('D8:E27'));
  sh.getRange('D8:E27').setNumberFormat(FMT.date);
  dvRange_(sh.getRange('F8:F27'), 'L_STATUS');
  fdown_(sh, 8, 7, 20, r => `=IF(B${r}="","",IFERROR(COUNTIFS($K$8:$K$207,B${r},$J$8:$J$207,TRUE)/COUNTIF($K$8:$K$207,B${r}),0))`);
  sh.getRange('G8:G27').setNumberFormat(FMT.pct);
  auto_(sh.getRange('G8:G27'));
  barCells_(sh, 8, 8, 20, r => `G${r}`, P.sage.s);
  sh.getRange('J8:J207').insertCheckboxes().setHorizontalAlignment('center').setFontColor(P.sage.s);
  dvRange_(sh.getRange('K8:K207'), 'PROJ_NAMES');
  dvDate_(sh.getRange('M8:M207'));
  sh.getRange('M8:M207').setNumberFormat(FMT.date);
  cf_(sh, 'K8:N207', '=$J8=TRUE', { color: C.faint, strike: true });
  cf_(sh, 'F8:F27', '=F8="Done"', { bg: P.sage.t });
  cf_(sh, 'F8:F27', '=F8="In progress"', { bg: P.sky.t });
  applyCF_(sh);
  sh.setFrozenRows(7);
  const t = todaySerial_();
  ex_(sh, 8, 2, [['Spring home refresh', 'Home', t - 7, t + 60, 'In progress']]);
  ex_(sh, 8, 10, [
    [true, 'Spring home refresh', 'Declutter every room', t - 3, ''],
    [false, 'Spring home refresh', 'Choose paint colours', t + 7, ''],
    [false, 'Spring home refresh', 'Paint the living room', t + 30, 'Book a weekend'],
    [false, 'Spring home refresh', 'New curtains and plants', t + 50, ''],
  ]);
}

/* ───────── Money ───────── */

function bTransactions_() {
  const N = 1500, R0 = 7;
  const sh = prep_('Transactions', R0 + N - 1, [105, 95, 170, 260, 125, 140, 200, 20, 160, 120]);
  header_(sh, 'Transactions', 'Log every bit of income and spending here. Budget, Dashboard and Money Year update automatically.', 11);
  th_(sh, 6, 2, ['Date', 'Type', 'Category', 'Description', 'Amount', 'Account', 'Notes'], 'butter');
  body_(sh, R0, 2, N, 7);
  sh.getRange(R0, 2, N, 1).setNumberFormat(FMT.date);
  dvDate_(sh.getRange(R0, 2, N, 1));
  dvRange_(sh.getRange(R0, 3, N, 1), 'L_TXTYPE');
  dvRange_(sh.getRange(R0, 4, N, 1), 'L_MONEYCAT');
  dvRange_(sh.getRange(R0, 7, N, 1), 'L_ACCOUNTS');
  sh.getRange(R0, 6, N, 1).setNumberFormat(FMT.money());
  cf_(sh, `C${R0}:C${R0 + N - 1}`, `=C${R0}="Income"`, { bg: P.sage.t });
  cf_(sh, `F${R0}:F${R0 + N - 1}`, `=$C${R0}="Income"`, { color: C.green, bold: true });
  // Side panel: this month
  card_(sh, 6, 10, 5, 2, '=TEXT(DASH_START,"mmmm")&" at a glance"', 'butter');
  sh.getRange('J7:J10').setValues([['Income'], ['Spent'], ['Left'], ['Entries']]).setFontColor(C.muted);
  sh.getRange('K7:K10').setFormulas([['=DASH_INC'], ['=DASH_EXP'], ['=DASH_INC-DASH_EXP'],
    [`=COUNTIFS(${X.date},">="&DASH_START,${X.date},"<="&DASH_END)`]]);
  sh.getRange('K7:K9').setNumberFormat(FMT.money()).setFontWeight('bold');
  applyCF_(sh);
  sh.setFrozenRows(6);
  const y = planYear_(), m = dashMonth_(), tp = todayParts_();
  const cap = (tp[0] === y && tp[1] === m) ? tp[2] : 28;
  const d = k => serial_(y, m, Math.max(1, Math.min(k, cap)));
  ex_(sh, R0, 2, [
    [d(1), 'Income', 'Salary', 'Monthly salary', m_(4200), 'Current account', ''],
    [d(1), 'Expense', 'Housing', 'Rent', m_(1200), 'Current account', ''],
    [d(2), 'Expense', 'Groceries', 'Weekly shop', m_(86.4), 'Credit card', ''],
    [d(3), 'Expense', 'Transport', 'Fuel', m_(55), 'Credit card', ''],
    [d(4), 'Expense', 'Dining out', 'Lunch with friends', m_(32.5), 'Credit card', ''],
    [d(5), 'Expense', 'Subscriptions', 'Streaming', m_(15), 'Credit card', ''],
    [d(6), 'Expense', 'Utilities', 'Electricity', m_(85), 'Current account', ''],
    [d(7), 'Income', 'Freelance', 'Side project', m_(350), 'Current account', ''],
    [d(8), 'Expense', 'Savings transfer', 'To emergency fund', m_(300), 'Savings account', ''],
    [d(9), 'Expense', 'Health', 'Pharmacy', m_(18.9), 'Cash', ''],
    [d(10), 'Expense', 'Groceries', 'Weekly shop', m_(92.1), 'Credit card', ''],
    [d(12), 'Expense', 'Shopping', 'New running shoes', m_(79), 'Credit card', ''],
  ]);
}

function bBudget_() {
  const sh = prep_('Budget', 64, [190, 105, 105, 105, 92, 92, 92, 92, 92, 92, 92, 92, 92, 20, 110, 100]);
  header_(sh, 'Budget', 'Pick a month to compare your plan with what you actually spent. Set your plan once at the bottom.', 14);
  label_(sh.getRange('B6'), 'Choose a month ▸');
  sh.getRange('C6:D6').merge().setValue(MFULL[dashMonth_() - 1]).setBackground(C.card).setFontWeight('bold')
    .setBorder(true, true, true, true, null, null, C.line, SpreadsheetApp.BorderStyle.SOLID);
  dvRange_(sh.getRange('C6:D6'), 'L_MONTHS');
  // helper cells
  label_(sh.getRange('P6'), 'Helper (don’t edit)');
  sh.getRange('P7:P9').setValues([['Month #'], ['Start'], ['End']]).setFontColor(C.muted).setFontSize(9);
  sh.getRange('Q7:Q9').setFormulas([['=MATCH(C6,L_MONTHS,0)'], ['=DATE(CFG_YEAR,Q7,1)'], ['=EOMONTH(Q8,0)']]);
  sh.getRange('Q8:Q9').setNumberFormat(FMT.date);
  auto_(sh.getRange('Q7:Q9'));
  const inM = (typ) => `SUMIFS(${X.amt},${X.type},"${typ}",${X.date},">="&$Q$8,${X.date},"<="&$Q$9)`;
  // Summary tiles
  card_(sh, 8, 2, 3, 10);
  sh.getRange('B8').setValue('Income');
  sh.getRange('C8:D8').merge().setValue('Spent');
  sh.getRange('E8:F8').merge().setValue('Left this month');
  sh.getRange('G8:H8').merge().setValue('Budgeted');
  sh.getRange('I8:J8').merge().setValue('Savings rate');
  sh.getRange('B8:K8').setFontColor(C.muted).setFontSize(9);
  sh.getRange('B9').setFormula('=' + inM('Income'));
  sh.getRange('C9:D9').merge().setFormula('=' + inM('Expense'));
  sh.getRange('E9:F9').merge().setFormula('=B9-C9');
  sh.getRange('G9:H9').merge().setFormula('=SUM(C13:C32)');
  sh.getRange('I9:J9').merge().setFormula('=IFERROR(E9/B9,0)');
  sh.getRange('B9:J9').setFontSize(18).setFontWeight('bold').setNumberFormat(FMT.money0());
  sh.getRange('I9').setNumberFormat(FMT.pct);
  sh.setRowHeight(9, 40);
  sh.getRange('B10').setFormula('="of "&CFG_CUR&IF(LEN(CFG_CUR)>1," ","")&TEXT(INDEX($C$39:$N$39,1,$Q$7),"#,##0")&" planned"').setFontColor(C.muted).setFontSize(9);
  sh.getRange('C10:D10').merge().setFormula(`=SPARKLINE(IF(N(G9)=0,0,MIN(1,C9/G9)),{"charttype","bar";"max",1;"color1",IF(C9>G9,"#E08A8A","${P.butter.s}")})`).setBackground(C.soft);
  sh.getRange('E10:H10').merge().setFormula('=IF(G9=0,"",IF(G9>=C9,CFG_CUR&IF(LEN(CFG_CUR)>1," ","")&TEXT(G9-C9,"#,##0")&" left in your budget","Over budget by "&CFG_CUR&IF(LEN(CFG_CUR)>1," ","")&TEXT(C9-G9,"#,##0")))').setFontColor(C.muted).setFontSize(9);
  // Month view
  th_(sh, 12, 2, ['Category', 'Budget', 'Spent', 'Left', 'Used'], 'butter');
  body_(sh, 13, 2, 22, 5);
  fdown_(sh, 13, 2, 20, r => `=IF(B${r + 27}="","",B${r + 27})`);
  fdown_(sh, 13, 3, 20, r => `=IF(B${r}="","",INDEX($C${r + 27}:$N${r + 27},1,$Q$7))`);
  fdown_(sh, 13, 4, 20, r => `=IF(B${r}="","",SUMIFS(${X.amt},${X.type},"Expense",${X.cat},B${r},${X.date},">="&$Q$8,${X.date},"<="&$Q$9))`);
  fdown_(sh, 13, 5, 20, r => `=IF(B${r}="","",C${r}-D${r})`);
  fdown_(sh, 13, 6, 20, r => `=IF(B${r}="","",SPARKLINE(IF(N(C${r})=0,IF(N(D${r})>0,1,0),MIN(1,D${r}/C${r})),{"charttype","bar";"max",1;"color1",IF(D${r}>C${r},"#E08A8A","${P.sage.s}")}))`);
  sh.getRange('F13:F32').setBackground(C.soft);
  sh.getRange('B33').setValue('Other / no category');
  sh.getRange('D33').setFormula('=C9-SUM(D13:D32)');
  sh.getRange('B34').setValue('Total').setFontWeight('bold');
  sh.getRange('C34:E34').setFormulas([['=SUM(C13:C32)', '=SUM(D13:D33)', '=C34-D34']]).setFontWeight('bold');
  sh.getRange('C13:E34').setNumberFormat(FMT.money());
  auto_(sh.getRange('B13:F34'));
  cf_(sh, 'E13:E34', '=AND(ISNUMBER(E13),E13<0)', { color: C.red, bold: true });
  // Weekly helper + charts
  sh.getRange('P12:Q12').setValues([['Week', 'Spent']]).setFontWeight('bold').setFontSize(9);
  for (let w = 0; w < 5; w++) {
    sh.getRange(13 + w, 16).setValue('Week ' + (w + 1));
    sh.getRange(13 + w, 17).setFormula(`=SUMIFS(${X.amt},${X.type},"Expense",${X.date},">="&($Q$8+${7 * w}),${X.date},"<="&MIN($Q$9,$Q$8+${7 * w + 6}))`);
  }
  sh.getRange('Q13:Q17').setNumberFormat(FMT.money0());
  sh.getRange('P12:Q17').setFontColor(C.muted);
  chart_(sh, Charts.ChartType.PIE, ['B13:B32', 'D13:D32'], 12, 8, 460, 300,
    { title: 'Where it went', pieHole: 0.55, legend: { position: 'right' }, colors: CYCLE.map(k => P[k].s).concat(CYCLE.map(k => P[k].s)), pieSliceText: 'none' });
  chart_(sh, Charts.ChartType.COLUMN, ['P13:P17', 'Q13:Q17'], 27, 8, 460, 230,
    { title: 'Spending by week', colors: [P.lav.s], vAxis: { gridlines: { color: '#EEEEEE' } } });
  // Budget plan
  sh.getRange('B37:N37').merge().setValue('Budget plan: type your amounts for January. Later months copy the month before until you type a different amount.')
    .setFontWeight('bold').setBackground(P.butter.t).setWrap(true);
  sh.setRowHeight(37, 36);
  th_(sh, 38, 2, ['Category'].concat(MABBR), 'butter');
  body_(sh, 39, 2, 23, 13);
  sh.getRange('B39').setValue('Planned income').setFontWeight('bold');
  sh.getRange('C39').setValue(m_(4200));
  const cats = [['Housing', 1200], ['Utilities', 180], ['Groceries', 450], ['Transport', 200], ['Insurance', 150], ['Health', 60],
    ['Debt payments', 300], ['Subscriptions', 40], ['Dining out', 120], ['Shopping', 100], ['Personal care', 60], ['Entertainment', 80],
    ['Gifts & giving', 50], ['Education', 50], ['Travel', 100], ['Savings transfer', 400], ['Kids & family', 0], ['Other', 50]];
  sh.getRange(40, 2, cats.length, 2).setValues(cats.map(c => [c[0], m_(c[1])]));
  const f = [];
  for (let r = 39; r <= 59; r++) { const row = []; for (let c = 4; c <= 14; c++) row.push(`=${L_(c - 1)}${r}`); f.push(row); }
  sh.getRange(39, 4, 21, 11).setFormulas(f);
  sh.getRange('B60').setValue('Total planned spending').setFontWeight('bold');
  sh.getRange('B61').setValue('Planned left over').setFontWeight('bold');
  const tot = [[], []];
  for (let c = 3; c <= 14; c++) { tot[0].push(`=SUM(${L_(c)}40:${L_(c)}59)`); tot[1].push(`=${L_(c)}39-${L_(c)}60`); }
  sh.getRange(60, 3, 2, 12).setFormulas(tot);
  auto_(sh.getRange('C60:N61'));
  sh.getRange('C39:N61').setNumberFormat(FMT.num0);
  sh.getRange('D39:N59').setFontColor(C.autoInk);
  cf_(sh, 'C61:N61', '=C61<0', { color: C.red, bold: true });
  applyCF_(sh);
}

function bBills_() {
  const sh = prep_('Bills', 42, [190, 140, 70, 110, 70].concat(MABBR.map(() => 44)).concat([70, 130]));
  header_(sh, 'Bills', 'List your regular bills once, then tick each one when it is paid. The current month is highlighted.', 20);
  th_(sh, 6, 2, ['Bill', 'Category', 'Due day', 'Amount', 'Autopay'].concat(MABBR).concat(['Paid (year)', 'This month']), 'butter');
  body_(sh, 7, 2, 30, 19);
  dvRange_(sh.getRange('C7:C36'), 'L_EXPCAT');
  dvNum_(sh.getRange('D7:D36'), 1, 31);
  sh.getRange('D7:D36').setHorizontalAlignment('center');
  sh.getRange('E7:E36').setNumberFormat(FMT.money());
  sh.getRange('F7:F36').insertCheckboxes().setHorizontalAlignment('center').setFontColor(P.butter.s);
  sh.getRange('G7:R36').insertCheckboxes().setHorizontalAlignment('center').setFontColor(P.sage.s);
  fdown_(sh, 7, 19, 30, r => `=IF(B${r}="","",COUNTIF(G${r}:R${r},TRUE))`);
  fdown_(sh, 7, 20, 30, r => `=IF(B${r}="","",IF(INDEX(G${r}:R${r},1,DASH_M)=TRUE,"Paid",IF(AND(YEAR(TODAY())=CFG_YEAR,MONTH(TODAY())=DASH_M,DAY(TODAY())>N(D${r})),"Overdue","Due on the "&D${r})))`);
  auto_(sh.getRange('S7:T36'));
  card_(sh, 38, 2, 3, 4);
  sh.getRange('B38:B40').setValues([['Bills per month'], ['Paid this month'], ['Still to pay this month']]).setFontColor(C.muted);
  sh.getRange('C38:C40').setFormulas([['=SUM(E7:E36)'], ['=SUMIFS($E$7:$E$36,INDEX($G$7:$R$36,0,DASH_M),TRUE)'], ['=C38-C39']])
    .setNumberFormat(FMT.money()).setFontWeight('bold');
  cf_(sh, 'G6:R6', '=COLUMN(G6)-6=INDIRECT("Calc!B2")', { bg: C.dark, color: C.white });
  cf_(sh, 'T7:T36', '=T7="Paid"', { bg: P.sage.t });
  cf_(sh, 'T7:T36', '=T7="Overdue"', { bg: C.redT, color: C.red, bold: true });
  applyCF_(sh);
  sh.setFrozenRows(6);
  ex_(sh, 7, 2, [
    ['Rent', 'Housing', 1, m_(1200), false],
    ['Electricity', 'Utilities', 15, m_(85), true],
    ['Phone & internet', 'Utilities', 20, m_(60), true],
    ['Streaming', 'Subscriptions', 5, m_(15), true],
    ['Car insurance', 'Insurance', 28, m_(70), true],
  ]);
}

function bSavings_() {
  const sh = prep_('Savings', 40, [180, 125, 110, 100, 110].concat(MABBR.map(() => 70)).concat([100, 60, 110, 140, 20, 150, 90, 90]));
  header_(sh, 'Savings, sinking funds & financial goals', 'Set a target, then add what you put aside each month. Progress and the monthly amount you need are calculated for you.', 22);
  th_(sh, 6, 2, ['Goal / fund', 'Type', 'Target', 'Target date', 'Already saved'].concat(MABBR).concat(['Saved', '%', 'Progress', 'Needed per month']), 'butter');
  body_(sh, 7, 2, 20, 21);
  dvRange_(sh.getRange('C7:C26'), 'L_FUNDTYPE');
  dvDate_(sh.getRange('E7:E26'));
  sh.getRange('E7:E26').setNumberFormat(FMT.date);
  sh.getRange('D7:D26').setNumberFormat(FMT.money0());
  sh.getRange('F7:S26').setNumberFormat(FMT.num0);
  fdown_(sh, 7, 19, 20, r => `=IF(B${r}="","",N(F${r})+SUM(G${r}:R${r}))`);
  fdown_(sh, 7, 20, 20, r => `=IF(OR(B${r}="",N(D${r})=0),"",MIN(1,S${r}/D${r}))`);
  barCells_(sh, 7, 21, 20, r => `T${r}`, P.butter.s);
  fdown_(sh, 7, 22, 20, r => `=IF(OR(B${r}="",N(D${r})=0,E${r}=""),"",IF(S${r}>=D${r},"Reached 🎉",IF(E${r}<=TODAY(),"Date passed",CFG_CUR&IF(LEN(CFG_CUR)>1," ","")&TEXT((D${r}-S${r})/MAX(1,ROUNDUP((E${r}-TODAY())/30.44)),"#,##0")&" / month")))`);
  sh.getRange('T7:T26').setNumberFormat(FMT.pct);
  auto_(sh.getRange('S7:V26'));
  card_(sh, 28, 2, 4, 3, 'Totals', 'butter');
  sh.getRange('B29:B31').setValues([['Total saved'], ['Total of all targets'], ['Overall progress']]).setFontColor(C.muted);
  sh.getRange('C29:C31').setFormulas([['=SUM(S7:S26)'], ['=SUM(D7:D26)'], ['=IFERROR(C29/C30,0)']]).setFontWeight('bold');
  sh.getRange('C29:C30').setNumberFormat(FMT.money0());
  sh.getRange('C31').setNumberFormat(FMT.pct);
  sh.getRange('D31').setFormula('=' + bar_('C31', P.butter.s)).setBackground(C.soft);
  // chart helper
  sh.getRange('X6:Z6').setValues([['Goal', 'Target', 'Saved']]).setFontWeight('bold').setFontSize(9);
  sh.getRange('X7').setFormula('=ARRAYFORMULA(IFERROR(ARRAY_CONSTRAIN(FILTER({B7:B26,D7:D26,S7:S26},B7:B26<>""),20,3),""))');
  sh.getRange('X7:Z26').setFontColor(C.muted).setFontSize(9);
  chart_(sh, Charts.ChartType.BAR, ['X7:Z26'], 28, 6, 620, 300,
    { title: 'Saved vs target', legend: { position: 'bottom' }, series: { 0: { color: P.butter.t, labelInLegend: 'Target' }, 1: { color: P.butter.s, labelInLegend: 'Saved' } } });
  applyCF_(sh);
  sh.setFrozenRows(6);
  const y = planYear_(), t = todaySerial_();
  ex_(sh, 7, 2, [
    ['Emergency fund', 'Emergency fund', m_(6000), serial_(y, 12, 31), m_(1500), m_(300)],
    ['Summer holiday', 'Sinking fund', m_(1800), serial_(y, 6, 30), m_(200), m_(150)],
    ['New laptop', 'Savings goal', m_(1200), t + 240, 0, m_(100)],
    ['Christmas gifts', 'Sinking fund', m_(600), serial_(y, 12, 1), 0, m_(50)],
  ]);
}

function bDebt_() {
  const sh = prep_('Debt', 36, [170, 125, 110, 75, 100, 65].concat(MABBR.map(() => 70)).concat([110, 110, 60, 110, 120, 95, 20, 150, 100]));
  header_(sh, 'Debt repayment', 'Add each debt and log what you pay every month. Pay off the debt with the smallest balance first (snowball order) or the highest rate first.', 25);
  th_(sh, 6, 2, ['Debt', 'Type', 'Starting balance', 'Interest (APR %)', 'Minimum payment', 'Due day'].concat(MABBR)
    .concat(['Paid this year', 'Remaining', '% paid', 'Progress', 'Months to go', 'Snowball order']), 'butter');
  body_(sh, 7, 2, 15, 24);
  dvRange_(sh.getRange('C7:C21'), 'L_DEBTTYPE');
  sh.getRange('D7:D21').setNumberFormat(FMT.money());
  sh.getRange('E7:E21').setNumberFormat('0.0%');
  sh.getRange('F7:F21').setNumberFormat(FMT.money());
  sh.getRange('H7:S21').setNumberFormat(FMT.num0);
  fdown_(sh, 7, 20, 15, r => `=IF(B${r}="","",SUM(H${r}:S${r}))`);
  fdown_(sh, 7, 21, 15, r => `=IF(B${r}="","",MAX(0,N(D${r})-T${r}))`);
  fdown_(sh, 7, 22, 15, r => `=IF(OR(B${r}="",N(D${r})=0),"",MIN(1,T${r}/D${r}))`);
  barCells_(sh, 7, 23, 15, r => `V${r}`, P.sage.s);
  fdown_(sh, 7, 24, 15, r => `=IF(B${r}="","",IF(U${r}=0,"Paid off 🎉",IFERROR(ROUNDUP(NPER(N(E${r})/12,-F${r},U${r}))&" months","Raise the payment")))`);
  fdown_(sh, 7, 25, 15, r => `=IF(OR(B${r}="",N(U${r})=0),"",COUNTIFS($U$7:$U$21,"<"&U${r},$U$7:$U$21,">0")+1)`);
  sh.getRange('T7:U21').setNumberFormat(FMT.money());
  sh.getRange('V7:V21').setNumberFormat(FMT.pct);
  auto_(sh.getRange('T7:Y21'));
  card_(sh, 23, 2, 4, 3, 'Totals', 'butter');
  sh.getRange('B24:B26').setValues([['Total starting debt'], ['Paid this year'], ['Still to pay']]).setFontColor(C.muted);
  sh.getRange('C24:C26').setFormulas([['=SUM(D7:D21)'], ['=SUM(T7:T21)'], ['=SUM(U7:U21)']]).setNumberFormat(FMT.money()).setFontWeight('bold');
  sh.getRange('AA6:AB6').setValues([['Debt', 'Remaining']]).setFontWeight('bold').setFontSize(9);
  sh.getRange('AA7').setFormula('=ARRAYFORMULA(IFERROR(ARRAY_CONSTRAIN(FILTER({B7:B21,U7:U21},B7:B21<>""),15,2),""))');
  sh.getRange('AA7:AB21').setFontColor(C.muted).setFontSize(9);
  chart_(sh, Charts.ChartType.BAR, ['AA7:AB21'], 23, 6, 560, 260, { title: 'Still to pay', colors: [P.rose.s] });
  applyCF_(sh);
  sh.setFrozenRows(6);
  ex_(sh, 7, 2, [
    ['Credit card', 'Credit card', m_(3200), 0.219, m_(120), 12, m_(150)],
    ['Car loan', 'Car loan', m_(9800), 0.069, m_(310), 5, m_(310)],
  ]);
}

function bNetWorth_() {
  const sh = prep_('Net Worth', 46, [190].concat(MABBR.map(() => 92)).concat([20, 80, 110]));
  header_(sh, 'Net worth', 'Once a month, write down what you own and what you owe. Your net worth and its trend are calculated for you.', 14);
  th_(sh, 6, 2, ['What I own'].concat(MABBR), 'butter');
  const assets = ['Current account', 'Savings', 'Emergency fund', 'Investments', 'Pension / retirement', 'Property', 'Vehicle', 'Other assets'];
  const liab = ['Mortgage', 'Car loan', 'Credit cards', 'Student loan', 'Personal loans', 'Store cards / buy now pay later', 'Other debts'];
  body_(sh, 7, 2, 8, 13);
  sh.getRange(7, 2, 8, 1).setValues(assets.map(a => [a]));
  sh.getRange('B15').setValue('Total assets').setFontWeight('bold');
  th_(sh, 17, 2, ['What I owe'].concat(MABBR), 'rose');
  body_(sh, 18, 2, 7, 13);
  sh.getRange(18, 2, 7, 1).setValues(liab.map(a => [a]));
  sh.getRange('B25').setValue('Total liabilities').setFontWeight('bold');
  sh.getRange('B27').setValue('NET WORTH').setFontWeight('bold').setFontSize(12);
  sh.getRange('B28').setValue('Change from last month').setFontColor(C.muted);
  const f = [[], [], [], []];
  for (let c = 3; c <= 14; c++) {
    const L = L_(c), P1 = L_(c - 1);
    f[0].push(`=SUM(${L}7:${L}14)`);
    f[1].push(`=SUM(${L}18:${L}24)`);
    f[2].push(`=IF(AND(${L}15=0,${L}25=0),"",${L}15-${L}25)`);
    f[3].push(c === 3 ? '' : `=IF(OR(${L}27="",${P1}27=""),"",${L}27-${P1}27)`);
  }
  sh.getRange('C15:N15').setFormulas([f[0]]);
  sh.getRange('C25:N25').setFormulas([f[1]]);
  sh.getRange('C27:N27').setFormulas([f[2]]);
  sh.getRange('C28:N28').setFormulas([f[3]]);
  auto_(sh.getRange('C15:N15')); auto_(sh.getRange('C25:N25')); auto_(sh.getRange('C27:N28'));
  sh.getRange('C27:N27').setFontWeight('bold').setFontSize(12).setBackground(P.butter.t);
  sh.getRange('C7:N28').setNumberFormat(FMT.num0);
  cf_(sh, 'C28:N28', '=AND(ISNUMBER(C28),C28<0)', { color: C.red });
  cf_(sh, 'C28:N28', '=AND(ISNUMBER(C28),C28>0)', { color: C.green });
  sh.getRange('P6:Q6').setValues([['Month', 'Net worth']]).setFontWeight('bold').setFontSize(9);
  sh.getRange('P7:P18').setValues(MABBR.map(m => [m]));
  fdown_(sh, 7, 17, 12, (r, i) => `=INDEX($C$27:$N$27,1,${i + 1})`);
  sh.getRange('P7:Q18').setFontColor(C.muted).setFontSize(9);
  sh.getRange('Q7:Q18').setNumberFormat(FMT.money0());
  chart_(sh, Charts.ChartType.LINE, ['P7:Q18'], 31, 2, 700, 260, { title: 'Net worth over the year', colors: [P.lav.s], lineWidth: 3, pointSize: 6 });
  applyCF_(sh);
  ex_(sh, 7, 3, [[2400], [1500], [300], [5200], [0], [0], [9000], [0]].map(r => [m_(r[0])]));
  ex_(sh, 18, 3, [[0], [9800], [3200], [0], [0], [0], [0]].map(r => [m_(r[0])]));
}

function bMoneyYear_() {
  const sh = prep_('Money Year', 62, [130].concat(MABBR.map(() => 92)));
  header_(sh, 'Money: your year', 'Monthly financial summaries, calculated from Transactions, Budget, Savings, Debt and Net Worth.', 14);
  th_(sh, 6, 2, ['Month', 'Income', 'Spent', 'Left over', 'Saved %', 'Planned spend', 'Vs plan', 'To savings', 'Debt paid', 'Net worth'], 'butter');
  body_(sh, 7, 2, 13, 10);
  const rows = [];
  for (let k = 1; k <= 12; k++) {
    const r = 6 + k, s = `DATE(CFG_YEAR,${k},1)`, e = `EOMONTH(DATE(CFG_YEAR,${k},1),0)`;
    rows.push([
      `=SUMIFS(${X.amt},${X.type},"Income",${X.date},">="&${s},${X.date},"<="&${e})`,
      `=SUMIFS(${X.amt},${X.type},"Expense",${X.date},">="&${s},${X.date},"<="&${e})`,
      `=C${r}-D${r}`,
      `=IF(N(C${r})=0,"",E${r}/C${r})`,
      `=INDEX(Budget!$C$60:$N$60,1,${k})`,
      `=G${r}-D${r}`,
      `=SUM(INDEX(Savings!$G$7:$R$26,0,${k}))`,
      `=SUM(INDEX(Debt!$H$7:$S$21,0,${k}))`,
      `=INDEX('Net Worth'!$C$27:$N$27,1,${k})`,
    ]);
  }
  sh.getRange('B7:B18').setValues(MFULL.map(m => [m]));
  sh.getRange('C7:K18').setFormulas(rows);
  sh.getRange('B19').setValue('Year').setFontWeight('bold');
  sh.getRange('C19:K19').setFormulas([['=SUM(C7:C18)', '=SUM(D7:D18)', '=SUM(E7:E18)', '=IFERROR(E19/C19,"")', '=SUM(G7:G18)', '=SUM(H7:H18)', '=SUM(I7:I18)', '=SUM(J7:J18)', '=IFERROR(INDEX(FILTER(K7:K18,K7:K18<>""),COUNT(K7:K18)),"")']]).setFontWeight('bold');
  sh.getRange('C7:K19').setNumberFormat(FMT.num0);
  sh.getRange('F7:F19').setNumberFormat(FMT.pct);
  auto_(sh.getRange('C7:K19'));
  cf_(sh, ['E7:E19', 'H7:H19'], '=AND(ISNUMBER(E7),E7<0)', { color: C.red, bold: true });
  chart_(sh, Charts.ChartType.COLUMN, ['B7:B18', 'C7:D18'], 21, 2, 720, 280,
    { title: 'Income vs spending', legend: { position: 'bottom' }, series: { 0: { color: P.sage.s, labelInLegend: 'Income' }, 1: { color: P.peach.s, labelInLegend: 'Spent' } } });
  sh.getRange('B37:N37').merge().setValue('Spending by category, month by month (darker = more)').setFontWeight('bold').setBackground(P.butter.t);
  sh.setRowHeight(37, 32);
  th_(sh, 38, 2, ['Category'].concat(MABBR), 'butter');
  body_(sh, 39, 2, 21, 13);
  fdown_(sh, 39, 2, 20, r => `=IF(Budget!B${r + 1}="","",Budget!B${r + 1})`);
  const m = [];
  for (let r = 39; r <= 58; r++) {
    const row = [];
    for (let k = 1; k <= 12; k++) row.push(`=IF($B${r}="","",SUMIFS(${X.amt},${X.type},"Expense",${X.cat},$B${r},${X.date},">="&DATE(CFG_YEAR,${k},1),${X.date},"<="&EOMONTH(DATE(CFG_YEAR,${k},1),0)))`);
    m.push(row);
  }
  sh.getRange('C39:N58').setFormulas(m);
  sh.getRange('B59').setValue('Total').setFontWeight('bold');
  const tot = [];
  for (let c = 3; c <= 14; c++) tot.push(`=SUM(${L_(c)}39:${L_(c)}58)`);
  sh.getRange('C59:N59').setFormulas([tot]).setFontWeight('bold');
  sh.getRange('C39:N59').setNumberFormat(FMT.num0);
  auto_(sh.getRange('B39:N59'));
  cfScale_(sh, 'C39:N58', P.peach.s);
  applyCF_(sh);
}

/* ───────── Goals & growth ───────── */

function goalCell_(k) {  // top-left of goal card k (0-based)
  return { r: 19 + Math.floor(k / 2) * 22, c: k % 2 === 0 ? 2 : 7 };
}

function bGoals_() {
  const sh = prep_('Goals', 130, [32, 230, 105, 80, 24, 32, 230, 105, 80]);
  header_(sh, 'Goals', 'Up to 10 SMART goals. Break each one into action steps and tick them off: the progress bars fill in by themselves.', 10);
  card_(sh, 6, 2, 12, 9, '="Goals at a glance  ·  average progress "&TEXT(IFERROR(AVERAGE(FILTER(E8:E17,C8:C17<>"")),0),"0%")', 'lav');
  th_(sh, 7, 2, ['#', 'Goal', 'Deadline', 'Done'], 'lav');
  sh.getRange('F7:J7').merge().setValue('Progress').setBackground(P.lav.t).setFontWeight('bold').setFontSize(9);
  const sum = [];
  for (let k = 0; k < 10; k++) {
    const g = goalCell_(k), L0 = L_(g.c), L2 = L_(g.c + 2), L3 = L_(g.c + 3), r = 8 + k;
    sum.push([`=IF(${L0}${g.r + 1}="","",${L0}${g.r + 1})`, `=IF(C${r}="","",${L3}${g.r + 3})`, `=IF(C${r}="","",${L2}${g.r + 4})`]);
    sh.getRange(r, 2).setValue(k + 1).setFontColor(C.muted).setHorizontalAlignment('center');
    sh.getRange(r, 6, 1, 5).merge().setFormula('=' + bar_(`E${r}`, P.lav.s)).setBackground(C.soft);
  }
  sh.getRange('C8:E17').setFormulas(sum);
  sh.getRange('D8:D17').setNumberFormat(FMT.date);
  sh.getRange('E8:E17').setNumberFormat(FMT.pct);
  auto_(sh.getRange('C8:E17'));
  for (let k = 0; k < 10; k++) {
    const g = goalCell_(k), r = g.r, c = g.c, tint = CYCLE[k % 6];
    card_(sh, r, c, 21, 4);
    sh.getRange(r, c, 1, 4).merge().setValue('GOAL ' + (k + 1)).setFontSize(9).setFontWeight('bold').setBackground(P[tint].t);
    sh.getRange(r + 1, c, 1, 4).merge().setFontSize(13).setFontWeight('bold').setWrap(true);
    sh.setRowHeight(r + 1, 36);
    sh.getRange(r + 2, c + 1, 1, 3).setValues([['Life area', 'Type', 'Deadline']]).setFontColor(C.muted).setFontSize(9);
    dvRange_(sh.getRange(r + 3, c + 1), 'L_AREAS');
    dvRange_(sh.getRange(r + 3, c + 2), 'L_HORIZON');
    dvDate_(sh.getRange(r + 3, c + 3));
    sh.getRange(r + 3, c + 3).setNumberFormat('d mmm yy');
    sh.getRange(r + 3, c + 1, 1, 3).setBorder(null, null, true, null, true, null, C.line, SpreadsheetApp.BorderStyle.SOLID);
    label_(sh.getRange(r + 4, c + 1), 'Progress');
    const chk = `${A_(r + 13, c)}:${A_(r + 20, c)}`, txt = `${A_(r + 13, c + 1)}:${A_(r + 20, c + 1)}`;
    sh.getRange(r + 4, c + 2).setFormula(`=IFERROR(COUNTIFS(${chk},TRUE,${txt},"<>")/COUNTIF(${txt},"<>"),0)`)
      .setNumberFormat(FMT.pct).setFontWeight('bold').setFontSize(12);
    sh.getRange(r + 5, c, 1, 4).merge().setFormula('=' + bar_(A_(r + 4, c + 2), P[tint].s)).setBackground(C.soft);
    sh.getRange(r + 6, c, 1, 4).merge().setValue('SMART  ·  Specific · Measurable · Achievable · Relevant · Time-bound')
      .setFontSize(9).setFontWeight('bold').setFontColor(C.muted).setBackground(C.soft);
    const notes = ['Specific: what exactly will you achieve?', 'Measurable: how will you know you have done it?',
      'Achievable: is it realistic? What will you need?', 'Relevant: why does this matter to you?', 'Time-bound: by when?'];
    'SMART'.split('').forEach((ch, i) => {
      sh.getRange(r + 7 + i, c).setValue(ch).setFontWeight('bold').setFontColor(P[tint].s).setHorizontalAlignment('center').setNote(notes[i]);
      sh.getRange(r + 7 + i, c + 1, 1, 3).merge().setWrap(true).setVerticalAlignment('top');
    });
    sh.setRowHeights(r + 7, 5, 34);
    sh.getRange(r + 7, c, 5, 4).setBorder(null, null, null, null, null, true, C.line, SpreadsheetApp.BorderStyle.SOLID);
    sh.getRange(r + 12, c, 1, 4).setValues([['✓', 'Action steps', 'Due', 'Status']]).setFontWeight('bold').setFontSize(9).setBackground(C.soft);
    sh.getRange(r + 13, c, 8, 1).insertCheckboxes().setHorizontalAlignment('center').setFontColor(P[tint].s);
    dvDate_(sh.getRange(r + 13, c + 2, 8, 1));
    sh.getRange(r + 13, c + 2, 8, 1).setNumberFormat(FMT.dshort);
    const st = [];
    for (let i = 0; i < 8; i++) {
      const rr = r + 13 + i, ck = A_(rr, c), tx = A_(rr, c + 1), du = A_(rr, c + 2);
      st.push([`=IF(${tx}="","",IF(${ck}=TRUE,"Done",IF(${du}="","",IF(${du}<TODAY(),"Late",IF(${du}-TODAY()<=7,"Soon","")))))`]);
    }
    sh.getRange(r + 13, c + 3, 8, 1).setFormulas(st).setFontColor(C.autoInk).setFontSize(9);
    sh.getRange(r + 13, c, 8, 4).setBorder(null, null, null, null, null, true, C.line, SpreadsheetApp.BorderStyle.SOLID);
    cf_(sh, `${A_(r + 13, c + 1)}:${A_(r + 20, c + 2)}`, `=${L_(c)}${r + 13}=TRUE`, { color: C.faint, strike: true });
    cf_(sh, `${A_(r + 13, c + 3)}:${A_(r + 20, c + 3)}`, `=${L_(c + 3)}${r + 13}="Late"`, { color: C.red, bold: true });
    cf_(sh, `${A_(r + 13, c + 3)}:${A_(r + 20, c + 3)}`, `=${L_(c + 3)}${r + 13}="Soon"`, { bg: P.butter.t });
  }
  applyCF_(sh);
  const t = todaySerial_(), g = goalCell_(0);
  ex_(sh, g.r + 1, g.c, [['Run a 10K race']]);
  ex_(sh, g.r + 3, g.c + 1, [['Health', 'Short-term', t + 120]]);
  ex_(sh, g.r + 7, g.c + 1, [['Finish a 10K race without walking'], ['Track every run; finish time under 65 minutes'],
    ['Three runs a week fits my schedule'], ['More energy and better sleep'], ['Race day in about four months']]);
  ex_(sh, g.r + 13, g.c, [[true, 'Buy proper running shoes', t - 10], [true, 'Download a beginner running plan', t - 7],
    [false, 'Run 3 times a week for 4 weeks', t + 28], [false, 'Run 5K without stopping', t + 45],
    [false, 'Sign up for a 10K race', t + 50], [false, 'Run 8K without stopping', t + 90]]);
}

function bVision_() {
  const sh = prep_('Vision', 26, [210, 16, 210, 16, 210, 16, 210]);
  header_(sh, 'Vision board', 'Your word for the year, how you want to feel, and a picture for every area of life.', 8);
  label_(sh.getRange('B6'), 'My word for the year');
  sh.getRange('B7:H7').merge().setFontSize(22).setFontWeight('bold').setHorizontalAlignment('center').setBackground(C.card)
    .setBorder(true, true, true, true, null, null, C.line, SpreadsheetApp.BorderStyle.SOLID);
  sh.setRowHeight(7, 52);
  label_(sh.getRange('B8'), 'This year I want to feel…');
  sh.getRange('B9:H9').merge().setFontSize(13).setHorizontalAlignment('center').setBackground(C.card).setWrap(true)
    .setBorder(true, true, true, true, null, null, C.line, SpreadsheetApp.BorderStyle.SOLID);
  sh.setRowHeight(9, 40);
  [11, 16].forEach((top, row) => {
    for (let i = 0; i < 4; i++) {
      const c = 2 + i * 2, n = row * 4 + i + 1, tint = CYCLE[(n - 1) % 6];
      card_(sh, top, c, 4, 1);
      sh.getRange(top, c).setFormula(`=IF(INDEX(L_AREAS,${n})="","Area ${n}",INDEX(L_AREAS,${n}))`).setFontWeight('bold')
        .setBackground(P[tint].t).setHorizontalAlignment('center');
      sh.getRange(top + 1, c).setFormula(`=IF(${A_(top + 2, c)}="","",IMAGE(${A_(top + 2, c)},1))`).setBackground(P[tint].t);
      sh.getRange(top + 2, c).setFontSize(8).setFontColor(C.faint);
      sh.getRange(top + 3, c).setWrap(true).setVerticalAlignment('top').setHorizontalAlignment('center').setFontStyle('italic');
    }
    sh.setRowHeight(top + 1, 150);
    sh.setRowHeight(top + 2, 20);
    sh.setRowHeight(top + 3, 50);
  });
  sh.getRange('B21:H22').merge().setValue('How to add pictures: find an image online, right-click it and choose “Copy image address”, then paste it into the small grey line under each picture. ' +
    'Or click the picture box and use Insert ▸ Image ▸ Image in cell. Write an affirmation or intention in the box at the bottom.')
    .setWrap(true).setFontColor(C.muted).setFontSize(9).setVerticalAlignment('top');
  applyCF_(sh);
}

function bReviews_() {
  const sh = prep_('Reviews', 42, [110, 210, 210, 210, 210, 75, 110]);
  header_(sh, 'Reviews', 'Take 15 minutes at the end of each month. The year in numbers fills in by itself.', 8);
  sh.getRange('B6:H6').merge().setValue('Monthly reviews').setFontWeight('bold').setFontSize(12).setBackground(P.lav.t);
  sh.setRowHeight(6, 34);
  th_(sh, 7, 2, ['Month', 'Wins', 'Challenges', 'Lessons', 'Focus for next month', 'Rating /10', ''], 'lav');
  body_(sh, 8, 2, 12, 7);
  sh.getRange('B8:B19').setValues(MFULL.map(m => [m])).setFontWeight('bold');
  sh.getRange('C8:F19').setWrap(true).setVerticalAlignment('top');
  dvRange_(sh.getRange('G8:G19'), 'L_TEN');
  sh.getRange('G8:G19').setHorizontalAlignment('center');
  barCells_(sh, 8, 8, 12, r => `IF(G${r}="","",G${r}/10)`, P.lav.s);
  sh.setRowHeights(8, 12, 64);
  card_(sh, 21, 2, 9, 3, '="Year in numbers · "&CFG_YEAR', 'lav');
  const habitRefs = MABBR.map(m => `'Habits ${m}'!$AI$21`).join(';');
  const stats = [
    ['Goals completed', `=COUNTIF(Goals!$E$8:$E$17,1)&" of "&COUNTIF(Goals!$C$8:$C$17,"?*")`],
    ['Average goal progress', '=IFERROR(AVERAGE(FILTER(Goals!$E$8:$E$17,Goals!$C$8:$C$17<>"")),0)'],
    ['Tasks completed', `=COUNTIFS(${T.done},TRUE,${T.date},">="&DATE(CFG_YEAR,1,1),${T.date},"<="&DATE(CFG_YEAR,12,31))`],
    ['Average habit completion', `=IFERROR(AVERAGE(FILTER({${habitRefs}},ISNUMBER({${habitRefs}}))),"")`],
    ['Books finished', `=COUNTIFS(Books!$E$7:$E$206,"Finished",Books!$L$7:$L$206,">="&DATE(CFG_YEAR,1,1))`],
    ['Workouts logged', `=COUNTIF(${WL.min},">0")`],
    ['Saved this year', '=SUM(Savings!$G$7:$R$26)'],
    ['Left over this year (income − spending)', "='Money Year'!$E$19"],
  ];
  sh.getRange(22, 2, 8, 1).setValues(stats.map(s => [s[0]])).setFontColor(C.muted);
  sh.getRange(22, 2, 8, 2).mergeAcross();
  sh.getRange(22, 4, 8, 1).setFormulas(stats.map(s => [s[1]])).setFontWeight('bold').setHorizontalAlignment('right');
  sh.getRange('D23').setNumberFormat(FMT.pct); sh.getRange('D25').setNumberFormat(FMT.pct);
  sh.getRange('D28:D29').setNumberFormat(FMT.money0());
  auto_(sh.getRange('D22:D29'));
  sh.getRange('B31:H31').merge().setValue('Annual review').setFontWeight('bold').setFontSize(12).setBackground(P.lav.t);
  sh.setRowHeight(31, 34);
  const prompts = ['My proudest wins this year', 'What didn’t go to plan, and why', 'The biggest lessons I learned', 'People I’m grateful for',
    'What I’m letting go of', 'How I have grown', 'My word or theme for next year', 'Three goals for next year'];
  body_(sh, 32, 2, 8, 7);
  prompts.forEach((p, i) => {
    sh.getRange(32 + i, 2, 1, 2).merge().setValue(p).setFontColor(C.muted).setWrap(true).setVerticalAlignment('top');
    sh.getRange(32 + i, 4, 1, 5).merge().setWrap(true).setVerticalAlignment('top');
  });
  sh.setRowHeights(32, 8, 60);
  applyCF_(sh);
}

function bLearning_() {
  const sh = prep_('Learning', 46, [230, 125, 150, 100, 100, 85, 85, 65, 120, 115, 260]);
  header_(sh, 'Learning & personal development', 'Courses, books, skills and anything else you are learning. Track how far through you are.', 12);
  th_(sh, 6, 2, ['What I’m learning', 'Type', 'Skill / area', 'Started', 'Finish by', 'Total (pages, lessons, hours)', 'Done so far', '%', 'Progress', 'Status', 'Key takeaway'], 'lav');
  body_(sh, 7, 2, 40, 11);
  dvRange_(sh.getRange('C7:C46'), 'L_LEARN');
  dvDate_(sh.getRange('E7:F46'));
  sh.getRange('E7:F46').setNumberFormat(FMT.date);
  fdown_(sh, 7, 9, 40, r => `=IF(OR(B${r}="",N(G${r})=0),"",MIN(1,H${r}/G${r}))`);
  sh.getRange('I7:I46').setNumberFormat(FMT.pct);
  auto_(sh.getRange('I7:I46'));
  barCells_(sh, 7, 10, 40, r => `I${r}`, P.lav.s);
  dvRange_(sh.getRange('K7:K46'), 'L_STATUS');
  sh.getRange('L7:L46').setWrap(true);
  cf_(sh, 'K7:K46', '=K7="Done"', { bg: P.sage.t });
  cf_(sh, 'K7:K46', '=K7="In progress"', { bg: P.sky.t });
  applyCF_(sh);
  sh.setFrozenRows(6);
  const t = todaySerial_();
  ex_(sh, 7, 2, [['Public speaking course', 'Online course', 'Communication', t - 20, t + 40, 12, 4]]);
  ex_(sh, 7, 11, [['In progress', 'Pause, breathe, slow down']]);
  ex_(sh, 8, 2, [['Conversational Spanish', 'Skill practice', 'Languages', t - 60, t + 300, 100, 18]]);
  ex_(sh, 8, 11, [['In progress', '15 minutes a day beats an hour on Sunday']]);
}

/* ───────── Habits & wellness ───────── */

function bHabits_(m) {
  const name = 'Habits ' + MABBR[m - 1];
  const widths = [190].concat(Array(31).fill(26)).concat([52, 52, 90, 16, 60, 60]);
  const sh = prep_(name, 45, widths);
  header_(sh, MFULL[m - 1] + ' habits', 'Tick each habit as you go. Percentages and charts update by themselves. Change habit names in Lists (or type over one for this month only).', 36, 3);
  // month switcher in row 5
  let text = '', runs = [];
  MABBR.forEach((ab, i) => { if (i) text += '  ·  '; runs.push([text.length, text.length + ab.length, 'Habits ' + ab, i + 1 === m]); text += ab; });
  const b = SpreadsheetApp.newRichTextValue().setText(text);
  runs.forEach(rn => {
    b.setLinkUrl(rn[0], rn[1], '#gid=' + gid_(rn[2]));
    b.setTextStyle(rn[0], rn[1], SpreadsheetApp.newTextStyle().setForegroundColor(rn[3] ? C.ink : C.muted).setBold(rn[3]).setUnderline(false).setFontSize(9).build());
  });
  sh.getRange('C5:AG5').merge().setRichTextValue(b.build());
  sh.setRowHeight(5, 24);
  const first = `DATE(CFG_YEAR,${m},1)`;
  sh.getRange('B6').setFormula(`=TEXT(${first},"mmmm yyyy")`).setFontWeight('bold').setFontSize(12);
  const bands = [[3, 7, 'rose', 'Week 1'], [10, 7, 'butter', 'Week 2'], [17, 7, 'sage', 'Week 3'], [24, 7, 'sky', 'Week 4'], [31, 3, 'lav', '29–31']];
  bands.forEach(bd => {
    sh.getRange(6, bd[0], 1, bd[1]).merge().setValue(bd[3]).setBackground(P[bd[2]].s).setFontColor(C.white).setFontWeight('bold').setFontSize(9).setHorizontalAlignment('center');
    sh.getRange(7, bd[0], 15, bd[1]).setBackground(P[bd[2]].t);
    sh.getRange(9, bd[0], 12, bd[1]).insertCheckboxes().setFontColor(P[bd[2]].s);
    cf_(sh, sh.getRange(9, bd[0], 12, bd[1]), `=${A_(9, bd[0])}=TRUE`, { bg: P[bd[2]].s, color: C.white });
  });
  label_(sh.getRange('AH6'), 'Days so far');
  sh.getRange('AI6').setFormula(`=MAX(0,MIN(EOMONTH(${first},0),TODAY())-${first}+1)`).setFontWeight('bold');
  const r7 = [], r8 = [], r21 = [];
  for (let d = 1; d <= 31; d++) {
    const c = L_(d + 2);
    r8.push(`=IF(MONTH(DATE(CFG_YEAR,${m},${d}))=${m},DATE(CFG_YEAR,${m},${d}),"")`);
    r7.push(`=IF(${c}8="","",MID("SMTWTFS",WEEKDAY(${c}8),1))`);
    r21.push(`=IF(OR(${c}$8="",${c}$8>TODAY()),"",IFERROR(COUNTIF(${c}9:${c}20,TRUE)/COUNTIF($B$9:$B$20,"?*"),""))`);
  }
  sh.getRange('C7:AG7').setFormulas([r7]).setFontColor(C.muted).setFontSize(8).setHorizontalAlignment('center');
  sh.getRange('C8:AG8').setFormulas([r8]).setNumberFormat('d').setFontWeight('bold').setFontSize(9).setHorizontalAlignment('center');
  sh.getRange('B7').setValue('Habit').setFontWeight('bold').setFontSize(9);
  sh.getRange('AH7:AJ7').setValues([['Done', '%', 'Progress']]).setFontWeight('bold').setFontSize(9).setHorizontalAlignment('center');
  fdown_(sh, 9, 2, 12, (r, i) => `=IF(INDEX(L_HABITS,${i + 1})="","",INDEX(L_HABITS,${i + 1}))`);
  sh.getRange('B9:B20').setBackground(C.card).setFontWeight('bold').setFontSize(9).setWrap(true)
    .setBorder(null, null, null, null, null, true, C.line, SpreadsheetApp.BorderStyle.SOLID);
  sh.setRowHeights(9, 12, 28);
  fdown_(sh, 9, 34, 12, r => `=IF(B${r}="","",COUNTIF(C${r}:AG${r},TRUE))`);
  fdown_(sh, 9, 35, 12, r => `=IF(OR(B${r}="",$AI$6=0),"",MIN(1,AH${r}/$AI$6))`);
  sh.getRange('AH9:AI21').setHorizontalAlignment('center').setBackground(C.card);
  sh.getRange('AI9:AI21').setNumberFormat(FMT.pct);
  barCells_(sh, 9, 36, 12, r => `AI${r}`, P.rose.s);
  sh.getRange('B21').setValue('Daily %').setFontWeight('bold').setFontSize(9).setBackground(C.card);
  sh.getRange('C21:AG21').setFormulas([r21]).setNumberFormat(FMT.pct).setFontSize(7).setHorizontalAlignment('center');
  sh.getRange('AH21').setFormula('=SUM(AH9:AH20)').setFontWeight('bold');
  sh.getRange('AI21').setFormula('=IFERROR(AH21/($AI$6*COUNTIF($B$9:$B$20,"?*")),"")').setFontWeight('bold');
  sh.getRange('AJ21').setFormula('=' + bar_('AI21', P.rose.s)).setBackground(C.soft);
  auto_(sh.getRange('AH9:AI21'), false);
  sh.getRange('B23').setValue('Summary').setFontWeight('bold').setFontSize(9).setBackground(P.rose.t);
  sh.getRange('C23:AG23').merge().setFormula('="Overall "&TEXT(N(AI21),"0%")&"   ·   Perfect days: "&COUNTIF(C21:AG21,1)&"   ·   Strongest habit: "&IFERROR(INDEX(B9:B20,MATCH(MAX(AI9:AI20),AI9:AI20,0)),"–")')
    .setFontWeight('bold').setBackground(P.rose.t);
  sh.setRowHeight(23, 32);
  // chart helpers
  sh.getRange('AL7:AM7').setValues([['Day', 'Daily %']]).setFontSize(8).setFontColor(C.muted);
  const help = [];
  for (let d = 1; d <= 31; d++) help.push([`=TEXT(${d},"0")`, `=INDEX($C$21:$AG$21,1,${d})`]);
  sh.getRange('AL8:AM38').setFormulas(help).setFontSize(8).setFontColor(C.muted);
  sh.getRange('AL40:AL41').setValues([['Done'], ['Not yet']]).setFontSize(8).setFontColor(C.muted);
  sh.getRange('AM40:AM41').setFormulas([['=AH21'], ['=MAX(0,$AI$6*COUNTIF($B$9:$B$20,"?*")-AH21)']]).setFontSize(8).setFontColor(C.muted);
  chart_(sh, Charts.ChartType.LINE, ['AL8:AM38'], 25, 2, 600, 240,
    { title: 'Daily progress', colors: [P.rose.s], lineWidth: 3, vAxis: { format: 'percent', viewWindow: { min: 0, max: 1 }, gridlines: { color: '#EEEEEE' } } });
  chart_(sh, Charts.ChartType.PIE, ['AL40:AM41'], 25, 21, 290, 240,
    { title: 'Month so far', pieHole: 0.6, colors: [P.rose.s, P.rose.t], legend: { position: 'bottom' }, pieSliceText: 'percentage' });
  sh.getRange('AH25:AJ25').merge().setValue('Notes & reminders').setFontWeight('bold').setFontSize(9).setBackground(P.rose.t);
  sh.getRange('AH26:AJ35').merge().setBackground(C.card).setWrap(true).setVerticalAlignment('top')
    .setBorder(true, true, true, true, null, null, C.line, SpreadsheetApp.BorderStyle.SOLID);
  cf_(sh, 'C7:AG8', '=C$8=TODAY()', { bg: C.dark, color: C.white });
  cf_(sh, 'C7:AG21', '=C$8=""', { bg: '#F1EFEB', color: '#F1EFEB' });
  // put the "hide unused days" rule first so it wins over the week colours
  const rules = CF_[name];
  rules.unshift(rules.pop()); rules.unshift(rules.pop());
  applyCF_(sh);
  sh.setFrozenRows(8);
  sh.setFrozenColumns(2);
}

function bRoutines_() {
  const sh = prep_('Routines', 44, [34, 75, 230, 60, 24, 34, 75, 230, 60]);
  header_(sh, 'Routines & self-care', 'Tick your routine steps each day. To untick them all, use Planner ▸ Untick routines on a computer, or just tap them again.', 10);
  const block = (c, title, tint, steps) => {
    card_(sh, 6, c, 15, 4, title, tint);
    sh.getRange(7, c, 1, 4).setValues([['✓', 'Time', 'Step', 'Minutes']]).setFontWeight('bold').setFontSize(9).setBackground(C.soft);
    sh.getRange(8, c, 12, 1).insertCheckboxes().setHorizontalAlignment('center').setFontColor(P[tint].s);
    sh.getRange(8, c + 1, steps.length, 3).setValues(steps);
    sh.getRange(8, c + 1, 12, 1).setNumberFormat(FMT.time);
    sh.getRange(8, c, 12, 4).setBorder(null, null, null, null, null, true, C.line, SpreadsheetApp.BorderStyle.SOLID);
    const ck = `${A_(8, c)}:${A_(19, c)}`, tx = `${A_(8, c + 2)}:${A_(19, c + 2)}`, mn = `${A_(8, c + 3)}:${A_(19, c + 3)}`;
    sh.getRange(20, c, 1, 2).merge().setFormula(`=IFERROR(COUNTIFS(${ck},TRUE,${tx},"<>")/COUNTIF(${tx},"<>"),0)`).setNumberFormat(FMT.pct).setFontWeight('bold');
    sh.getRange(20, c + 2).setFormula('=' + bar_(A_(20, c), P[tint].s)).setBackground(C.soft);
    sh.getRange(20, c + 3).setFormula(`=SUM(${mn})&" min"`).setFontColor(C.muted).setFontSize(9);
    cf_(sh, `${A_(8, c + 1)}:${A_(19, c + 3)}`, `=${L_(c)}8=TRUE`, { color: C.faint, strike: true });
  };
  const h = x => x / 24;
  block(2, '☀  Morning routine', 'butter', [[h(6.5), 'Wake up, glass of water', 5], [h(6.6), 'Stretch', 10], [h(6.8), 'Shower & skincare', 20],
    [h(7.2), 'Breakfast & vitamins', 15], [h(7.5), 'Look at today’s plan (Day tab)', 5], [h(7.6), 'Get dressed & out the door', 15]]);
  block(7, '☾  Evening routine', 'lav', [[h(19), 'Dinner', 30], [h(20.5), '10-minute tidy', 10], [h(21), 'Phone away', 1],
    [h(21.1), 'Skincare', 10], [h(21.3), 'Journal & gratitude', 10], [h(21.5), 'Read', 20], [h(22.5), 'Lights out', 1]]);
  card_(sh, 23, 2, 18, 4, 'Self-care planner', 'rose');
  sh.getRange(24, 2, 1, 4).setValues([['✓', 'Type', 'Activity', 'Date']]).setFontWeight('bold').setFontSize(9).setBackground(C.soft);
  sh.getRange('B25:B40').insertCheckboxes().setHorizontalAlignment('center').setFontColor(P.rose.s);
  dvRange_(sh.getRange('C25:C40'), 'L_SELFCARE');
  dvDate_(sh.getRange('E25:E40'));
  sh.getRange('E25:E40').setNumberFormat(FMT.dshort);
  sh.getRange('B25:E40').setBorder(null, null, null, null, null, true, C.line, SpreadsheetApp.BorderStyle.SOLID);
  cf_(sh, 'C25:E40', '=$B25=TRUE', { color: C.faint, strike: true });
  card_(sh, 23, 7, 18, 4, 'Self-care ideas', 'rose');
  const ideas = [['Body', 'A long walk outside'], ['Body', 'Early night, no screens'], ['Body', 'Cook a nourishing meal'], ['Body', 'Bath or long shower'],
    ['Mind', 'Read for pleasure'], ['Mind', 'Brain-dump into the journal'], ['Mind', 'Unfollow accounts that drain you'], ['Mind', 'Learn something fun'],
    ['Soul', 'Listen to a favourite album'], ['Soul', 'Pray, meditate or sit quietly'], ['Soul', 'Make something by hand'],
    ['Social', 'Call someone you love'], ['Social', 'Coffee with a friend'], ['Rest', 'An afternoon with no plans'], ['Rest', 'Nap guilt-free'], ['Rest', 'Say no to one thing']];
  sh.getRange(24, 8, ideas.length, 2).setValues(ideas);
  sh.getRange(24, 8, ideas.length, 1).setFontColor(C.muted).setFontSize(9);
  sh.getRange(24, 9, ideas.length, 2).mergeAcross();
  applyCF_(sh);
}

function dateLogRows_(sh, R0, n, col) {
  fdown_(sh, R0, col, n, (r, i) => `=IF(YEAR(DATE(CFG_YEAR,1,1)+${i})=CFG_YEAR,DATE(CFG_YEAR,1,1)+${i},"")`);
  auto_(sh.getRange(R0, col, n, 1));
  sh.getRange(R0, col, n, 1).setNumberFormat(FMT.dday).setFontWeight('bold');
  sh.getRange('B5').setFormula(`=IF(YEAR(TODAY())=CFG_YEAR,HYPERLINK("#gid=${sh.getSheetId()}&range=B"&(${R0}+TODAY()-DATE(CFG_YEAR,1,1)),"↓  Jump to today"),"")`)
    .setFontWeight('bold').setFontSize(9);
  sh.setRowHeight(5, 22);
}

function bWellness_() {
  const R0 = 7, N = 366;
  const sh = prep_('Wellness', R0 + N - 1, [110, 70, 80, 65, 110, 70, 80, 85, 70, 70, 70, 220, 20, 160, 110, 20, 90, 70, 70, 70, 16, 90, 60]);
  header_(sh, 'Health & wellness', 'One row for every day. Fill in what you like: sleep, water, exercise, mood and energy.', 14, 3);
  th_(sh, 6, 2, ['Date', 'Sleep (hours)', 'Sleep quality (1–5)', 'Water (glasses)', 'Exercise', 'Minutes', 'Steps', 'Mood', 'Energy (1–5)', 'Weight', 'Self-care', 'Notes'], 'rose');
  body_(sh, R0, 2, N, 12);
  dateLogRows_(sh, R0, N, 2);
  dvNum_(sh.getRange(R0, 3, N, 1), 0, 24);
  dvRange_(sh.getRange(R0, 4, N, 1), 'L_SCALE');
  dvNum_(sh.getRange(R0, 5, N, 1), 0, 30);
  dvRange_(sh.getRange(R0, 6, N, 1), 'L_EXERCISE');
  dvNum_(sh.getRange(R0, 7, N, 1), 0, 600);
  dvRange_(sh.getRange(R0, 9, N, 1), 'L_MOODS');
  dvRange_(sh.getRange(R0, 10, N, 1), 'L_SCALE');
  sh.getRange(R0, 12, N, 1).insertCheckboxes().setFontColor(P.rose.s);
  sh.getRange(R0, 3, N, 10).setHorizontalAlignment('center');
  cf_(sh, `B${R0}:M${R0 + N - 1}`, `=$B${R0}=TODAY()`, { bg: P.butter.t, bold: true });
  cf_(sh, `I${R0}:I${R0 + N - 1}`, `=OR(I${R0}="Great",I${R0}="Good")`, { bg: P.sage.t });
  cf_(sh, `I${R0}:I${R0 + N - 1}`, `=OR(I${R0}="Low",I${R0}="Rough")`, { bg: P.rose.t });
  // panel
  const inM = `${WL.date},">="&DASH_START,${WL.date},"<="&DASH_END`;
  card_(sh, 6, 15, 9, 2, '=TEXT(DASH_START,"mmmm")&" so far"', 'rose');
  const stats = [
    ['Average sleep', `=IFERROR(AVERAGEIFS(${WL.sleep},${inM},${WL.sleep},">0"),"–")`, '0.0 "h"'],
    ['Workouts', `=COUNTIFS(${inM},${WL.min},">0")`, '0'],
    ['Minutes moved', `=SUMIFS(${WL.min},${inM})`, '#,##0'],
    ['Average water', `=IFERROR(AVERAGEIFS(${WL.water},${inM},${WL.water},">0"),"–")`, '0.0 "glasses"'],
    ['Self-care days', `=COUNTIFS(${inM},${WL.self},TRUE)`, '0'],
    ['Most common mood', '=IF(MAX(X7:X16)=0,"–",INDEX(W7:W16,MATCH(MAX(X7:X16),X7:X16,0)))', '@'],
    ['Average energy', `=IFERROR(AVERAGEIFS(Wellness!$J$7:$J$372,${inM},Wellness!$J$7:$J$372,">0"),"–")`, '0.0'],
  ];
  stats.forEach((s, i) => {
    sh.getRange(7 + i, 15).setValue(s[0]).setFontColor(C.muted);
    sh.getRange(7 + i, 16).setFormula(s[1]).setNumberFormat(s[2]).setFontWeight('bold');
  });
  sh.getRange('R6:U6').setValues([['Date', 'Sleep', 'Minutes', 'Water']]).setFontSize(8).setFontColor(C.muted);
  sh.getRange('R7').setFormula(`=ARRAYFORMULA(IFERROR(ARRAY_CONSTRAIN(FILTER({B7:B372,C7:C372,G7:G372,E7:E372},B7:B372<>"",B7:B372<=TODAY(),B7:B372>TODAY()-14),14,4),""))`);
  sh.getRange('R7:U20').setFontSize(8).setFontColor(C.muted);
  sh.getRange('W6:X6').setValues([['Mood', 'Days']]).setFontSize(8).setFontColor(C.muted);
  fdown_(sh, 7, 23, 10, (r, i) => `=IFERROR(INDEX(FILTER(L_MOODS,L_MOODS<>""),${i + 1}),"")`);
  fdown_(sh, 7, 24, 10, r => `=IF(W${r}="","",COUNTIFS(Wellness!$I$7:$I$372,W${r},${inM}))`);
  sh.getRange('W7:X16').setFontSize(8).setFontColor(C.muted);
  sh.getRange('R7:R20').setNumberFormat(FMT.dshort);
  chart_(sh, Charts.ChartType.LINE, ['R7:S20'], 17, 15, 360, 220, { title: 'Sleep, last 14 days', colors: [P.lav.s], lineWidth: 3, pointSize: 5 });
  chart_(sh, Charts.ChartType.COLUMN, ['R7:R20', 'T7:T20'], 28, 15, 360, 220, { title: 'Exercise minutes, last 14 days', colors: [P.sage.s] });
  applyCF_(sh);
  sh.setFrozenRows(6);
  sh.setFrozenColumns(2);
}

function bJournal_() {
  const R0 = 7, N = 366;
  const sh = prep_('Journal', R0 + N - 1, [110, 230, 170, 170, 170, 320, 190, 90]);
  header_(sh, 'Gratitude & reflection journal', 'A prompt for every day. Three things you are grateful for, a few lines of reflection, and your win of the day.', 9, 3);
  th_(sh, 6, 2, ['Date', 'Today’s prompt', 'Grateful for… (1)', '(2)', '(3)', 'Reflection', 'Win of the day', 'Mood'], 'rose');
  body_(sh, R0, 2, N, 8);
  dateLogRows_(sh, R0, N, 2);
  fdown_(sh, R0, 3, N, r => `=IF(B${r}="","",INDEX(L_PROMPTS,MOD(ROW()-${R0},31)+1))`);
  auto_(sh.getRange(R0, 3, N, 1));
  sh.getRange(R0, 3, N, 1).setFontStyle('italic').setFontSize(9);
  sh.getRange(R0, 3, N, 6).setWrap(true).setVerticalAlignment('top');
  sh.getRange(R0, 2, N, 1).setVerticalAlignment('top');
  dvRange_(sh.getRange(R0, 9, N, 1), 'L_MOODS');
  sh.setRowHeights(R0, N, 52);
  cf_(sh, `B${R0}:I${R0 + N - 1}`, `=$B${R0}=TODAY()`, { bg: P.butter.t });
  applyCF_(sh);
  sh.setFrozenRows(6);
  sh.setFrozenColumns(2);
}

/* ───────── More ───────── */

function bBooks_() {
  const sh = prep_('Books', 206, [220, 150, 110, 100, 95, 65, 80, 60, 110, 100, 100, 95, 240, 20, 170, 110]);
  header_(sh, 'Reading tracker', 'Every book you want to read, are reading or have finished, with a reading goal for the year.', 14);
  th_(sh, 6, 2, ['Title', 'Author', 'Genre', 'Status', 'Format', 'Pages', 'Pages read', '%', 'Progress', 'Started', 'Finished', 'Rating', 'Notes & favourite quote'], 'sky');
  body_(sh, 7, 2, 200, 13);
  dvRange_(sh.getRange('E7:E206'), 'L_BOOKSTATUS');
  dvRange_(sh.getRange('F7:F206'), 'L_FORMAT');
  fdown_(sh, 7, 9, 200, r => `=IF(B${r}="","",IF(E${r}="Finished",1,IF(N(G${r})=0,"",MIN(1,H${r}/G${r}))))`);
  sh.getRange('I7:I206').setNumberFormat(FMT.pct);
  auto_(sh.getRange('I7:I206'));
  barCells_(sh, 7, 10, 200, r => `I${r}`, P.sky.s);
  dvDate_(sh.getRange('K7:L206'));
  sh.getRange('K7:L206').setNumberFormat(FMT.date);
  dvRange_(sh.getRange('M7:M206'), 'L_RATING');
  sh.getRange('M7:M206').setFontColor(P.butter.s);
  cf_(sh, 'E7:E206', '=E7="Reading"', { bg: P.sky.t, bold: true });
  cf_(sh, 'E7:E206', '=E7="Finished"', { bg: P.sage.t });
  card_(sh, 6, 16, 8, 2, '="Reading goal · "&CFG_YEAR', 'sky');
  sh.getRange('P7:P12').setValues([['Books I want to read'], ['Finished this year'], ['Progress'], [''], ['Pages read'], ['Reading now']]).setFontColor(C.muted);
  sh.getRange('Q7').setValue(24).setFontWeight('bold').setBorder(true, true, true, true, null, null, C.line, SpreadsheetApp.BorderStyle.SOLID);
  sh.getRange('Q8').setFormula('=COUNTIFS(E7:E206,"Finished",L7:L206,">="&DATE(CFG_YEAR,1,1),L7:L206,"<="&DATE(CFG_YEAR,12,31))');
  sh.getRange('Q9').setFormula('=IFERROR(MIN(1,Q8/Q7),0)').setNumberFormat(FMT.pct);
  sh.getRange('P10:Q10').merge().setFormula('=' + bar_('Q9', P.sky.s)).setBackground(C.soft);
  sh.getRange('Q11').setFormula('=SUM(H7:H206)').setNumberFormat('#,##0');
  sh.getRange('Q12').setFormula('=COUNTIF(E7:E206,"Reading")');
  sh.getRange('Q8:Q12').setFontWeight('bold');
  sh.getRange('P15:Q15').setValues([['Month', 'Books finished']]).setFontSize(8).setFontColor(C.muted);
  sh.getRange('P16:P27').setValues(MABBR.map(m => [m]));
  fdown_(sh, 16, 17, 12, (r, i) => `=COUNTIFS($L$7:$L$206,">="&DATE(CFG_YEAR,${i + 1},1),$L$7:$L$206,"<="&EOMONTH(DATE(CFG_YEAR,${i + 1},1),0))`);
  sh.getRange('P16:Q27').setFontSize(8).setFontColor(C.muted);
  chart_(sh, Charts.ChartType.COLUMN, ['P16:Q27'], 29, 16, 300, 220, { title: 'Books finished by month', colors: [P.sky.s] });
  applyCF_(sh);
  sh.setFrozenRows(6);
  const t = todaySerial_();
  ex_(sh, 7, 2, [['Book club novel', '', 'Fiction', 'Reading', 'Paper', 320, 140], ['A memoir I was lent', '', 'Memoir', 'Finished', 'Audiobook', 280, 280],
    ['A personal finance book', '', 'Money', 'To read', 'E-book', 250, 0]]);
  ex_(sh, 7, 11, [[t - 9, ''], [t - 40, t - 12], ['', '']]);
  ex_(sh, 8, 13, [['★★★★', 'Funny and moving']]);
}

function bMeals_() {
  const R0 = 7, N = 366;
  const sh = prep_('Meals', R0 + N - 1, [110, 160, 160, 160, 140, 170, 20, 34, 190, 65, 130, 20, 200, 240]);
  header_(sh, 'Meals & groceries', 'Plan meals for any day (they show on the Week page). Keep your grocery list on the right.', 15, 3);
  th_(sh, 6, 2, ['Date', 'Breakfast', 'Lunch', 'Dinner', 'Snacks', 'Notes'], 'sky');
  body_(sh, R0, 2, N, 6);
  dateLogRows_(sh, R0, N, 2);
  sh.getRange(R0, 3, N, 5).setWrap(true);
  cf_(sh, `B${R0}:G${R0 + N - 1}`, `=$B${R0}=TODAY()`, { bg: P.butter.t, bold: true });
  th_(sh, 6, 9, ['✓', 'Grocery list', 'Qty', 'Aisle'], 'sage');
  body_(sh, 7, 9, 100, 4);
  sh.getRange('I7:I106').insertCheckboxes().setHorizontalAlignment('center').setFontColor(P.sage.s);
  dvRange_(sh.getRange('L7:L106'), 'L_GROCERY');
  cf_(sh, 'J7:L106', '=$I7=TRUE', { color: C.faint, strike: true });
  sh.getRange('I5:L5').merge().setFormula('=COUNTIFS(J7:J106,"<>",I7:I106,FALSE)&" items still to buy"').setFontColor(C.muted).setFontSize(9);
  th_(sh, 6, 14, ['Favourite recipes', 'Link, ingredients or notes'], 'peach');
  body_(sh, 7, 14, 60, 2);
  sh.getRange('N7:O66').setWrap(true);
  applyCF_(sh);
  sh.setFrozenRows(6);
  sh.setFrozenColumns(2);
  const tp = todayParts_(), y = planYear_();
  const start = tp[0] === y ? Math.min(N - 2, todaySerial_() - serial_(y, 1, 1)) : 0;
  ex_(sh, R0 + start, 3, [['Overnight oats & berries', 'Chicken salad wrap', 'Salmon, rice & greens', 'Apple & peanut butter'],
    ['Yoghurt & granola', 'Leftover salmon bowl', 'Veggie chilli', 'Hummus & carrots']]);
  ex_(sh, 7, 9, [[false, 'Oats', 1, 'Pantry'], [false, 'Berries', 2, 'Produce'], [false, 'Greek yoghurt', 1, 'Dairy & eggs'],
    [true, 'Salmon fillets', 4, 'Meat & fish'], [false, 'Spinach', 1, 'Produce'], [false, 'Wholewheat wraps', 1, 'Bakery']]);
  ex_(sh, 7, 14, [['Veggie chilli', 'Onion, peppers, 2 tins beans, tinned tomatoes, cumin, paprika. 40 minutes.']]);
}

function bTravel_() {
  const sh = prep_('Travel', 70, [190, 150, 100, 100, 65, 110, 110, 110, 110, 110, 200]);
  header_(sh, 'Travel planner', 'Trips and travel budgets, a reusable packing list and a day-by-day itinerary.', 12);
  th_(sh, 6, 2, ['Trip', 'Destination', 'From', 'To', 'Nights', 'Status', 'Budget', 'Spent', 'Left', 'Budget used', 'Notes'], 'sky');
  body_(sh, 7, 2, 15, 11);
  dvDate_(sh.getRange('D7:E21'));
  sh.getRange('D7:E21').setNumberFormat(FMT.date);
  fdown_(sh, 7, 6, 15, r => `=IF(OR(D${r}="",E${r}=""),"",E${r}-D${r})`);
  dvRange_(sh.getRange('G7:G21'), 'L_TRIP');
  sh.getRange('H7:J21').setNumberFormat(FMT.money0());
  fdown_(sh, 7, 10, 15, r => `=IF(B${r}="","",N(H${r})-N(I${r}))`);
  auto_(sh.getRange('F7:F21')); auto_(sh.getRange('J7:J21'));
  barCells_(sh, 7, 11, 15, r => `IF(N(H${r})=0,"",I${r}/H${r})`, P.sky.s);
  cf_(sh, 'G7:G21', '=G7="Booked"', { bg: P.sage.t });
  cf_(sh, 'G7:G21', '=G7="Travelling"', { bg: P.butter.t, bold: true });
  card_(sh, 24, 2, 43, 3, 'Packing list', 'sky');
  sh.getRange('B25:D25').setValues([['Item', 'Category', 'Packed']]).setFontWeight('bold').setFontSize(9).setBackground(C.soft);
  const pack = [['Passport / ID', 'Documents'], ['Tickets & bookings', 'Documents'], ['Wallet & cards', 'Documents'], ['Travel insurance details', 'Documents'],
    ['Phone & charger', 'Tech'], ['Plug adapter', 'Tech'], ['Headphones', 'Tech'], ['Power bank', 'Tech'], ['Medication', 'Health'], ['First-aid basics', 'Health'],
    ['Sunscreen', 'Toiletries'], ['Toothbrush & toothpaste', 'Toiletries'], ['Skincare', 'Toiletries'], ['Hairbrush', 'Toiletries'],
    ['Underwear', 'Clothes'], ['Socks', 'Clothes'], ['Tops', 'Clothes'], ['Trousers / skirts', 'Clothes'], ['Something smart', 'Clothes'], ['Pyjamas', 'Clothes'],
    ['Swimwear', 'Clothes'], ['Walking shoes', 'Clothes'], ['Jacket', 'Clothes'], ['Sunglasses', 'Other'], ['Reusable water bottle', 'Other'], ['Book / e-reader', 'Other'],
    ['Snacks', 'Other'], ['Laundry bag', 'Other']];
  sh.getRange(26, 2, pack.length, 2).setValues(pack);
  dvRange_(sh.getRange('C26:C66'), 'L_PACK');
  sh.getRange('D26:D66').insertCheckboxes().setHorizontalAlignment('center').setFontColor(P.sky.s);
  sh.getRange('B26:D66').setBorder(null, null, null, null, null, true, C.line, SpreadsheetApp.BorderStyle.SOLID);
  cf_(sh, 'B26:C66', '=$D26=TRUE', { color: C.faint, strike: true });
  card_(sh, 24, 6, 43, 7, 'Itinerary', 'sky');
  sh.getRange('F25:L25').setValues([['', 'Trip', 'Date', 'Time', 'Plan', '', 'Booking ref / link']]).setFontWeight('bold').setFontSize(9).setBackground(C.soft);
  dvRange_(sh.getRange('G26:G66'), 'TRIP_NAMES');
  dvDate_(sh.getRange('H26:H66'));
  sh.getRange('H26:H66').setNumberFormat(FMT.dday);
  sh.getRange('I26:I66').setNumberFormat(FMT.time);
  sh.getRange('J25:K66').mergeAcross();
  sh.getRange('F26:L66').setBorder(null, null, null, null, null, true, C.line, SpreadsheetApp.BorderStyle.SOLID);
  applyCF_(sh);
  const y = planYear_();
  ex_(sh, 7, 2, [['Summer getaway', 'Lisbon', serial_(y, 7, 10), serial_(y, 7, 16)]]);
  ex_(sh, 7, 7, [['Planning', m_(2000), m_(450)]]);
  ex_(sh, 26, 7, [['Summer getaway', serial_(y, 7, 10), 14 / 24, 'Flight & check in']]);
}

function bEvents_() {
  const sh = prep_('Events', 190, [200, 100, 80, 170, 110, 110, 85, 110, 220]);
  header_(sh, 'Event planner', 'Parties, celebrations and gatherings: checklist, costs and guest list for each event.', 10);
  th_(sh, 6, 2, ['Event', 'Date', 'Time', 'Venue', 'Budget', 'Spent', 'Guests (yes)', 'Status', 'Notes'], 'sky');
  body_(sh, 7, 2, 15, 9);
  dvDate_(sh.getRange('C7:C21'));
  sh.getRange('C7:C21').setNumberFormat(FMT.date);
  sh.getRange('D7:D21').setNumberFormat(FMT.time);
  sh.getRange('F7:G21').setNumberFormat(FMT.money0());
  fdown_(sh, 7, 7, 15, r => `=IF(B${r}="","",SUMIFS($F$26:$F$85,$E$26:$E$85,B${r}))`);
  fdown_(sh, 7, 8, 15, r => `=IF(B${r}="","",COUNTIFS($E$90:$E$189,B${r},$C$90:$C$189,"Yes")+SUMIFS($D$90:$D$189,$E$90:$E$189,B${r},$C$90:$C$189,"Yes"))`);
  auto_(sh.getRange('G7:H21'));
  dvRange_(sh.getRange('I7:I21'), 'L_STATUS');
  cf_(sh, 'G7:G21', '=AND(N(F7)>0,G7>F7)', { color: C.red, bold: true });
  sh.getRange('B24:J24').merge().setValue('Checklist').setFontWeight('bold').setBackground(P.sky.t);
  th_(sh, 25, 2, ['Task', 'Due', 'Done', 'Event', 'Cost'], 'sky');
  body_(sh, 26, 2, 60, 5);
  dvDate_(sh.getRange('C26:C85'));
  sh.getRange('C26:C85').setNumberFormat(FMT.dshort);
  sh.getRange('D26:D85').insertCheckboxes().setHorizontalAlignment('center').setFontColor(P.sky.s);
  dvRange_(sh.getRange('E26:E85'), 'EVENT_NAMES');
  sh.getRange('F26:F85').setNumberFormat(FMT.money0());
  cf_(sh, 'B26:C85', '=$D26=TRUE', { color: C.faint, strike: true });
  sh.getRange('B88:J88').merge().setValue('Guest list').setFontWeight('bold').setBackground(P.sky.t);
  th_(sh, 89, 2, ['Guest', 'RSVP', 'Extra guests', 'Event', 'Dietary needs / notes'], 'sky');
  sh.getRange('F89:J89').merge();
  body_(sh, 90, 2, 100, 9);
  dvRange_(sh.getRange('C90:C189'), 'L_RSVP');
  dvRange_(sh.getRange('E90:E189'), 'EVENT_NAMES');
  sh.getRange('F90:J189').mergeAcross();
  cf_(sh, 'C90:C189', '=C90="Yes"', { bg: P.sage.t });
  cf_(sh, 'C90:C189', '=C90="No"', { color: C.faint });
  applyCF_(sh);
  const t = todaySerial_();
  ex_(sh, 7, 2, [['Mum’s birthday dinner', t + 30, 19 / 24, 'Garden restaurant', m_(600)]]);
  ex_(sh, 7, 9, [['In progress', 'Surprise! Don’t tell her.']]);
  ex_(sh, 26, 2, [['Book the restaurant', t + 2, true, 'Mum’s birthday dinner', 0], ['Send invitations', t + 5, false, 'Mum’s birthday dinner', 0],
    ['Order the cake', t + 20, false, 'Mum’s birthday dinner', m_(60)], ['Buy a gift', t + 25, false, 'Mum’s birthday dinner', m_(120)]]);
  ex_(sh, 90, 2, [['Aunt Grace', 'Yes', 1, 'Mum’s birthday dinner'], ['Tom', 'Maybe', 0, 'Mum’s birthday dinner'], ['Lerato', 'Yes', 0, 'Mum’s birthday dinner']]);
}

function bNotes_() {
  const sh = prep_('Notes', 306, [100, 220, 120, 440, 70, 20, 200, 300]);
  header_(sh, 'Notes & ideas', 'Capture anything: ideas, quotes, gift ideas, things to look up. Tick “Pin” to keep a note at the top right.', 9);
  th_(sh, 6, 2, ['Date', 'Title', 'Tag', 'Note', 'Pin'], 'sky');
  body_(sh, 7, 2, 300, 5);
  dvDate_(sh.getRange('B7:B306'));
  sh.getRange('B7:B306').setNumberFormat(FMT.dshort);
  dvRange_(sh.getRange('D7:D306'), 'L_NOTETAG');
  sh.getRange('E7:E306').setWrap(true).setVerticalAlignment('top');
  sh.getRange('F7:F306').insertCheckboxes().setHorizontalAlignment('center').setFontColor(P.butter.s);
  sh.setRowHeights(7, 300, 40);
  cf_(sh, 'B7:F306', '=$F7=TRUE', { bg: P.butter.t });
  th_(sh, 6, 8, ['📌 Pinned', ''], 'butter');
  sh.getRange('H7').setFormula('=ARRAYFORMULA(IFERROR(ARRAY_CONSTRAIN(FILTER({C7:C306,E7:E306},F7:F306=TRUE,C7:C306&E7:E306<>""),12,2),""))');
  sh.getRange('H7:I18').setBackground(C.card).setWrap(true).setVerticalAlignment('top')
    .setBorder(null, null, true, null, null, true, C.line, SpreadsheetApp.BorderStyle.SOLID);
  sh.getRange('H7:H18').setFontWeight('bold');
  applyCF_(sh);
  sh.setFrozenRows(6);
  const t = todaySerial_();
  ex_(sh, 7, 2, [[t, 'Gift ideas for Mum', 'Gift idea', 'Silk scarf, cookbook, a framed family photo, spa voucher', true],
    [t - 2, 'Idea: Sunday reset', 'Idea', 'Every Sunday at 5 pm: plan the week, prep lunches, tidy for 20 minutes', false]]);
}

function bHome_() {
  const sh = prep_('Home', 126, [210, 120, 115, 105, 105, 105, 120]);
  header_(sh, 'Household', 'Chores that remind you when they are due, home maintenance and supplies. Type the date you last did a chore.', 8);
  th_(sh, 6, 2, ['Chore', 'Room', 'How often', 'Last done', 'Next due', 'Status', 'Who'], 'sky');
  body_(sh, 7, 2, 40, 7);
  const chores = [['Make the beds', 'Bedroom', 'Daily'], ['Wash the dishes', 'Kitchen', 'Daily'], ['Laundry', 'Laundry', 'Weekly'], ['Vacuum', 'Whole home', 'Weekly'],
    ['Mop the floors', 'Whole home', 'Weekly'], ['Clean the bathroom', 'Bathroom', 'Weekly'], ['Dust surfaces', 'Whole home', 'Weekly'], ['Take out recycling', 'Kitchen', 'Weekly'],
    ['Change bed sheets', 'Bedroom', 'Fortnightly'], ['Clean the fridge', 'Kitchen', 'Monthly'], ['Declutter one drawer', 'Whole home', 'Monthly'], ['Wash the bins', 'Outside', 'Monthly'],
    ['Clean windows', 'Whole home', 'Quarterly'], ['Deep-clean the oven', 'Kitchen', 'Quarterly'], ['Test smoke alarms', 'Whole home', 'Twice a year'], ['Service boiler / air-con', 'Whole home', 'Yearly']];
  sh.getRange(7, 2, chores.length, 3).setValues(chores);
  dvRange_(sh.getRange('D7:D46'), 'L_FREQ');
  dvDate_(sh.getRange('E7:E46'));
  sh.getRange('E7:F46').setNumberFormat(FMT.dday);
  fdown_(sh, 7, 6, 40, r => `=IF(OR(B${r}="",E${r}=""),"",E${r}+IFERROR(VLOOKUP(D${r},L_FREQTABLE,2,FALSE),7))`);
  fdown_(sh, 7, 7, 40, r => `=IF(B${r}="","",IF(E${r}="","Not started",IF(F${r}<TODAY(),"Overdue",IF(F${r}-TODAY()<=2,"Due soon","On track"))))`);
  auto_(sh.getRange('F7:G46'));
  cf_(sh, 'G7:G46', '=G7="Overdue"', { bg: C.redT, color: C.red, bold: true });
  cf_(sh, 'G7:G46', '=G7="Due soon"', { bg: P.butter.t });
  cf_(sh, 'G7:G46', '=G7="On track"', { bg: P.sage.t });
  sh.getRange('B49:H49').merge().setValue('Maintenance & repairs').setFontWeight('bold').setBackground(P.sky.t);
  th_(sh, 50, 2, ['What', 'Date', 'Cost', 'Who did it', 'Next service', 'Notes', ''], 'sky');
  sh.getRange('G50:H50').merge();
  body_(sh, 51, 2, 30, 7);
  dvDate_(sh.getRange('C51:C80')); dvDate_(sh.getRange('F51:F80'));
  sh.getRange('C51:C80').setNumberFormat(FMT.date); sh.getRange('F51:F80').setNumberFormat(FMT.date);
  sh.getRange('D51:D80').setNumberFormat(FMT.money0());
  sh.getRange('G51:H80').mergeAcross();
  cf_(sh, 'F51:F80', '=AND(F51<>"",F51<=TODAY()+14)', { bg: P.butter.t, bold: true });
  sh.getRange('B83:H83').merge().setValue('Household supplies').setFontWeight('bold').setBackground(P.sky.t);
  th_(sh, 84, 2, ['Item', 'Kept where', 'I have', 'Keep at least', 'Status'], 'sky');
  body_(sh, 85, 2, 40, 5);
  const sup = [['Toilet paper', 'Bathroom', '', 6], ['Dish soap', 'Kitchen', '', 1], ['Laundry detergent', 'Laundry', '', 1], ['Bin bags', 'Kitchen', '', 1],
    ['Light bulbs', 'Cupboard', '', 2], ['Batteries (AA)', 'Drawer', '', 4], ['Cleaning spray', 'Kitchen', '', 1], ['Hand soap', 'Bathroom', '', 2]];
  sh.getRange(85, 2, sup.length, 4).setValues(sup);
  fdown_(sh, 85, 6, 40, r => `=IF(OR(B${r}="",D${r}=""),"",IF(N(D${r})<N(E${r}),"Buy more","OK"))`);
  auto_(sh.getRange('F85:F124'));
  cf_(sh, 'F85:F124', '=F85="Buy more"', { bg: P.rose.t, bold: true });
  applyCF_(sh);
  sh.setFrozenRows(6);
}

function bContacts_() {
  const sh = prep_('Contacts', 206, [180, 120, 140, 210, 100, 230, 220, 20, 180, 260]);
  header_(sh, 'Contacts & important information', 'People you need to reach, key information to hand, and birthdays coming up.', 11);
  th_(sh, 6, 2, ['Name', 'Group', 'Phone', 'Email', 'Birthday', 'Address', 'Notes'], 'sky');
  body_(sh, 7, 2, 200, 7);
  dvRange_(sh.getRange('C7:C206'), 'L_CONTACTCAT');
  sh.getRange('D7:D206').setNumberFormat('@');
  dvDate_(sh.getRange('F7:F206'));
  sh.getRange('F7:F206').setNumberFormat(FMT.dshort);
  sh.getRange('G7:H206').setWrap(true);
  card_(sh, 6, 10, 15, 2, 'Important information', 'sky');
  const info = ['Doctor / GP', 'Dentist', 'Pharmacy', 'Medical aid / health insurance', 'Home insurance', 'Car insurance', 'Vet', 'Emergency contact',
    'Landlord / managing agent', 'Electricity & water account', 'Bank helpline', 'Employer HR', 'Blood type & allergies', 'Other'];
  sh.getRange(7, 10, info.length, 1).setValues(info.map(i => [i])).setFontColor(C.muted).setWrap(true);
  sh.getRange(7, 11, info.length, 1).setWrap(true);
  sh.getRange(7, 10, info.length, 2).setBorder(null, null, null, null, null, true, C.line, SpreadsheetApp.BorderStyle.SOLID);
  sh.getRange('J21:K21').merge().setValue('Tip: avoid storing passwords or full ID numbers here.').setFontColor(C.faint).setFontSize(8);
  card_(sh, 23, 10, 10, 2, 'Birthdays coming up', 'rose');
  sh.getRange('J24').setFormula('=ARRAYFORMULA(IFERROR(ARRAY_CONSTRAIN(SORT(FILTER({B7:B206,IF(DATE(YEAR(TODAY()),MONTH(F7:F206),DAY(F7:F206))>=TODAY(),DATE(YEAR(TODAY()),MONTH(F7:F206),DAY(F7:F206)),DATE(YEAR(TODAY())+1,MONTH(F7:F206),DAY(F7:F206)))},F7:F206<>"",B7:B206<>""),2,TRUE),9,2),"Add birthdays in the Birthday column"))');
  sh.getRange('K24:K32').setNumberFormat('ddd d mmm');
  applyCF_(sh);
  sh.setFrozenRows(6);
}

/* ───────── Views: Year, Month, Week, Day, Calendar, Dashboard ───────── */

function bYear_() {
  const sh = prep_('Year', 30, [110, 220, 220, 250, 80, 100, 80]);
  header_(sh, 'Year planner', 'Your annual life planner. Themes and plans are yours to write; key dates, tasks, money and habits fill in by themselves.', 8);
  sh.getRange('B2').setFormula('="Year planner · "&CFG_YEAR');  // live year in the title
  card_(sh, 6, 2, 2, 7);
  sh.getRange('B6:H6').merge().setFormula('="Day "&MAX(0,MIN(TODAY(),DATE(CFG_YEAR,12,31))-DATE(CFG_YEAR,1,1)+1)&" of "&(DATE(CFG_YEAR,12,31)-DATE(CFG_YEAR,1,1)+1)&"   ·   "&TEXT(MAX(0,MIN(1,(TODAY()-DATE(CFG_YEAR,1,1)+1)/(DATE(CFG_YEAR,12,31)-DATE(CFG_YEAR,1,1)+1))),"0%")&" of the year done"').setFontWeight('bold');
  sh.getRange('B7:H7').merge().setFormula('=SPARKLINE(MAX(0,MIN(1,(TODAY()-DATE(CFG_YEAR,1,1)+1)/(DATE(CFG_YEAR,12,31)-DATE(CFG_YEAR,1,1)+1))),{"charttype","bar";"max",1;"color1","' + P.sage.s + '"})').setBackground(C.soft);
  label_(sh.getRange('B9'), 'Word of the year');
  sh.getRange('C9:H9').merge().setFormula('=IF(Vision!B7="","(set it on the Vision tab)",Vision!B7)').setFontWeight('bold').setFontSize(13);
  card_(sh, 11, 2, 4, 7, 'Top 3 priorities for the year', 'sage');
  for (let i = 0; i < 3; i++) {
    sh.getRange(12 + i, 2).setValue(i + 1).setFontWeight('bold').setFontColor(P.sage.s).setHorizontalAlignment('center');
    sh.getRange(12 + i, 3, 1, 6).merge();
  }
  sh.getRange('B12:H14').setBorder(null, null, null, null, null, true, C.line, SpreadsheetApp.BorderStyle.SOLID);
  th_(sh, 16, 2, ['Month', 'Theme / focus', 'Big plans & goals', 'Key dates (automatic)', 'Tasks done', 'Left over', 'Habits'], 'sage');
  body_(sh, 17, 2, 12, 7);
  const f = [];
  for (let k = 1; k <= 12; k++) {
    const s = `DATE(CFG_YEAR,${k},1)`, e = `EOMONTH(DATE(CFG_YEAR,${k},1),0)`;
    f.push([
      `=IFERROR(TEXTJOIN(CHAR(10),TRUE,ARRAY_CONSTRAIN(SORT(FILTER(TEXT(${DT.py},"dd")&"  "&${DT.what},${DT.py}>=${s},${DT.py}<=${e},${DT.what}<>"")),6,1)),"")`,
      `=COUNTIFS(${T.date},">="&${s},${T.date},"<="&${e},${T.done},TRUE)&" / "&COUNTIFS(${T.date},">="&${s},${T.date},"<="&${e},${T.task},"<>")`,
      `='Money Year'!E${6 + k}`,
      `='Habits ${MABBR[k - 1]}'!AI21`,
    ]);
    sh.getRange(16 + k, 2).setValue(MFULL[k - 1]).setFontWeight('bold').setBackground(P[CYCLE[(k - 1) % 6]].t);
  }
  sh.getRange('E17:H28').setFormulas(f);
  sh.getRange('C17:E28').setWrap(true).setVerticalAlignment('top');
  sh.getRange('E17:E28').setFontSize(9);
  sh.getRange('G17:G28').setNumberFormat(FMT.money0());
  sh.getRange('H17:H28').setNumberFormat(FMT.pct);
  sh.getRange('F17:H28').setHorizontalAlignment('center');
  auto_(sh.getRange('E17:H28'));
  sh.setRowHeights(17, 12, 72);
  applyCF_(sh);
  sh.setFrozenRows(0);
}

function monthTop_(m) { return 8 + (m - 1) * 13; }

function bMonth_() {
  const sh = prep_('Month', 164, [32, 230, 110, 18, 75, 200, 18, 170, 105]);
  header_(sh, 'Monthly planner', 'One page per month: priorities and intentions are yours to write; key dates and numbers fill in by themselves.', 10);
  let text = '', runs = [];
  MABBR.forEach((ab, i) => { if (i) text += '   ·   '; runs.push([text.length, text.length + ab.length, monthTop_(i + 1)]); text += ab; });
  const b = SpreadsheetApp.newRichTextValue().setText(text);
  runs.forEach(rn => {
    b.setLinkUrl(rn[0], rn[1], '#gid=' + sh.getSheetId() + '&range=B' + rn[2]);
    b.setTextStyle(rn[0], rn[1], SpreadsheetApp.newTextStyle().setForegroundColor(C.ink).setBold(true).setUnderline(false).setFontSize(10).build());
  });
  sh.getRange('B6:J6').merge().setRichTextValue(b.build()).setBackground(C.card).setHorizontalAlignment('center')
    .setBorder(true, true, true, true, null, null, C.line, SpreadsheetApp.BorderStyle.SOLID);
  sh.setRowHeight(6, 32);
  for (let m = 1; m <= 12; m++) {
    const r = monthTop_(m), tint = CYCLE[(m - 1) % 6], ab = MABBR[m - 1];
    const s = `DATE(CFG_YEAR,${m},1)`, e = `EOMONTH(DATE(CFG_YEAR,${m},1),0)`;
    card_(sh, r, 2, 11, 9);
    sh.getRange(r, 2, 1, 9).setBackground(P[tint].t);
    sh.getRange(r, 2, 1, 3).merge().setFormula(`=UPPER(TEXT(${s},"mmmm yyyy"))`).setFontWeight('bold').setFontSize(14);
    sh.getRange(r, 9, 1, 2).merge().setFormula(`=COUNTIFS(${T.date},">="&${s},${T.date},"<="&${e},${T.done},TRUE)&" of "&COUNTIFS(${T.date},">="&${s},${T.date},"<="&${e},${T.task},"<>")&" tasks done"`)
      .setFontColor(C.muted).setHorizontalAlignment('right').setFontSize(9);
    sh.setRowHeight(r, 36);
    sh.getRange(r + 1, 2, 1, 3).merge().setValue('Top priorities');
    sh.getRange(r + 1, 6, 1, 2).merge().setValue('Key dates');
    sh.getRange(r + 1, 9, 1, 2).merge().setValue('Month in numbers');
    sh.getRange(r + 1, 2, 1, 9).setFontWeight('bold').setFontSize(9).setFontColor(C.muted);
    sh.getRange(r + 2, 2, 5, 1).insertCheckboxes().setHorizontalAlignment('center').setFontColor(P[tint].s);
    sh.getRange(r + 2, 3, 5, 2).mergeAcross();
    sh.getRange(r + 7, 2, 1, 3).merge().setValue('Intentions & focus').setFontWeight('bold').setFontSize(9).setFontColor(C.muted);
    sh.getRange(r + 8, 2, 3, 1).setValue('•').setHorizontalAlignment('center').setFontColor(P[tint].s);
    sh.getRange(r + 8, 3, 3, 2).mergeAcross();
    sh.getRange(r + 2, 2, 9, 3).setBorder(null, null, null, null, null, true, C.line, SpreadsheetApp.BorderStyle.SOLID);
    cf_(sh, sh.getRange(r + 2, 3, 5, 2), `=$B${r + 2}=TRUE`, { color: C.faint, strike: true });
    sh.getRange(r + 2, 6).setFormula(`=ARRAYFORMULA(IFERROR(ARRAY_CONSTRAIN(SORT(FILTER({${DT.py},${DT.what}},${DT.py}>=${s},${DT.py}<=${e},${DT.what}<>"")),9,2),""))`);
    sh.getRange(r + 2, 6, 9, 1).setNumberFormat(FMT.dshort).setFontWeight('bold');
    sh.getRange(r + 2, 6, 9, 2).setFontColor(C.autoInk);
    const inW = `${WL.date},">="&${s},${WL.date},"<="&${e}`;
    const stats = [
      ['Tasks due', `=COUNTIFS(${T.date},">="&${s},${T.date},"<="&${e},${T.task},"<>")`, '0'],
      ['Tasks done', `=COUNTIFS(${T.date},">="&${s},${T.date},"<="&${e},${T.done},TRUE)`, '0'],
      ['Habits', `='Habits ${ab}'!$AI$21`, FMT.pct],
      ['Income', `=SUMIFS(${X.amt},${X.type},"Income",${X.date},">="&${s},${X.date},"<="&${e})`, FMT.money0()],
      ['Spent', `=SUMIFS(${X.amt},${X.type},"Expense",${X.date},">="&${s},${X.date},"<="&${e})`, FMT.money0()],
      ['Left over', `=J${r + 5}-J${r + 6}`, FMT.money0()],
      ['Workouts', `=COUNTIFS(${inW},${WL.min},">0")`, '0'],
      ['Average sleep', `=IFERROR(AVERAGEIFS(${WL.sleep},${inW},${WL.sleep},">0"),"–")`, '0.0 "h"'],
      ['Books finished', `=COUNTIFS(Books!$L$7:$L$206,">="&${s},Books!$L$7:$L$206,"<="&${e})`, '0'],
    ];
    sh.getRange(r + 2, 9, 9, 1).setValues(stats.map(x => [x[0]])).setFontColor(C.muted).setFontSize(9);
    stats.forEach((x, i) => sh.getRange(r + 2 + i, 10).setFormula(x[1]).setNumberFormat(x[2]));
    sh.getRange(r + 2, 10, 9, 1).setFontWeight('bold').setHorizontalAlignment('right').setFontColor(C.autoInk);
  }
  applyCF_(sh);
}

function bWeek_() {
  const sh = prep_('Week', 56, [150, 150, 150, 150, 150, 150, 150, 18, 110]);
  header_(sh, 'Week', 'Everything for one week. Type any date to see its week (type =TODAY() to come back). Add tasks in Tasks, meals in Meals.', 9);
  label_(sh.getRange('B6'), 'Week of ▸');
  sh.getRange('C6').setFormula('=TODAY()').setNumberFormat(FMT.date).setFontWeight('bold').setBackground(C.card)
    .setBorder(true, true, true, true, null, null, C.line, SpreadsheetApp.BorderStyle.SOLID);
  dvDate_(sh.getRange('C6'));
  sh.getRange('J5').setValue('Week starts').setFontColor(C.muted).setFontSize(8);
  sh.getRange('J6').setFormula('=C6-WEEKDAY(C6,WSTYPE)+1').setNumberFormat(FMT.date).setFontColor(C.muted).setFontSize(9);
  sh.getRange('D6:E6').merge().setFormula('="Week "&IF(WSTYPE=2,ISOWEEKNUM($J$6),WEEKNUM($J$6,1))').setFontWeight('bold').setHorizontalAlignment('center');
  const wk = `${T.date},">="&$J$6,${T.date},"<="&$J$6+6`;
  sh.getRange('F6:G6').merge().setFormula(`=COUNTIFS(${wk},${T.done},TRUE)&" of "&COUNTIFS(${wk},${T.task},"<>")&" tasks done"`).setHorizontalAlignment('center');
  sh.getRange('H6').setFormula(`=SPARKLINE(IFERROR(COUNTIFS(${wk},${T.done},TRUE)/COUNTIFS(${wk},${T.task},"<>"),0),{"charttype","bar";"max",1;"color1","${P.sage.s}"})`).setBackground(C.soft);
  const dayTints = ['rose', 'peach', 'butter', 'sage', 'sky', 'lav', 'rose'];
  card_(sh, 8, 2, 37, 7);
  const sect = (r, text) => { sh.getRange(r, 2, 1, 7).merge().setValue(text).setFontWeight('bold').setFontSize(9).setFontColor(C.muted).setBackground(C.soft); };
  for (let k = 0; k < 7; k++) {
    const c = 2 + k, L = L_(c), tint = dayTints[k];
    sh.getRange(8, c).setFormula(`=$J$6+${k}`).setNumberFormat(FMT.dday).setFontWeight('bold').setHorizontalAlignment('center').setBackground(P[tint].t);
    sh.getRange(9, c).setFormula(`=SPARKLINE(IFERROR(COUNTIFS(${T.date},${L}$8,${T.done},TRUE)/COUNTIFS(${T.date},${L}$8,${T.task},"<>"),0),{"charttype","bar";"max",1;"color1","${P[tint].s}"})`).setBackground(C.soft);
    sh.getRange(10, c).setFormula(`=IF(COUNTIFS(${T.date},${L}$8,${T.task},"<>")=0,"",COUNTIFS(${T.date},${L}$8,${T.done},TRUE)&"/"&COUNTIFS(${T.date},${L}$8,${T.task},"<>")&" done")`)
      .setFontColor(C.muted).setFontSize(8).setHorizontalAlignment('center');
    sh.getRange(12, c).setFormula(`=ARRAYFORMULA(IFERROR(ARRAY_CONSTRAIN(SORT(FILTER({IF(${T.done}=TRUE,"✓ ","○ ")&IF(${T.from}<>"",TEXT(${T.from},"${FMT.ttext}")&"  ","")&${T.task},${T.from}},${T.date}=${L}$8,${T.task}<>""),2,TRUE),16,1),""))`);
    sh.getRange(29, c).setFormula(`=ARRAYFORMULA(IFERROR(ARRAY_CONSTRAIN(FILTER("• "&${DT.what},${DT.py}=${L}$8,${DT.what}<>""),3,1),""))`);
    ['B · ', 'L · ', 'D · ', 'S · '].forEach((p, i) => {
      sh.getRange(33 + i, c).setFormula(`=IFERROR(IF(VLOOKUP(${L}$8,Meals!$B$7:$F$372,${i + 2},FALSE)&""="","","${p}"&VLOOKUP(${L}$8,Meals!$B$7:$F$372,${i + 2},FALSE)),"")`);
    });
    sh.getRange(38, c).setFormula(`=IF(YEAR(${L}$8)<>CFG_YEAR,"",IFERROR(INDEX(INDIRECT("'Habits "&${abbrExpr_(`MONTH(${L}$8)`)}&"'!C21:AG21"),1,DAY(${L}$8)),""))`)
      .setNumberFormat(FMT.pct).setHorizontalAlignment('center').setFontWeight('bold');
    sh.getRange(39, c).setFormula('=' + bar_(`${L}38`, P[tint].s)).setBackground(C.soft);
    sh.getRange(41, c).setFormula(`=IFERROR(IF(VLOOKUP(${L}$8,${WL.table},2,FALSE)&""="","","Sleep "&VLOOKUP(${L}$8,${WL.table},2,FALSE)&" h"),"")`);
    sh.getRange(42, c).setFormula(`=IFERROR(IF(VLOOKUP(${L}$8,${WL.table},6,FALSE)&""="","","Moved "&VLOOKUP(${L}$8,${WL.table},6,FALSE)&" min"),"")`);
    sh.getRange(43, c).setFormula(`=IFERROR(IF(VLOOKUP(${L}$8,${WL.table},8,FALSE)&""="","","Mood: "&VLOOKUP(${L}$8,${WL.table},8,FALSE)),"")`);
  }
  sect(11, 'TASKS & SCHEDULE');
  sect(28, 'DATES & REMINDERS');
  sect(32, 'MEALS');
  sect(37, 'HABITS DONE');
  sect(40, 'WELLNESS');
  sh.getRange('B12:H43').setFontSize(9).setVerticalAlignment('top');
  clip_(sh, ['B12:H43', 'B47:D55']);
  sh.getRange('B12:H27').setBorder(null, null, null, null, true, true, C.line, SpreadsheetApp.BorderStyle.SOLID);
  sh.setRowHeights(12, 16, 22);
  cf_(sh, 'B12:H27', '=LEFT(B12,1)="✓"', { color: C.faint, strike: true });
  cf_(sh, 'B8:H8', '=B8=TODAY()', { bg: C.dark, color: C.white });
  card_(sh, 46, 2, 10, 7, 'This week’s high-priority tasks (not done yet)', 'sage');
  sh.getRange('B47').setFormula(`=ARRAYFORMULA(IFERROR(ARRAY_CONSTRAIN(SORT(FILTER({${T.date},${T.task},${T.cat}},${T.date}>=$J$6,${T.date}<=$J$6+6,${T.pri}="High",${T.done}=FALSE,${T.task}<>""),1,TRUE),9,3),"Nothing urgent this week 🎉"))`);
  sh.getRange('B47:B55').setNumberFormat(FMT.dday);
  applyCF_(sh);
}

function bDay_() {
  const sh = prep_('Day', 40, [72, 260, 18, 30, 210, 85, 18, 120, 150, 18, 120]);
  header_(sh, 'Day', 'Your daily planner. Tasks with a time fill the schedule; tasks without one appear under “Any time today”. Add them in Tasks.', 10);
  label_(sh.getRange('B6'), 'Date ▸');
  sh.getRange('C6').setFormula('=TODAY()').setNumberFormat('dddd d mmmm yyyy').setFontWeight('bold').setFontSize(14).setBackground(C.card)
    .setBorder(true, true, true, true, null, null, C.line, SpreadsheetApp.BorderStyle.SOLID);
  dvDate_(sh.getRange('C6'));
  sh.setRowHeight(6, 38);
  sh.getRange('C7').setValue('Type any date to plan ahead. Type =TODAY() to come back.').setFontColor(C.faint).setFontSize(8);
  sh.getRange('L5').setValue('Habit tab').setFontColor(C.muted).setFontSize(8);
  sh.getRange('L6').setFormula(`=IF(YEAR(C6)=CFG_YEAR,"Habits "&${abbrExpr_('MONTH(C6)')},"")`).setFontColor(C.muted).setFontSize(8);
  const dd = `${T.date},$C$6`;
  sh.getRange('E6:F6').merge().setValue('Day progress').setFontColor(C.muted).setHorizontalAlignment('right');
  sh.getRange('G6').setFormula(`=IFERROR(COUNTIFS(${dd},${T.done},TRUE)/COUNTIFS(${dd},${T.task},"<>"),0)`).setNumberFormat(FMT.pct).setFontSize(20).setFontWeight('bold');
  sh.getRange('E7:G7').merge().setFormula('=' + bar_('G6', P.sage.s)).setBackground(C.soft);
  sh.getRange('I6:J6').merge().setFormula(`=IF(HOUR(NOW())<12,"Good morning",IF(HOUR(NOW())<18,"Good afternoon","Good evening"))&", "&CFG_NAME&"."`).setFontWeight('bold').setFontSize(12);
  sh.getRange('I7:J7').merge().setFormula(`=COUNTIFS(${dd},${T.done},FALSE,${T.task},"<>")&" tasks left today"`).setFontColor(C.muted);
  // Schedule
  card_(sh, 9, 2, 20, 2, 'Schedule', 'sage');
  const sched = [];
  for (let h = 5; h <= 23; h++) {
    const cond = h === 5 ? `HOUR(${T.from})<=5` : h === 23 ? `HOUR(${T.from})>=23` : `HOUR(${T.from})=${h}`;
    sched.push([h / 24, `=ARRAYFORMULA(IFERROR(TEXTJOIN("   ·   ",TRUE,FILTER(IF(${T.done}=TRUE,"✓ ","")&TEXT(${T.from},"${FMT.ttext}")&"  "&${T.task}&IF(${T.to}<>"","  (until "&TEXT(${T.to},"${FMT.ttext}")&")",""),${T.date}=$C$6,${T.from}<>"",${cond},${T.task}<>"")),""))`]);
  }
  sh.getRange('B10:B28').setValues(sched.map(s => [s[0]])).setNumberFormat(FMT.hour).setFontColor(C.muted).setFontSize(9).setHorizontalAlignment('right');
  sh.getRange('C10:C28').setFormulas(sched.map(s => [s[1]])).setFontSize(9);
  clip_(sh, ['C10:C28']);
  sh.getRange('B10:C28').setBorder(null, null, null, null, null, true, C.line, SpreadsheetApp.BorderStyle.SOLID);
  cf_(sh, 'C10:C28', '=AND(C10<>"",LEFT(C10,1)="✓",ISERROR(FIND("·",C10)))', { bg: P.sage.t, color: C.muted });
  cf_(sh, 'C10:C28', '=C10<>""', { bg: P.lav.t, bold: true });
  cf_(sh, 'B10:B28', '=AND($C$6=TODAY(),HOUR(NOW())=HOUR(B10))', { bg: C.dark, color: C.white });
  // Priorities & any time
  card_(sh, 9, 5, 6, 3, 'Priorities', 'rose');
  sh.getRange('E10').setFormula(`=ARRAYFORMULA(IFERROR(ARRAY_CONSTRAIN(SORT(FILTER({IF(${T.done}=TRUE,"✓","○"),${T.task},${T.pri},IFERROR(MATCH(${T.pri},{"High","Medium","Low"},0),4)},${T.date}=$C$6,${T.task}<>""),4,TRUE,1,TRUE),5,3),"Nothing planned yet"))`);
  card_(sh, 16, 5, 6, 3, 'Any time today', 'butter');
  sh.getRange('E17').setFormula(`=ARRAYFORMULA(IFERROR(ARRAY_CONSTRAIN(FILTER({IF(${T.done}=TRUE,"✓","○"),${T.task},${T.cat}},${T.date}=$C$6,${T.from}="",${T.task}<>""),5,3),""))`);
  card_(sh, 23, 5, 13, 3, 'Habits', 'rose');
  const hab = [];
  for (let n = 1; n <= 12; n++) {
    const r = 23 + n;
    hab.push([`=IF(F${r}="","",IF(INDEX(INDIRECT("'"&$L$6&"'!C${8 + n}:AG${8 + n}"),1,DAY($C$6))=TRUE,"✓","○"))`,
      `=IF($L$6="","",IFERROR(INDIRECT("'"&$L$6&"'!B${8 + n}"),""))`]);
  }
  sh.getRange('E24:F35').setFormulas(hab);
  ['E10:E14', 'E17:E21', 'E24:E35'].forEach(a => sh.getRange(a).setHorizontalAlignment('center').setFontColor(C.green).setFontWeight('bold'));
  sh.getRange('F10:G35').setFontSize(9);
  clip_(sh, ['F10:F14', 'F17:F21', 'F24:F35']);
  sh.getRange('G10:G14').setFontColor(C.muted);
  cf_(sh, 'F10:G21', '=$E10="✓"', { color: C.faint, strike: true });
  cf_(sh, 'F24:F35', '=$E24="✓"', { color: C.faint });
  // Wellness & gratitude
  card_(sh, 9, 9, 8, 2, 'Wellness', 'sky');
  const look = (col) => `=IFERROR(IF(VLOOKUP($C$6,${WL.table},${col},FALSE)&""="","–",VLOOKUP($C$6,${WL.table},${col},FALSE)),"–")`;
  const wl = [['Sleep (hours)', 2], ['Water (glasses)', 4], ['Exercise', 5], ['Minutes', 6], ['Mood', 8], ['Energy (1–5)', 9]];
  sh.getRange(10, 9, wl.length, 1).setValues(wl.map(w => [w[0]])).setFontColor(C.muted).setFontSize(9);
  sh.getRange(10, 10, wl.length, 1).setFormulas(wl.map(w => [look(w[1])])).setFontWeight('bold').setHorizontalAlignment('right');
  sh.getRange('I16:J16').merge().setFormula(link_('Wellness', 'Log today in Wellness →')).setFontSize(9);
  card_(sh, 18, 9, 5, 2, 'Grateful for', 'butter');
  for (let i = 0; i < 3; i++) {
    sh.getRange(19 + i, 9, 1, 2).merge().setFormula(`=IFERROR(IF(VLOOKUP($C$6,Journal!$B$7:$F$372,${3 + i},FALSE)&""="","","• "&VLOOKUP($C$6,Journal!$B$7:$F$372,${3 + i},FALSE)),"")`).setFontSize(9).setWrap(true);
  }
  sh.getRange('I22:J22').merge().setFormula(link_('Journal', 'Write in your journal →')).setFontSize(9);
  card_(sh, 24, 9, 10, 2, 'Coming up (next 7 days)', 'lav');
  sh.getRange('I25').setFormula(`=ARRAYFORMULA(IFERROR(ARRAY_CONSTRAIN(SORT(FILTER({${DT.py},${DT.what}},${DT.py}>=$C$6,${DT.py}<=$C$6+7,${DT.what}<>""),1,TRUE),9,2),"Nothing in the next week"))`);
  sh.getRange('I25:I33').setNumberFormat(FMT.dday).setFontWeight('bold').setFontSize(9);
  sh.getRange('J25:J33').setFontSize(9);
  applyCF_(sh);
}

function bCalendar_() {
  const sh = prep_('Calendar', 36, [140, 140, 140, 140, 140, 140, 140, 18, 18, 18, 18, 100]);
  header_(sh, 'Calendar', 'Choose a month. Dates (•) and tasks (○ to do, ✓ done) appear by themselves. Add them in Dates and Tasks.', 11);
  label_(sh.getRange('B6'), 'Month ▸');
  sh.getRange('C6:D6').merge().setValue(MFULL[dashMonth_() - 1]).setFontWeight('bold').setFontSize(12).setBackground(C.card)
    .setBorder(true, true, true, true, null, null, C.line, SpreadsheetApp.BorderStyle.SOLID);
  dvRange_(sh.getRange('C6:D6'), 'L_MONTHS');
  sh.getRange('F6:H6').merge().setFormula('=TEXT(DATE(CFG_YEAR,$M$6,1),"mmmm yyyy")').setFontWeight('bold').setFontSize(18).setHorizontalAlignment('right');
  sh.setRowHeight(6, 40);
  sh.getRange('M5').setValue('Helper').setFontColor(C.muted).setFontSize(8);
  sh.getRange('M6').setFormula('=MATCH(C6,L_MONTHS,0)').setFontColor(C.muted).setFontSize(8);
  sh.getRange('M7').setFormula('=DATE(CFG_YEAR,M6,1)-WEEKDAY(DATE(CFG_YEAR,M6,1),WSTYPE)+1').setNumberFormat(FMT.date).setFontColor(C.muted).setFontSize(8);
  const hdr = [];
  for (let d = 0; d < 7; d++) hdr.push(`=CHOOSE(WEEKDAY($M$7+${d}),"Sun","Mon","Tue","Wed","Thu","Fri","Sat")`);
  sh.getRange('B8:H8').setFormulas([hdr]).setFontWeight('bold').setFontSize(9).setHorizontalAlignment('center').setBackground(P.sage.t);
  for (let w = 0; w < 6; w++) {
    const nr = 9 + w * 2, cr = nr + 1, nums = [], cont = [];
    for (let d = 0; d < 7; d++) {
      const ref = A_(nr, 2 + d);
      nums.push(`=$M$7+${w * 7 + d}`);
      cont.push(`=ARRAYFORMULA(IFERROR(TEXTJOIN(CHAR(10),TRUE,IFERROR(FILTER("• "&${DT.what},${DT.py}=${ref},${DT.what}<>""),""),IFERROR(FILTER(IF(${T.done}=TRUE,"✓ ","○ ")&${T.task},${T.date}=${ref},${T.task}<>""),"")),""))`);
    }
    sh.getRange(nr, 2, 1, 7).setFormulas([nums]).setNumberFormat('d').setFontWeight('bold').setFontSize(10).setBackground(C.card).setHorizontalAlignment('left');
    sh.getRange(cr, 2, 1, 7).setFormulas([cont]).setFontSize(8).setWrap(true).setVerticalAlignment('top').setBackground(C.card);
    sh.setRowHeight(nr, 22);
    sh.setRowHeight(cr, 82);
  }
  sh.getRange('B9:H20').setBorder(true, true, true, true, true, null, C.line, SpreadsheetApp.BorderStyle.SOLID);
  for (let w = 0; w < 6; w++) sh.getRange(10 + w * 2, 2, 1, 7).setBorder(null, null, true, null, null, null, C.line, SpreadsheetApp.BorderStyle.SOLID);
  const numRows = [], contRows = [];
  for (let w = 0; w < 6; w++) { numRows.push(`B${9 + w * 2}:H${9 + w * 2}`); contRows.push(`B${10 + w * 2}:H${10 + w * 2}`); }
  cf_(sh, numRows, '=B9=TODAY()', { bg: C.dark, color: C.white });
  cf_(sh, contRows, '=B9=TODAY()', { bg: P.butter.t });
  cf_(sh, numRows, '=MONTH(B9)<>$M$6', { bg: '#F7F6F3', color: C.faint });
  cf_(sh, contRows, '=MONTH(B9)<>$M$6', { bg: '#F7F6F3', color: C.faint });
  card_(sh, 22, 2, 14, 7, 'This month’s highlights', 'sage');
  sh.getRange('B23').setFormula(`=ARRAYFORMULA(IFERROR(ARRAY_CONSTRAIN(SORT(FILTER({${DT.py},${DT.what}},${DT.py}>=DATE(CFG_YEAR,$M$6,1),${DT.py}<=EOMONTH(DATE(CFG_YEAR,$M$6,1),0),${DT.what}<>""),1,TRUE),12,2),"No dates yet this month"))`);
  sh.getRange('B23:B34').setNumberFormat(FMT.dday).setFontWeight('bold').setFontSize(9);
  sh.getRange('C23:C34').setFontSize(9);
  applyCF_(sh);
}

function bDashboard_() {
  const sh = prep_('Dashboard', 70, [28, 175, 95, 18, 28, 175, 95, 18, 38, 38, 38, 38, 38, 38, 38, 18,
    50, 60, 130, 80, 60, 80, 80, 18, 90, 160, 50, 18, 50, 150, 80]);
  header_(sh, 'Dashboard', 'Everything at a glance. It all fills in from the other tabs.', 16);
  // Hero
  card_(sh, 6, 2, 5, 7);
  sh.getRange('C6:G6').merge().setFormula('=IF(HOUR(NOW())<12,"Good morning",IF(HOUR(NOW())<18,"Good afternoon","Good evening"))&", "&CFG_NAME&"."')
    .setFontSize(22).setFontWeight('bold');
  sh.setRowHeight(6, 46);
  sh.getRange('C7:G7').merge().setFormula('=TEXT(TODAY(),"dddd, d mmmm")&"   ·   Week "&IF(WSTYPE=2,ISOWEEKNUM(TODAY()),WEEKNUM(TODAY(),1))').setFontColor(C.muted);
  const td = `${T.date},TODAY()`;
  sh.getRange('H6:H8').merge().setFormula(`=IFERROR(COUNTIFS(${td},${T.done},TRUE)/COUNTIFS(${td},${T.task},"<>"),0)`)
    .setNumberFormat(FMT.pct).setFontSize(30).setFontWeight('bold').setHorizontalAlignment('center');
  sh.getRange('H9').setValue('of today done').setFontColor(C.muted).setFontSize(9).setHorizontalAlignment('center');
  sh.getRange('H10').setFormula('=' + bar_('H6', P.sage.s)).setBackground(C.soft);
  sh.getRange('C9:D9').merge().setFormula(`="✓  "&COUNTIFS(${td},${T.done},TRUE)&" of "&COUNTIFS(${td},${T.task},"<>")&" tasks done today"`);
  sh.getRange('C10:D10').merge().setFormula('=IF(TODAY_HSHEET="","✓  Habits start in "&CFG_YEAR,"✓  "&COUNTIF(INDEX(INDIRECT("\'"&TODAY_HSHEET&"\'!C9:AG20"),0,DAY(TODAY())),TRUE)&" of "&COUNTIF(INDIRECT("\'"&TODAY_HSHEET&"\'!B9:B20"),"?*")&" habits done today")');
  sh.getRange('F9:G9').merge().setFormula('=IF(Z7="","No dates coming up","Next: "&AA7&" · "&IF(AB7=0,"today",IF(AB7=1,"tomorrow","in "&AB7&" days")))');
  sh.getRange('F10:G10').merge().setFormula('="Left to spend: "&IF(DASH_INC-DASH_EXP<0,"-","")&CFG_CUR&IF(LEN(CFG_CUR)>1," ","")&TEXT(ABS(DASH_INC-DASH_EXP),"#,##0")');
  sh.getRange('C9:G10').setFontSize(9).setFontColor(C.ink);
  // Mini calendar
  card_(sh, 6, 10, 9, 7, '=TEXT(DASH_START,"mmmm yyyy")', 'sage');
  sh.getRange('J6').setHorizontalAlignment('center');
  const start = 'DASH_START-WEEKDAY(DASH_START,WSTYPE)+1';
  const hd = [];
  for (let d = 0; d < 7; d++) hd.push(`=MID("SMTWTFS",WEEKDAY(${start}+${d}),1)`);
  sh.getRange('J7:P7').setFormulas([hd]).setFontColor(C.muted).setFontSize(8).setHorizontalAlignment('center');
  const cal = [];
  for (let w = 0; w < 6; w++) { const row = []; for (let d = 0; d < 7; d++) row.push(`=${start}+${w * 7 + d}`); cal.push(row); }
  sh.getRange('J8:P13').setFormulas(cal).setNumberFormat('d').setFontSize(9).setHorizontalAlignment('center');
  sh.getRange('J14:P14').merge().setValue('shaded = something planned').setFontColor(C.faint).setFontSize(8).setHorizontalAlignment('center');
  cf_(sh, 'J8:P13', '=J8=TODAY()', { bg: C.dark, color: C.white, bold: true });
  cf_(sh, 'J8:P13', '=MONTH(J8)<>INDIRECT("Calc!B2")', { color: C.line });
  cf_(sh, 'J8:P13', '=COUNTIF(INDIRECT("Dates!$H$7:$H$306"),J8)+COUNTIF(INDIRECT("Tasks!$C$7:$C$1006"),J8)>0', { bg: P.lav.t, bold: true });
  // Jump-to tiles
  sh.getRange('C12').setValue('Plan');
  sh.getRange('D12').setValue('Goals · Habits');
  sh.getRange('G12').setValue('Money');
  sh.getRange('H12').setValue('More');
  sh.getRange('B12:H12').setFontColor(C.muted).setFontSize(8).setFontWeight('bold');
  const habGids = MABBR.map(m => gid_('Habits ' + m)).join(',');
  const cols = {
    3: [['Calendar', 'plan'], ['Day', 'plan'], ['Week', 'plan'], ['Month', 'plan'], ['Year', 'plan'], ['Tasks', 'plan'], ['Dates', 'plan'], ['Projects', 'plan']],
    4: [['Goals', 'goals'], ['Vision', 'goals'], ['Reviews', 'goals'], ['Learning', 'goals'], ['HABITS', 'habits'], ['Routines', 'habits'], ['Wellness', 'habits'], ['Journal', 'habits']],
    7: [['Budget', 'money'], ['Bills', 'money'], ['Transactions', 'money'], ['Savings', 'money'], ['Debt', 'money'], ['Net Worth', 'money'], ['Money Year', 'money'], ['Start Here', 'core']],
    8: [['Books', 'more'], ['Meals', 'more'], ['Travel', 'more'], ['Events', 'more'], ['Notes', 'more'], ['Home', 'more'], ['Contacts', 'more'], ['Lists', 'system']],
  };
  Object.keys(cols).forEach(c => {
    cols[c].forEach((t, i) => {
      const rg = sh.getRange(13 + i, Number(c));
      if (t[0] === 'HABITS') rg.setFormula(`=HYPERLINK("#gid="&CHOOSE(DASH_M,${habGids}),"Habits")`);
      else rg.setFormula(link_(t[0], t[0]));
      rg.setBackground(P[GROUP[t[1]].tint].t).setFontWeight('bold').setFontSize(9)
        .setBorder(true, true, true, true, null, null, C.bg, SpreadsheetApp.BorderStyle.SOLID_THICK);
    });
  });
  // Coming up & bills (helpers on the right)
  sh.getRange('Z5').setValue('Helper data for this page (don’t edit)').setFontColor(C.faint).setFontSize(8);
  sh.getRange('Z7').setFormula(`=ARRAYFORMULA(IFERROR(ARRAY_CONSTRAIN(SORT(FILTER({${DT.next},${DT.what},${DT.days}},${DT.what}<>"",${DT.next}<>"",${DT.days}>=0,${DT.days}<=60),1,TRUE),12,3),""))`);
  sh.getRange('AD7').setFormula('=ARRAYFORMULA(IFERROR(ARRAY_CONSTRAIN(SORT(FILTER({Bills!$D$7:$D$36,Bills!$B$7:$B$36,Bills!$E$7:$E$36},Bills!$B$7:$B$36<>"",Bills!$T$7:$T$36<>"Paid"),1,TRUE),5,3),""))');
  sh.getRange('Z7:Z18').setNumberFormat(FMT.date);
  card_(sh, 16, 10, 13, 7, 'Coming up', 'lav');
  sh.getRange('J17:K28').mergeAcross();
  sh.getRange('L17:P28').mergeAcross();
  fdown_(sh, 17, 10, 12, (r, i) => `=IF($Z${7 + i}="","",$Z${7 + i})`);
  fdown_(sh, 17, 12, 12, (r, i) => `=IF($AA${7 + i}="","",$AA${7 + i}&"  ·  "&IF($AB${7 + i}=0,"today",IF($AB${7 + i}=1,"tomorrow","in "&$AB${7 + i}&" days")))`);
  sh.getRange('J17').setFormula('=IF($Z$7="","Nothing in the next 60 days",$Z7)');
  sh.getRange('J17:J28').setNumberFormat('ddd d mmm').setFontWeight('bold').setFontSize(9);
  sh.getRange('L17:L28').setFontSize(9);
  card_(sh, 30, 10, 6, 7, 'Bills still to pay this month', 'butter');
  sh.getRange('J31:K35').mergeAcross();
  sh.getRange('L31:P35').mergeAcross();
  fdown_(sh, 31, 10, 5, (r, i) => `=IF($AE${7 + i}="","","Day "&$AD${7 + i})`);
  fdown_(sh, 31, 12, 5, (r, i) => `=IF($AE${7 + i}="","",$AE${7 + i}&"  ·  "&CFG_CUR&IF(LEN(CFG_CUR)>1," ","")&TEXT($AF${7 + i},"#,##0"))`);
  sh.getRange('J31').setFormula('=IF($AE$7="",IF(COUNTA(Bills!$B$7:$B$36)=0,"Add your bills in the Bills tab","All paid ✓"),"Day "&$AD7)');
  sh.getRange('J31:P35').setFontSize(9);
  // Today + priorities
  card_(sh, 22, 2, 14, 3, 'Today', 'sage');
  sh.getRange('B23').setFormula(`=ARRAYFORMULA(IFERROR(ARRAY_CONSTRAIN(SORT(FILTER({IF(${T.done}=TRUE,"✓","○"),${T.task},${T.from}},${T.date}=TODAY(),${T.task}<>""),3,TRUE),12,3),"Nothing planned today"))`);
  sh.getRange('B23:B34').setHorizontalAlignment('center').setFontColor(C.green).setFontWeight('bold');
  sh.getRange('C23:D34').setFontSize(9);
  clip_(sh, ['C23:C34', 'G23:G34', 'C38:C47', 'G38:G49']);
  sh.getRange('D23:D34').setNumberFormat(FMT.time).setFontColor(C.muted).setHorizontalAlignment('right');
  cf_(sh, 'C23:D34', '=$B23="✓"', { color: C.faint, strike: true });
  card_(sh, 22, 6, 14, 3, 'High priority', 'rose');
  sh.getRange('F23').setFormula(`=ARRAYFORMULA(IFERROR(ARRAY_CONSTRAIN(SORT(FILTER({IF(${T.date}="","•",IF(${T.date}<TODAY(),"!","•")),${T.task},${T.date}},${T.done}=FALSE,${T.pri}="High",${T.task}<>""),3,TRUE),12,3),"No high-priority tasks 🎉"))`);
  sh.getRange('F23:F34').setHorizontalAlignment('center').setFontWeight('bold').setFontColor(C.red);
  sh.getRange('G23:H34').setFontSize(9);
  sh.getRange('H23:H34').setNumberFormat(FMT.dshort).setFontColor(C.muted).setHorizontalAlignment('right');
  cf_(sh, 'H23:H34', '=AND(ISNUMBER(H23),H23<TODAY())', { color: C.red, bold: true });
  // Goals
  card_(sh, 37, 2, 13, 3, '="Goals  ·  "&TEXT(IFERROR(AVERAGE(FILTER(Goals!$E$8:$E$17,Goals!$C$8:$C$17<>"")),0),"0%")&" average"', 'lav');
  const gl = [];
  for (let n = 1; n <= 10; n++) {
    const r = 37 + n;
    gl.push([`=IF(C${r}="","",IFERROR(INDEX(FILTER(Goals!$E$8:$E$17,Goals!$C$8:$C$17<>""),${n}),""))`,
      `=IFERROR(INDEX(FILTER(Goals!$C$8:$C$17,Goals!$C$8:$C$17<>""),${n}),"")`, '=' + bar_(`B${r}`, P.lav.s)]);
  }
  sh.getRange('B38:D47').setFormulas(gl);
  sh.getRange('B38:B47').setNumberFormat(FMT.pct).setFontSize(8).setFontColor(C.muted);
  sh.getRange('C38:C47').setFontSize(9);
  sh.getRange('D38:D47').setBackground(C.soft);
  sh.getRange('B48:D48').merge().setFormula(link_('Goals', 'Open your goals →')).setFontSize(9);
  // Habits this month
  card_(sh, 37, 6, 13, 3, '="Habits  ·  "&TEXT(N(INDIRECT("\'"&HSHEET&"\'!AI21")),"0%")&" this month"', 'rose');
  const hb = [];
  for (let n = 1; n <= 12; n++) {
    const r = 37 + n;
    hb.push([`=IF(G${r}="","",IFERROR(INDIRECT("'"&HSHEET&"'!AI${8 + n}"),""))`, `=IFERROR(INDIRECT("'"&HSHEET&"'!B${8 + n}"),"")`, '=' + bar_(`F${r}`, P.rose.s)]);
  }
  sh.getRange('F38:H49').setFormulas(hb);
  sh.getRange('F38:F49').setNumberFormat(FMT.pct).setFontSize(8).setFontColor(C.muted);
  sh.getRange('G38:G49').setFontSize(9);
  sh.getRange('H38:H49').setBackground(C.soft);
  // Money
  card_(sh, 37, 10, 13, 7, '="Money  ·  "&TEXT(DASH_START,"mmmm")', 'butter');
  ['J38:L42', 'M38:P42', 'J44:L49', 'M44:P49'].forEach(a => sh.getRange(a).mergeAcross());
  const money = [
    ['Income', '=DASH_INC', FMT.money0()],
    ['Spent', '=DASH_EXP', FMT.money0()],
    ['Left over', '=DASH_INC-DASH_EXP', FMT.money0()],
    ['Savings rate', '=IFERROR((DASH_INC-DASH_EXP)/DASH_INC,0)', FMT.pct],
    ['Budget used', `=IFERROR(DASH_EXP/INDEX(Budget!$C$60:$N$60,1,DASH_M),0)`, FMT.pct],
    ['', '=' + bar_('M42', P.butter.s), '@'],
    ['Saved this year', '=SUM(Savings!$G$7:$R$26)', FMT.money0()],
    ['Debt paid this year', '=SUM(Debt!$T$7:$T$21)', FMT.money0()],
    ['Debt still to pay', '=SUM(Debt!$U$7:$U$21)', FMT.money0()],
    ['Net worth (latest)', `=IFERROR(INDEX(FILTER('Net Worth'!$C$27:$N$27,'Net Worth'!$C$27:$N$27<>""),1,COUNT('Net Worth'!$C$27:$N$27)),"–")`, FMT.money0()],
    ['Bills left to pay', '=Bills!$C$40', FMT.money0()],
  ];
  money.forEach((x, i) => {
    if (i === 5) return;
    sh.getRange(38 + i, 10).setValue(x[0]).setFontColor(C.muted).setFontSize(9);
    sh.getRange(38 + i, 13).setFormula(x[1]).setNumberFormat(x[2]).setFontWeight('bold').setHorizontalAlignment('right');
  });
  sh.getRange('J43:P43').merge().setFormula('=' + bar_('M42', P.butter.s)).setBackground(C.soft);
  cf_(sh, 'M40', '=M40<0', { color: C.red });
  // Chart helpers
  sh.getRange('R6:X6').setValues([['Day', 'Habits %', 'Category', 'Spent', 'Month', 'Income', 'Spent']]).setFontSize(8).setFontColor(C.faint);
  const hh = [];
  for (let d = 1; d <= 31; d++) hh.push([`=TEXT(${d},"0")`, `=IFERROR(INDEX(INDIRECT("'"&HSHEET&"'!C21:AG21"),1,${d}),"")`]);
  sh.getRange('R7:S37').setFormulas(hh);
  const cats = [];
  for (let i = 0; i < 20; i++) cats.push([`=IF(Budget!B${40 + i}="","",Budget!B${40 + i})`,
    `=IF(T${7 + i}="","",SUMIFS(${X.amt},${X.type},"Expense",${X.cat},T${7 + i},${X.date},">="&DASH_START,${X.date},"<="&DASH_END))`]);
  sh.getRange('T7:U26').setFormulas(cats);
  const mo = [];
  for (let k = 0; k < 12; k++) mo.push([MABBR[k], `='Money Year'!C${7 + k}`, `='Money Year'!D${7 + k}`]);
  sh.getRange('V7:X18').setValues(mo.map(x => [x[0], '', '']));
  sh.getRange('W7:X18').setFormulas(mo.map(x => [x[1], x[2]]));
  sh.getRange('R7:AF37').setFontSize(8).setFontColor(C.faint);
  sh.hideColumns(18, 15);   // R:AF hold helper data for the charts and lists; hidden so the page stays clean
  sh.getRange('B51:P51').merge().setValue('Charts').setFontWeight('bold').setFontColor(C.muted).setFontSize(9);
  chart_(sh, Charts.ChartType.LINE, ['R7:S37'], 52, 2, 298, 230,
    { title: 'Habits, day by day', colors: [P.rose.s], lineWidth: 3, vAxis: { format: 'percent', viewWindow: { min: 0, max: 1 }, gridlines: { color: '#EEEEEE' } } });
  chart_(sh, Charts.ChartType.PIE, ['T7:T26', 'U7:U26'], 52, 6, 298, 230,
    { title: 'Spending this month', pieHole: 0.55, colors: CYCLE.map(k => P[k].s).concat(CYCLE.map(k => P[k].s)), pieSliceText: 'none', legend: { position: 'right' } });
  chart_(sh, Charts.ChartType.COLUMN, ['V7:V18', 'W7:X18'], 52, 10, 266, 230,
    { title: 'Income vs spending', legend: { position: 'bottom' }, series: { 0: { color: P.sage.s, labelInLegend: 'Income' }, 1: { color: P.peach.s, labelInLegend: 'Spent' } } });
  sh.getRange('B66:P66').merge().setValue('Everything on this page fills in automatically. To change something, edit it in its own tab.').setFontColor(C.faint).setFontSize(8);
  applyCF_(sh);
}

function bFinish_() {
  const ss = SS_();
  ss.getSheetByName('Calc').hideSheet();
  ss.setActiveSheet(ss.getSheetByName('Dashboard'));
  ss.getSheetByName('Dashboard').getRange('A1').activate();
  if (/^Untitled/i.test(ss.getName())) ss.rename('Life Planner ' + planYear_());
}
