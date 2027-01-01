/**
 * Quick Win Radar: automation for the Google Sheet engine.
 * Menu: Run checks now, Draft messages with Claude, Post scoreboard to Slack, Turn on daily schedule.
 * Setup (Project Settings > Script properties):
 *   ANTHROPIC_API_KEY  - Claude API key
 *   SLACK_WEBHOOK_URL  - incoming webhook for #ops-leadership
 *   EXPORTS_FOLDER_ID  - Drive folder where Seller Central exports land (optional)
 */

const MODEL = 'claude-sonnet-5-5';

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Quick Win Radar')
    .addItem('Run checks now', 'runChecks')
    .addItem('Draft messages with Claude', 'draftMessages')
    .addItem('Post scoreboard to Slack', 'postScoreboard')
    .addSeparator()
    .addItem('Import Seller Central exports', 'importExports')
    .addItem('Turn on daily schedule', 'installTriggers')
    .addToUi();
}

/** Recalculates every rule for every brand and logs the run. */
function runChecks() {
  const ss = SpreadsheetApp.getActive();
  SpreadsheetApp.flush();
  const brands = ss.getSheetByName('Brands').getRange('A2:A').getValues().filter(r => r[0]).length;
  const rules = ss.getSheetByName('Rules').getRange('A2:A').getValues().filter(r => r[0]).length;
  const one = ss.getSheetByName('One thing');
  const leaks = one.getRange('E2:E15').getValues().filter(r => r[0] > 0).length;
  const total = one.getRange('E17').getValue();
  logRun_(`Checks run: ${brands * rules} across ${brands} brands. ${leaks} leaks worth $${Math.round(total).toLocaleString()} a month.`);
  ss.toast(`${brands * rules} checks run. ${leaks} leaks found.`, 'Quick Win Radar', 6);
}

/** Asks Claude for a Slack note to the consultant and a plain-English note to the client, per leak. */
function draftMessages() {
  const key = PropertiesService.getScriptProperties().getProperty('ANTHROPIC_API_KEY');
  if (!key) throw new Error('Add ANTHROPIC_API_KEY in Project Settings > Script properties.');
  const ss = SpreadsheetApp.getActive();
  const one = ss.getSheetByName('One thing').getRange('B2:E15').getValues();
  const brands = ss.getSheetByName('Brands').getDataRange().getValues();
  const head = brands.shift();
  const drafts = ss.getSheetByName('Drafts');
  drafts.getRange('A2:F100').clearContent();
  let row = 2;
  one.forEach(([brand, consultant, leak, impact]) => {
    if (!(impact > 0)) return;
    const b = brands.find(r => r[1] === brand);
    const facts = head.map((h, i) => `${h}: ${b[i]}`).join('\n');
    const prompt = `You work in client operations at an Amazon growth agency.\n` +
      `Brand facts:\n${facts}\n\nBiggest leak today: ${leak}, about $${Math.round(impact)} a month in profit.\n\n` +
      `Write two short messages.\n1) A Slack message to ${consultant} with the numbers, one concrete fix, and that the fix will be re-measured 14 days after it is marked done.\n` +
      `2) A note to the client in plain English, no jargon, no acronyms, saying what we will do and when they will see the result.\n` +
      `Return JSON: {"consultant": "...", "client": "..."}`;
    const res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      headers: { 'x-api-key': key, 'anthropic-version': '2023-06-01' },
      payload: JSON.stringify({ model: MODEL, max_tokens: 700, messages: [{ role: 'user', content: prompt }] })
    });
    const text = JSON.parse(res.getContentText()).content[0].text;
    const json = JSON.parse(text.slice(text.indexOf('{'), text.lastIndexOf('}') + 1));
    drafts.getRange(row, 1, 1, 6).setValues([[brand, '', impact, json.consultant, json.client, 'No']]);
    row++;
  });
  logRun_(`Claude drafted messages for ${row - 2} leaks.`);
  ss.toast(`Drafts ready for ${row - 2} brands. Approve them on the Drafts tab.`, 'Quick Win Radar', 6);
}

/** Posts the Monday scoreboard to Slack. */
function postScoreboard() {
  const hook = PropertiesService.getScriptProperties().getProperty('SLACK_WEBHOOK_URL');
  if (!hook) throw new Error('Add SLACK_WEBHOOK_URL in Project Settings > Script properties.');
  const lines = SpreadsheetApp.getActive().getSheetByName('Scoreboard').getRange('B4:B30').getDisplayValues()
    .map(r => r[0]).filter(String);
  const text = '*Weekly scoreboard*\n' + lines.map(l => l.startsWith('-') ? l.replace(/^- /, '• ') : `*${l}*`).join('\n');
  UrlFetchApp.fetch(hook, { method: 'post', contentType: 'application/json', payload: JSON.stringify({ text }) });
  logRun_('Scoreboard posted to Slack.');
}

/** Reads Seller Central search term exports (CSV) from a Drive folder into the Search terms tab. */
function importExports() {
  const id = PropertiesService.getScriptProperties().getProperty('EXPORTS_FOLDER_ID');
  if (!id) throw new Error('Add EXPORTS_FOLDER_ID in Project Settings > Script properties.');
  const ss = SpreadsheetApp.getActive();
  const brands = ss.getSheetByName('Brands').getRange('A2:B15').getValues();
  const out = [];
  const files = DriveApp.getFolderById(id).getFilesByType(MimeType.CSV);
  while (files.hasNext()) {
    const f = files.next();
    const brandId = f.getName().split('_')[0];           // e.g. B01_search_terms.csv
    const brand = (brands.find(b => b[0] === brandId) || [])[1];
    if (!brand) continue;
    const rows = Utilities.parseCsv(f.getBlob().getDataAsString());
    const h = rows.shift().map(x => x.toLowerCase());
    const col = n => h.findIndex(x => x.includes(n));
    const [t, c, s, o] = [col('customer search term'), col('clicks'), col('spend'), col('7 day total orders')];
    rows.forEach(r => out.push([brandId, brand, r[t], +r[c], +String(r[s]).replace(/[$,]/g, ''), +r[o]]));
  }
  if (!out.length) return ss.toast('No export files found.', 'Quick Win Radar', 5);
  const sh = ss.getSheetByName('Search terms');
  sh.getRange('A2:F').clearContent();
  sh.getRange(2, 1, out.length, 6).setValues(out);
  logRun_(`Imported ${out.length} search terms from Seller Central exports.`);
}

/** Every day at 07:00: import, check, draft. Every Monday at 08:00: post the scoreboard. */
function installTriggers() {
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('dailyRun').timeBased().everyDays(1).atHour(7).create();
  ScriptApp.newTrigger('postScoreboard').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(8).create();
  SpreadsheetApp.getActive().toast('Daily checks at 07:00 and the Monday scoreboard at 08:00 are on.', 'Quick Win Radar', 6);
}

function dailyRun() {
  try { importExports(); } catch (e) { logRun_('Import skipped: ' + e.message); }
  runChecks();
  draftMessages();
}

function logRun_(msg) {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName('Run log') || ss.insertSheet('Run log');
  if (sh.getLastRow() === 0) sh.appendRow(['Time', 'What happened']);
  sh.appendRow([new Date(), msg]);
}
