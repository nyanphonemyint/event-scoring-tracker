/**
 * Live scoring tracker for team events, built in Google Sheets.
 *
 * Run setup() once. It creates one tab per team, a hidden Scores tab and a
 * live Leaderboard. During the event, the scorekeeper only picks ✅ or ❌.
 */

const TEAMS = ['Red Team', 'Blue Team', 'Green Team', 'Yellow Team'];

// Area, challenge, points. Change this list for each event.
const CHALLENGES = [
  ['Start', 'Team photo with your flag', 10],
  ['Old Town', 'Find the blue door', 20],
  ['Old Town', 'Learn to say thank you in Thai', 15],
  ['Old Town', 'Count the lanterns', 20],
  ['Riverside', 'Film a 10-second boat dance', 30],
  ['Riverside', 'Solve the bridge riddle', 25],
  ['Market', 'Taste three fruits', 15],
  ['Market', 'Trade a pen for something better', 40],
];

const DONE = '✅';
const FAILED = '❌';
const HEADER_ROW = 4;
const FIRST_ROW = HEADER_ROW + 1;
const LAST_ROW = HEADER_ROW + CHALLENGES.length;
const COL_STATUS = 4;
const COL_TIME = 5;

/** Adds a menu so nobody has to open the script during an event. */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Event tracker')
    .addItem('Build the tracker (clears results)', 'setup')
    .addItem('Clear all results', 'resetResults')
    .addToUi();
}

/** Builds every tab. Running it again rebuilds the tabs and clears the results. */
function setup() {
  const ss = SpreadsheetApp.getActive();
  TEAMS.forEach(team => buildTeamTab(ss, team));
  buildScores(ss);
  buildLeaderboard(ss);
}

function freshTab(ss, name) {
  const sheet = ss.getSheetByName(name) || ss.insertSheet(name);
  sheet.clear();
  sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns()).clearDataValidations();
  sheet.clearConditionalFormatRules();
  return sheet;
}

function buildTeamTab(ss, team) {
  const sheet = freshTab(ss, team);
  const points = `C${FIRST_ROW}:C${LAST_ROW}`;
  const status = `D${FIRST_ROW}:D${LAST_ROW}`;

  sheet.getRange('A1').setValue(team).setFontSize(18).setFontWeight('bold');
  sheet.getRange('A2').setValue('Score').setFontWeight('bold');
  sheet.getRange('B2').setFormula(`=SUMIF(${status},"${DONE}",${points})`)
    .setFontWeight('bold').setHorizontalAlignment('left');

  sheet.getRange(HEADER_ROW, 1, 1, 5)
    .setValues([['Area', 'Challenge', 'Points', 'Result', 'Time']])
    .setFontWeight('bold').setBackground('#1f4e8c').setFontColor('#ffffff');
  sheet.getRange(FIRST_ROW, 1, CHALLENGES.length, 3).setValues(CHALLENGES);

  const results = sheet.getRange(FIRST_ROW, COL_STATUS, CHALLENGES.length, 1);
  results.setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireValueInList([DONE, FAILED], true)
      .setAllowInvalid(false)
      .build()
  ).setHorizontalAlignment('center');
  sheet.getRange(FIRST_ROW, COL_TIME, CHALLENGES.length, 1).setNumberFormat('h:mm');

  // Colour the whole row, so the state of a team is clear at a glance.
  const rows = sheet.getRange(FIRST_ROW, 1, CHALLENGES.length, 5);
  const colourRule = (mark, colour) => SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied(`=$D${FIRST_ROW}="${mark}"`)
    .setBackground(colour)
    .setRanges([rows])
    .build();
  sheet.setConditionalFormatRules([colourRule(DONE, '#d9f0dd'), colourRule(FAILED, '#f9dcdc')]);

  sheet.setColumnWidth(1, 110);
  sheet.setColumnWidth(2, 280);
  sheet.setFrozenRows(HEADER_ROW);
}

/**
 * One line per team: score, challenges done, time of the last ✅, and position.
 * If two teams have the same score, the one that got there first is ahead.
 */
function buildScores(ss) {
  const sheet = freshTab(ss, 'Scores');
  const last = TEAMS.length + 1;
  sheet.getRange(1, 1, 1, 5).setValues([['Team', 'Score', 'Done', 'Last finish', 'Position']]);

  TEAMS.forEach((team, i) => {
    const row = i + 2;
    const tab = `'${team.replace(/'/g, "''")}'!`;
    sheet.getRange(row, 1).setValue(team);
    sheet.getRange(row, 2).setFormula(`=${tab}B2`);
    sheet.getRange(row, 3).setFormula(`=COUNTIF(${tab}D${FIRST_ROW}:D${LAST_ROW},"${DONE}")`);
    sheet.getRange(row, 4).setFormula(`=MAX(${tab}E${FIRST_ROW}:E${LAST_ROW})`);
    const score = `$B$2:$B$${last}`;
    const time = `$D$2:$D$${last}`;
    sheet.getRange(row, 5).setFormula(
      `=1+SUMPRODUCT((${score}>B${row})+(${score}=B${row})*(${time}<D${row})` +
      `+(${score}=B${row})*(${time}=D${row})*(ROW(${score})<ROW(B${row})))`
    );
  });
  sheet.hideSheet();
}

function buildLeaderboard(ss) {
  const sheet = freshTab(ss, 'Leaderboard');
  const last = TEAMS.length + 1;
  sheet.getRange('A1').setValue('Leaderboard').setFontSize(18).setFontWeight('bold');
  sheet.getRange(3, 1, 1, 4).setValues([['Position', 'Team', 'Score', 'Done']])
    .setFontWeight('bold').setBackground('#1f4e8c').setFontColor('#ffffff');

  TEAMS.forEach((_, i) => {
    const row = i + 4;
    const pick = column =>
      `=INDEX(Scores!$${column}$2:$${column}$${last},MATCH($A${row},Scores!$E$2:$E$${last},0))`;
    sheet.getRange(row, 1).setValue(i + 1);
    sheet.getRange(row, 2).setFormula(pick('A'));
    sheet.getRange(row, 3).setFormula(pick('B'));
    sheet.getRange(row, 4).setFormula(pick('C'));
  });
  sheet.getRange(4, 1, TEAMS.length, 4).setFontSize(14);
  sheet.getRange(4, 1, 1, 4).setBackground('#fff2cc').setFontWeight('bold');
  sheet.setColumnWidth(2, 220);
}

/** Runs on every edit: ✅ fills in the time, anything else clears it. */
function onEdit(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  if (TEAMS.indexOf(sheet.getName()) < 0) return;
  if (e.range.getColumn() > COL_STATUS || e.range.getLastColumn() < COL_STATUS) return;

  const first = Math.max(e.range.getRow(), FIRST_ROW);
  const last = Math.min(e.range.getLastRow(), LAST_ROW);
  if (first > last) return;

  const now = new Date();
  const values = sheet.getRange(first, COL_STATUS, last - first + 1, 2).getValues();
  values.forEach(([status, time], i) => {
    const cell = sheet.getRange(first + i, COL_TIME);
    if (status === DONE && time === '') cell.setValue(now);
    if (status !== DONE && time !== '') cell.clearContent();
  });
}

/** Clears every result and time, ready for the next event. */
function resetResults() {
  const ss = SpreadsheetApp.getActive();
  TEAMS.forEach(team => {
    const sheet = ss.getSheetByName(team);
    if (sheet) sheet.getRange(FIRST_ROW, COL_STATUS, CHALLENGES.length, 2).clearContent();
  });
}
