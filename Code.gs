const SPREADSHEET_ID = '1yJHttDdfTnDxD1TSMxT_nCt22PJUhh18vrZXdT145Jg';
const AUTO_CREATE_FROM_DAY = 25;
const HABIT_START_ROW = 4;
const HEADER_ROW = 3;
const SCORE_ROW = 2;
const FIRST_DAY_COL = 2; // B
const META_SHEET_NAME = '_HabitTrackerMeta';
const META_VERSION = 'v10';
const META_INITIALIZED_KEY = 'HABIT_META_V8_INITIALIZED';
const NO_AUTO_ZERO_BEFORE = '2026-09-01'; // protects the Aug 27–31 soft trial

function doGet() {
  return json_({ok:true, message:'Habit Tracker API is running', version:'v10'});
}

function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const action = body.action || '';

    if (action === 'getAll') return json_(getAll_(body.profile));
    if (action === 'setValue') return json_(setValue_(body));
    if (action === 'ensureMonths') return json_(ensureMonths_());

    return json_({ok:false,error:'Unknown action: '+action});
  } catch (err) {
    return json_({ok:false,error:String(err && err.message ? err.message : err)});
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function ss_() {
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

function getAll_(requestedProfile) {
  const createdSheets = ensureMonths_().createdSheets;
  const ss = ss_();
  let parsed = trackerSheets_(ss);
  const profiles = [...new Set(parsed.map(x => x.meta.profile))].sort();
  let profile = requestedProfile && profiles.includes(requestedProfile) ? requestedProfile : (profiles.includes('Joe') ? 'Joe' : profiles[0]);
  if (!profile) throw new Error('No valid habit sheets found.');

  // v8 remembers when a habit row first appeared and when its name changed.
  syncHabitHistory_(ss, parsed);

  // Finalize completed calendar days for every profile whenever the app loads.
  // This keeps the Sheet correct even if a different profile was last selected.
  autoZeroPastBlanks_(ss, parsed);

  // Re-read after any automatic zeroes.
  parsed = trackerSheets_(ss);
  const history = readHabitHistory_(ss);
  const daysByDate = {};

  parsed.filter(x => x.meta.profile === profile)
    .sort((a,b) => a.meta.monthKey.localeCompare(b.meta.monthKey))
    .forEach(x => {
      readSheet_(x.sheet, x.meta, history).forEach(day => {
        const nominalMatch = day.date.slice(0,7) === x.meta.monthKey;
        if (!daysByDate[day.date] || nominalMatch) daysByDate[day.date] = day;
      });
    });

  const days = Object.values(daysByDate).sort((a,b) => a.date.localeCompare(b.date));
  return {ok:true, version:'v10', profile, profiles, days, createdSheets};
}

function setValue_(body) {
  const sheetName = String(body.sheet || '');
  const row = Number(body.row);
  const col = Number(body.col);
  let value = body.value;

  if (!sheetName || !Number.isInteger(row) || !Number.isInteger(col)) throw new Error('Invalid save location.');
  if (row < HABIT_START_ROW || col < FIRST_DAY_COL) throw new Error('Refusing to write outside habit area.');
  if (!(value === null || value === '' || value === 0 || value === 0.5 || value === 1)) throw new Error('Invalid habit value.');

  const sh = ss_().getSheetByName(sheetName);
  if (!sh) throw new Error('Sheet not found: '+sheetName);

  const cell = sh.getRange(row,col);
  if (value === null || value === '') cell.clearContent();
  else cell.setValue(Number(value));
  SpreadsheetApp.flush();
  return {ok:true};
}

function trackerSheets_(ss) {
  return ss.getSheets()
    .map(sh => ({sheet:sh, meta:parseSheetName_(sh.getName())}))
    .filter(x => x.meta);
}

function readSheet_(sh, meta, history) {
  const lastRow = Math.max(sh.getLastRow(), HABIT_START_ROW);
  const lastCol = Math.max(sh.getLastColumn(), FIRST_DAY_COL);
  const values = sh.getRange(1,1,lastRow,lastCol).getValues();
  const rows = currentHabitRowsFromValues_(values, lastRow);
  if (!rows.length) return [];

  const out=[];
  for (let c=FIRST_DAY_COL; c<=lastCol; c++) {
    const raw = values[HEADER_ROW-1][c-1];
    const date = dateKeyFromHeader_(raw, meta, c);
    if (!date) continue;

    const habits=[];
    rows.forEach(h => {
      const version = activeHabitVersion_(history, sh.getName(), h.row, date);
      if (!version) return; // habit did not exist yet (or was not this version yet)
      const rawVal = values[h.row-1][c-1];
      const value = (rawVal === 0 || rawVal === 0.5 || rawVal === 1) ? Number(rawVal) : null;
      habits.push({name:version.name,row:h.row,col:c,value});
    });
    out.push({date,sheet:sh.getName(),habits});
  }
  return out;
}

function currentHabitRowsFromValues_(values, lastRow) {
  const rows=[];
  for (let r=HABIT_START_ROW; r<=Math.min(lastRow,40); r++) {
    const name = String(values[r-1] && values[r-1][0] || '').trim();
    if (name) rows.push({row:r,name});
  }
  return rows;
}

function parseSheetName_(name) {
  if (/^Copy of\s/i.test(name)) return null;
  if (String(name).trim() === META_SHEET_NAME) return null;
  const m = String(name).trim().match(/^(.+?)\s*-?\s*(January|February|March|April|May|June|July|August|September|October|November|December)\s+(\d{2}|\d{4})$/i);
  if (!m) return null;
  const profile = m[1].trim().replace(/\s*-\s*$/,'').trim();
  let year = Number(m[3]);
  if (year < 100) year += 2000;
  const month = monthNumber_(m[2]);
  return {profile,year,month,monthKey:`${year}-${String(month).padStart(2,'0')}`};
}

function monthNumber_(name) {
  const months=['january','february','march','april','may','june','july','august','september','october','november','december'];
  return months.indexOf(String(name).toLowerCase())+1;
}

function dateKeyFromHeader_(raw, meta, col) {
  if (raw instanceof Date && !isNaN(raw)) return Utilities.formatDate(raw, Session.getScriptTimeZone(), 'yyyy-MM-dd');

  if (typeof raw === 'number' && raw >= 1 && raw <= 31) return inferDay_(Math.round(raw), meta, col);

  const s=String(raw || '').trim();
  if (!s) return null;
  if (/^\d{1,2}$/.test(s)) return inferDay_(Number(s), meta, col);

  const d=new Date(s);
  if (!isNaN(d)) return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return null;
}

function inferDay_(day, meta, col) {
  let y=meta.year, m=meta.month;
  // Existing September sheets contain Aug 27–31 in their first five day columns.
  if (day > 20 && col < 7) {
    m--;
    if (m===0) {m=12;y--;}
  }
  const max=new Date(y,m,0).getDate();
  if (day<1 || day>max) return null;
  return `${y}-${String(m).padStart(2,'0')}-${String(day).padStart(2,'0')}`;
}

// ---------- v8 habit history ----------

function metaSheet_(ss) {
  let sh=ss.getSheetByName(META_SHEET_NAME);
  if (!sh) {
    sh=ss.insertSheet(META_SHEET_NAME);
    sh.getRange(1,1,1,6).setValues([['Sheet','Row','Name','StartDate','EndDate','MetaVersion']]);
    try { sh.hideSheet(); } catch(e) {}
  }
  return sh;
}

function readHabitHistory_(ss) {
  const sh=metaSheet_(ss);
  const last=sh.getLastRow();
  const map={};
  if (last < 2) return map;
  const rows=sh.getRange(2,1,last-1,6).getValues();
  rows.forEach(r => {
    const sheet=String(r[0]||'');
    const row=Number(r[1]);
    const name=String(r[2]||'').trim();
    const start=normalizeDateKey_(r[3]);
    const end=normalizeDateKey_(r[4]);
    if (!sheet || !row || !name || !start) return;
    const key=historyKey_(sheet,row);
    if (!map[key]) map[key] = [];
    map[key].push({sheet:sheet,row:row,name:name,start:start,end:end||''});
  });
  Object.values(map).forEach(arr => arr.sort((a,b)=>a.start.localeCompare(b.start)));
  return map;
}

function writeHabitHistory_(ss, map) {
  const sh=metaSheet_(ss);
  const rows=[];
  Object.keys(map).sort().forEach(key => {
    map[key].sort((a,b)=>a.start.localeCompare(b.start)).forEach(v => rows.push([v.sheet,v.row,v.name,v.start,v.end||'',META_VERSION]));
  });
  if (sh.getLastRow()>1) sh.getRange(2,1,sh.getLastRow()-1,6).clearContent();
  if (rows.length) sh.getRange(2,1,rows.length,6).setValues(rows);
}

function syncHabitHistory_(ss, parsed) {
  const props=PropertiesService.getScriptProperties();
  const initialized=props.getProperty(META_INITIALIZED_KEY)==='1';
  const history=readHabitHistory_(ss);
  const today=todayKey_();
  let changed=false;

  parsed.forEach(x => {
    const sh=x.sheet;
    const lastRow=Math.max(sh.getLastRow(),HABIT_START_ROW);
    const values=sh.getRange(1,1,lastRow,Math.max(sh.getLastColumn(),FIRST_DAY_COL)).getValues();
    const habitRows=currentHabitRowsFromValues_(values,lastRow);

    // If a Google Sheets row was inserted/reordered, follow uniquely named habits to their new row
    // before deciding that anything was renamed. This keeps historical scores attached correctly.
    if (realignHistoryRows_(history, sh.getName(), habitRows)) changed=true;

    const sheetDates=[];
    for(let c=FIRST_DAY_COL;c<=values[0].length;c++) {
      const d=dateKeyFromHeader_(values[HEADER_ROW-1][c-1],x.meta,c);
      if(d) sheetDates.push(d);
    }
    const firstDate=sheetDates.length ? sheetDates.sort()[0] : `${x.meta.monthKey}-01`;

    habitRows.forEach(h => {
      const key=historyKey_(sh.getName(),h.row);
      const versions=history[key] || (history[key]=[]);
      if (!versions.length) {
        // First v8 run treats all existing rows as historical, so nothing is penalized by the upgrade.
        // Rows first seen after v8 starts become active from the day they are first detected.
        const start = initialized ? effectiveStartForSheet_(today, firstDate, x.meta.monthKey) : firstDate;
        versions.push({sheet:sh.getName(),row:h.row,name:h.name,start,end:''});
        changed=true;
        return;
      }

      const latest=versions[versions.length-1];
      if (latest.name !== h.name) {
        const start=effectiveStartForSheet_(today,firstDate,x.meta.monthKey);
        if (latest.start === start) {
          // Multiple edits on the same day: keep only the final wording for that day.
          latest.name=h.name;
        } else {
          latest.end=dayBefore_(start);
          versions.push({sheet:sh.getName(),row:h.row,name:h.name,start,end:''});
        }
        changed=true;
      }
    });
  });

  if (changed) writeHabitHistory_(ss,history);
  if (!initialized) props.setProperty(META_INITIALIZED_KEY,'1');
}

function realignHistoryRows_(history, sheetName, habitRows) {
  const sheetKeys=Object.keys(history).filter(k=>k.startsWith(sheetName+'||'));
  if (!sheetKeys.length) return false;

  const entries=sheetKeys.map(key=>({key,versions:history[key]}));
  const currentCounts={};
  habitRows.forEach(h=>currentCounts[h.name]=(currentCounts[h.name]||0)+1);
  const historyByName={};
  entries.forEach(e=>{
    const latest=e.versions[e.versions.length-1];
    if (!latest) return;
    if (!historyByName[latest.name]) historyByName[latest.name] = [];
    historyByName[latest.name].push(e);
  });

  const moves=[];
  const used=new Set();
  habitRows.forEach(h=>{
    const matches=historyByName[h.name]||[];
    if (currentCounts[h.name]!==1 || matches.length!==1) return;
    const e=matches[0];
    const oldRow=e.versions[e.versions.length-1].row;
    if (oldRow!==h.row) { moves.push({entry:e,newRow:h.row}); used.add(e.key); }
  });
  if (!moves.length) return false;

  // Remove first so a shift such as 8→9, 9→10 cannot overwrite another history record.
  moves.forEach(m=>delete history[m.entry.key]);
  moves.forEach(m=>{
    m.entry.versions.forEach(v=>v.row=m.newRow);
    history[historyKey_(sheetName,m.newRow)]=m.entry.versions;
  });
  return true;
}

function effectiveStartForSheet_(today, firstDate, monthKey) {
  // A future month's row is active from that month's first date, not from the day the sheet was prepared.
  if (monthKey > today.slice(0,7)) return firstDate;
  // If someone edits an old sheet, do not retroactively rewrite that old month.
  if (monthKey < today.slice(0,7)) return today;
  return today < firstDate ? firstDate : today;
}

function activeHabitVersion_(history, sheetName, row, date) {
  const versions=history[historyKey_(sheetName,row)] || [];
  for (let i=versions.length-1;i>=0;i--) {
    const v=versions[i];
    if (date >= v.start && (!v.end || date <= v.end)) return v;
  }
  return null;
}

function historyKey_(sheetName,row) { return sheetName+'||'+row; }

function normalizeDateKey_(v) {
  if (!v) return '';
  if (v instanceof Date && !isNaN(v)) return Utilities.formatDate(v,Session.getScriptTimeZone(),'yyyy-MM-dd');
  const s=String(v).trim();
  return /^\d{4}-\d{2}-\d{2}$/.test(s) ? s : '';
}

function todayKey_() {
  // The tracker is used in Helsinki. Pinning the calendar timezone prevents
  // Apps Script project/deployment timezone settings from delaying rollover.
  return Utilities.formatDate(new Date(),'Europe/Helsinki','yyyy-MM-dd');
}

function dayBefore_(iso) {
  const d=new Date(iso+'T12:00:00');
  d.setDate(d.getDate()-1);
  return Utilities.formatDate(d,Session.getScriptTimeZone(),'yyyy-MM-dd');
}

function autoZeroPastBlanks_(ss, parsed) {
  const history=readHabitHistory_(ss);
  const today=todayKey_();

  // Run for every tracker sheet, not merely the profile currently open in the UI.
  parsed.forEach(x => {
    const sh=x.sheet;
    const lastRow=Math.max(sh.getLastRow(),HABIT_START_ROW);
    const lastCol=Math.max(sh.getLastColumn(),FIRST_DAY_COL);
    const values=sh.getRange(1,1,lastRow,lastCol).getValues();
    const habitRows=currentHabitRowsFromValues_(values,lastRow);
    if (!habitRows.length) return;

    const pending=[];
    for(let c=FIRST_DAY_COL;c<=lastCol;c++) {
      const date=dateKeyFromHeader_(values[HEADER_ROW-1][c-1],x.meta,c);
      if (!date || date >= today || date < NO_AUTO_ZERO_BEFORE) continue;

      habitRows.forEach(h => {
        const versions=history[historyKey_(sh.getName(),h.row)] || [];
        // syncHabitHistory_ runs immediately before this function, so every current
        // row should have history. If metadata is unexpectedly missing, treat an
        // existing row as active rather than silently leaving old days blank.
        if (versions.length && !activeHabitVersion_(history,sh.getName(),h.row,date)) return;

        const current=values[h.row-1][c-1];
        if (current === '' || current === null) pending.push(sh.getRange(h.row,c));
      });
    }

    // Write only the cells that need finalizing. This avoids rewriting the whole
    // habit grid and is safer around formatting/formulas/row changes.
    pending.forEach(cell => cell.setValue(0));
  });
  SpreadsheetApp.flush();
}

// ---------- automatic next month ----------

function ensureMonths_() {
  const ss=ss_();
  const now=new Date();
  const tz=Session.getScriptTimeZone();
  const todayYear=Number(Utilities.formatDate(now,tz,'yyyy'));
  const todayMonth=Number(Utilities.formatDate(now,tz,'M'));
  const todayDay=Number(Utilities.formatDate(now,tz,'d'));

  const parsed=trackerSheets_(ss);
  const profiles=[...new Set(parsed.map(x=>x.meta.profile))];
  const created=[];

  profiles.forEach(profile => {
    const currentKey=`${todayYear}-${String(todayMonth).padStart(2,'0')}`;
    const profileSheets=trackerSheets_(ss).filter(x=>x.meta.profile===profile);
    const hasCurrent=profileSheets.some(x=>x.meta.monthKey===currentKey);
    const hasFuture=profileSheets.some(x=>x.meta.monthKey>currentKey);

    if (!hasCurrent && !hasFuture) {
      const current=createMonthIfMissing_(ss,profile,todayYear,todayMonth);
      if (current) created.push(current);
    }

    if (todayDay >= AUTO_CREATE_FROM_DAY) {
      let y=todayYear, m=todayMonth+1;
      if (m===13) {m=1;y++;}
      const next=createMonthIfMissing_(ss,profile,y,m);
      if (next) created.push(next);
    }
  });

  // Keep the workbook useful as an archive: newest month tabs first.
  reorderTrackerSheets_(ss);
  return {ok:true,createdSheets:created};
}

function createMonthIfMissing_(ss, profile, year, month) {
  const targetKey=`${year}-${String(month).padStart(2,'0')}`;
  const sheets=trackerSheets_(ss).filter(x=>x.meta.profile===profile);
  if (sheets.some(x=>x.meta.monthKey===targetKey)) return null;

  const sources=sheets.filter(x=>x.meta.monthKey<targetKey).sort((a,b)=>b.meta.monthKey.localeCompare(a.meta.monthKey));
  if (!sources.length) return null;
  const src=sources[0].sheet;
  const copy=src.copyTo(ss);
  const monthName=['January','February','March','April','May','June','July','August','September','October','November','December'][month-1];
  const newName=`${profile} - ${monthName} ${String(year).slice(-2)}`;
  copy.setName(newName);

  const lastRow=Math.max(copy.getLastRow(),HABIT_START_ROW);
  const habitNames=copy.getRange(HABIT_START_ROW,1,Math.min(lastRow,40)-HABIT_START_ROW+1,1).getValues();
  let lastHabitRow=HABIT_START_ROW-1;
  habitNames.forEach((r,i)=>{if(String(r[0]||'').trim()) lastHabitRow=HABIT_START_ROW+i;});
  if (lastHabitRow < HABIT_START_ROW) throw new Error('No habits found in source sheet '+src.getName());

  const daysInMonth=new Date(year,month,0).getDate();
  const requiredLastCol=FIRST_DAY_COL+daysInMonth-1;
  const summaryCol=requiredLastCol+2; // one spacer column after the final day
  const labelCol=summaryCol+1;
  if (copy.getMaxColumns() < labelCol) copy.insertColumnsAfter(copy.getMaxColumns(), labelCol-copy.getMaxColumns());

  // Clear the copied month while preserving the habit names in column A.
  const clearWidth=copy.getMaxColumns()-FIRST_DAY_COL+1;
  copy.getRange(HEADER_ROW,FIRST_DAY_COL,1,clearWidth).clearContent();
  copy.getRange(HABIT_START_ROW,FIRST_DAY_COL,lastHabitRow-HABIT_START_ROW+1,clearWidth).clearContent();
  copy.getRange(SCORE_ROW,FIRST_DAY_COL,1,clearWidth).clearContent();
  copy.getRange(1,FIRST_DAY_COL,1,clearWidth).clearContent();

  const dates=[];
  for (let d=1; d<=daysInMonth; d++) dates.push(new Date(year,month-1,d,12,0,0));
  copy.getRange(HEADER_ROW,FIRST_DAY_COL,1,daysInMonth).setValues([dates]).setNumberFormat('d');

  // Daily score: blank until at least one habit has a value, so future days never show #DIV/0!.
  const formulas=[];
  for (let c=FIRST_DAY_COL;c<=requiredLastCol;c++) {
    const letter=columnLetter_(c);
    formulas.push(`=IF(COUNT(${letter}${HABIT_START_ROW}:${letter}${lastHabitRow})=0,"",AVERAGE(${letter}${HABIT_START_ROW}:${letter}${lastHabitRow}))`);
  }
  copy.getRange(SCORE_ROW,FIRST_DAY_COL,1,daysInMonth).setFormulas([formulas]);

  // Month-end summary: one overall monthly success score plus one average per habit.
  const firstLetter=columnLetter_(FIRST_DAY_COL);
  const lastLetter=columnLetter_(requiredLastCol);
  const summaryLetter=columnLetter_(summaryCol);
  copy.getRange(HEADER_ROW,summaryCol).setValue('Month Avg');
  copy.getRange(HEADER_ROW,labelCol).setValue('Habit');
  copy.getRange(1,summaryCol).setFormula(`=IF(COUNT(${firstLetter}${SCORE_ROW}:${lastLetter}${SCORE_ROW})=0,"",AVERAGE(${firstLetter}${SCORE_ROW}:${lastLetter}${SCORE_ROW}))`);
  copy.getRange(1,labelCol).setValue('Overall');

  const habitSummary=[];
  const habitLabels=[];
  for (let r=HABIT_START_ROW;r<=lastHabitRow;r++) {
    habitSummary.push([`=IF(COUNT(${firstLetter}${r}:${lastLetter}${r})=0,"",AVERAGE(${firstLetter}${r}:${lastLetter}${r}))`]);
    habitLabels.push([`=A${r}`]);
  }
  copy.getRange(HABIT_START_ROW,summaryCol,habitSummary.length,1).setFormulas(habitSummary);
  copy.getRange(HABIT_START_ROW,labelCol,habitLabels.length,1).setFormulas(habitLabels);
  copy.getRange(1,summaryCol,lastHabitRow,1).setNumberFormat('0.0%');

  applyTrackerConditionalFormatting_(copy,lastHabitRow,requiredLastCol,summaryCol);
  copy.setFrozenRows(Math.min(copy.getFrozenRows() || 3,3));
  SpreadsheetApp.flush();
  return newName;
}

function applyTrackerConditionalFormatting_(sh,lastHabitRow,lastDayCol,summaryCol) {
  const rules=[];
  const scoreRange=sh.getRange(SCORE_ROW,FIRST_DAY_COL,1,lastDayCol-FIRST_DAY_COL+1);
  const habitRange=sh.getRange(HABIT_START_ROW,FIRST_DAY_COL,lastHabitRow-HABIT_START_ROW+1,lastDayCol-FIRST_DAY_COL+1);
  const summaryRanges=[sh.getRange(1,summaryCol),sh.getRange(HABIT_START_ROW,summaryCol,lastHabitRow-HABIT_START_ROW+1,1)];

  // Habit cells: 1 = green, 0.5 = yellow, 0 = red. Blanks stay untouched.
  rules.push(SpreadsheetApp.newConditionalFormatRule().whenNumberEqualTo(1).setBackground('#b7d7b0').setRanges([habitRange]).build());
  rules.push(SpreadsheetApp.newConditionalFormatRule().whenNumberEqualTo(0.5).setBackground('#f4d77b').setRanges([habitRange]).build());
  rules.push(SpreadsheetApp.newConditionalFormatRule().whenNumberEqualTo(0).setBackground('#e7a39b').setRanges([habitRange]).build());

  // Daily/monthly averages use the same four bands as the existing workbook.
  const avgRanges=[scoreRange].concat(summaryRanges);
  rules.push(SpreadsheetApp.newConditionalFormatRule().whenNumberBetween(0,0.4166666667).setBackground('#e7a39b').setRanges(avgRanges).build());
  rules.push(SpreadsheetApp.newConditionalFormatRule().whenNumberBetween(0.4166666668,0.5833333333).setBackground('#f4d77b').setRanges(avgRanges).build());
  rules.push(SpreadsheetApp.newConditionalFormatRule().whenNumberBetween(0.5833333334,0.6666666667).setBackground('#b7d7b0').setRanges(avgRanges).build());
  rules.push(SpreadsheetApp.newConditionalFormatRule().whenNumberGreaterThan(0.6666666667).setBackground('#62b06f').setRanges(avgRanges).build());

  sh.setConditionalFormatRules(rules);
}

function reorderTrackerSheets_(ss) {
  const trackers=trackerSheets_(ss);
  const profileOrder=[];
  trackers.forEach(x=>{ if(!profileOrder.includes(x.meta.profile)) profileOrder.push(x.meta.profile); });
  trackers.sort((a,b)=>{
    const byMonth=b.meta.monthKey.localeCompare(a.meta.monthKey);
    if(byMonth) return byMonth;
    return profileOrder.indexOf(a.meta.profile)-profileOrder.indexOf(b.meta.profile);
  });
  trackers.forEach((x,i)=>{
    ss.setActiveSheet(x.sheet);
    ss.moveActiveSheet(i+1);
  });
  const meta=ss.getSheetByName(META_SHEET_NAME);
  if(meta){ ss.setActiveSheet(meta); ss.moveActiveSheet(ss.getNumSheets()); try{meta.hideSheet();}catch(e){} }
}

function columnLetter_(n) {
  let s='';
  while(n>0){n--;s=String.fromCharCode(65+(n%26))+s;n=Math.floor(n/26);}
  return s;
}
