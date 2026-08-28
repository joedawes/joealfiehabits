const SPREADSHEET_ID = '1yJHttDdfTnDxD1TSMxT_nCt22PJUhh18vrZXdT145Jg';
const AUTO_CREATE_FROM_DAY = 25;
const HABIT_START_ROW = 4;
const HEADER_ROW = 3;
const SCORE_ROW = 2;
const FIRST_DAY_COL = 2; // B

function doGet() {
  return json_({ok:true, message:'Habit Tracker API is running', version:'v6'});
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
  const parsed = ss.getSheets().map(sh => ({sheet:sh, meta:parseSheetName_(sh.getName())})).filter(x => x.meta);
  const profiles = [...new Set(parsed.map(x => x.meta.profile))].sort();
  let profile = requestedProfile && profiles.includes(requestedProfile) ? requestedProfile : (profiles.includes('Joe') ? 'Joe' : profiles[0]);
  if (!profile) throw new Error('No valid habit sheets found.');

  const days = [];
  parsed.filter(x => x.meta.profile === profile)
    .sort((a,b) => a.meta.monthKey.localeCompare(b.meta.monthKey))
    .forEach(x => days.push(...readSheet_(x.sheet, x.meta)));

  days.sort((a,b) => a.date.localeCompare(b.date));
  return {ok:true, version:'v6', profile, profiles, days, createdSheets};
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

function readSheet_(sh, meta) {
  const lastRow = Math.max(sh.getLastRow(), HABIT_START_ROW);
  const lastCol = Math.max(sh.getLastColumn(), FIRST_DAY_COL);
  const values = sh.getRange(1,1,lastRow,lastCol).getValues();

  const habitRows = [];
  for (let r=HABIT_START_ROW; r<=Math.min(lastRow,40); r++) {
    const name = String(values[r-1][0] || '').trim();
    if (name) habitRows.push({row:r,name});
  }
  if (!habitRows.length) return [];

  const out=[];
  for (let c=FIRST_DAY_COL; c<=lastCol; c++) {
    const raw = values[HEADER_ROW-1][c-1];
    const date = dateKeyFromHeader_(raw, meta, c);
    if (!date) continue;
    const habits = habitRows.map(h => {
      const rawVal = values[h.row-1][c-1];
      const value = (rawVal === 0 || rawVal === 0.5 || rawVal === 1) ? Number(rawVal) : null;
      return {name:h.name,row:h.row,col:c,value};
    });
    out.push({date,sheet:sh.getName(),habits});
  }
  return out;
}

function parseSheetName_(name) {
  if (/^Copy of\s/i.test(name)) return null;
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

function ensureMonths_() {
  const ss=ss_();
  const now=new Date();
  const tz=Session.getScriptTimeZone();
  const todayYear=Number(Utilities.formatDate(now,tz,'yyyy'));
  const todayMonth=Number(Utilities.formatDate(now,tz,'M'));
  const todayDay=Number(Utilities.formatDate(now,tz,'d'));

  const parsed=ss.getSheets().map(sh=>({sheet:sh,meta:parseSheetName_(sh.getName())})).filter(x=>x.meta);
  const profiles=[...new Set(parsed.map(x=>x.meta.profile))];
  const created=[];

  profiles.forEach(profile => {
    // Safety net: after a month rolls over, create the current month if somehow missing.
    const current=createMonthIfMissing_(ss,profile,todayYear,todayMonth);
    if (current) created.push(current);

    // From the 25th onward, quietly prepare next month.
    if (todayDay >= AUTO_CREATE_FROM_DAY) {
      let y=todayYear, m=todayMonth+1;
      if (m===13) {m=1;y++;}
      const next=createMonthIfMissing_(ss,profile,y,m);
      if (next) created.push(next);
    }
  });

  return {ok:true,createdSheets:created};
}

function createMonthIfMissing_(ss, profile, year, month) {
  const targetKey=`${year}-${String(month).padStart(2,'0')}`;
  const sheets=ss.getSheets().map(sh=>({sheet:sh,meta:parseSheetName_(sh.getName())})).filter(x=>x.meta && x.meta.profile===profile);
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
  if (copy.getMaxColumns() < requiredLastCol) copy.insertColumnsAfter(copy.getMaxColumns(), requiredLastCol-copy.getMaxColumns());

  // Clear old date headers and old score entries across the duplicated month area.
  const clearWidth=copy.getMaxColumns()-FIRST_DAY_COL+1;
  copy.getRange(HEADER_ROW,FIRST_DAY_COL,1,clearWidth).clearContent();
  copy.getRange(HABIT_START_ROW,FIRST_DAY_COL,lastHabitRow-HABIT_START_ROW+1,clearWidth).clearContent();

  const dates=[];
  for (let d=1; d<=daysInMonth; d++) dates.push(new Date(year,month-1,d,12,0,0));
  copy.getRange(HEADER_ROW,FIRST_DAY_COL,1,daysInMonth).setValues([dates]).setNumberFormat('d');

  // Keep the spreadsheet's own daily averages useful as habits change month to month.
  const formulas=[];
  for (let c=FIRST_DAY_COL;c<=requiredLastCol;c++) {
    const letter=columnLetter_(c);
    formulas.push(`=AVERAGE(${letter}${HABIT_START_ROW}:${letter}${lastHabitRow})`);
  }
  copy.getRange(SCORE_ROW,FIRST_DAY_COL,1,daysInMonth).setFormulas([formulas]);
  if (clearWidth>daysInMonth) copy.getRange(SCORE_ROW,requiredLastCol+1,1,clearWidth-daysInMonth).clearContent();

  copy.setFrozenRows(Math.min(copy.getFrozenRows() || 3,3));
  SpreadsheetApp.flush();
  return newName;
}

function columnLetter_(n) {
  let s='';
  while(n>0){n--;s=String.fromCharCode(65+(n%26))+s;n=Math.floor(n/26);}
  return s;
}
