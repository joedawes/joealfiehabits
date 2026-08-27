const SPREADSHEET_ID = '1yJHttDdfTnDxD1TSMxT_nCt22PJUhh18vrZXdT145Jg';

function doGet() {
  return json_({ok:true,message:'Habit Tracker API is running'});
}

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents || '{}');
    if (body.action === 'getAll') return json_(getAll_(body.profile));
    if (body.action === 'setValue') return json_(setValue_(body));
    return json_({ok:false,error:'Unknown action'});
  } catch (err) {
    return json_({ok:false,error:String(err && err.message ? err.message : err)});
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function getAll_(requestedProfile) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const meta = ss.getSheets().map(s => parseSheetName_(s.getName())).filter(Boolean);
  const profiles = [...new Set(meta.map(x => x.profile))];
  const profile = profiles.includes(requestedProfile) ? requestedProfile : (profiles[0] || requestedProfile || 'Joe');
  const sheets = meta.filter(x => x.profile === profile);
  const days = [];
  sheets.forEach(m => days.push(...readSheet_(ss.getSheetByName(m.sheet),m)));
  days.sort((a,b)=>a.date.localeCompare(b.date));
  return {ok:true,profile,profiles,days};
}

function parseSheetName_(name) {
  // Accepted: "Joe September 26" or "Joe - September 26"
  const clean = name.replace(/\s+/g,' ').trim();
  if (/^copy of /i.test(clean)) return null;
  const m = clean.match(/^(.+?)\s*-?\s*(January|February|March|April|May|June|July|August|September|October|November|December)\s+(\d{2}|\d{4})$/i);
  if (!m) return null;
  const months = ['january','february','march','april','may','june','july','august','september','october','november','december'];
  let y = Number(m[3]); if (y < 100) y += 2000;
  return {sheet:name,profile:m[1].trim(),year:y,month:months.indexOf(m[2].toLowerCase())+1};
}

function readSheet_(sheet, meta) {
  const values = sheet.getDataRange().getValues();
  if (values.length < 4) return [];
  const habitRows=[];
  for(let r=3;r<values.length;r++) { // sheet row 4+
    const name=String(values[r][0]||'').trim();
    if(name) habitRows.push({row:r+1,name});
  }
  const out=[];
  for(let c=1;c<values[2].length;c++) { // sheet row 3
    const day=Number(values[2][c]);
    if(!day || day<1 || day>31) continue;
    let year=meta.year, month=meta.month;
    // Allows Sept sheet to contain Aug 27-31 before Sept 1.
    if(day>20 && c<7) { month--; if(month===0){month=12;year--;} }
    const date = Utilities.formatString('%04d-%02d-%02d',year,month,day);
    const habits=habitRows.map(h=>{
      const raw=values[h.row-1][c];
      const value=(raw===1||raw===0.5||raw===0)?Number(raw):null;
      return {name:h.name,row:h.row,col:c+1,value};
    });
    out.push({date,sheet:sheet.getName(),habits});
  }
  return out;
}

function setValue_(body) {
  const ss=SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet=ss.getSheetByName(body.sheet);
  if(!sheet) throw new Error('Sheet not found');
  const row=Number(body.row), col=Number(body.col);
  if(row<4||col<2) throw new Error('Invalid cell');
  const v=body.value;
  if(v===null || v==='' || typeof v==='undefined') sheet.getRange(row,col).clearContent();
  else if([0,0.5,1].includes(Number(v))) sheet.getRange(row,col).setValue(Number(v));
  else throw new Error('Value must be blank, 0, 0.5 or 1');
  return {ok:true};
}
