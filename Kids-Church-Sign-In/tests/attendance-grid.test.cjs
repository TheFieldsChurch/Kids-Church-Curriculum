// Synthetic records only. Run: node Kids-Church-Sign-In/tests/attendance-grid.test.cjs
const fs = require('node:fs');
const vm = require('node:vm');
const assert = require('node:assert/strict');
const path = require('node:path');
const app = { Utilities: { formatDate(date, zone, format) {
  return format === 'yyyy-MM-dd' ? date.toISOString().slice(0, 10) : '10:00 AM';
} } };
vm.createContext(app);
vm.runInContext(fs.readFileSync(path.join(__dirname, '../Code.gs'), 'utf8'), app);
const registerHeaders = ['Child ID','Child name','Date of birth','Age','Parent or guardian','Contact number','Medical notes','Archived','Has allergies','Allergy details'];
const registerRows = [registerHeaders,
 ['a','Alice Smith','2020-01-01',6,'Pat Smith','0412345678','',false,'no',''],
 ['b','Ben Smith','2021-01-01',5,'Pat Smith','0412345678','',false,'no',''],
 ['c','Casey New','2022-01-01',4,'New Guardian','0499999999','',false,'no','']];
const rows = [['Name','Surname','Age','Parent / Guardian','Contact','21/06/2026'],
 ['Alice','Smith',6,'Pat Smith','0412345678','Yes'],
 ['Ben','Smith',5,'Pat Smith','0412345678','Yes']];
const notes = new Map([['2:1','Existing human note']]);
let failMark = false, failOut = false, width = 6, height = 3;
const formats=new Map(), copiedFormats=[], columnWidths=new Map([[6,160]]);
let bandRange;
const banding={getRange:()=>bandRange,setRange(range){bandRange=range;}};
const strip = value => typeof value === 'string' && value.startsWith("'") ? value.slice(1) : value;
function gridRange(row, column, count = 1, columns = 1) {
  const key = `${row}:${column}`;
  return {
    getRow:()=>row,getColumn:()=>column,getLastRow:()=>row+count-1,getLastColumn:()=>column+columns-1,
    copyFormatToRange(sheet,start,end,first,last){copiedFormats.push({source:column,start,end,first,last});return this;},
    setFontColor(value){formats.set(key,{...formats.get(key),color:value});return this;},
    setFontWeight(value){formats.set(key,{...formats.get(key),weight:value});return this;},
    setHorizontalAlignment(value){formats.set(key,{...formats.get(key),align:value});return this;},
    setBackground(){return this;},
    getValues: () => Array.from({length:count}, (_,r) => Array.from({length:columns}, (_,c) => rows[row+r-1]?.[column+c-1] ?? '')),
    getNotes: () => Array.from({length:count}, (_,r) => Array.from({length:columns}, (_,c) => notes.get(`${row+r}:${column+c}`) || '')),
    getValue() { return this.getValues()[0][0]; },
    getNote: () => notes.get(key) || '',
    setNote(value) { if (failOut && value.includes('"timeOut":"2026')) {failOut=false;throw Error('Partial sign-out');} notes.set(key,value);return this; },
    setValue(value) { if (failMark && value === 'Yes') {failMark=false;throw Error('Partial sign-in');} return this.setValues([[value]]); },
    setValues(values) {values.forEach((line,r) => line.forEach((value,c) => { rows[row+r-1] ||= []; rows[row+r-1][column+c-1] = strip(value); }));return this;},
  };
}
const register = {getMaxColumns:()=>10,getLastRow:()=>registerRows.length,getRange(row,col,count=1,columns=1) {return {getValues:()=>Array.from({length:count},(_,r)=>Array.from({length:columns},(_,c)=>registerRows[row+r-1]?.[col+c-1]??''))};}};
bandRange=gridRange(1,1,3,6);
const grid = {getBandings:()=>[banding],getColumnWidth:column=>columnWidths.get(column),setColumnWidth(column,value){columnWidths.set(column,value);},getLastRow:()=>rows.length,getLastColumn:()=>Math.max(...rows.map(r=>r.length)),getMaxColumns:()=>width,getMaxRows:()=>height,
 insertColumnsAfter(after,count){assert.equal(after,width);width+=count;},insertRowsAfter(after,count){assert.equal(after,height);height+=count;},getRange:gridRange,getParent:()=>book};
const book = {getId:()=> '1CCmCcvtFc0IfFw7wF7IFtHERD8ruDWB3gy72N13QFy0',getSheetById:id=>id===531397003?grid:register,
 getSheetByName(){throw Error('No name-based lookup');},insertSheet(){throw Error('No new tabs');}};
const attendance = app.openTab_(book,'Kids Church Attendance',[]);
assert.equal(attendance.matrixSheet,grid);
const children = app.readRegister_(register);
const day = '2026-11-29', now = new Date('2026-11-29T00:00:00Z');
const history = JSON.stringify(rows.map(row=>row.slice(0,6)));
assert.equal(app.readDay_(attendance,day).length,0);
app.signIn_(attendance,[],children[0],day,now);
assert.equal(rows[0][6],'29/11/2026');assert.equal(rows[1][6],'Yes');assert.equal(rows[2][6],undefined);
assert.equal(JSON.stringify(rows.map(row=>row.slice(0,6))),history);
assert(gridRange(2,1).getNote().startsWith('Existing human note'));
let today=app.readDay_(attendance,day);assert.equal(today.length,1);assert.equal(today[0].registryId,'a');assert.equal(today[0].out,false);assert(today[0].timeIn);
const savedNote=gridRange(2,7).getNote();
app.signIn_(attendance,today,children[0],day,new Date('2026-11-29T00:30:00Z'));assert.equal(gridRange(2,7).getNote(),savedNote);assert.equal(rows.length,3);assert.equal(rows[0].length,7);
// Partial sign-in stores metadata first; retry completes the Yes mark with the initial time.
failMark=true;assert.throws(()=>app.signIn_(attendance,today,children[1],day,now),/Partial sign-in/);
const partialNote=gridRange(3,7).getNote();assert.equal(app.readDay_(attendance,day).length,1);
app.signIn_(attendance,app.readDay_(attendance,day),children[1],day,new Date('2026-11-29T00:30:00Z'));
assert.equal(gridRange(3,7).getNote(),partialNote);assert.equal(app.readDay_(attendance,day).length,2);
// New child gets one row; repeat submissions do not duplicate it.
app.signIn_(attendance,app.readDay_(attendance,day),children[2],day,now);assert.equal(rows.length,4);assert.equal(rows[3][0],'Casey');assert.equal(rows[3][1],'New');assert.equal(rows[3][6],'Yes');
app.signIn_(attendance,app.readDay_(attendance,day),children[2],day,now);assert.equal(rows.length,4);
// One sign-out and a partially failed bulk sign-out retain original times on retry.
today=app.readDay_(attendance,day);const outAt=new Date('2026-11-29T01:00:00Z');
app.signOutVisit_(attendance,today[0],day,outAt);const firstOut=gridRange(2,7).getNote();
failOut=true;assert.throws(()=>app.readDay_(attendance,day).filter(v=>!v.out).forEach(v=>app.signOutVisit_(attendance,v,day,outAt)),/Partial sign-out/);
app.readDay_(attendance,day).filter(v=>!v.out).forEach(v=>app.signOutVisit_(attendance,v,day,outAt));
assert(app.readDay_(attendance,day).every(v=>v.out));assert.equal(gridRange(2,7).getNote(),firstOut);assert(rows.slice(1).every(row=>row[6]==='Yes'));
assert.throws(()=>app.signIn_(attendance,app.readDay_(attendance,day),children[0],day,now),/already signed out/);
// Cell notes bind IDs across leader changes to names/contact details.
registerRows[1][1]='Alice Changed';registerRows[1][5]='0400111222';
assert.equal(app.readDay_(attendance,day)[0].registryId,'a');
const nextDay='2026-12-06';app.signIn_(attendance,[],app.readRegister_(register)[0],nextDay,now);assert.equal(rows.length,4);assert.equal(rows[1][7],'Yes');
// Existing manual Yes marks remain attendance, with no invented sign-in time.
const manual=app.readDay_(attendance,'2026-06-21');assert.equal(manual.length,2);assert.equal(manual[0].timeIn,'');
rows[0][8]='06/12/2026';assert.throws(()=>app.readDay_(attendance,nextDay),/duplicate date/);rows[0].pop();
console.log('Passed original attendance-grid routing, date columns, historical preservation, Yes marks, note timestamps, ID binding, new children, manual marks, partial retries, sign-out and duplicate-date guard.');
// Exercise the real leader API with the grid adapter (authorization is tested separately).
app.requireLeaderAccess_ = token => assert.equal(token,'test-leader');
app.PropertiesService = {getScriptProperties:()=>({getProperty:()=>book.getId()})};
app.SpreadsheetApp = {openById:()=>book,flush(){}};
let locked=false;
app.LockService = {getScriptLock:()=>({waitLock(){assert(!locked);locked=true;},releaseLock(){locked=false;}})};
app.Utilities.formatDate=(date,zone,format)=>format==='yyyy-MM-dd'?nextDay:'10:00 AM';
let snapshot=app.attendanceRequest({action:'getAll',leaderToken:'test-leader'});
assert.equal(snapshot.registry.length,3);assert.equal(snapshot.today.length,1);assert.equal(snapshot.today[0].status,'in');assert(!('column' in snapshot.today[0]));
snapshot=app.attendanceRequest({action:'signOutAll',day:nextDay,leaderToken:'test-leader'});
assert.equal(snapshot.today[0].status,'out');assert.equal(rows[1][7],'Yes');assert(!locked);
assert.equal(app.attendanceRequest({action:'getLabels',day:nextDay,leaderToken:'test-leader',registryIds:['a']}).labels[0].name,'Alice Changed');
assert.throws(()=>app.attendanceRequest({action:'getAll',leaderToken:'invalid'}));
console.log('Passed real leader API grid loading, bulk sign-out, label lookup and authorization entry point.');

// Today's existing column is repaired through Refresh Attendance without changing data/notes.
const beforeRepair=JSON.stringify(rows), beforeRepairNotes=JSON.stringify([...notes]);
formats.clear();
app.attendanceRequest({action:'getAll',leaderToken:'test-leader'});
assert.equal(JSON.stringify(rows),beforeRepair);assert.equal(JSON.stringify([...notes]),beforeRepairNotes);
assert(copiedFormats.some(copy=>copy.source===6&&copy.start===8));
assert.equal(columnWidths.get(8),160);assert.equal(bandRange.getLastColumn(),8);assert.equal(bandRange.getLastRow(),4);
assert.deepEqual(formats.get('2:8'),{color:'#188038',weight:'bold',align:'center'});
console.log('Passed format-only repair on refresh, template date-column copying, matching widths, extended alternating shading, and green bold centred Yes marks; values and notes unchanged.');
