const fs = require('fs'), vm = require('vm');
const ctx = { console, Date, Math, JSON, Object, Array, String, Number, isNaN, parseInt, Error };
vm.createContext(ctx);
vm.runInContext(fs.readFileSync(__dirname + '/fake-gas.js', 'utf8'), ctx);
vm.runInContext(fs.readFileSync(__dirname + '/../Code.gs', 'utf8'), ctx);
const run = (code) => vm.runInContext(code, ctx);
let pass = 0, fail = 0;
const ok = (cond, label, extra) => { if (cond) pass++; else { fail++; console.log('FAIL', label, extra || ''); } };
run('setup()');
ok(run('ss_().getSheetByName("Settings").getRange(4,1).getValue()') === 'Branch name', 'settings created');
let r = run(`submitEnrollment({program:'Toddler PlayTrack', name:'  benedict   GAMUEDA ', package:'6 Months', startMonth:'January', startYear:2026, discount:2000})`);
ok(r.ok && /Benedict Gamueda/.test(r.message), 'submit 1', r.message);
let rows = r.data.rows; ok(rows[0][0] === 'UPK-2026-0001' && rows[0][1] === 'STU-2026-0001' && rows[0][13] === 16000 && rows[0][14] === 2666.67, 'row values', JSON.stringify(rows[0]));
r = run(`submitEnrollment({program:'Toddler PlayTrack', name:'Benedict Gamueda', package:'3 Months', startMonth:'March', startYear:2026})`);
ok(r.needsConfirm && /March 2026/.test(r.message), 'duplicate warning', JSON.stringify(r));
r = run(`submitEnrollment({program:'Preschool PlayTrack', name:'benedict gamueda', package:'3 Months', startMonth:'July', startYear:2026})`);
ok(r.ok && r.data.rows[1][3] === 'Re-enrollment' && r.data.rows[1][1] === 'STU-2026-0001', 're-enrollment same SID', JSON.stringify(r.data && r.data.rows[1]));
r = run(`submitEnrollment({program:'Preschool PlayTrack', name:'Ana Cruz', package:'6 Months', startMonth:'October', startYear:2026})`);
ok(r.ok && /October 2026 - March 2027/.test(r.message), 'cross-year range', r.message);
r = run(`submitEnrollment({program:'Toddler PlayTrack', name:'', package:'6 Months', startMonth:'January', startYear:2026})`);
ok(!r.ok && /full name/.test(r.message), 'missing name');
r = run(`submitEnrollment({program:'Preschool PlayTrack', name:'X Y', package:'10 Months', startMonth:'January', startYear:2026})`);
ok(!r.ok && /not listed/.test(r.message), 'bad package');
r = run(`submitEnrollment({program:'Preschool PlayTrack', name:'X Y', package:'3 Months', startMonth:'January', startYear:2026, discount:99999})`);
ok(!r.ok && /greater/.test(r.message), 'discount > fee');
r = run(`submitEnrollment({program:'Preschool PlayTrack', name:'X Y', package:'3 Months', startMonth:'January', startYear:2026, status:'Dropped'})`);
ok(!r.ok && /only used when editing/.test(r.message), 'Dropped blocked on new enrollment', r.message);
r = run(`submitEnrollment({program:'Preschool PlayTrack', name:'X Y', package:'3 Months', startMonth:'January', startYear:2026})`);
ok(r.ok && r.data.rows[3][0] === 'UPK-2026-0004', 'submit 4', r.message);
// drop Benedict: last month March
r = run(`updateEnrollment('UPK-2026-0001', {program:'Toddler PlayTrack', name:'Benedict Gamueda', package:'6 Months', startMonth:'January', startYear:2026, discount:2000, status:'Dropped', lastMonth:'June', lastYear:2026})`);
ok(!r.ok && /final month/.test(r.message), 'drop in final month blocked', r.message);
r = run(`updateEnrollment('UPK-2026-0001', {program:'Toddler PlayTrack', name:'Benedict Gamueda', package:'6 Months', startMonth:'January', startYear:2026, discount:2000, status:'Dropped', lastMonth:'August', lastYear:2026})`);
ok(!r.ok && /outside/.test(r.message), 'drop outside blocked', r.message);
r = run(`updateEnrollment('UPK-2026-0001', {program:'Toddler PlayTrack', name:'Benedict Gamueda', package:'6 Months', startMonth:'January', startYear:2026, discount:2000, status:'Dropped', lastMonth:'March', lastYear:2026})`);
ok(r.ok && r.data.rows[0][15] === 'Dropped' && r.data.rows[0][16] === 'March' && r.data.rows[0][17] === 2026, 'drop saved', JSON.stringify(r));
// price kept when settings change
run(`ss_().getSheetByName('Settings').getRange(5,11).setValue(20000)`);  // Toddler 6 Months fee row (H5:K5)
r = run(`updateEnrollment('UPK-2026-0001', {program:'Toddler PlayTrack', name:'Benedict Gamueda', package:'6 Months', startMonth:'January', startYear:2026, discount:2000, status:'Dropped', lastMonth:'March', lastYear:2026})`);
ok(r.ok && r.data.rows[0][11] === 18000, 'original price kept on edit', r.data && r.data.rows[0][11]);
r = run(`cancelEnrollment('UPK-2026-0004')`);
ok(r.ok && r.data.rows[3][15] === 'Cancelled', 'cancel');
r = run(`cancelEnrollment('UPK-2026-0004')`);
ok(!r.ok, 'cancel twice blocked');
r = run(`updateEnrollment('UPK-2026-0004', {program:'Preschool PlayTrack', name:'X Y', package:'3 Months', startMonth:'January', startYear:2026})`);
ok(!r.ok && /cancelled/.test(r.message), 'edit cancelled blocked');
ok(run('getBootstrap()').canEditSettings === true && /docs.google/.test(run('getBootstrap()').sheetUrl), 'owner sees settings');
run("__activeEmail = 'staff@example.com'");
ok(run('getBootstrap()').canEditSettings === false && run('getBootstrap()').sheetUrl === '', 'staff does not see settings');
r = run(`saveConfig({branch:'Hacked'})`); ok(!r.ok && /owner/.test(r.message), 'staff cannot save settings', r.message);
run("__activeEmail = ''"); ok(run('getBootstrap()').canEditSettings === false, 'anonymous visitor does not see settings');
run("__activeEmail = 'owner@example.com'");
// dues payments: owner verifies, staff can only see
r = run(`setDuesStatus(2026, 'October', true, 2592.4, '2026-11-05', 'OR #1234')`);
ok(r.ok && r.data.dues['2026-10'].status === 'Paid' && r.data.dues['2026-10'].amount === 2592.4 && /2026-11-05/.test(r.data.dues['2026-10'].paidDate) && r.data.dues['2026-10'].note === 'OR #1234' && r.data.dues['2026-10'].verifiedBy === 'owner@example.com', 'owner marks dues paid', JSON.stringify(r.data && r.data.dues));
r = run(`setDuesStatus(2026, 10, true, 2600, '2026-11-06', 'OR #1235')`);
ok(r.ok && Object.keys(r.data.dues).length === 1 && r.data.dues['2026-10'].note === 'OR #1235', 'edit keeps one row');
run("__activeEmail = 'staff@example.com'");
ok(run('getBootstrap()').dues['2026-10'].status === 'Paid', 'staff sees paid status');
r = run(`setDuesStatus(2026, 10, false)`); ok(!r.ok && /owner/.test(r.message), 'staff cannot change dues', r.message);
run("__activeEmail = 'owner@example.com'");
r = run(`setDuesStatus(2026, 10, false)`); ok(r.ok && r.data.dues['2026-10'].status === '', 'owner removes paid status (blank)');
r = run(`setDuesStatus(2026, 13, true, 10)`); ok(!r.ok, 'invalid month rejected');
r = run(`saveConfig({branch:'Malasiqui Branch', tHealthy:0.75})`); ok(r.ok && r.data.settings.config.branch === 'Malasiqui Branch' && r.data.settings.config.tHealthy === 0.75, 'config save');
// import: Excel history layout with header at A3 (22 columns like the Excel file)
const H = ['Enrollment ID','Student ID','Date Submitted','Type','Program','Section','Full Name','Package','Months','Start Month','Start Year','Months Covered (this year)','Next-Year Months','Program Fee','Discount','Net Price','Per Month','Status','Last Month Attended','Last Month Year','Last Updated','Remarks'];
run(`(function(){var s=ss_().getSheetByName('Import'); s.getRange(3,1,1,${H.length}).setValues([${JSON.stringify(H)}]);
 s.getRange(4,1,3,${H.length}).setValues([
  ['UPK-2025-0007','STU-2025-0003',new Date(2025,10,1),'New','Toddler PlayTrack','Toddlers Group','juan dela cruz','6 Months',6,'November',2025,'November, December','January, February, March, April',15000,0,15000,2500,'Active','','',new Date(),''],
  ['UPK-2025-0007','STU-2025-0003',new Date(2025,10,1),'Carry-over','Toddler PlayTrack','Toddlers Group','Juan Dela Cruz','6 Months',6,'November',2025,'January, February, March, April','',15000,0,15000,2500,'Active','','',new Date(),''],
  ['UPK-2026-0001','STU-2026-0009',new Date(2026,0,1),'New','Toddler PlayTrack','Toddlers Group','Someone Else','6 Months',6,'January',2026,'','',18000,0,18000,3000,'Active','','',new Date(),'']]);})()`);
r = run('importRows_()');
ok(r.ok && /Imported 1 /.test(r.message) && /Skipped 2/.test(r.message), 'import dedupe', r.message);
const b = run('getBootstrap()');
ok(b.rows.length === 5 && typeof b.rows[0][2] === 'string', 'bootstrap rows + ISO dates', b.rows.length);
const imp = b.rows.find(x => x[0] === 'UPK-2025-0007');
ok(imp && imp[6] === 'Juan Dela Cruz' && imp[10] === 2025, 'imported row', JSON.stringify(imp));
// website upload (importUpload): owner only, optional catalog replace, dedupe
run("__activeEmail = 'staff@example.com'");
r = run(`importUpload({table:[['Enrollment ID','Full Name','Program','Package','Start Month','Start Year'],['UPK-2024-0001','Up Load','Toddler PlayTrack','6 Months','March',2026]]})`);
ok(!r.ok && /owner/.test(r.message), 'staff cannot upload', r.message);
run("__activeEmail = 'owner@example.com'");
const upT = `[['Enrollment ID','Full Name','Program','Package','Start Month','Start Year','Date Submitted'],['UPK-2024-0001','up load','Toddler PlayTrack','6 Months','March',2026,'2026-03-01'],['UPK-2026-0001','Dup','Toddler PlayTrack','6 Months','January',2026,'']]`;
r = run(`importUpload({table:${upT}})`);
ok(r.ok && r.imported === 1 && r.skipped === 1 && r.data.rows.some(x => x[0] === 'UPK-2024-0001' && x[6] === 'Up Load'), 'owner upload imports new, skips existing', r.message);
r = run(`importUpload({table:${upT}})`); ok(r.ok && r.imported === 0, 'upload again adds nothing');
r = run(`importUpload({table:[], updateCatalog:true, programs:[['Toddler PlayTrack','Toddlers Group',''],['Reading','One-on-One Tutoring','']], packages:[['Toddler PlayTrack','6 Months',6,18000],['Reading','1 Month',1,2000]]})`);
ok(r.ok && /2 programs, 2 packages/.test(r.message), 'upload replaces programs + price list', r.message);
r = run(`importUpload({table:[], updateCatalog:true, programs:[['X','Nowhere','']], packages:[['X','1 Month',1,100]]})`);
ok(!r.ok, 'bad section rejected', r.message);
// people & roles: owner manages co-owners and admins
run("__activeEmail = 'staff@example.com'");
r = run(`saveMembers([{email:'x@example.com', role:'admin'}])`); ok(!r.ok && /owner/.test(r.message), 'staff cannot change people');
ok(run('getBootstrap()').admins === null, 'staff does not receive the list');
run("__activeEmail = 'owner@example.com'");
r = run(`saveMembers([{email:'not-an-email', role:'admin'}])`); ok(!r.ok && /valid/.test(r.message), 'invalid email rejected');
r = run(`saveMembers([{email:'Staff@Example.com', role:'admin'}, {email:'co@example.com', role:'coowner'}, {email:'owner@example.com', role:'admin'}, {email:'staff@example.com', role:'coowner'}], true)`);
ok(r.ok && JSON.stringify(r.data.admins.members) === '[{"email":"staff@example.com","role":"admin"},{"email":"co@example.com","role":"coowner"}]', 'owner saves people (lowercased, owner and duplicates left out)', JSON.stringify(r.data && r.data.admins));
ok(JSON.stringify(run('__editors')) === '["staff@example.com","co@example.com"]', 'spreadsheet shared with them');
run("__activeEmail = 'staff@example.com'");
let bs = run('getBootstrap()'); ok(!bs.denied && bs.canEditSettings === false && bs.admins === null, 'admin can use the app but not Settings');
r = run(`saveConfig({branch:'Nope'})`); ok(!r.ok, 'admin cannot save settings');
run("__activeEmail = 'co@example.com'");
bs = run('getBootstrap()'); ok(!bs.denied && bs.canEditSettings === true && bs.admins && bs.admins.myRole === 'coowner', 'co-owner gets Settings and the list');
r = run(`setDuesStatus(2026, 9, true, 100, '2026-10-01', 'co-owner check')`); ok(r.ok, 'co-owner can verify dues');
r = run(`saveMembers([{email:'staff@example.com', role:'coowner'}, {email:'co@example.com', role:'admin'}])`); ok(!r.ok && /own co-owner/.test(r.message), 'co-owner cannot demote themselves');
r = run(`saveMembers([{email:'staff@example.com', role:'coowner'}, {email:'co@example.com', role:'coowner'}], true)`); ok(r.ok, 'co-owner promotes an admin', r.message);
run(`setDuesStatus(2026, 9, false)`);
run("__activeEmail = 'stranger@example.com'");
const dn = run('getBootstrap()'); ok(dn.denied && /does not have access/.test(dn.message) && !dn.rows, 'unlisted account denied, no data', dn.message);
r = run(`submitEnrollment({program:'Toddler PlayTrack', name:'Sneaky One', package:'3 Months', startMonth:'March', startYear:2026})`);
ok(!r.ok && /does not have access/.test(r.message), 'unlisted account cannot add students');
run("__activeEmail = ''"); ok(run('getBootstrap()').denied, 'unknown account denied when a list exists');
run("__activeEmail = 'owner@example.com'");
r = run(`saveMembers([{email:'co@example.com', role:'admin'}], true)`);
ok(r.ok && JSON.stringify(run('__editors')) === '["co@example.com"]', 'removed person loses spreadsheet access');
run("__activeEmail = 'co@example.com'"); ok(run('getBootstrap()').canEditSettings === false, 'demoted co-owner loses Settings');
run("__activeEmail = 'owner@example.com'");
r = run(`saveMembers([])`); ok(r.ok && r.data.admins.members.length === 0, 'list cleared');
run("__activeEmail = 'stranger@example.com'"); ok(!run('getBootstrap()').denied, 'no list: anyone with the link');
run("__activeEmail = 'owner@example.com'");
// sharing is re-checked against real editors (someone removed by hand gets re-shared)
run("__activeEmail = 'owner@example.com'");
run(`saveMembers([{email:'a1@example.com', role:'admin'}], true)`);
run("__editors = []");
r = run(`saveMembers([{email:'a1@example.com', role:'admin'}], true)`);
ok(r.ok && JSON.stringify(run('__editors')) === '["a1@example.com"]', 're-shares when access was removed by hand');
run(`saveMembers([])`); run("__editors = []");
// owner is never "whoever runs the script" (Execute as: User accessing + spreadsheet owner unknown)
run("PropertiesService.getScriptProperties().deleteProperty('OWNER_EMAIL'); __sheetOwner = null; __ownerEmail = 'visitor@example.com'; __activeEmail = 'visitor@example.com'");
ok(run('getBootstrap()').canEditSettings === false, 'visitor is not treated as owner when the owner is unknown');
run("__sheetOwner = undefined; __ownerEmail = 'owner@example.com'; __activeEmail = 'owner@example.com'");
ok(run('getBootstrap()').canEditSettings === true && run("PropertiesService.getScriptProperties().getProperty('OWNER_EMAIL')") === 'owner@example.com', 'owner found from the spreadsheet and remembered');
// delete student: owner / co-owner only, all enrollments of the Student ID, copy kept in "Deleted"
run("__activeEmail = 'owner@example.com'");
r = run(`submitEnrollment({program:'Toddler PlayTrack', name:'Delete Me', package:'6 Months', startMonth:'March', startYear:2026})`);
const delSid = r.saved && r.saved.sid;
r = run(`submitEnrollment({program:'Reading', name:'Delete Me', package:'1 Month', startMonth:'October', startYear:2026}, true)`);
const before = run('getBootstrap()').rows.length;
ok(run('getBootstrap()').rows.filter(x => x[1] === delSid).length === 2, 'student has 2 enrollments before delete');
run("__activeEmail = 'staff@example.com'");
r = run(`saveMembers([{email:'staff@example.com', role:'admin'}])`);
run("__activeEmail = 'owner@example.com'"); run(`saveMembers([{email:'staff@example.com', role:'admin'}])`);
run("__activeEmail = 'staff@example.com'");
r = run(`deleteStudent('${delSid}')`); ok(!r.ok && /owner/.test(r.message), 'admin cannot delete a student', r.message);
run("__activeEmail = 'owner@example.com'");
r = run(`deleteStudent('${delSid}')`);
ok(r.ok && r.data.rows.length === before - 2 && !r.data.rows.some(x => x[1] === delSid), 'owner deletes the student and all enrollments', r.message);
ok(run(`ss_().getSheetByName('Deleted').getLastRow()`) === 3, 'deleted rows copied to the Deleted sheet');
r = run(`deleteStudent('${delSid}')`); ok(!r.ok && /not found/.test(r.message), 'deleting again: not found');
run(`saveMembers([])`);
// mark all as paid
run("__activeEmail = 'staff@example.com'");
r = run(`markDuesPaid(2026, [{month:1, amount:100}], '2026-12-01', 'x')`); ok(!r.ok && /owner/.test(r.message), 'staff cannot mark all paid');
run("__activeEmail = 'owner@example.com'");
r = run(`markDuesPaid(2026, [{month:1, amount:100.5}, {month:'February', amount:200}], '2026-12-01', 'GCash batch')`);
ok(r.ok && r.data.dues['2026-1'].status === 'Paid' && r.data.dues['2026-2'].amount === 200 && r.data.dues['2026-2'].note === 'GCash batch' && /2 months/.test(r.message), 'owner marks several months paid', r.message);
r = run(`markDuesPaid(2026, [{month:1, amount:111}], '2026-12-02', '')`);
ok(r.ok && r.data.dues['2026-1'].amount === 111 && Object.keys(r.data.dues).filter(k => k === '2026-1').length === 1, 'marking again updates the same row');
r = run(`markDuesPaid(2026, [], '', '')`); ok(!r.ok, 'nothing to mark');
run(`setDuesStatus(2026, 1, false)`); run(`setDuesStatus(2026, 2, false)`);
// price list: new price with an effective month; enrollments get the price for their start month
run("__activeEmail = 'owner@example.com'");
{
  const pk = run('getBootstrap()').settings.packages[0], P = JSON.stringify(pk.program), K = JSON.stringify(pk.package), oldFee = pk.fee;
  r = run(`savePrice({program:${P}, package:${K}, fee:${oldFee + 1000}, effYear:2031, effMonth:3})`);
  let b = r.data;
  ok(r.ok && b.settings.packages[0].fee === oldFee && b.settings.prices.filter(x => x.package === pk.package && x.program === pk.program).length === 2, 'future price saved, current price unchanged', r.message);
  r = run(`submitEnrollment({program:${P}, name:'Price Before', package:${K}, startMonth:'February', startYear:2031})`);
  ok(r.ok && r.saved.net === oldFee, 'start before the effective month: old price', JSON.stringify(r.saved));
  r = run(`submitEnrollment({program:${P}, name:'Price After', package:${K}, startMonth:'March', startYear:2031})`);
  ok(r.ok && r.saved.net === oldFee + 1000, 'start in the effective month: new price', JSON.stringify(r.saved));
  r = run(`savePrice({program:${P}, package:${K}, fee:${oldFee + 1500}, effYear:2031, effMonth:3})`);
  ok(r.ok && r.data.settings.prices.filter(x => x.package === pk.package && x.program === pk.program).length === 2, 'same effective month replaces the price');
  run("__activeEmail = 'staff@example.com'");
  r = run(`savePrice({program:${P}, package:${K}, fee:1, effYear:2031, effMonth:4})`);
  ok(!r.ok, 'admin cannot change prices');
  run("__activeEmail = 'owner@example.com'");
  r = run(`savePrice({program:${P}, package:${K}, eff:'2031-03', remove:true})`);
  ok(r.ok && r.data.settings.prices.filter(x => x.package === pk.package && x.program === pk.program).length === 1, 'scheduled price removed');
  const only = r.data.settings.prices.filter(x => x.package === pk.package && x.program === pk.program)[0];
  r = run(`savePrice({program:${P}, package:${K}, eff:${JSON.stringify(only.eff)}, remove:true})`);
  ok(!r.ok, 'last price of a package cannot be removed');
  // keep data as it was: cancel the two test enrollments
  run('getBootstrap()').rows.filter(x => /^Price (Before|After)$/.test(x[6])).forEach(x => run(`cancelEnrollment(${JSON.stringify(x[0])})`));
}
// lock busy -> friendly message, nothing written; data is refreshed after the lock is released
run("__activeEmail = 'owner@example.com'; __lockBusy = true");
r = run(`markDuesPaid(2026, [{month:3, amount:50}], '2026-12-01', '')`);
ok(!r.ok && r.busy && /busy/.test(r.message) && !run('getBootstrap()').dues['2026-3'], 'lock busy: friendly message, nothing saved', r.message);
run("__lockBusy = false");
r = run(`markDuesPaid(2026, [{month:3, amount:50}], '2026-12-01', '')`);
ok(r.ok && r.data && r.data.rows && r.data.dues['2026-3'].status === 'Paid', 'after the lock frees: saved and fresh data returned');
run(`setDuesStatus(2026, 3, false)`);
r = run('loadSampleData()'); ok(!r.ok, 'sample data refuses non-empty sheet');
// upload with "replace all": old enrollments go to the Deleted sheet, the file's rows replace them
run("__activeEmail = 'owner@example.com'");
{
  const before = run('getBootstrap()').rows.length;
  const bad = `[['Enrollment ID','Full Name','Program','Package','Start Month','Start Year'],['','Nobody','Toddler PlayTrack','6 Months','March',2026]]`;
  r = run(`importUpload({table:${bad}, replaceAll:true})`);
  ok(!r.ok && run('getBootstrap()').rows.length === before, 'replace with a bad file keeps the existing data', r.message);
  const good = `[['Enrollment ID','Full Name','Program','Package','Start Month','Start Year'],['UPK-2030-0001','Fresh One','Toddler PlayTrack','6 Months','March',2030],['UPK-2030-0002','Fresh Two','Toddler PlayTrack','6 Months','April',2030]]`;
  const binBefore = run("ss_().getSheetByName('Deleted') ? ss_().getSheetByName('Deleted').getLastRow() : 0");
  r = run(`importUpload({table:${good}, replaceAll:true})`);
  const binAfter = run("ss_().getSheetByName('Deleted').getLastRow()");
  ok(r.ok && r.data.rows.length === 2 && r.data.rows.every(x => /^Fresh/.test(x[6])) && binAfter - Math.max(binBefore, 1) === before,
     'replace all: only the file rows remain, old ones backed up', r.message);
}
// dues freeze: editing a paid month keeps the verified amount and time; mark-all saves a per-month note
run("__activeEmail = 'owner@example.com'");
{
  run(`setDuesStatus(2027, 3, true, 500, '2027-04-05', 'OR #1')`);
  const first = run('getBootstrap()').dues['2027-3'];
  r = run(`setDuesStatus(2027, 3, true, 999, '2027-04-06', 'OR #1 corrected')`);
  const again = r.data.dues['2027-3'];
  ok(again.amount === 500 && again.verifiedAt === first.verifiedAt && again.note === 'OR #1 corrected', 'editing a paid month keeps the frozen amount and verification time', JSON.stringify(again));
  r = run(`markDuesPaid(2027, [{month:4, amount:300, note:'RF & MC for late joiner: A B ₱280.00 (Mar 2027)'}], '2027-05-05', 'BDO')`);
  ok(r.ok && r.data.dues['2027-4'].note === 'RF & MC for late joiner: A B ₱280.00 (Mar 2027) • BDO', 'mark all: late-joiner note saved with the reference', r.data && JSON.stringify(r.data.dues['2027-4']));
}
// one-time: standard One-on-One packages + rename old package names
run("__activeEmail = 'owner@example.com'");
{
  const progs = `[['Toddler PlayTrack','Toddlers Group',''],['Mathematics','One-on-One Tutoring','Math'],['After-school','One-on-One Tutoring','After-school']]`;
  const pkgs = `[['Toddler PlayTrack','6 Months',6,18000],['Mathematics','1 Month',1,2000],['After-school','Summer 2 Months',2,6500],['After-school','1 Month (4x)',1,3500]]`;
  const tbl = `[['Enrollment ID','Full Name','Program','Package','Start Month','Start Year'],['UPK-2031-0001','Math Kid','Mathematics','1 Month','June',2031],['UPK-2031-0002','Summer Kid','After-school','Summer 2 Months','April',2031],['UPK-2031-0003','Four Kid','After-school','1 Month (4x)','May',2031],['UPK-2031-0004','Tod Kid','Toddler PlayTrack','6 Months','May',2031]]`;
  r = run(`importUpload({table:${tbl}, programs:${progs}, packages:${pkgs}, updateCatalog:true})`);
  ok(r.ok, 'set up old-style One-on-One catalog', r.message);
  r = run('standardizeOneOnOne()');
  const d = run('getBootstrap()');
  const pk = d.settings.packages.filter(x => x.program === 'Mathematics').map(x => x.package + '=' + x.fee).join(',');
  ok(r.ok && pk === '1 Month (2x)=2000,3 Months (2x)=5000,10 Months (2x)=15700,1 Month (4x)=3500,2 Months (4x)=6500', 'every One-on-One program gets the same packages', r.message + ' | ' + pk);
  ok(d.settings.packages.filter(x => x.program === 'After-school').length === 5 && d.settings.packages.some(x => x.program === 'Toddler PlayTrack' && x.package === '6 Months'), 'group programs untouched, old One-on-One packages removed');
  const pkgOf = n => d.rows.filter(x => x[6] === n)[0][7];
  ok(pkgOf('Math Kid') === '1 Month (2x)' && pkgOf('Summer Kid') === '2 Months (4x)' && pkgOf('Four Kid') === '1 Month (4x)' && pkgOf('Tod Kid') === '6 Months', 'old package names renamed on enrollments', [pkgOf('Math Kid'), pkgOf('Summer Kid'), pkgOf('Four Kid'), pkgOf('Tod Kid')].join(','));
  r = run('standardizeOneOnOne()'); ok(r.ok && /0 enrollment/.test(r.message), 'running it again changes nothing', r.message);
}
// automatic: a One-on-One program with no packages gets the standard ones when the app opens
{
  const progs = `[['Toddler PlayTrack','Toddlers Group',''],['After-school','One-on-One Tutoring','After-school'],['Mathematics','One-on-One Tutoring','Math']]`;
  const pkgs = `[['Toddler PlayTrack','6 Months',6,18000],['Mathematics','1 Month (2x)',1,2000]]`;
  r = run(`importUpload({table:[['Enrollment ID','Full Name','Program','Package','Start Month','Start Year'],['UPK-2032-0001','Auto Kid','Toddler PlayTrack','6 Months','May',2032]], programs:${progs}, packages:${pkgs}, updateCatalog:true})`);
  const d = run('getBootstrap()');
  const as = d.settings.packages.filter(x => x.program === 'After-school').map(x => x.package).join(',');
  ok(as === '1 Month (2x),3 Months (2x),10 Months (2x),1 Month (4x),2 Months (4x)' && d.settings.packages.filter(x => x.program === 'Mathematics').length === 5, 'opening the app fills missing One-on-One packages', as);
}
console.log(`passed ${pass}, failed ${fail}`);
