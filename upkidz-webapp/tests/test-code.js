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
r = run('loadSampleData()'); ok(!r.ok, 'sample data refuses non-empty sheet');
console.log(`passed ${pass}, failed ${fail}`);
