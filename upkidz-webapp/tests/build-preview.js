// Builds preview.html: the real Index.html with includes resolved, running the real Code.gs
// on an in-memory spreadsheet behind a google.script.run stand-in.
const fs = require('fs');
const W = __dirname + '/../';
let html = fs.readFileSync(W + 'Index.html', 'utf8');
html = html.replace(/<\?!= include\('(\w+)'\); \?>/g, (m, n) => fs.readFileSync(W + n + '.html', 'utf8'));
const shim = `
<script>${fs.readFileSync(__dirname + '/fake-gas.js', 'utf8')}</script>
<script>${fs.readFileSync(W + 'Code.gs', 'utf8')}</script>
<script>
(function(){
  function hasDate(o){ if(o instanceof Date) return true; if(o && typeof o==='object'){ for(var k in o){ if(hasDate(o[k])) return true; } } return false; }
  function mk(ok, fail){ return new Proxy({}, { get: function(t, p){
    if (p === 'withSuccessHandler') return function(fn){ return mk(fn, fail); };
    if (p === 'withFailureHandler') return function(fn){ return mk(ok, fn); };
    return function(){ var args = Array.prototype.slice.call(arguments);
      setTimeout(function(){ try { var r = window[p].apply(null, JSON.parse(JSON.stringify(args)));
        if (hasDate(r)) throw new Error('Apps Script cannot return Date objects (from ' + p + ')');
        window.__calls = (window.__calls||[]).concat(p); ok && ok(r === undefined ? null : JSON.parse(JSON.stringify(r))); }
        catch(e){ console.error('server error', e); fail && fail(e); } }, 120); };
  }}); }
  window.google = { script: { run: mk(null, null) } };
  ensureSetup_();
  if (window.__SEED !== false) { var d = ${JSON.stringify(process.argv[2] || 'sample')}; if (d === 'sample') { loadSampleData(); seedExtra_(); } }
  function seedExtra_(){
    var y = new Date().getFullYear();
    submitEnrollment({program:'Preschool PlayTrack', name:'Amara Santos', package:'6 Months', startMonth: 10, startYear: y});
    submitEnrollment({program:'One-on-One Tutoring 2x', name:'Gab Torres', package:'10 Months', startMonth: 9, startYear: y});
    saveConfig({branch:'Demo Branch', admin:'Branch Admin'});
  }
})();
</script>`;
html = html.replace('<script src="https://cdnjs', shim + '\n<script src="https://cdnjs');
if (process.argv[3]) html = html.replace(/<script src="https:\/\/cdnjs[^"]+"><\/script>/, '<script>' + fs.readFileSync(process.argv[3], 'utf8') + '</script>');
fs.writeFileSync(__dirname + '/preview.html', html);
console.log('preview.html', html.length);
