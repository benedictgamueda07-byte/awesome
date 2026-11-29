"""Builds the two ready-to-use versions from the source files (app.js, app.css, logo.js):

  dist/PlayTrack-Progress-Reports.html   one file, opens by double-click (data saved in the browser)
  apps-script/Styles.html, Logo.html, App.html   files to paste into Google Apps Script

Run:  python3 build.py
"""
from pathlib import Path

here = Path(__file__).resolve().parent
css = (here / 'app.css').read_text(encoding='utf-8')
js = (here / 'app.js').read_text(encoding='utf-8')
logo = (here / 'logo.js').read_text(encoding='utf-8')
safe_js = js.replace('</script', '<\\/script')

# 1. Single-file offline version
html = (here / 'index.html').read_text(encoding='utf-8')
html = html.replace('<link rel="stylesheet" href="app.css">', '<style>\n' + css + '\n</style>')
html = html.replace('<script src="logo.js"></script>', '<script>\n' + logo + '\n</script>')
html = html.replace('<script src="app.js"></script>', '<script>\n' + safe_js + '\n</script>')
(here / 'dist').mkdir(exist_ok=True)
(here / 'dist' / 'PlayTrack-Progress-Reports.html').write_text(html, encoding='utf-8')

# 2. Google Apps Script HTML files
gas = here / 'apps-script'
(gas / 'Styles.html').write_text('<style>\n' + css + '\n</style>\n', encoding='utf-8')
(gas / 'Logo.html').write_text('<script>\n' + logo + '\n</script>\n', encoding='utf-8')
(gas / 'App.html').write_text('<script>\n' + safe_js + '\n</script>\n', encoding='utf-8')
print('Built dist/ and apps-script/')
