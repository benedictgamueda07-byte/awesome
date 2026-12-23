# Usage: python3 build_preview.py reel2   ->  out/reel2_preview.html (one self-contained file)
import base64, re, sys
MIME = {'woff2': 'font/woff2', 'png': 'image/png', 'mp3': 'audio/mpeg'}
for name in sys.argv[1:]:
    s = open(name + '.html').read()
    s = re.sub(r'<link rel="stylesheet" href="([\w.]+)">', lambda m: '<style>' + open(m[1]).read() + '</style>', s)
    s = re.sub(r'<script src="([\w.]+)"></script>', lambda m: '<script>' + open(m[1]).read() + '</script>', s)
    for f in sorted(set(re.findall(r'(?:fonts|assets|audio)/[\w.-]+', s))):
        data = base64.b64encode(open(f, 'rb').read()).decode()
        s = s.replace(f, f'data:{MIME[f.rsplit(".", 1)[1]]};base64,{data}')
    open(f'out/{name}_preview.html', 'w').write(s)
