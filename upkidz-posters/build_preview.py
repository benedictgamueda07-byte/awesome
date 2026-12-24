# Usage: python3 build_preview.py reel2   ->  out/reel2_preview.html (one self-contained file)
import base64, glob, re, subprocess, sys
MIME = {'woff2': 'font/woff2', 'png': 'image/png', 'mp3': 'audio/mpeg'}
for name in sys.argv[1:]:
    s = open(name + '.html').read()
    s = re.sub(r'<link rel="stylesheet" href="([\w.]+)">', lambda m: '<style>' + open(m[1]).read() + '</style>', s)
    s = re.sub(r'<script src="([\w.]+)"></script>', lambda m: '<script>' + open(m[1]).read() + '</script>', s)
    for f in sorted(set(re.findall(r'(?:fonts|assets|audio)/[\w.-]+', s))):
        data = base64.b64encode(open(f, 'rb').read()).decode()
        s = s.replace(f, f'data:{MIME[f.rsplit(".", 1)[1]]};base64,{data}')
    if name == 'classroom':  # small copies of every second clip frame
        clips = re.findall(r'(\w+):\d+', re.search(r'LEN=\{(.*?)\}', s)[1])
        js = []
        for f in sorted(f for c in clips for f in glob.glob(f'media/{c}/*.jpg') if int(f[-7:-4]) % 2):
            jpg = subprocess.run(['ffmpeg', '-v', 'error', '-i', f, '-vf', 'scale=486:-1', '-q:v', '7', '-f', 'mjpeg', '-'], capture_output=True, check=True).stdout
            js.append(f'"{f[6:-4]}":"data:image/jpeg;base64,{base64.b64encode(jpg).decode()}"')
        s = s.replace('</head>', '<script>window.MEDIA={' + ','.join(js) + '}</script></head>', 1)
    s = s.replace('PREVIEW=false', 'PREVIEW=true')
    open(f'out/{name}_preview.html', 'w').write(s)
