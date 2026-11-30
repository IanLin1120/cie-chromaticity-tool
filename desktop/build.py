#!/usr/bin/env python3
"""Build the portable Windows exe (desktop/dist/CIE色度圖工具.exe).

1. downloads the third-party files from npm (cached in desktop/.cache)
2. builds desktop/web/: index.html from the repo root, patched to load everything locally
   (Excel / ZIP / OCR libraries, OCR engine + English data, fonts), without PWA / service worker
3. go build for windows/amd64 (GUI subsystem, no console window) with icon / version / manifest resources (winres.py)

Requirements: python3 (+ Pillow), npm, go (1.21+). Run from anywhere:  python3 desktop/build.py
"""
import json, os, re, shutil, subprocess, sys, tarfile, glob

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
CACHE = os.path.join(HERE, '.cache')
WEB = os.path.join(HERE, 'web')
DIST = os.path.join(HERE, 'dist')
EXE = os.path.join(DIST, 'CIE色度圖工具.exe')
VERSION = '1.0.0.0'

PKGS = {   # npm spec -> folder name in cache
    'xlsx@0.18.5': 'xlsx',
    'exceljs@4.4.0': 'exceljs',
    'jszip@3.10.1': 'jszip',
    'tesseract.js@5.1.1': 'tesseract',
    'tesseract.js-core@5.1.1': 'tesseract-core',
    '@tesseract.js-data/eng@1.0.0': 'tesseract-eng',
    '@fontsource-variable/noto-sans-tc@5.3.1': 'font-noto',
    '@fontsource/jetbrains-mono@5.3.0': 'font-mono',
}

def sh(*cmd, **kw):
    print('$', ' '.join(cmd)); subprocess.run(cmd, check=True, **kw)

def fetch():
    os.makedirs(CACHE, exist_ok=True)
    for spec, name in PKGS.items():
        dst = os.path.join(CACHE, name)
        if os.path.isdir(dst): continue
        out = subprocess.run(['npm', 'pack', spec, '--silent', '--pack-destination', CACHE], check=True, capture_output=True, text=True).stdout.strip().splitlines()[-1]
        with tarfile.open(os.path.join(CACHE, out)) as t: t.extractall(os.path.join(CACHE, name + '.tmp'), filter='data')
        shutil.move(os.path.join(CACHE, name + '.tmp', 'package'), dst)
        shutil.rmtree(os.path.join(CACHE, name + '.tmp')); os.remove(os.path.join(CACHE, out))

def cp(src, dst):
    os.makedirs(os.path.dirname(dst), exist_ok=True); shutil.copyfile(src, dst)

def fonts(vdir):
    fdir = os.path.join(vdir, 'fonts'); os.makedirs(fdir, exist_ok=True); css = []
    # Noto Sans TC (variable, 100-900) registered under the family name the page uses
    noto = os.path.join(CACHE, 'font-noto')
    t = open(os.path.join(noto, 'wght.css'), encoding='utf-8').read().replace("'Noto Sans TC Variable'", "'Noto Sans TC'")
    for f in set(re.findall(r'url\(\./files/([^)]+\.woff2)\)', t)): cp(os.path.join(noto, 'files', f), os.path.join(fdir, f))
    css.append(t.replace('./files/', ''))
    # JetBrains Mono 400 / 600 / 700, woff2 only
    mono = os.path.join(CACHE, 'font-mono')
    for w in (400, 600, 700):
        t = open(os.path.join(mono, f'{w}.css'), encoding='utf-8').read()
        t = re.sub(r",\s*url\(\./files/[^)]+\.woff\) format\('woff'\)", '', t)
        for f in set(re.findall(r'url\(\./files/([^)]+\.woff2)\)', t)): cp(os.path.join(mono, 'files', f), os.path.join(fdir, f))
        css.append(t.replace('./files/', ''))
    open(os.path.join(fdir, 'fonts.css'), 'w', encoding='utf-8').write('\n'.join(css))

def patch(html):
    def rep(a, b, count=1):
        nonlocal html
        n = html.count(a)
        assert n == count, f'patch target found {n}x (expected {count}): {a[:90]}'
        html = html.replace(a, b)
    # fonts
    html = re.sub(r'<link rel="preconnect" href="https://fonts\.[^>]*>\s*', '', html)
    gf = '<link href="https://fonts.googleapis.com/css2?family=Noto+Sans+TC:wght@400;500;700;900&family=JetBrains+Mono:wght@400;600;700&display=swap" rel="stylesheet">'
    # the floating picker window (about:blank document) needs an absolute URL
    rep('+ `' + gf, "+ `<link href=\"${new URL('vendor/fonts/fonts.css', location.href).href}\" rel=\"stylesheet\">")
    rep(gf, '<link href="vendor/fonts/fonts.css" rel="stylesheet">')
    # PWA bits are not used in the desktop app
    rep('<link rel="manifest" href="manifest.webmanifest">\n', '')
    rep("if ('serviceWorker' in navigator && /^https?:$/.test(location.protocol)){", "if (false){")
    # libraries
    rep('https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js', 'vendor/xlsx.full.min.js')
    rep("try{ await loadScript('https://cdnjs.cloudflare.com/ajax/libs/exceljs/4.4.0/exceljs.min.js'); }\n  catch(e){ await loadScript('https://cdn.jsdelivr.net/npm/exceljs@4.4.0/dist/exceljs.min.js'); }",
        "await loadScript('vendor/exceljs.min.js');")
    rep("try{ await loadScript('https://cdnjs.cloudflare.com/ajax/libs/jszip/3.10.1/jszip.min.js'); }\n  catch(e){ await loadScript('https://cdn.jsdelivr.net/npm/jszip@3.10.1/dist/jszip.min.js'); }",
        "await loadScript('vendor/jszip.min.js');")
    rep("try{ await loadScript('https://cdn.jsdelivr.net/npm/tesseract.js@5.1.1/dist/tesseract.min.js'); }\n  catch(e){ await loadScript('https://unpkg.com/tesseract.js@5.1.1/dist/tesseract.min.js'); }",
        "await loadScript('vendor/tesseract/tesseract.min.js');")
    rep("OCR.worker = await Tesseract.createWorker('eng', 1, { logger:",
        "const vb = new URL('vendor/tesseract/', location.href).href;\n"
        "    OCR.worker = await Tesseract.createWorker('eng', 1, { workerPath: vb + 'worker.min.js', corePath: vb + 'core', langPath: vb + 'lang', logger:")
    for msg in ('文字辨識元件載入失敗（需要網路連線）', 'Excel 元件載入失敗（需要網路連線）', '壓縮元件載入失敗（需要網路連線）'):
        rep(msg, msg.replace('（需要網路連線）', ''))
    # nothing should still point at a CDN
    left = re.findall(r'https://(?:cdnjs|cdn\.jsdelivr|unpkg|fonts\.g)[^\s\'"]*', html)
    assert not left, f'still loading from the network: {left}'
    # keep-alive connection: the exe ends after every window has been closed
    head, _, tail = html.rpartition('</body>')   # the page's own end tag (the picker window template has one too)
    assert tail.strip() == '</html>', 'unexpected end of index.html'
    html = head + '''<script>
(() => {
  let lost = null, bar = null;
  const es = new EventSource('/__alive');
  es.onopen = () => { clearTimeout(lost); if (bar){ bar.remove(); bar = null; } };
  es.onerror = () => { clearTimeout(lost); lost = setTimeout(() => {
    if (bar) return;
    bar = document.createElement('div');
    bar.textContent = '程式已結束，請重新開啟「CIE色度圖工具.exe」後再繼續（目前畫面的資料不會再更新）';
    bar.style.cssText = 'position:fixed;left:0;right:0;top:0;z-index:99999;padding:10px 14px;background:#b3261e;color:#fff;font:600 14px/1.4 system-ui,sans-serif;text-align:center;';
    document.body.appendChild(bar);
  }, 6000); };
})();
</script>
</body>''' + tail
    return html

def build_web():
    if os.path.isdir(WEB): shutil.rmtree(WEB)
    vdir = os.path.join(WEB, 'vendor')
    html = open(os.path.join(ROOT, 'index.html'), encoding='utf-8').read()
    os.makedirs(WEB)
    open(os.path.join(WEB, 'index.html'), 'w', encoding='utf-8').write(patch(html))
    shutil.copytree(os.path.join(ROOT, 'icons'), os.path.join(WEB, 'icons'))
    C = lambda *p: os.path.join(CACHE, *p)
    cp(C('xlsx', 'dist', 'xlsx.full.min.js'), os.path.join(vdir, 'xlsx.full.min.js'))
    cp(C('exceljs', 'dist', 'exceljs.min.js'), os.path.join(vdir, 'exceljs.min.js'))
    cp(C('jszip', 'dist', 'jszip.min.js'), os.path.join(vdir, 'jszip.min.js'))
    cp(C('tesseract', 'dist', 'tesseract.min.js'), os.path.join(vdir, 'tesseract', 'tesseract.min.js'))
    cp(C('tesseract', 'dist', 'worker.min.js'), os.path.join(vdir, 'tesseract', 'worker.min.js'))
    for f in ('tesseract-core-lstm.wasm.js', 'tesseract-core-simd-lstm.wasm.js'):   # OEM 1 (LSTM) only
        cp(C('tesseract-core', f), os.path.join(vdir, 'tesseract', 'core', f))
    cp(C('tesseract-eng', '4.0.0_best_int', 'eng.traineddata.gz'), os.path.join(vdir, 'tesseract', 'lang', 'eng.traineddata.gz'))
    fonts(vdir)
    # licences of the bundled third-party files
    lic = []
    for name in PKGS.values():
        for f in glob.glob(C(name, 'LICEN[SC]E*')):
            lic.append(f'===== {name} =====\n' + open(f, encoding='utf-8', errors='replace').read())
    open(os.path.join(vdir, 'THIRD-PARTY-LICENSES.txt'), 'w', encoding='utf-8').write('\n\n'.join(lic))

def winres():
    """Icon, version info and manifest as rsrc_windows_amd64.syso (see winres.py)."""
    sys.path.insert(0, HERE)
    import winres as W
    out = os.path.join(HERE, 'rsrc_windows_amd64.syso')
    W.build_syso(out, os.path.join(ROOT, 'icons', 'icon-512.png'), VERSION, {
        'CompanyName': '', 'FileDescription': 'CIE 色度圖工具', 'FileVersion': VERSION, 'InternalName': 'cie-tool',
        'OriginalFilename': 'CIE色度圖工具.exe', 'ProductName': 'CIE 色度圖工具', 'ProductVersion': VERSION, 'LegalCopyright': ''})
    print('resources', out, os.path.getsize(out), 'bytes')

def build_exe():
    os.makedirs(DIST, exist_ok=True)
    env = dict(os.environ, GOOS='windows', GOARCH='amd64', CGO_ENABLED='0')
    sh('go', 'build', '-trimpath', '-ldflags', '-s -w -H windowsgui', '-o', EXE, '.', cwd=HERE, env=env)
    print('built', EXE, f'{os.path.getsize(EXE)/1e6:.1f} MB')

if __name__ == '__main__':
    fetch(); build_web(); winres(); build_exe()
