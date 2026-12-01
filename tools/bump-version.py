#!/usr/bin/env python3
"""Setzt eine neue App-Version in allen Seiten (Cache-Busting für GitHub Pages).

Aufruf:  python3 tools/bump-version.py            (Version = aktueller Zeitstempel)
         python3 tools/bump-version.py 2026-12-02a
"""
import pathlib, re, sys, time

root = pathlib.Path(__file__).resolve().parent.parent
version = sys.argv[1] if len(sys.argv) > 1 else time.strftime('%Y%m%d%H%M')

for page in sorted(root.glob('*.html')):
    s = page.read_text(encoding='utf-8')
    # lokale Skripte/Styles mit ?v=<version> versehen
    s = re.sub(r'((?:src|href)="(?:assets|vendor)/[^"?]+\.(?:js|css))(?:\?v=[^"]*)?"', rf'\1?v={version}"', s)
    if 'name="nr3-version"' in s:
        s = re.sub(r'<meta name="nr3-version" content="[^"]*">', f'<meta name="nr3-version" content="{version}">', s)
    else:
        s = s.replace('<meta charset="utf-8">', f'<meta charset="utf-8">\n<meta name="nr3-version" content="{version}">', 1)
    page.write_text(s, encoding='utf-8')

common = root / 'assets' / 'common.js'
c = common.read_text(encoding='utf-8')
c = re.sub(r"const APP_VERSION = '[^']*';", f"const APP_VERSION = '{version}';", c)
common.write_text(c, encoding='utf-8')
print('Version', version)
