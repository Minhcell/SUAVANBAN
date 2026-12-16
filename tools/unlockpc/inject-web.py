#!/usr/bin/env python3
"""Chèn khóa mã kích hoạt vào file HTML: inject-web.py <file.html> <TenApp>  (khóa công khai lấy từ PUB / PUB_DEFAULT)"""
import os, re, sys
f, app = sys.argv[1], sys.argv[2]
pub = (os.environ.get('PUB') or os.environ.get('PUB_DEFAULT') or '').strip()
js = open(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'minhcell-unlock-web.js'), encoding='utf-8').read()
if pub: js = js.replace('__UNLOCKPUB__', pub)
s = open(f, encoding='utf-8').read()
if 'mcu-lock' in s:
    print('Da co khoa:', f); sys.exit(0)
tag = '<!-- khoa ma kich hoat -->\n<script>var MCU_APP=%r;</script>\n<script>\n%s</script>\n' % (app, js.replace('</script', '<\\/script'))
m = re.search(r'<head[^>]*>', s, re.I)
s = s[:m.end()] + '\n' + tag + s[m.end():] if m else tag + s
open(f, 'w', encoding='utf-8').write(s)
print(('Kich hoat: BAT' if pub else 'Kich hoat: TAT') + ' ->', f)
