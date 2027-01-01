#!/usr/bin/env python3
"""يُشغَّل في GitHub Actions بعد `cap add android`:
   - يولّد أيقونة التطبيق بكل الأحجام
   - للمسؤول: يسمح بـ HTTP محلي (127.0.0.1) فقط، ويقتصر على معماريات الهواتف الحديثة
الاستخدام: prepare_android.py <admin|customer> <مجلد التطبيق>"""
import os, re, sys
from PIL import Image, ImageDraw

app, appdir = sys.argv[1], sys.argv[2]
here = os.path.dirname(os.path.abspath(__file__))
res = os.path.join(appdir, 'android', 'app', 'src', 'main', 'res')
src = Image.open(os.path.join(here, 'icons', app + '.png')).convert('RGBA')
BG = '#0f0f13'

legacy = {'mdpi': 48, 'hdpi': 72, 'xhdpi': 96, 'xxhdpi': 144, 'xxxhdpi': 192}
fore   = {'mdpi': 108, 'hdpi': 162, 'xhdpi': 216, 'xxhdpi': 324, 'xxxhdpi': 432}
for d, sz in legacy.items():
    out = os.path.join(res, 'mipmap-' + d); os.makedirs(out, exist_ok=True)
    ic = src.resize((sz, sz), Image.LANCZOS)
    ic.save(os.path.join(out, 'ic_launcher.png'))
    mask = Image.new('L', (sz, sz), 0); ImageDraw.Draw(mask).ellipse((0, 0, sz - 1, sz - 1), fill=255)
    rd = Image.new('RGBA', (sz, sz), (0, 0, 0, 0)); rd.paste(ic, (0, 0), mask)
    rd.save(os.path.join(out, 'ic_launcher_round.png'))
for d, sz in fore.items():
    out = os.path.join(res, 'mipmap-' + d); os.makedirs(out, exist_ok=True)
    inner = int(sz * 0.62)
    canvas = Image.new('RGBA', (sz, sz), (0, 0, 0, 0))
    canvas.paste(src.resize((inner, inner), Image.LANCZOS), ((sz - inner) // 2, (sz - inner) // 2))
    canvas.save(os.path.join(out, 'ic_launcher_foreground.png'))
bgxml = os.path.join(res, 'values', 'ic_launcher_background.xml')
if os.path.exists(bgxml):
    t = open(bgxml, encoding='utf8').read()
    open(bgxml, 'w', encoding='utf8').write(re.sub(r'#[0-9A-Fa-f]{6,8}', BG, t))

if app == 'admin':
    # 1) HTTP مسموح لـ 127.0.0.1 فقط (الخادم المحلي داخل الهاتف) — وكل ما عداه HTTPS إجباري
    xmld = os.path.join(res, 'xml'); os.makedirs(xmld, exist_ok=True)
    open(os.path.join(xmld, 'network_security_config.xml'), 'w', encoding='utf8').write(
        '<?xml version="1.0" encoding="utf-8"?>\n<network-security-config>\n'
        '  <base-config cleartextTrafficPermitted="false"><trust-anchors><certificates src="system"/></trust-anchors></base-config>\n'
        '  <domain-config cleartextTrafficPermitted="true">\n'
        '    <domain includeSubdomains="false">127.0.0.1</domain>\n'
        '    <domain includeSubdomains="false">localhost</domain>\n'
        '  </domain-config>\n</network-security-config>\n')
    mf = os.path.join(appdir, 'android', 'app', 'src', 'main', 'AndroidManifest.xml')
    m = open(mf, encoding='utf8').read()
    if 'networkSecurityConfig' not in m:
        m = m.replace('<application', '<application android:networkSecurityConfig="@xml/network_security_config"', 1)
    open(mf, 'w', encoding='utf8').write(m)
    # 2) معماريات الهواتف الحديثة فقط (يقلّل حجم الـ APK)
    for name in ('build.gradle', 'build.gradle.kts'):
        g = os.path.join(appdir, 'android', 'app', name)
        if os.path.exists(g) and name.endswith('.gradle'):
            t = open(g, encoding='utf8').read()
            if 'abiFilters' not in t:
                t = re.sub(r'defaultConfig\s*\{', "defaultConfig {\n        ndk { abiFilters 'arm64-v8a', 'armeabi-v7a' }", t, count=1)
                open(g, 'w', encoding='utf8').write(t)
print('prepare_android: done for', app)
