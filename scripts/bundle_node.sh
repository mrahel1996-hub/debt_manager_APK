#!/usr/bin/env bash
# يدمج النظام ومكتباته في ملف واحد (index.js) بدل آلاف الملفات — أسرع بكثير في أول تشغيل على أندرويد.
# الاستخدام: bundle_node.sh <مجلد www/nodejs>
set -euo pipefail
SRC="$(cd "$1" && pwd)"; WWW="$(dirname "$SRC")"; OUT="$WWW/_nodebuild"
cd "$SRC"
npm install --omit=dev
rm -rf "$OUT"; mkdir -p "$OUT"
npx --yes esbuild@0.25.5 index.js --bundle --platform=node --target=node18 --external:bridge --legal-comments=none --log-level=warning --outfile="$OUT/index.js"
cp -r public "$OUT/public"
cp relay-config.json "$OUT/relay-config.json"
echo '{"name":"debt-manager-phone","version":"1.0.0","main":"index.js"}' > "$OUT/package.json"
cd "$WWW"; rm -rf nodejs; mv _nodebuild nodejs
echo "bundle ok: $(du -sh nodejs | cut -f1)"
