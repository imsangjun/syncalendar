#!/bin/bash
# Syncalendar - Mac 앱 빌드 스크립트 (Mac 에서 실행)
# 사용법:  bash build_mac.sh      (결과물: dist/Syncalendar.app, dist/Syncalendar-mac.zip)
set -euo pipefail
cd "$(dirname "$0")"

PY="${PYTHON:-python3}"
if [ ! -x .venv-mac/bin/python ]; then
  echo "가상환경 생성: .venv-mac"
  "$PY" -m venv .venv-mac
fi
. .venv-mac/bin/activate
python -m pip install --upgrade pip >/dev/null
python -m pip install -r requirements.txt pyinstaller

# 아이콘 (Mac 아이콘은 가장자리에 여백을 둠)
python - <<'PY'
from PIL import Image
import syncalendar as w
size = 1024
art = w.make_icon_image(int(size * 0.80))
img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
img.paste(art, ((size - art.width) // 2, (size - art.height) // 2), art)
img.save("app.icns")
PY

python -m PyInstaller --noconfirm --windowed \
  --name Syncalendar \
  --icon app.icns \
  --osx-bundle-identifier com.syncalendar.app \
  --hidden-import keyring.backends.macOS \
  --collect-data recurring_ical_events \
  syncalendar.py

rm -f dist/Syncalendar-mac.zip
(cd dist && ditto -c -k --keepParent Syncalendar.app Syncalendar-mac.zip)
echo ""
echo "완료: dist/Syncalendar.app  (배포용 압축: dist/Syncalendar-mac.zip)"
