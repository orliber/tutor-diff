#!/usr/bin/env bash
# Build the BROWSER version of tutor-diff (web_app.py) as a double-click app with PyInstaller.
# It needs no PyQt: the app starts a local server on this computer and opens the default browser.
# Usage: bash build_web_app.sh        (on macOS → .app + zip; on Windows/Linux → a folder in dist/)
set -euo pipefail

APP_NAME="דוח פערים מתרגלים - דפדפן"
ZIP_NAME="דוח_פערים_מתרגלים_דפדפן.zip"
VENV_DIR=".venv-web"

if [ ! -d "$VENV_DIR" ]; then
    echo "→ Creating virtualenv…"
    python3 -m venv "$VENV_DIR"
fi
source "$VENV_DIR/bin/activate"

echo "→ Installing dependencies…"
pip install --quiet --upgrade pip
pip install --quiet "openpyxl>=3.1.0,<4.0" pyinstaller

echo "→ Checking that the web files are current…"
python3 web/build_web.py > /dev/null

echo "→ Building…"
# Only index.html and demo.json are shipped: the packaged app runs build_excel.py natively,
# so the in-browser Python runtime (engine.json, web/py/) is not needed inside it.
# --clean: see build_app.sh — a stale analysis cache can silently ship old code.
pyinstaller \
    --name        "$APP_NAME" \
    --windowed \
    --onedir \
    --noconfirm \
    --clean \
    --add-data    "web/index.html:web" \
    --add-data    "web/demo.json:web" \
    --hidden-import "openpyxl.cell._writer" \
    --hidden-import "openpyxl.styles.differential" \
    web_app.py

if [ "$(uname)" = "Darwin" ]; then
    echo "→ Creating zip for sharing…"
    rm -f "dist/$ZIP_NAME"
    ditto -c -k --keepParent "dist/$APP_NAME.app" "dist/$ZIP_NAME"
    echo ""
    echo "✓ הושלם!  קובץ לשליחה:  dist/$ZIP_NAME"
    echo ""
    echo "  הוראות לנמענת:"
    echo "  1. פתחי את ה-zip"
    echo "  2. לחצי פעמיים על האפליקציה — הכלי נפתח בדפדפן"
    echo "  3. אם Mac חוסם את הפתיחה: הגדרות המערכת → פרטיות ואבטחה → ״פתח בכל זאת״"
    echo "     (ב-macOS ישן יותר: קליק ימני על האפליקציה → פתח → פתח). צריך רק בפעם הראשונה."
    echo "  4. לסיום פשוט סוגרים את הלשונית; האפליקציה נסגרת לבד אחרי כמה שניות"
else
    echo ""
    echo "✓ הושלם!  התיקייה: dist/$APP_NAME"
fi
