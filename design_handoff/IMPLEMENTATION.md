# IMPLEMENTATION.md — מדריך יישום מדויק ל-Claude Code

מדריך זה נצמד ל-`app.py` **הקיימת** בפועל (לא בנייה מאפס). הוא ממפה כל שינוי עיצובי/פונקציה
קיימת, עם קטעי קוד PyQt6 מוכנים. עבוד לפי סדר. אם מדריך יש שם שאינו תואם את הקוד המדויק
בשלב שאתה בו — התאם את המימוש למבנה המחלקות ב-`reference/`.

## ⛔ מסמך זה (וכלל השינוי):
`compare_files.py`, `build_excel.py`, `SKILL.md`. לא נוגעים בפונקציות `run_comparison`, `build_report`,
`fix_xlsx`, ולא במה שקורה ב-`Worker.run()` שקורא להן. מותר ומצופה שינוי/סיכום שכבת/סינון מ-`Worker`
או להוסיף עיבוד תצוגה נוסף שממיין את רשימת ה-`diffs` בלבד לצורך התצוגה המקוונת (ראה שלב 6) — לא לשנות את הפלט.

---

## שלב 0 — החלפת הפלטה (5 דקות, משפיע על הכל)

בראש `app.py` יש בלוק `# ── Palette ──`. **החלף אותו כולו** (שמות המשתנים נשארים אותו דבר
שמי שאר קוד ממשיך לעבוד; רק ערכים משתנים ל-hex ירוק/פסטל טרקוטה):

```python
# ── Palette (warm + pastel green) ──────────────────────────────────────────
BG        = '#e7e0d5'   # רקע מחוץ אזור התוכן
CARD      = '#ffffff'
PRIMARY   = '#c8674a'   # טרקוטה — פעולה ראשית
PRIMARY_H = '#b3543a'   # טרקוטה hover
ACCENT    = '#c8674a'   # מקביל = טרקוטה (מוקד ראשי)
SUCCESS   = '#7cc598'   # ירוק פסטל
SUCCESS_H = '#63b183'
MUTED     = '#8a8076'
BORDER    = '#ece3d6'
TEXT      = '#2b2620'

# מוספים — הוסף למודל קיים:
CONTENT_BG = '#f7f2eb'   # רקע אזור תוכן
NAV_BG     = '#f3ece1'   # רקע ניווט
FAINT      = '#a99c8a'   # טקסט עמום
PRIMARY_SOFT = '#f7e9e3' # טרקוטה רך (רקע active/כפתורים משניים)
GREEN_BG   = '#eef7f0'   # רקע כרטיס ירוק
GREEN_BD   = '#a9dcbb'   # מסגרת ירוק
GREEN_TX   = '#3d8a5d'   # טקסט ירוק
AMBER_BG   = '#fdf3e0'; AMBER_SOFT='#fdf6ea'; AMBER_BD='#f3dca8'; AMBER_TX='#9a6c1d'; AMBER_TX2='#b07d2f'
RED_BG     = '#fbeeea'; RED_BD='#f3d3c8'; RED_TX='#c0573f'
MATH_BG='#eceafa'; MATH_TX='#5257c4'; MATH_BAR='#7257c4'
ENG_BG ='#e1f3ef'; ENG_TX='#3a9181'; ENG_BAR='#3a9181'

BRANCH_COLORS_UI = {
    'ירקון': '#BCD9F2', 'צורן': '#C8E6C0', 'אלתרמן': '#FBE0B0',
    'תל מונד': '#DDD0F0', 'בית יצחק': '#F8CFC6', 'גאולים': '#C5E8DF',
}
```
אם סניפי `build_excel.py` בפועל שונים מהרשימה שלמעלה, בנה את `BRANCH_COLORS_UI` דינמית
מתוך `BRANCH_COLORS`/`BRANCHES_ORDER` שב-`build_excel.py` (import בלבד, ללא שינוי שם).
כל שאר הצבעים הישנים (כחול/כהה) בקובץ — יש להחליף לפלטה זו.

### פונטים
בתחילת `main()` (או ב-`MainWindow.__init__`) טען Rubik + Heebo אם קיימים מקומית:
```python
from PyQt6.QtGui import QFontDatabase
for f in ['Rubik-Regular.ttf','Rubik-Bold.ttf','Heebo-Regular.ttf','Heebo-Bold.ttf']:
    p = Path(__file__).parent/'assets'/'fonts'/f
    if p.exists(): QFontDatabase.addApplicationFont(str(p))
app.setFont(QFont('Heebo', 10))
```
אם הפונטים לא זמינים במערכת/בריפו — **אל תעצור**, פשוט תפול בחזרה ל-`Calibri`/מערכת
(השתמש ב-`QFont('Rubik', ...)` / `QFont('Heebo', ...)` בכל מקום; PyQt יבחר פאלבק אוטומטית
אם המשפחה לא קיימת).

---

## שלב 1 — הוספת helper לצל + גודל חלון

וודא ש-`_shadow` קיים (או הוסף):
```python
def _shadow(blur=20, y=5, alpha=30, color=(60,40,20)):
    e = QGraphicsDropShadowEffect()
    e.setBlurRadius(blur); e.setXOffset(0); e.setYOffset(y)
    e.setColor(QColor(*color, alpha))
    return e
```
`MainWindow.__init__`: `self.setMinimumWidth(1000)`, `self.resize(1100, 720)`.

---

## שלב 2 — מבנה חדש: Sidebar + QStackedWidget

זהו השינוי המבני המרכזי. `MainWindow._build_ui` (או המקבילה שלה) עוברת מ-`QVBoxLayout` יחיד
ל: `QHBoxLayout` (RTL) עם `QStackedWidget` (תוכן, flex) מימין ל-Sidebar קבוע (218px).

```python
def _build_ui(self):
    root_widget = QWidget()
    root_widget.setStyleSheet(f'background: {BG};')
    self.setCentralWidget(root_widget)

    outer = QHBoxLayout(root_widget)
    outer.setContentsMargins(0, 0, 0, 0)
    outer.setSpacing(0)

    self.stack = QStackedWidget()
    self.stack.setStyleSheet(f'background: {CONTENT_BG};')

    self.home_screen      = self._build_home_screen()       # שלב 3
    self.preview_screen   = self._build_preview_screen()    # שלב 6
    self.dashboard_screen = self._build_dashboard_screen()  # שלב 7
    self.history_screen   = self._build_history_screen()    # שלב 8
    self.config_screen    = self._build_config_screen()     # שלב 9
    for w in (self.home_screen, self.preview_screen, self.dashboard_screen,
              self.history_screen, self.config_screen):
        self.stack.addWidget(w)

    self.sidebar = self._build_sidebar()

    outer.addWidget(self.stack, 1)
    outer.addWidget(self.sidebar, 0)
    self._go(0)

def _build_sidebar(self) -> QWidget:
    bar = QWidget()
    bar.setFixedWidth(218)
    bar.setStyleSheet(f'background: {NAV_BG}; border-left: 1px solid #e7ddcf;')
    lay = QVBoxLayout(bar)
    lay.setContentsMargins(14, 22, 14, 18); lay.setSpacing(4)

    top = QHBoxLayout(); top.setSpacing(11); top.setContentsMargins(8, 0, 8, 12)
    logo = QLabel('📊'); logo.setFixedSize(40, 40)
    logo.setAlignment(Qt.AlignmentFlag.AlignCenter)
    logo.setStyleSheet(f'background:{PRIMARY}; border-radius:12px; font-size:20px;')
    logo.setGraphicsEffect(_shadow(14, 5, 60, (200,103,74)))
    tt = QVBoxLayout(); tt.setSpacing(0)
    n1 = QLabel('מתכנן הפערים'); n1.setStyleSheet(f'color:{TEXT}; background:transparent;')
    n1.setFont(QFont('Rubik', 13, QFont.Weight.Bold))
    n2 = QLabel('השוואת קבצים'); n2.setStyleSheet(f'color:{FAINT}; font-size:11px; background:transparent;')
    tt.addWidget(n1); tt.addWidget(n2)
    top.addWidget(logo); top.addLayout(tt); top.addStretch()
    lay.addLayout(top)

    self._nav_btns = []
    items = [('🏠','בית'),('📋','פערים'),('📊','סיכום'),('🕐','היסטוריה'),('⚙️','הגדרות')]
    for i,(icon,label) in enumerate(items):
        b = QPushButton(f'  {icon}   {label}')
        b.setCheckable(True); b.setCursor(Qt.CursorShape.PointingHandCursor)
        b.setLayoutDirection(Qt.LayoutDirection.RightToLeft)
        b.setStyleSheet(f"""
            QPushButton {{ text-align:right; border:none; border-radius:11px;
                padding:12px 13px; font-family:'Heebo'; font-size:15px; font-weight:600;
                color:{MUTED}; background:transparent; }}
            QPushButton:hover {{ background:#ece2d4; }}
            QPushButton:checked {{ background:{PRIMARY_SOFT}; color:{PRIMARY_H}; }}
        """)
        b.clicked.connect(lambda _,idx=i: self._go(idx))
        self._nav_btns.append(b); lay.addWidget(b)

    lay.addStretch()
    foot = QLabel('גרסה 2.0 · עיצוב ממשק\nהשוואת קבצים לוח שיעורים')
    foot.setStyleSheet(f'color:{FAINT}; font-size:11px; background:transparent; '
                       f'border-top:1px solid #e7ddcf; padding-top:12px;')
    lay.addWidget(foot)
    return bar

def _go(self, idx: int):
    self.stack.setCurrentIndex(idx)
    for i,b in enumerate(self._nav_btns):
        b.setChecked(i == idx)
```

כל `_build_*_screen` עוטף `QScrollArea` (border:none, רקע שקוף) עם `QWidget` פנימי
עם `QVBoxLayout` עם `setContentsMargins(34, 30, 34, 30)`. השתמש ב-helper:
```python
def _screen_scaffold(self):
    scroll = QScrollArea(); scroll.setWidgetResizable(True)
    scroll.setStyleSheet('QScrollArea{border:none;background:transparent;}')
    inner = QWidget(); inner.setStyleSheet('background:transparent;')
    lay = QVBoxLayout(inner); lay.setContentsMargins(34,30,34,30); lay.setSpacing(14)
    scroll.setWidget(inner); return scroll, lay
```

---

## שלב 3 — מסך הבית (`_build_home_screen`)

עוטף את התוכן שכבר קיים בגרסה הקודמת, בתוך אזור מקסימום 660 ממורכז, עם כותרת + רצועת שלבים.
משתמש בקומפוננטות הקיימות `DropZone`, `DateRangeCard` (רק תיקוני פלטה, ראה שלב 4).

```python
def _build_home_screen(self) -> QWidget:
    scroll, lay = self._screen_scaffold()
    wrap = QWidget(); wrap.setMaximumWidth(660); wrap.setStyleSheet('background:transparent;')
    v = QVBoxLayout(wrap); v.setSpacing(18); v.setContentsMargins(0,0,0,0)

    h1 = QLabel('בואו נתחיל'); h1.setAlignment(Qt.AlignmentFlag.AlignCenter)
    h1.setFont(QFont('Rubik', 24, QFont.Weight.Bold))
    h1.setStyleSheet(f'color:{TEXT}; background:transparent;')
    h2 = QLabel('העלו את שני הקבצים — ונכין לכם דוח מסודר של מה לתקן')
    h2.setAlignment(Qt.AlignmentFlag.AlignCenter)
    h2.setStyleSheet(f'color:{MUTED}; font-size:15px; background:transparent;')
    v.addWidget(h1); v.addWidget(h2)

    v.addWidget(self._build_stepper())

    zones = QHBoxLayout(); zones.setSpacing(10)
    self.darush_zone = DropZone('דרוש תיקון', 'גרור לכאן את קובץ התיקון')
    self.yitzua_zone = DropZone('ייצוא שיטס', 'גרור לכאן את קובץ שיטס')
    # ... חיווט הסיגנלים הקיים (file_changed / cleared) ...
    swap = QPushButton('⇄'); swap.setFixedSize(40,40); swap.setCursor(Qt.CursorShape.PointingHandCursor)
    swap.setStyleSheet(f"QPushButton{{background:#fff;border:1.5px solid #e7ddcf;"
                       f"border-radius:12px;font-size:19px;color:{MUTED};}}"
                       f"QPushButton:hover{{border-color:{PRIMARY};color:{PRIMARY};}}")
    swap.clicked.connect(self._swap_files)
    zones.addWidget(self.darush_zone); zones.addWidget(swap, 0, Qt.AlignmentFlag.AlignVCenter)
    zones.addWidget(self.yitzua_zone)
    v.addLayout(zones)

    self.date_card = DateRangeCard(); v.addWidget(self.date_card)

    v.addWidget(self.progress_bar); v.addWidget(self.status_lbl); v.addWidget(self.cancel_btn, 0, Qt.AlignmentFlag.AlignCenter)

    self.build_btn = QPushButton('✦   צור דוח פערים')
    self.build_btn.setMinimumHeight(56); self.build_btn.setCursor(Qt.CursorShape.PointingHandCursor)
    self.build_btn.setFont(QFont('Rubik', 18, QFont.Weight.Bold))
    self.build_btn.setStyleSheet(f"""
        QPushButton {{ background:{PRIMARY}; color:white; border:none; border-radius:15px; }}
        QPushButton:hover {{ background:{PRIMARY_H}; }}
        QPushButton:disabled {{ background:#cbb8ac; color:#f0e7df; }}
    """)
    self.build_btn.setGraphicsEffect(_shadow(24, 9, 82, (200,103,74)))
    self.build_btn.clicked.connect(self._run)
    v.addWidget(self.build_btn)

    reassure = QLabel('מומלץ לא לשנות את הקבצים שלכם — רק ליצור דוח חדש')
    reassure.setAlignment(Qt.AlignmentFlag.AlignCenter)
    reassure.setStyleSheet(f'color:{FAINT}; font-size:12px; background:transparent;')
    v.addWidget(reassure)

    row = QHBoxLayout(); row.addStretch(); row.addWidget(wrap); row.addStretch()
    lay.addLayout(row); lay.addStretch()
    return scroll

def _build_stepper(self) -> QWidget:
    w = QWidget(); w.setStyleSheet('background:transparent;')
    row = QHBoxLayout(w); row.setSpacing(8); row.setAlignment(Qt.AlignmentFlag.AlignCenter)
    steps = [('1','העלאת קבצים',True),('2','יצירת דוח',False),('3','תוצאות',False)]
    for i,(num,label,active) in enumerate(steps):
        chip = QWidget(); ch = QHBoxLayout(chip); ch.setSpacing(9); ch.setContentsMargins(8,7,15,7)
        dot = QLabel(num); dot.setFixedSize(24,24); dot.setAlignment(Qt.AlignmentFlag.AlignCenter)
        dot.setFont(QFont('Rubik', 12, QFont.Weight.Bold))
        if active:
            dot.setStyleSheet(f'background:{PRIMARY}; color:white; border-radius:12px;')
            chip.setStyleSheet(f'background:#fff; border:1.5px solid #ecc9bb; border-radius:999px;')
            txt_c = TEXT
        else:
            dot.setStyleSheet(f'background:#e7ddcf; color:{FAINT}; border-radius:12px;')
            chip.setStyleSheet('background:transparent;')
            txt_c = FAINT
        t = QLabel(label); t.setStyleSheet(f'color:{txt_c}; font-size:14px; font-weight:600; background:transparent;')
        ch.addWidget(dot); ch.addWidget(t)
        row.addWidget(chip)
        if i < 2:
            line = QLabel(); line.setFixedSize(24,2); line.setStyleSheet('background:#e0d4c4;')
            row.addWidget(line)
    return w
```

---

## שלב 4 — תיקון `DropZone` ו-`DateRangeCard` (פלטה בלבד, לא מבנה)

### DropZone
כבר קיים ועובד — רק להחליף צבעי מצב:
```python
styles = {
    'empty':  f'background:{GREEN_BG}; border:2px dashed #bfe0cb; border-radius:16px;',
    'filled': f'background:{GREEN_BG}; border:2px solid {GREEN_BD}; border-radius:16px;',
    'hover':  f'background:#e3f3e8; border:2px dashed {SUCCESS}; border-radius:16px;',
}
```
`self.setMinimumHeight(150)`. צבע שם הקובץ `self._file` → `color:{GREEN_TX}`.

### DateRangeCard
- ה-`ToggleSwitch.paintEvent` — צבע כשמופעל: `SUCCESS` (ירוק) במקום `ACCENT`.
  `QColor(SUCCESS if self.isChecked() else '#d8cdbd')`.
- גודל 48×27 (מעגל 21px).
- רקע כרטיס `CARD`, מסגרת `{BORDER}`.
- תוויות: `'(לא חובה)'` ל-"מ:"/"עד:".

---

## שלב 5 — צבעים מקושטים ישנים (חשוב!)

חפש והחלף כל מקום (כל מקום שעדיין משתמש בפלטה הישנה):

**`StyledCalendar.paintCell`**: כל צבע ישן → `{PRIMARY_SOFT}`/`{PRIMARY}`,
hover → `#efe7db`. כפתורי חודש קדימה/אחורה → `{PRIMARY}`/`{PRIMARY_H}`.

**`ResultsCard`** (אם קיים כ-widget נפרד, לא נדרש לשימוש בו — ראה שלב 6). אם משאירים
כ-fallback: רקעים ומסגרות → `{GREEN_BG}`/`{GREEN_BD}`, טקסט → `{GREEN_TX}`, כפתור פתיחה →
`{SUCCESS}`/hover `{SUCCESS_H}`.

**כפתורי "ביטול"/"מחק"** אדומים — מותר להשאיר; לא נדרש שינוי.

---

## שלב 6 — מסך פערים (`_build_preview_screen`) — המתסף המרכזי

**המתסף המרכזי.** מציג את ה-`diffs` מתוך האפליקציה. לא תלוי בקובץ Excel שנפתח.

### 6א. העברת נתונים מ-Worker (שינוי מינימלי במבנה הפלט)
ל-`Worker.finished` כרגע מועבר רק ספירות. **הוסף** העברת רשימת ה-diffs עצמה כדי שהתצוגה
תוכל להציג אותם (לא לגעת בלוגיקה של `build_excel.py` — רק בעטיפת ה-emit):
```python
# בראש Worker:
finished = pyqtSignal(object)   # dict עם כל נתוני התוצאה
# בסוף run(), במקום ה-emit הישן:
self.finished.emit({
    'output': self.output, 'drange': drange,
    'diffs': diffs, 'empty_sessions': empty_sessions, 'missing_darush': missing_darush,
    'math': math_count, 'eng': eng_count, 'mark': mark_count, 'warnings': warnings_count,
})
```
`MainWindow._on_worker_finished(res)`: שומר `self._last = res`, קורא
`self._populate_preview(res)` ו-`self._populate_dashboard(res)`, ואז `self._go(1)`
(עובר למסך הפערים ומאכלס אותו).

> מבנה כל `diff` (מתוך `run_comparison`, לא לשנות): יש בו `subject`, `date` (datetime),
> `type` (למשל `'לסמן באדום'`), ופרטי מתרגל/שעה/תלמיד. בדוק פרט מדויק ב-`print(diffs[0])`
> לפני שבונים את מיפוי התצוגה. **אין להניח מבנה — יש להשתמש במה שקיים בפועל.**

### 6ב. פריסת המסך
מבנה (כולם עם רקע `CONTENT_BG`, כרטיסים כולם עם `border:1.5px solid {BORDER}; border-radius:14px`):
1. **שורת ראש**: כותרת "הפערים שצריך לתקן" (Rubik 24/700) + תת "{drange} · נמצאו N פערים".
   מצד שלושה כפתורים: "📤 שיתוף" ו-"📄 ייצוא PDF" (לבן, מסגרת `{BORDER}`, טקסט `{MUTED}`),
   ו-"📂 פתח ב-Excel" (רקע `{SUCCESS}`, טקסט `#1f5b39`) — מחובר ל-`subprocess.run(['open', res['output']])`.
2. **3 כרטיסי סיכום** (`QHBoxLayout`, רוחב שווה): "תלמידים להוסיף"/"להסיר"/"ממתינים לסימון".
   בנה עם helper `_stat_card(number, label, bg, bd, tx)`; מספר Rubik 24/700.
3. **מנר אזהרות** (אם `empty_sessions+missing_darush`): רקע `{AMBER_BG}`, מסגרת `{AMBER_BD}`,
   כותרת "⚠️ שימו לב — N דברים לבדוק", שורה לכל פריט: **מתרגל · תאריך** (`{AMBER_TX}`) + הסבר.
4. **סרגל סינונים** (`QFrame` לבן): צ'יפים לפי מקצוע (כל/מתמטיקה/אנגלית), צ'יפים לפי סניף (נקודת צבע
   מ-`BRANCH_COLORS_UI`), תיבת חיפוש `QLineEdit` ("חיפוש תלמיד / מתרגל…"). מסנן מסנן
   **רק את התצוגה** — פועל על `self._last['diffs']` ומרנדר מחדש ב-`_render_gap_cards`.
5. **כרטיסי פער** בתוך `QVBoxLayout` (`self._gaps_container`). כל כרטיס — ראה שלב 6ג.
6. **מצב ריק**: כשמסנון תוצאות מסנן הכל — 🔍 + "לא נמצאו פערים שתואמים לסינון הזה".

### 6ג. כרטיס פער בודד + "סמן כטופל"
```python
def _gap_card(self, g, idx) -> QFrame:
    card = QFrame()
    handled = idx in self._handled
    card.setStyleSheet(f"QFrame{{background:#fff;border:1.5px solid {BORDER};border-radius:14px;}}")
    outer = QVBoxLayout(card); outer.setContentsMargins(18,16,18,16); outer.setSpacing(12)

    top = QHBoxLayout(); top.setSpacing(12)
    dt = QLabel(f"{g_date} · {g_time}"); dt.setFont(QFont('Rubik',13,QFont.Weight.Bold))
    dt.setStyleSheet(f'color:{TEXT};background:transparent;')
    tutor = QLabel(g_tutor); tutor.setStyleSheet(f'color:{MUTED};font-size:14px;font-weight:600;background:transparent;')
    bc = BRANCH_COLORS_UI.get(g_branch, '#e7ddcf')
    branch = QLabel(f'  {g_branch}'); branch.setStyleSheet(
        f'background:{bc}55; color:{MUTED}; border-radius:7px; padding:3px 10px; font-size:13px; font-weight:600;')
    is_math = g_subject=='מתמטיקה'
    subj = QLabel(g_subject); subj.setStyleSheet(
        f"background:{MATH_BG if is_math else ENG_BG}; color:{MATH_TX if is_math else ENG_TX};"
        f"border-radius:7px; padding:3px 10px; font-size:12px; font-weight:700;")
    handled_btn = QPushButton('✓ טופל' if handled else 'סמן כטופל')
    handled_btn.setCursor(Qt.CursorShape.PointingHandCursor)
    handled_btn.setStyleSheet(
        (f"QPushButton{{background:#dcefe2;color:{GREEN_TX};border:1.5px solid {GREEN_BD};"
         if handled else
         f"QPushButton{{background:#fff;color:#8a6a4f;border:1.5px solid {BORDER};")
        + "border-radius:9px;padding:7px 14px;font-size:13px;font-weight:700;}}")
    handled_btn.clicked.connect(lambda _,i=idx: self._toggle_handled(i))
    top.addWidget(dt); top.addWidget(_dotsep()); top.addWidget(tutor)
    top.addWidget(branch); top.addWidget(subj); top.addStretch(); top.addWidget(handled_btn)
    outer.addLayout(top)

    # שורת תלמידים: "להוסיף:" pills עם אימוג'י נוכחות, "להסיר:" pills עם קו חוצה
    # אימוג'י: 🟢 הגיע / 🔴 לא הגיע / ⬜ לא סומן — צבע רקע לפי סטטוס:
    #   הגיע: bg #e9f6ee tx #3d8a5d | לא הגיע: bg #fbeeea tx #c0573f | לא סומן: bg #fdf6ea tx #b07d2f
    outer.addLayout(self._student_pills(g))
    if handled:
        eff = QGraphicsOpacityEffect(card); eff.setOpacity(0.5); card.setGraphicsEffect(eff)
    return card

def _toggle_handled(self, idx):
    self._handled ^= {idx}          # self._handled: set (UI בלבד, לא נוגע ב-Excel)
    self._render_gap_cards()
```
`_handled = set()` מאותחל ב-`__init__`. "סמן כטופל" הוא **מצב UI קליינטי בלבד** — לא נוגע בקובץ.

---

## שלב 7 — מסך סיכום (`_build_dashboard_screen`)

מחושב מ-`self._last['diffs']`.
- כותרת "סיכום מהיר" + תת טווח.
- **4 כרטיסי סה"כ** (סך פערים / להוסיף / להסיר / אזהרות): helper `_stat_card`, מספר Rubik 32/700.
- **"פערים לפי סניף"**: לכל סניף בר מפוגם — `QLabel` שם (רוחב 74) + מסגרת
  (`QFrame` רקע `#f3ece1` רדיוס 7) + מילוי (`QFrame` צבע סניף, רוחב מוגדר יחסי `count/max`) + מספר.
  מסודר יורד.
- **"מפל מקצוע"**: **בר אחד מפוצל** — `QHBoxLayout` בתוך רכיב אחד `QFrame` רדיוס 8 גובה 16:
  בלוק סגול `MATH_BAR` (stretch=math_count) + בלוק טורקיז `ENG_BAR` (stretch=eng_count),
  ותחתית מקרא.
- **"נוכחות (במוספים)"**: 3 שורות — הגיעו `#7cc598` / לא הגיעו `#e09a86` / לא סומנו `#e6c486`.
- **"פערים לפי מתרגל"**: כרטיסייות קטנות (שם + מספר טרקוטה Rubik 22/700), `QHBoxLayout` wrap.

> חישוב הספירות: `Counter(d['subject'] for d in diffs)`, ולפי סניף/מתרגל בהתאם למפתחות
> שקיימים בפועל ב-`diffs[0]`. אין להמציא שדות שלא קיימים בפועל בנתונים.

---

## שלב 8 — היסטוריה (`_build_history_screen`)

מחליף את `HistoryDialog` הקיים ב**מסך מובנה** (מותאם ממקור נתונים: `_load_run_history`,
`QSettings 'run_history'`). שמור על `HistoryDialog` או פרק אותו ל-`_make_card` helper משותפת.
- כותרת "היסטוריית ריצות" + תת "כל הדוחות שיצרת נשמרים כאן…".
- כרטיס ריצה: אימוג'י 📁 ברקע `{PRIMARY_SOFT}` (44×44, רדיוס 12) · "N פערים"
  (Rubik 16/700, `QLabel` עם `setWordWrap(False)`) · תג "לסמן: N" (`{AMBER_SOFT}`/`{AMBER_TX2}`) ·
  תג "⚠️ N" (`{AMBER_BG}`/`{AMBER_TX}`) · שורת טווח תאריכים: מלא · ותאריך ריצה (`{FAINT}`).
  מקצה 📄→📁 (38×38, `#f7f2eb`/מסגרת `#e7ddcf`) — פותח `subprocess.run(['open', p])` קיים.
- **אין מסגרת** סביב כותרת מעל הרשימה.

---

## שלב 9 — הגדרות (`_build_config_screen`)

תצוגה של ערכי קונפיג פני. **read-only מספיק כמשמו ראשוני.**
- כותרת "הגדרות התצוגה" + תת.
- **מנר ירוק**: `QFrame` רקע `{GREEN_BG}`, מסגרת `{GREEN_BD}`, רדיוס 11, 🔒 +
  "השינויים כאן משפיעים רק על **המראה** של הדוח — לוגיקת ההשוואה נשארת מדויקת כמו שהיא."
- **"סניפים וצבעים"** (`QLabel` כותרת, ללא מסגרת): שורה לכל סניף מ-`BRANCH_COLORS_UI` —
  משבצת צבע 30×30 (רדיוס 9) · שם · hex (LTR, `{FAINT}`) · ✏. כפתור "+ הוסף סניף"
  (`{PRIMARY_SOFT}`/`{PRIMARY_H}`).
- **שני כרטיסי מתרגלים** — "מתרגלי מתמטיקה" (תגי `{MATH_BG}`/`{MATH_TX}`) ו-"מתרגלי אנגלית"
  (`{ENG_BG}`/`{ENG_TX}`). מקור: `MATH_TUTORS`/`ENG_TUTORS` מ-`build_excel.py`
  (import בלבד: `from build_excel import MATH_TUTORS, ENG_TUTORS`). לא נדרש שינוי — תצוגה
  "+ הוסף" קוסמטית (לא פעילה משמעו ראשוני).

---

## שלב 10 — ניקוי סופי

- מחק/הסתר את קוד הכותרת המנוסחת עבר (`header`) מתוך `ResultsCard`/`_build_ui`
  (מוחלף במסך פערים). אם `ResultsCard` אינו בשימוש עוד — אפשר להשאיר מוגדר, לא נדרש למחוק.
- `HistoryDialog` — אם הוחלף במסך מובנה, לא נדרש פתיחת חלון מוקפץ נוסף; אם נשאר תלוי-החלטה —
  תעדיף להשאיר גם וגם (מסך + כפתור פתיחה מוקפצת).
- שמור את מצב הניווט הפעיל: `self._settings.setValue('screen', idx)` ב-`_go`, ומשוחזר ב-init.
- ודא שכל `QLabel` שפועל מעל רקע צבעוני מוגדר `background:transparent;` (מונע ריבוע לבן מכוער).
- הרץ, בדוק כל מסך-מסך, השווה מול `README.md`/צבעים.

## סדר עבודה מומלץ
0 פלטה → 1 helper → 2 מבנה sidebar/stack → 3+4 בית → 6 פערים → 7 סיכום →
8 היסטוריה → 9 הגדרות → 10 ניקוי. תעדוף כה: פלטה + מבנה תואמים לחלוטין.
