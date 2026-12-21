"""Silvius Time Tracker.

Entry model:
  * one Date field for the whole entry (defaults to today)
  * one HH:MM field each for Start and End; accepts 937 / 9:37 / 09.37 and
    normalises to HH:MM when you leave the field
  * Up/Down = +/-1 minute, Shift+Up/Down = +/-15 minutes, mouse wheel too
  * an End time earlier than Start means next day (shown as a "+1 day" badge)
  * large live duration: normal text when valid, red with a reason when
    invalid or longer than 16 hours
  * End = Start + presets (15m to 2h in 15-minute steps)

Every timestamp is normalised to YYYY-MM-DD HH:MM before it is written to
time_tracking.xlsx or copied into the next entry's Start field.
"""
import os
import re
import tkinter as tk
from datetime import date, datetime, time, timedelta
from tkinter import messagebox, ttk
from tkinter import font as tkfont

import sv_ttk
from openpyxl import Workbook, load_workbook

TIMESTAMP_FORMAT = "%Y-%m-%d %H:%M"
TIME_FORMAT = "%H:%M"
DATE_FORMATS = ("%Y-%m-%d", "%d/%m/%Y", "%d.%m.%Y")
INPUT_FORMATS = (
    "%Y-%m-%d %H:%M",
    "%Y-%m-%d %H:%M:%S",
    "%Y-%m-%dT%H:%M",
    "%Y-%m-%dT%H:%M:%S",
    "%d/%m/%Y %H:%M",
    "%d.%m.%Y %H:%M",
)
TIME_TEXT_RE = re.compile(r"^(\d{1,2})[:.](\d{1,2})$")

APP_DIR = os.path.dirname(os.path.abspath(__file__))
ASSETS_DIR = os.path.join(APP_DIR, "assets")
ICON_ICO = os.path.join(ASSETS_DIR, "time_tracker.ico")
ICON_PNG = os.path.join(ASSETS_DIR, "time_tracker.png")

UI_FONT = "Segoe UI"
FONT_DURATION = (UI_FONT, 20, "bold")

# Monospace family for time values: Cascadia Mono where installed, else Consolas.
MONO_FONT = "Consolas"
MONO_FONT_CANDIDATES = ("Cascadia Mono", "Consolas")
RECENT_TASK_LIMIT = 44  # characters shown in the recent-entries task column

# tk.Text is not a ttk widget and sv-ttk's tk_setPalette resets its colours on
# the first idle cycle, so they are re-applied explicitly after the theme settles.
TASK_TEXT_COLORS = {
    "background": "#ffffff",
    "foreground": "#1a1a1a",
    "insertbackground": "#1a1a1a",
    "selectbackground": "#005fb8",
    "selectforeground": "#ffffff",
    "highlightbackground": "#8f8f8f",
    "highlightcolor": "#005fb8",
}

SUCCESS_COLOR = "#2e7d32"
ERROR_COLOR = "#c62828"
WARN_COLOR = "#e65100"
INFO_COLOR = "#37474f"
MUTED_COLOR = "#555555"
TEXT_COLOR = "#222222"

# Entries longer than this turn red and ask for confirmation when logged.
LONG_ENTRY_LIMIT = timedelta(hours=16)

# End = Start + presets, in the order shown (also bound to Ctrl+1 ... Ctrl+8).
END_PRESETS = (
    ("15m", 15),
    ("30m", 30),
    ("45m", 45),
    ("1h", 60),
    ("1h15m", 75),
    ("1h30m", 90),
    ("1h45m", 105),
    ("2h", 120),
)


def parse_date_text(value):
    """Parse a typed date (YYYY-MM-DD, DD/MM/YYYY, DD.MM.YYYY) -> date or None."""
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = str(value or "").strip()
    if not text:
        return None
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    return None


def parse_timestamp(value):
    """Parse a stored cell or typed timestamp -> datetime (minutes) or None.

    Handles the hand-typed quirks already present in the workbook, e.g.
    '2025-10-29 8:07' (unpadded hour) and real Excel datetime cells.
    """
    if isinstance(value, datetime):
        return value.replace(second=0, microsecond=0)
    if isinstance(value, date):
        return datetime(value.year, value.month, value.day)
    text = str(value or "").strip()
    if not text:
        return None
    for fmt in INPUT_FORMATS:
        try:
            return datetime.strptime(text, fmt).replace(second=0, microsecond=0)
        except ValueError:
            continue
    parsed_date = parse_date_text(text)
    if parsed_date is not None:
        return datetime(parsed_date.year, parsed_date.month, parsed_date.day)
    return None


def parse_time_text(value):
    """Parse 'HH:MM', 'H:MM', 'HH.MM' or digits ('937', '1430', '9').

    Returns (hour, minute) or None.
    """
    text = str(value or "").strip()
    if not text:
        return None
    match = TIME_TEXT_RE.match(text)
    if match:
        hour, minute = int(match.group(1)), int(match.group(2))
    elif text.isdigit() and 1 <= len(text) <= 4:
        if len(text) <= 2:
            hour, minute = int(text), 0
        elif len(text) == 3:
            hour, minute = int(text[0]), int(text[1:])
        else:
            hour, minute = int(text[:2]), int(text[2:])
    else:
        return None
    if 0 <= hour <= 23 and 0 <= minute <= 59:
        return hour, minute
    return None


def format_time(hour, minute):
    """Zero-padded 24h time for the HH:MM fields."""
    return f"{hour:02d}:{minute:02d}"


def format_timestamp(moment):
    """Normalised storage format, e.g. '2025-11-03 09:07'."""
    return moment.strftime(TIMESTAMP_FORMAT)


def format_duration(delta):
    """Human friendly duration, e.g. '1h 15m', '2d 3h 05m', '-25m'."""
    total_minutes = int(delta.total_seconds() / 60)
    sign = "-" if total_minutes < 0 else ""
    total_minutes = abs(total_minutes)
    days, remainder = divmod(total_minutes, 24 * 60)
    hours, minutes = divmod(remainder, 60)
    if days:
        return f"{sign}{days}d {hours}h {minutes:02d}m"
    if hours:
        return f"{sign}{hours}h {minutes:02d}m"
    return f"{sign}{minutes}m"

def enable_dpi_awareness():
    """Ask Windows for system-DPI awareness before Tk creates any windows."""
    if os.name != "nt":
        return
    try:
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        try:
            import ctypes
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


def enable_windows_app_id():
    """Give the process its own taskbar identity instead of pythonw.exe's."""
    if os.name != "nt":
        return
    try:
        import ctypes
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("Linkoid01.TimeTrack")
    except Exception:
        pass


def configure_fonts(root):
    """Use Segoe UI for ttk widgets, dialogs and menus."""
    for name, size, weight in (
        ("TkDefaultFont", 10, "normal"),
        ("TkTextFont", 10, "normal"),
        ("TkMenuFont", 10, "normal"),
        ("TkHeadingFont", 10, "bold"),
        ("TkCaptionFont", 11, "bold"),
        ("TkSmallCaptionFont", 9, "normal"),
        ("TkIconFont", 10, "normal"),
        ("TkTooltipFont", 9, "normal"),
    ):
        try:
            tkfont.nametofont(name).configure(family=UI_FONT, size=size, weight=weight)
        except tk.TclError:
            pass


def choose_mono_font(root):
    """Prefer Cascadia Mono, falling back to Consolas."""
    families = set(tkfont.families(root))
    for candidate in MONO_FONT_CANDIDATES:
        if candidate in families:
            return candidate
    return "Consolas"


def apply_theme(root):
    """Apply sv-ttk's Windows 11 (Sun Valley) light theme and app styles."""
    global MONO_FONT
    MONO_FONT = choose_mono_font(root)
    sv_ttk.set_theme("light")
    configure_fonts(root)
    style = ttk.Style(root)
    # Large variant of the accent button for the primary "Log Time" action.
    style.layout("BigAccent.TButton", style.layout("Accent.TButton"))
    style.configure("BigAccent.TButton", font=(UI_FONT, 12, "bold"))
    # Section titles.
    style.configure("TLabelframe.Label", font=(UI_FONT, 10, "bold"))
    # Recent-entries table: mono Start/End columns, normal task column.
    style.configure("RecentHeader.TLabel", font=(UI_FONT, 9, "bold"))
    style.configure("RecentHeaderTime.TLabel", font=(MONO_FONT, 9, "bold"))
    style.configure("RecentTime.TLabel", font=(MONO_FONT, 9))
    style.configure("RecentTask.TLabel", font=(UI_FONT, 9))
    # Small "+1 day" pill next to the End time.
    style.configure("Badge.TLabel", background="#ffe0b2", foreground="#8a4b00",
                    font=(UI_FONT, 9, "bold"), padding=(6, 1))


def apply_window_icon(root):
    """Use the custom clock icon in the title bar and on the Windows taskbar."""
    # On Windows the ICO must be the only icon call: adding iconphoto there
    # replaces the taskbar icon with the Python interpreter's icon.
    if os.name == "nt" and os.path.exists(ICON_ICO):
        try:
            root.iconbitmap(default=ICON_ICO)
            return
        except Exception:
            pass
    if os.path.exists(ICON_PNG):
        try:
            image = tk.PhotoImage(file=ICON_PNG)
            root.iconphoto(True, image)
            root.icon_image = image  # keep a reference
        except Exception:
            pass


class TimeTrackerApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Silvius Time Tracker")
        self.root.geometry("520x470")
        self.root.minsize(500, 460)
        apply_window_icon(root)
        apply_theme(root)

        # Keep the original relative path; TimeTracker.bat starts us in this folder.
        self.excel_file = r".\time_tracking.xlsx"
        self.init_excel()

        # Previous end time: normalised and parsed (never a raw str() of a cell).
        self.last_end_dt = self.get_last_end_datetime()
        self.recent_dates = self.load_recent_dates()
        initial_start = self.last_end_dt or datetime.now().replace(second=0, microsecond=0)
        self._badge_visible = False
        self._hint_visible = False

        self._build_ui(initial_start)
        self._attach_traces()
        self._bind_shortcuts()
        self.root.update_idletasks()
        self._style_task_text()
        self.task_text.bind("<Map>", self._style_task_text, add="+")
        self.root.bind_all("<<ThemeChanged>>", self._style_task_text, add="+")
        self.update_duration()
        self.refresh_recent_entries()

    # ------------------------------------------------------------- Excel I/O
    def init_excel(self):
        """Initialize Excel file if it doesn't exist"""
        if not os.path.exists(self.excel_file):
            wb = Workbook()
            ws = wb.active
            ws.title = "Time Log"
            ws.append(["Start Time", "End Time", "What is done?"])
            wb.save(self.excel_file)

    def get_last_end_datetime(self):
        """Return the last End Time in the workbook as a datetime, or None."""
        try:
            wb = load_workbook(self.excel_file)
            ws = wb.active
            last = None
            for row in ws.iter_rows(min_row=2, max_col=2, values_only=True):
                if len(row) >= 2 and row[1] not in (None, ""):
                    parsed = parse_timestamp(row[1])
                    if parsed is not None:
                        last = parsed
            return last
        except Exception:
            return None

    def get_last_end_time(self):
        """Get the last end time from Excel, normalised to YYYY-MM-DD HH:MM."""
        last = self.get_last_end_datetime()
        if last is not None:
            return format_timestamp(last)
        return datetime.now().strftime(TIMESTAMP_FORMAT)

    def load_recent_dates(self):
        """Unique dates already present in the log, newest first, plus today."""
        dates = {date.today()}
        try:
            wb = load_workbook(self.excel_file)
            ws = wb.active
            for row in ws.iter_rows(min_row=2, max_col=2, values_only=True):
                for value in row:
                    parsed = parse_timestamp(value)
                    if parsed is not None:
                        dates.add(parsed.date())
        except Exception:
            pass
        return [d.strftime("%Y-%m-%d") for d in sorted(dates, reverse=True)]

    def refresh_date_choices(self):
        self.recent_dates = self.load_recent_dates()
        self.date_box.config(values=self.recent_dates)

    def load_recent_entries(self, limit=5):
        """Return up to `limit` latest log rows as (start, end, task) text."""
        entries = []
        try:
            wb = load_workbook(self.excel_file, read_only=True)
            ws = wb.active
            for row in ws.iter_rows(min_row=2, max_col=3, values_only=True):
                row = tuple(row) if row is not None else ()
                if not row or all(value in (None, "") for value in row):
                    continue
                start_val = row[0] if len(row) > 0 else None
                end_val = row[1] if len(row) > 1 else None
                task_val = row[2] if len(row) > 2 else None
                start_dt = parse_timestamp(start_val)
                end_dt = parse_timestamp(end_val)
                start_text = format_timestamp(start_dt) if start_dt else str(start_val or "")
                end_text = format_timestamp(end_dt) if end_dt else str(end_val or "")
                task_text = str(task_val or "").replace("\n", " ").strip()
                entries.append((start_text, end_text, task_text))
            wb.close()
        except Exception:
            return None
        return entries[-limit:]

    def refresh_recent_entries(self):
        """Reload the last 5 entries into the bottom table."""
        if not hasattr(self, "recent_rows"):
            return
        entries = self.load_recent_entries(5)
        if entries is None:
            return  # keep whatever is already shown if the workbook is unreadable
        for index, (start_label, end_label, task_label) in enumerate(self.recent_rows):
            if index < len(entries):
                start_text, end_text, task_text = entries[index]
                if len(task_text) > RECENT_TASK_LIMIT:
                    task_text = task_text[:RECENT_TASK_LIMIT - 1] + "…"
                start_label.config(text=start_text)
                end_label.config(text=end_text)
                task_label.config(text=task_text)
            else:
                start_label.config(text="")
                end_label.config(text="")
                task_label.config(text="")

    def _style_task_text(self, *_args):
        """Keep the task box visibly bordered after sv-ttk applies its palette."""
        if hasattr(self, "task_text"):
            self.task_text.configure(**TASK_TEXT_COLORS)

    def _show_hint(self, text, color=WARN_COLOR):
        """Show the reason line under the duration only when there is a reason."""
        if text:
            self.hint_label.config(text=text, foreground=color)
            if not self._hint_visible:
                self.hint_label.pack(fill="x", pady=(1, 0))
                self._hint_visible = True
        elif self._hint_visible:
            self.hint_label.pack_forget()
            self._hint_visible = False

    def _task_tab_to_log(self, _event=None):
        """Tab from the task box moves to Log Time instead of inserting a tab."""
        self.log_button.focus_set()
        return "break"

    def _task_tab_to_end(self, _event=None):
        """Shift+Tab from the task box returns to the End time field."""
        self.end_time_entry.focus_set()
        return "break"

    def show_shortcuts(self):
        """Full shortcut and time-format reference (kept off the main window)."""
        messagebox.showinfo(
            "Shortcuts",
            "Ctrl+Enter            Log Time\n"
            "Ctrl+O                Open Excel\n"
            "F5                    End = Now\n"
            "F6                    Start = Now\n"
            "Ctrl+1 … Ctrl+8       End = Start + 15m … 2h (left to right)\n"
            "Alt+← / Alt+T / Alt+→  Entry date −1 day / Today / +1 day\n"
            "↑ / ↓                 Focused time ±1 minute\n"
            "Shift+↑ / Shift+↓     Focused time ±15 minutes\n"
            "Mouse wheel           Focused time ±1 minute (±15 with Shift)\n"
            "Tab                   Start → End → What is done? → Log Time\n\n"
            "Time input: 937 · 9:37 · 09.37 → HH:MM\n"
            "An End time earlier than Start means next day (+1 day badge).")

    # ------------------------------------------------------------------- UI
    def _build_ui(self, initial_start):
        self.date_var = tk.StringVar(value=date.today().strftime("%Y-%m-%d"))
        self.start_time_var = tk.StringVar(value=initial_start.strftime(TIME_FORMAT))
        self.end_time_var = tk.StringVar(value="")

        main = ttk.Frame(self.root, padding=(12, 8))
        main.pack(fill="both", expand=True)

        # Date + times + presets (flat section, no label-frame chrome)
        entry_frame = ttk.Frame(main)
        entry_frame.pack(fill="x", pady=(0, 6))

        date_row = ttk.Frame(entry_frame)
        date_row.pack(fill="x")
        ttk.Label(date_row, text="Date:", width=6, anchor="w").pack(side=tk.LEFT)
        self.date_box = ttk.Combobox(date_row, textvariable=self.date_var,
                                     values=self.recent_dates, width=12,
                                     font=(UI_FONT, 10), takefocus=False)
        self.date_box.pack(side=tk.LEFT, padx=(4, 4))
        ttk.Button(date_row, text="◀", width=2, takefocus=False,
                   command=lambda: self.step_date(self.date_var, -1)).pack(side=tk.LEFT)
        ttk.Button(date_row, text="Today", style="Accent.TButton", takefocus=False,
                   command=lambda: self.set_date_today(self.date_var)).pack(side=tk.LEFT, padx=4)
        ttk.Button(date_row, text="▶", width=2, takefocus=False,
                   command=lambda: self.step_date(self.date_var, 1)).pack(side=tk.LEFT)

        # Start time
        start_row = ttk.Frame(entry_frame)
        start_row.pack(fill="x", pady=(6, 0))
        ttk.Label(start_row, text="Start:", width=6, anchor="w").pack(side=tk.LEFT)
        self.start_time_entry = self._make_time_field(start_row, self.start_time_var)
        self.start_time_entry.pack(side=tk.LEFT, padx=(4, 8))
        ttk.Button(start_row, text="Now (F6)", style="Accent.TButton", takefocus=False,
                   command=lambda: self.set_now("start")).pack(side=tk.LEFT)

        # End time (earlier than Start = next day, shown by the badge)
        end_row = ttk.Frame(entry_frame)
        end_row.pack(fill="x", pady=(6, 0))
        ttk.Label(end_row, text="End:", width=6, anchor="w").pack(side=tk.LEFT)
        self.end_time_entry = self._make_time_field(end_row, self.end_time_var)
        self.end_time_entry.pack(side=tk.LEFT, padx=(4, 8))
        ttk.Button(end_row, text="Now (F5)", style="Accent.TButton", takefocus=False,
                   command=lambda: self.set_now("end")).pack(side=tk.LEFT)
        self.next_day_badge = ttk.Label(end_row, text="+1 day", style="Badge.TLabel")

        chips_row = ttk.Frame(entry_frame)
        chips_row.pack(fill="x", pady=(6, 0))
        ttk.Label(chips_row, text="Start +", foreground=MUTED_COLOR,
                  font=(UI_FONT, 8)).pack(side=tk.LEFT, padx=(0, 4))
        for label, minutes in END_PRESETS:
            ttk.Button(chips_row, text=label, padding=(6, 1), takefocus=False,
                       command=lambda m=minutes: self.apply_end_offset(m)).pack(side=tk.LEFT, padx=(3, 0))

        # One feedback line: duration + status; reason appears below only when needed
        feedback = ttk.Frame(main)
        feedback.pack(fill="x", pady=(0, 2))
        feedback_row = ttk.Frame(feedback)
        feedback_row.pack(fill="x")
        ttk.Label(feedback_row, text="Duration", foreground=MUTED_COLOR,
                  font=(UI_FONT, 9)).pack(side=tk.LEFT, anchor="s", pady=(0, 4), padx=(0, 8))
        self.duration_label = ttk.Label(feedback_row, text="—", font=FONT_DURATION,
                                        foreground=MUTED_COLOR, anchor="w")
        self.duration_label.pack(side=tk.LEFT)
        self.status_label = ttk.Label(feedback_row, text="", font=(UI_FONT, 10, "bold"),
                                      foreground=SUCCESS_COLOR, wraplength=300,
                                      justify="left", anchor="w")
        self.status_label.pack(side=tk.LEFT, padx=(12, 0), anchor="s", pady=(0, 3))
        self.hint_label = ttk.Label(feedback, text="", font=(UI_FONT, 9),
                                    foreground=WARN_COLOR, anchor="w", justify="left",
                                    wraplength=480)
        self._hint_visible = False

        # Task description: label sits inline so it costs no extra row
        task_row = ttk.Frame(main)
        task_row.pack(fill="x", pady=(4, 0))
        self.task_label = ttk.Label(task_row, text="What is done?", font=(UI_FONT, 10),
                                    foreground=MUTED_COLOR, anchor="nw")
        self.task_label.pack(side=tk.LEFT, anchor="n", padx=(0, 8), pady=(4, 0))
        self.task_text = tk.Text(task_row, font=(UI_FONT, 10), height=3, width=30,
                                 wrap=tk.WORD, relief="flat", bd=0,
                                 highlightthickness=2, padx=6, pady=4,
                                 **TASK_TEXT_COLORS)
        self.task_text.pack(side=tk.LEFT, fill="x", expand=True)
        self.task_text.bind("<Tab>", self._task_tab_to_log)
        self.task_text.bind("<Shift-Tab>", self._task_tab_to_end)
        self.task_text.bind("<ISO_Left_Tab>", self._task_tab_to_end)

        # Buttons: Log Time is the only large coloured button
        button_frame = ttk.Frame(main)
        button_frame.pack(pady=(6, 2))
        self.log_button = ttk.Button(button_frame, text="Log Time (Ctrl+Enter)",
                                     style="BigAccent.TButton", padding=(16, 5),
                                     command=self.log_time)
        self.log_button.pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(button_frame, text="Open Excel (Ctrl+O)", takefocus=False,
                   command=self.open_excel).pack(side=tk.LEFT)

        # Last 5 rows already saved (compact rows, mono Start/End)
        recent_frame = ttk.LabelFrame(main, text=" Recent entries (last 5) ", padding=(6, 2))
        recent_frame.pack(fill="x", pady=(4, 2))
        table = ttk.Frame(recent_frame)
        table.pack(fill="x")
        table.grid_columnconfigure(0, minsize=115, weight=0)
        table.grid_columnconfigure(1, minsize=115, weight=0)
        table.grid_columnconfigure(2, weight=1)
        self.recent_rows = []
        for grid_row in range(5):
            start_label = ttk.Label(table, text="", style="RecentTime.TLabel", anchor="w")
            end_label = ttk.Label(table, text="", style="RecentTime.TLabel", anchor="w")
            task_label = ttk.Label(table, text="", style="RecentTask.TLabel", anchor="w")
            start_label.grid(row=grid_row, column=0, sticky="w")
            end_label.grid(row=grid_row, column=1, sticky="w")
            task_label.grid(row=grid_row, column=2, sticky="ew")
            self.recent_rows.append((start_label, end_label, task_label))

        # One-line shortcut hint + full reference in a popup
        footer = ttk.Frame(main)
        footer.pack(fill="x")
        self.shortcuts_label = ttk.Label(
            footer,
            text="Ctrl+Enter Log · Ctrl+O Excel · F5 End Now · F6 Start Now · Ctrl+1…8 presets",
            font=(UI_FONT, 8), foreground=MUTED_COLOR)
        self.shortcuts_label.pack(side=tk.LEFT)
        self.help_link = ttk.Label(footer, text="? Shortcuts", font=(UI_FONT, 9, "bold"),
                                   foreground="#005fb8", cursor="hand2")
        self.help_link.pack(side=tk.RIGHT, padx=(8, 0))
        self.help_link.bind("<Button-1>", lambda _event: self.show_shortcuts())

    # ------------------------------------------------------------ time input
    def _make_time_field(self, parent, var):
        """One HH:MM entry: accepts 937 / 9:37 / 09.37 and normalises on focus-out."""
        entry = ttk.Entry(parent, textvariable=var, width=6, font=(MONO_FONT, 12),
                          justify="center")
        entry.bind("<FocusOut>", lambda _event: self._normalize_time_field(var))
        entry.bind("<Up>", lambda _event: self._time_key_step(var, 1))
        entry.bind("<Down>", lambda _event: self._time_key_step(var, -1))
        entry.bind("<Shift-Up>", lambda _event: self._time_key_step(var, 15))
        entry.bind("<Shift-Down>", lambda _event: self._time_key_step(var, -15))
        entry.bind("<MouseWheel>", lambda event: self._time_wheel_step(event, var, 1))
        entry.bind("<Shift-MouseWheel>", lambda event: self._time_wheel_step(event, var, 15))
        entry.bind("<Button-4>", lambda _event: self._time_key_step(var, 1))
        entry.bind("<Button-5>", lambda _event: self._time_key_step(var, -1))
        return entry

    def _normalize_time_field(self, var):
        parsed = parse_time_text(var.get())
        if parsed is not None:
            var.set(format_time(*parsed))

    def _time_key_step(self, var, minutes):
        self._step_time(var, minutes)
        return "break"

    def _time_wheel_step(self, event, var, minutes_per_notch):
        delta = getattr(event, "delta", 0)
        if delta == 0:
            return "break"
        notches = int(delta / 120)
        if notches == 0:
            notches = 1 if delta > 0 else -1
        self._step_time(var, minutes_per_notch * notches)
        return "break"

    def _step_time(self, var, minutes):
        """Change an HH:MM field by +/- minutes, wrapping over midnight."""
        parsed = parse_time_text(var.get())
        if parsed is None:
            total = 0 if minutes > 0 else 24 * 60 - 1
        else:
            total = (parsed[0] * 60 + parsed[1] + minutes) % (24 * 60)
        hour, minute = divmod(total, 60)
        var.set(format_time(hour, minute))

    def _attach_traces(self):
        for var in (self.date_var, self.start_time_var, self.end_time_var):
            var.trace_add("write", self.update_duration)

    def _bind_shortcuts(self):
        """Global keyboard shortcuts; every one is labelled in the GUI."""
        self.root.bind_all("<Control-Return>", self._shortcut_log)
        self.task_text.bind("<Control-Return>", self._shortcut_log)
        self.root.bind_all("<Control-o>", lambda _event: self._run_shortcut(self.open_excel))
        self.root.bind_all("<F5>", lambda _event: self._run_shortcut(lambda: self.set_now("end")))
        self.root.bind_all("<F6>", lambda _event: self._run_shortcut(lambda: self.set_now("start")))
        self.root.bind_all("<Alt-Key-Left>",
                           lambda _event: self._run_shortcut(lambda: self.step_date(self.date_var, -1)))
        self.root.bind_all("<Alt-Key-Right>",
                           lambda _event: self._run_shortcut(lambda: self.step_date(self.date_var, 1)))
        self.root.bind_all("<Alt-Key-t>",
                           lambda _event: self._run_shortcut(lambda: self.set_date_today(self.date_var)))
        for index, (_label, minutes) in enumerate(END_PRESETS, start=1):
            self.root.bind_all(
                f"<Control-Key-{index}>",
                lambda _event, m=minutes: self._run_shortcut(lambda: self.apply_end_offset(m)))

    def _run_shortcut(self, action):
        action()
        return "break"

    def _shortcut_log(self, _event=None):
        self.log_time()
        return "break"

    def _set_badge(self, visible):
        """Show/hide the small '+1 day' badge next to the End time."""
        if visible == self._badge_visible:
            return
        if visible:
            self.next_day_badge.pack(side=tk.LEFT, padx=(10, 0))
        else:
            self.next_day_badge.pack_forget()
        self._badge_visible = visible

    # ----------------------------------------------------- small UI actions
    def step_date(self, date_var, days):
        base = parse_date_text(date_var.get()) or date.today()
        date_var.set((base + timedelta(days=days)).strftime("%Y-%m-%d"))

    def set_date_today(self, date_var):
        date_var.set(date.today().strftime("%Y-%m-%d"))

    def set_now(self, which):
        """Set the entry date to today and Start/End to the current HH:MM."""
        now = datetime.now()
        self.date_var.set(now.strftime("%Y-%m-%d"))
        stamp = now.strftime(TIME_FORMAT)
        if which == "start":
            self.start_time_var.set(stamp)
        else:
            self.end_time_var.set(stamp)

    def apply_end_offset(self, minutes):
        """Set End = Start + minutes (the common 'add a chunk' action)."""
        start_dt, error = self.read_start()
        if error:
            self.set_status(f"Fix Start time first: {error}", ERROR_COLOR)
            return
        end_dt = start_dt + timedelta(minutes=minutes)
        self.end_time_var.set(format_time(end_dt.hour, end_dt.minute))
        self.clear_status()

    # -------------------------------------------------------- reading fields
    def _read_time_field(self, var, label):
        text = var.get().strip()
        if not text:
            if label == "End":
                return None, "Enter an End time."
            return None, f"Enter a {label} time."
        parsed = parse_time_text(text)
        if parsed is None:
            return None, f"The {label} time '{text}' is not valid (use HH:MM, e.g. 09:37)."
        return parsed, None

    def read_start(self):
        day = parse_date_text(self.date_var.get())
        if day is None:
            return None, "Entry date is not valid (use YYYY-MM-DD)."
        start_hm, error = self._read_time_field(self.start_time_var, "Start")
        if error:
            return None, error
        return datetime.combine(day, time(*start_hm)), None

    def read_entry(self):
        """Return (start_dt, end_dt, next_day, error) for the current fields."""
        start_dt, error = self.read_start()
        if error:
            return None, None, False, error
        end_hm, error = self._read_time_field(self.end_time_var, "End")
        if error:
            return None, None, False, error
        start_minutes = start_dt.hour * 60 + start_dt.minute
        end_minutes = end_hm[0] * 60 + end_hm[1]
        next_day = end_minutes < start_minutes
        end_day = start_dt.date() + timedelta(days=1) if next_day else start_dt.date()
        end_dt = datetime.combine(end_day, time(*end_hm))
        return start_dt, end_dt, next_day, None

    def collect_issues(self, start_dt, end_dt, now):
        """Return (errors, warnings, notes) for a candidate entry."""
        errors, warnings, notes = [], [], []
        if end_dt == start_dt:
            errors.append("End time must be after Start time.")
        elif end_dt < start_dt:
            errors.append(f"End time is before Start time ({format_duration(start_dt - end_dt)} earlier).")
        else:
            delta = end_dt - start_dt
            if end_dt > now + timedelta(minutes=2):
                warnings.append(f"End time is in the future ({format_timestamp(end_dt)}).")
            if delta > LONG_ENTRY_LIMIT:
                limit_hours = int(LONG_ENTRY_LIMIT.total_seconds() // 3600)
                warnings.append(
                    f"Entry is longer than {limit_hours} hours ({format_duration(delta)}).")
        previous = self.last_end_dt
        if previous is not None and start_dt < previous:
            overlap = previous - start_dt
            warnings.append(
                f"Start overlaps the previous entry by {format_duration(overlap)} "
                f"(previous ended {format_timestamp(previous)}).")
        elif previous is not None:
            gap = start_dt - previous
            if gap >= timedelta(minutes=1):
                notes.append(
                    f"Gap of {format_duration(gap)} since the previous entry "
                    f"ended at {format_timestamp(previous)}.")
        return errors, warnings, notes

    # ---------------------------------------------------------- live feedback
    def update_duration(self, *_args):
        if not hasattr(self, "duration_label"):
            return

        if parse_date_text(self.date_var.get()) is None:
            self._set_badge(False)
            self.duration_label.config(text="—", foreground=ERROR_COLOR)
            self._show_hint("Entry date is not valid (use YYYY-MM-DD).", ERROR_COLOR)
            return

        start_text = self.start_time_var.get().strip()
        end_text = self.end_time_var.get().strip()

        start_error = end_error = None
        if start_text:
            _parsed, start_error = self._read_time_field(self.start_time_var, "Start")
        if end_text:
            _parsed, end_error = self._read_time_field(self.end_time_var, "End")
        if start_error or end_error:
            self._set_badge(False)
            self.duration_label.config(text="—", foreground=ERROR_COLOR)
            self._show_hint(start_error or end_error, ERROR_COLOR)
            return

        if not start_text or not end_text:
            self._set_badge(False)
            self.duration_label.config(text="—", foreground=MUTED_COLOR)
            self._show_hint("")
            return

        start_dt, end_dt, next_day, error = self.read_entry()
        if error:
            self._set_badge(False)
            self.duration_label.config(text="—", foreground=ERROR_COLOR)
            self._show_hint(error, ERROR_COLOR)
            return

        self._set_badge(next_day)
        delta = end_dt - start_dt
        errors, warnings, _notes = self.collect_issues(
            start_dt, end_dt, datetime.now().replace(second=0, microsecond=0))

        if errors:
            self.duration_label.config(text=format_duration(delta), foreground=ERROR_COLOR)
            self._show_hint(errors[0], ERROR_COLOR)
            return

        if delta > LONG_ENTRY_LIMIT:
            self.duration_label.config(text=format_duration(delta), foreground=ERROR_COLOR)
            long_message = next((w for w in warnings if "longer than" in w), warnings[0])
            self._show_hint(long_message, ERROR_COLOR)
        elif warnings:
            self.duration_label.config(text=format_duration(delta), foreground=WARN_COLOR)
            self._show_hint(warnings[0], WARN_COLOR)
        else:
            self.duration_label.config(text=format_duration(delta), foreground=TEXT_COLOR)
            self._show_hint("")

    def set_status(self, text, color):
        self.status_label.config(text=text, foreground=color)

    def clear_status(self):
        self.status_label.config(text="")

    # -------------------------------------------------------------- logging
    def log_time(self):
        """Validate and append the entry to Excel, normalised to YYYY-MM-DD HH:MM."""
        start_dt, end_dt, _next_day, error = self.read_entry()
        if error:
            self.set_status(error, ERROR_COLOR)
            return
        task = self.task_text.get("1.0", tk.END).strip()
        if not task:
            self.set_status("Describe what is done before logging.", ERROR_COLOR)
            self.task_text.focus_set()
            return

        now = datetime.now().replace(second=0, microsecond=0)
        errors, warnings, notes = self.collect_issues(start_dt, end_dt, now)
        if errors:
            self.set_status(errors[0], ERROR_COLOR)
            return
        if warnings:
            if not messagebox.askokcancel("Check entry", "\n".join(warnings) + "\n\nLog anyway?"):
                self.set_status("Not logged — adjust the entry and try again.", WARN_COLOR)
                return

        start_text = format_timestamp(start_dt)
        end_text = format_timestamp(end_dt)
        try:
            wb = load_workbook(self.excel_file)
            ws = wb.active
            ws.append([start_text, end_text, task])
            wb.save(self.excel_file)
        except PermissionError:
            messagebox.showerror(
                "Could not save",
                "time_tracking.xlsx is open in Excel or is read-only.\n"
                "Close the workbook and click Log Time again.")
            self.set_status("Not logged — the workbook is locked by Excel.", ERROR_COLOR)
            return
        except Exception as error:
            messagebox.showerror("Could not save", f"Could not write to the workbook:\n{error}")
            self.set_status("Not logged — see the error dialog.", ERROR_COLOR)
            return

        # Prepare the next entry: Start becomes the End that was just logged.
        self.last_end_dt = end_dt
        self.date_var.set(end_dt.strftime("%Y-%m-%d"))
        self.start_time_var.set(format_time(end_dt.hour, end_dt.minute))
        self.end_time_var.set("")
        self.task_text.delete("1.0", tk.END)
        self.refresh_date_choices()
        self.refresh_recent_entries()

        summary = f"✓ Logged {start_text} → {end_text} ({format_duration(end_dt - start_dt)})"
        if notes:
            summary = f"{summary} · {notes[0]}"
        self.set_status(summary, SUCCESS_COLOR)
        self.end_time_entry.focus_set()

    def open_excel(self):
        """Open the Excel file in default application"""
        try:
            os.startfile(self.excel_file)
        except Exception as e:
            messagebox.showerror("Error", f"Could not open Excel file:\n{str(e)}")


if __name__ == "__main__":
    enable_dpi_awareness()
    enable_windows_app_id()
    root = tk.Tk()
    app = TimeTrackerApp(root)
    root.mainloop()






