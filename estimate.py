#!/usr/bin/env python3
"""
Monthly Payment Calculator — A modern, dark-themed GUI for estimating
housing purchase costs including principal & interest, taxes, insurance,
HOA fees, PMI, Mello-Roos detection, and cost-per-sqft analysis.

Tax logic: When the user enters assessed value + actual tax bill, the app
detects Mello-Roos by comparing actual tax vs expected base tax.  The
*projected* annual tax after purchase is recalculated as:
    new_base = purchase_price × base_tax_rate + mello_roos
This reflects California Prop 13 reassessment on sale.
"""

import tkinter as tk
from tkinter import ttk, font as tkfont, filedialog, messagebox
import os
import datetime

# Excel support via openpyxl
try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

# ── Colour palette ──────────────────────────────────────────────────────────
BG            = "#1e1e2e"
BG_CARD       = "#2a2a3c"
BG_ENTRY      = "#363650"
FG            = "#e8ecf8"
FG_DIM        = "#b0b8d0"
ACCENT        = "#89b4fa"   # blue
ACCENT2       = "#a6e3a1"   # green
ACCENT3       = "#fab387"   # peach
ACCENT4       = "#f38ba8"   # pink / red
ACCENT5       = "#cba6f7"   # mauve
ACCENT6       = "#f9e2af"   # yellow
BORDER        = "#45475a"
SLIDER_TROUGH = "#313244"
GREEN_BG      = "#1e3a2f"
GREEN_FG      = "#a6e3a1"
RED_BG        = "#3a1e2a"
RED_FG        = "#f38ba8"
BTN_BG        = "#45478a"
BTN_BG_HOVER  = "#5a5cb0"
BTN_FG        = "#ffffff"
BTN_SAVE_BG   = "#2d6a4f"
BTN_SAVE_HOVER = "#40916c"

# ── Helpers ─────────────────────────────────────────────────────────────────

def fmt_currency(value: float) -> str:
    return f"${value:,.2f}"

def fmt_currency_int(value: float) -> str:
    return f"${value:,.0f}"

def safe_float(var, fallback: float = 0.0) -> float:
    raw = str(var.get()).replace(",", "").replace("$", "").replace("%", "").strip()
    try:
        return float(raw)
    except (ValueError, TypeError):
        return fallback


def estimate_ho6_insurance(purchase_price: float) -> float:
    """Estimate annual HO-6 (condo) insurance.
    HO-6 covers interior / personal property / liability.
    base $300 + $0.04 per $100 of price (capped extra at $500).
    """
    base = 300.0
    price_component = purchase_price * 0.0004
    return round(base + min(price_component, 500), 0)


# ── Zip code → base tax rate lookup (California) ──────────────────────────
# Effective total rates (base 1% + voter-approved bonds/assessments).
# Sources: county assessor tax rate books 2024-2025.

CA_ZIP_TAX_RATES: dict[str, tuple[float, str]] = {
    # Contra Costa County
    "94583": (1.25, "San Ramon"),
    "94582": (1.25, "San Ramon"),
    "94506": (1.25, "Danville"),
    "94526": (1.25, "Danville"),
    "94507": (1.22, "Alamo"),
    "94595": (1.24, "Walnut Creek"),
    "94596": (1.24, "Walnut Creek"),
    "94597": (1.24, "Walnut Creek"),
    "94598": (1.24, "Walnut Creek"),
    "94521": (1.26, "Concord"),
    "94518": (1.26, "Concord"),
    "94519": (1.26, "Concord"),
    "94520": (1.26, "Concord"),
    "94523": (1.26, "Pleasant Hill"),
    "94549": (1.22, "Lafayette"),
    "94553": (1.24, "Martinez"),
    "94556": (1.22, "Moraga"),
    "94563": (1.22, "Orinda"),
    "94564": (1.28, "Pinole"),
    "94572": (1.28, "Rodeo"),
    "94547": (1.28, "Hercules"),
    "94803": (1.30, "El Cerrito"),
    "94804": (1.38, "Richmond"),
    "94805": (1.38, "Richmond"),
    "94530": (1.30, "El Cerrito"),
    "94531": (1.26, "Antioch"),
    "94509": (1.26, "Antioch"),
    "94513": (1.24, "Brentwood"),
    "94561": (1.24, "Oakley"),
    "94565": (1.28, "Pittsburg"),
    # Alameda County
    "94568": (1.42, "Dublin"),
    "94588": (1.15, "Pleasanton"),
    "94566": (1.15, "Pleasanton"),
    "94550": (1.18, "Livermore"),
    "94551": (1.18, "Livermore"),
    "94536": (1.20, "Fremont"),
    "94538": (1.20, "Fremont"),
    "94539": (1.20, "Fremont"),
    "94555": (1.20, "Fremont"),
    "94560": (1.22, "Newark"),
    "94587": (1.20, "Union City"),
    "94541": (1.32, "Hayward"),
    "94542": (1.32, "Hayward"),
    "94544": (1.32, "Hayward"),
    "94545": (1.32, "Hayward"),
    "94546": (1.28, "Castro Valley"),
    "94577": (1.32, "San Leandro"),
    "94578": (1.32, "San Leandro"),
    "94579": (1.32, "San Leandro"),
    "94501": (1.35, "Alameda"),
    "94502": (1.35, "Alameda"),
    "94601": (1.40, "Oakland"),
    "94602": (1.40, "Oakland"),
    "94603": (1.40, "Oakland"),
    "94605": (1.40, "Oakland"),
    "94606": (1.40, "Oakland"),
    "94607": (1.40, "Oakland"),
    "94608": (1.40, "Oakland"),
    "94609": (1.40, "Oakland"),
    "94610": (1.40, "Oakland"),
    "94611": (1.40, "Oakland"),
    "94612": (1.40, "Oakland"),
    "94618": (1.40, "Oakland"),
    "94619": (1.40, "Oakland"),
    "94621": (1.40, "Oakland"),
    "94702": (1.38, "Berkeley"),
    "94703": (1.38, "Berkeley"),
    "94704": (1.38, "Berkeley"),
    "94705": (1.38, "Berkeley"),
    "94706": (1.32, "Albany"),
    "94707": (1.38, "Berkeley"),
    # Santa Clara County
    "95051": (1.25, "Santa Clara"),
    "95050": (1.25, "Santa Clara"),
    "95054": (1.25, "Santa Clara"),
    "95110": (1.28, "San Jose"),
    "95111": (1.28, "San Jose"),
    "95112": (1.28, "San Jose"),
    "95113": (1.28, "San Jose"),
    "95116": (1.28, "San Jose"),
    "95117": (1.28, "San Jose"),
    "95118": (1.28, "San Jose"),
    "95119": (1.28, "San Jose"),
    "95120": (1.28, "San Jose"),
    "95121": (1.28, "San Jose"),
    "95123": (1.28, "San Jose"),
    "95124": (1.28, "San Jose"),
    "95125": (1.28, "San Jose"),
    "95126": (1.28, "San Jose"),
    "95127": (1.28, "San Jose"),
    "95128": (1.28, "San Jose"),
    "95129": (1.28, "San Jose"),
    "95130": (1.28, "San Jose"),
    "95131": (1.28, "San Jose"),
    "95132": (1.28, "San Jose"),
    "95133": (1.28, "San Jose"),
    "95134": (1.28, "San Jose"),
    "95135": (1.28, "San Jose"),
    "95136": (1.28, "San Jose"),
    "95138": (1.28, "San Jose"),
    "95139": (1.28, "San Jose"),
    "95148": (1.28, "San Jose"),
    "95008": (1.25, "Campbell"),
    "95014": (1.25, "Cupertino"),
    "95030": (1.25, "Los Gatos"),
    "95032": (1.25, "Los Gatos"),
    "95035": (1.22, "Milpitas"),
    "95070": (1.25, "Saratoga"),
    "95037": (1.22, "Morgan Hill"),
    "95020": (1.22, "Gilroy"),
    "94301": (1.20, "Palo Alto"),
    "94303": (1.20, "Palo Alto"),
    "94304": (1.20, "Palo Alto"),
    "94305": (1.20, "Stanford"),
    "94022": (1.18, "Los Altos"),
    "94024": (1.18, "Los Altos"),
    "94040": (1.22, "Mountain View"),
    "94041": (1.22, "Mountain View"),
    "94043": (1.22, "Mountain View"),
    "94085": (1.25, "Sunnyvale"),
    "94086": (1.25, "Sunnyvale"),
    "94087": (1.25, "Sunnyvale"),
    "94089": (1.25, "Sunnyvale"),
    # San Mateo County
    "94002": (1.15, "Belmont"),
    "94010": (1.12, "Burlingame"),
    "94014": (1.15, "Daly City"),
    "94015": (1.15, "Daly City"),
    "94025": (1.12, "Menlo Park"),
    "94028": (1.10, "Portola Valley"),
    "94030": (1.12, "Millbrae"),
    "94044": (1.15, "Pacifica"),
    "94061": (1.15, "Redwood City"),
    "94062": (1.15, "Redwood City"),
    "94063": (1.15, "Redwood City"),
    "94065": (1.15, "Redwood City"),
    "94066": (1.12, "San Bruno"),
    "94070": (1.15, "San Carlos"),
    "94080": (1.18, "South San Francisco"),
    "94401": (1.15, "San Mateo"),
    "94402": (1.15, "San Mateo"),
    "94403": (1.15, "San Mateo"),
    "94404": (1.15, "Foster City"),
    # San Francisco
    "94102": (1.18, "San Francisco"),
    "94103": (1.18, "San Francisco"),
    "94104": (1.18, "San Francisco"),
    "94105": (1.18, "San Francisco"),
    "94107": (1.18, "San Francisco"),
    "94108": (1.18, "San Francisco"),
    "94109": (1.18, "San Francisco"),
    "94110": (1.18, "San Francisco"),
    "94111": (1.18, "San Francisco"),
    "94112": (1.18, "San Francisco"),
    "94114": (1.18, "San Francisco"),
    "94115": (1.18, "San Francisco"),
    "94116": (1.18, "San Francisco"),
    "94117": (1.18, "San Francisco"),
    "94118": (1.18, "San Francisco"),
    "94121": (1.18, "San Francisco"),
    "94122": (1.18, "San Francisco"),
    "94123": (1.18, "San Francisco"),
    "94124": (1.18, "San Francisco"),
    "94127": (1.18, "San Francisco"),
    "94131": (1.18, "San Francisco"),
    "94132": (1.18, "San Francisco"),
    "94133": (1.18, "San Francisco"),
    "94134": (1.18, "San Francisco"),
    # Southern CA highlights
    "90001": (1.16, "Los Angeles"),
    "90024": (1.16, "Los Angeles"),
    "90210": (1.10, "Beverly Hills"),
    "92101": (1.13, "San Diego"),
    "92614": (1.08, "Irvine"),
    "92660": (1.08, "Newport Beach"),
    "95610": (1.15, "Citrus Heights"),
    "95814": (1.15, "Sacramento"),
}


def lookup_tax_rate(zipcode: str) -> tuple[float, str] | None:
    """Return (rate_percent, city_name) or None."""
    return CA_ZIP_TAX_RATES.get(zipcode.strip())


# ── Excel column headers ───────────────────────────────────────────────────

EXCEL_HEADERS = [
    "Date/Time",
    "Address / Notes",
    "Purchase Price",
    "Down Payment (%)",
    "Down Payment ($)",
    "Loan Amount",
    "Interest Rate (%)",
    "Loan Term (yr)",
    "Sqft",
    "Assessed Value",
    "Current Tax Bill",
    "Mello-Roos (/yr)",
    "Projected Tax (/yr)",
    "Insurance (/yr)",
    "HOA (/mo)",
    "PMI (/mo)",
    "P&I (/mo)",
    "Tax (/mo)",
    "Insurance (/mo)",
    "Total Monthly",
    "Cost/Sqft (/mo)",
    "Total Cost of Loan",
]


# ═══════════════════════════════════════════════════════════════════════════
#  APPLICATION
# ═══════════════════════════════════════════════════════════════════════════

class MortgageCalculator(tk.Tk):

    def __init__(self):
        super().__init__()
        self.title("Monthly Payment Calculator")
        self.configure(bg=BG)
        self.minsize(1020, 720)
        self.geometry("1120x800")

        # ── Fonts ────────────────────────────────────────────────────────
        self.font_title   = tkfont.Font(family="Helvetica Neue", size=24, weight="bold")
        self.font_heading = tkfont.Font(family="Helvetica Neue", size=15, weight="bold")
        self.font_label   = tkfont.Font(family="Helvetica Neue", size=13)
        self.font_entry   = tkfont.Font(family="Helvetica Neue", size=14)
        self.font_big     = tkfont.Font(family="Helvetica Neue", size=40, weight="bold")
        self.font_medium  = tkfont.Font(family="Helvetica Neue", size=18, weight="bold")
        self.font_small   = tkfont.Font(family="Helvetica Neue", size=12)
        self.font_item    = tkfont.Font(family="Helvetica Neue", size=13)
        self.font_badge   = tkfont.Font(family="Helvetica Neue", size=13, weight="bold")
        self.font_btn     = tkfont.Font(family="Helvetica Neue", size=14, weight="bold")

        self._configure_styles()

        # ── Variables ────────────────────────────────────────────────────
        self.home_price_var    = tk.StringVar(value="400000")
        self.down_pct_var      = tk.StringVar(value="20")
        self.down_mode_var     = tk.StringVar(value="percent")
        self.rate_var          = tk.StringVar(value="6.5")
        self.term_var          = tk.IntVar(value=30)
        self.insurance_var     = tk.StringVar(value="")
        self.hoa_var           = tk.StringVar(value="0")
        self.pmi_rate_var      = tk.StringVar(value="0.5")
        self.sqft_var          = tk.StringVar(value="")
        self.assessed_val_var  = tk.StringVar(value="")
        self.actual_tax_var    = tk.StringVar(value="")
        self.base_tax_rate_var = tk.StringVar(value="1.1")
        self.notes_var         = tk.StringVar(value="")
        self.zipcode_var       = tk.StringVar(value="")

        # Slider DoubleVar
        self._slider_var = tk.DoubleVar(value=400_000)
        self._syncing = False

        # Excel file path (persists across saves in a session)
        self._excel_path: str | None = None

        # Current calculation results cache (for saving)
        self._last_calc: dict = {}

        # ── Layout ───────────────────────────────────────────────────────
        self._build_ui()

        # ── Traces ───────────────────────────────────────────────────────
        for var in (self.home_price_var, self.down_pct_var, self.rate_var,
                    self.insurance_var, self.hoa_var, self.pmi_rate_var,
                    self.down_mode_var, self.sqft_var, self.assessed_val_var,
                    self.actual_tax_var, self.base_tax_rate_var):
            var.trace_add("write", self._on_input_change)
        self.term_var.trace_add("write", self._on_input_change)
        self.home_price_var.trace_add("write", self._sync_slider_from_entry)
        self._slider_var.trace_add("write", self._sync_entry_from_slider)

        self._recalculate()

    # ──────────────────────────────────────────────────────────────────────
    #  Styles
    # ──────────────────────────────────────────────────────────────────────

    def _configure_styles(self):
        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure("Card.TFrame",   background=BG_CARD)
        style.configure("BG.TFrame",     background=BG)
        style.configure("TLabel",        background=BG_CARD, foreground=FG,     font=self.font_label)
        style.configure("Dim.TLabel",    foreground=FG_DIM,  background=BG_CARD, font=self.font_small)
        style.configure("Heading.TLabel", foreground=ACCENT, background=BG_CARD, font=self.font_heading)
        style.configure("Title.TLabel",  foreground=FG,      background=BG,     font=self.font_title)
        style.configure("Big.TLabel",    foreground=ACCENT,  background=BG_CARD, font=self.font_big)
        style.configure("Medium.TLabel", foreground=ACCENT,  background=BG_CARD, font=self.font_medium)
        style.configure("BigSub.TLabel", foreground=FG_DIM,  background=BG_CARD, font=self.font_label)
        style.configure("Item.TLabel",   foreground=FG,      background=BG_CARD, font=self.font_item)
        style.configure("ItemDim.TLabel", foreground=FG_DIM, background=BG_CARD, font=self.font_item)
        style.configure("Term.TRadiobutton", background=BG_CARD, foreground=FG,
                        font=self.font_label, indicatorsize=14)
        style.map("Term.TRadiobutton",
                  background=[("active", BG_CARD)], foreground=[("active", ACCENT)])
        style.configure("DPMode.TRadiobutton", background=BG_CARD, foreground=FG_DIM,
                        font=self.font_small)
        style.map("DPMode.TRadiobutton",
                  background=[("active", BG_CARD)], foreground=[("active", ACCENT)])
        style.configure("Home.Horizontal.TScale",
                        background=BG_CARD, troughcolor=SLIDER_TROUGH, sliderthickness=18)

    # ──────────────────────────────────────────────────────────────────────
    #  UI
    # ──────────────────────────────────────────────────────────────────────

    def _build_ui(self):
        # Title bar
        title_frame = ttk.Frame(self, style="BG.TFrame")
        title_frame.pack(fill="x", padx=30, pady=(22, 6))
        ttk.Label(title_frame, text="🏠  Monthly Payment Calculator",
                  style="Title.TLabel").pack(side="left")

        content = ttk.Frame(self, style="BG.TFrame")
        content.pack(fill="both", expand=True, padx=30, pady=(6, 24))
        content.columnconfigure(0, weight=1, minsize=440)
        content.columnconfigure(1, weight=1, minsize=440)
        content.rowconfigure(0, weight=1)

        self._build_input_panel(content)
        self._build_result_panel(content)

    # ── Input panel ──────────────────────────────────────────────────────

    def _build_input_panel(self, parent):
        outer = ttk.Frame(parent, style="Card.TFrame")
        outer.grid(row=0, column=0, sticky="nsew", padx=(0, 10))
        outer.rowconfigure(0, weight=1)
        outer.columnconfigure(0, weight=1)

        canvas = tk.Canvas(outer, bg=BG_CARD, highlightthickness=0, bd=0)
        scrollbar = ttk.Scrollbar(outer, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.grid(row=0, column=0, sticky="nsew")
        scrollbar.grid(row=0, column=1, sticky="ns")

        card = tk.Frame(canvas, bg=BG_CARD, padx=24, pady=24)
        card_window = canvas.create_window((0, 0), window=card, anchor="nw")

        def _on_card_configure(event):
            canvas.configure(scrollregion=canvas.bbox("all"))
        card.bind("<Configure>", _on_card_configure)
        def _on_canvas_configure(event):
            canvas.itemconfigure(card_window, width=event.width)
        canvas.bind("<Configure>", _on_canvas_configure)
        def _on_mousewheel(event):
            canvas.yview_scroll(-1 * (event.delta // 120), "units")
        canvas.bind_all("<MouseWheel>", _on_mousewheel)

        # ── Loan Details ───────────────────────────────────────
        self._heading(card, "Loan Details")

        self._section_label(card, "Home Price ($)")
        price_row = tk.Frame(card, bg=BG_CARD)
        price_row.pack(fill="x", pady=(0, 4))
        self._make_entry(price_row, self.home_price_var, width=14, pack_side="left")

        slider = ttk.Scale(card, from_=50_000, to=2_000_000,
                           variable=self._slider_var, orient="horizontal",
                           style="Home.Horizontal.TScale")
        slider.pack(fill="x", pady=(0, 10))

        dp_frame = tk.Frame(card, bg=BG_CARD)
        dp_frame.pack(fill="x", pady=(0, 4))
        tk.Label(dp_frame, text="Down Payment", bg=BG_CARD, fg=FG,
                 font=self.font_label).pack(side="left")
        ttk.Radiobutton(dp_frame, text="$", variable=self.down_mode_var,
                        value="dollar", style="DPMode.TRadiobutton").pack(side="right", padx=(4, 0))
        ttk.Radiobutton(dp_frame, text="%", variable=self.down_mode_var,
                        value="percent", style="DPMode.TRadiobutton").pack(side="right")
        self._make_entry(card, self.down_pct_var, width=12)

        self._section_label(card, "Annual Interest Rate (%)")
        self._make_entry(card, self.rate_var, width=10)

        self._section_label(card, "Loan Term")
        term_frame = tk.Frame(card, bg=BG_CARD)
        term_frame.pack(fill="x", pady=(0, 12))
        for years in (15, 20, 30):
            ttk.Radiobutton(term_frame, text=f"{years} yr", variable=self.term_var,
                            value=years, style="Term.TRadiobutton").pack(side="left", padx=(0, 18))

        self._separator(card)

        # ── Additional Costs ─────────────────────────────────
        self._heading(card, "Additional Costs")

        self._section_label(card, "Annual Homeowners Insurance ($)")
        tk.Label(card, text="Leave blank for auto HO-6 estimate (condo)",
                 bg=BG_CARD, fg=FG_DIM, font=self.font_small).pack(anchor="w", pady=(0, 2))
        self._make_entry(card, self.insurance_var, width=12, placeholder="auto")

        self._section_label(card, "Monthly HOA Fees ($)")
        self._make_entry(card, self.hoa_var, width=12)

        self.pmi_frame = tk.Frame(card, bg=BG_CARD)
        self._section_label(self.pmi_frame, "PMI Rate (% of loan / yr)")
        self._make_entry(self.pmi_frame, self.pmi_rate_var, width=10)

        self._separator(card)

        # ── Property Analysis ────────────────────────────────
        self._heading(card, "Property Analysis")
        tk.Label(card, text="Enter from listing to analyse",
                 bg=BG_CARD, fg=FG_DIM, font=self.font_small).pack(anchor="w", pady=(0, 8))

        self._section_label(card, "Square Footage")
        self._make_entry(card, self.sqft_var, width=10, placeholder="e.g. 2000")

        self._separator(card)

        # ── Mello-Roos Detection ─────────────────────────────
        self._heading(card, "Mello-Roos Detection")
        tk.Label(card, text="Tax is recalculated based on purchase price\n(Prop 13 reassessment on sale).",
                 bg=BG_CARD, fg=FG_DIM, font=self.font_small, justify="left").pack(anchor="w", pady=(0, 8))

        self._section_label(card, "Current Assessed Value ($)")
        self._make_entry(card, self.assessed_val_var, width=14, placeholder="e.g. 870433")

        self._section_label(card, "Current Annual Tax Bill ($)")
        self._make_entry(card, self.actual_tax_var, width=14, placeholder="e.g. 11337")

        self._section_label(card, "Zip Code (for tax rate lookup)")
        zip_row = tk.Frame(card, bg=BG_CARD)
        zip_row.pack(fill="x", pady=(0, 6))
        self._make_entry(zip_row, self.zipcode_var, width=8, pack_side="left",
                         placeholder="e.g. 94583")
        # Custom "flat button" via Label to ensure BG color works on macOS
        self.zip_lookup_btn = self._make_flat_button(
            zip_row, text="Look up", font=self.font_small,
            bg=BTN_BG, fg=BTN_FG, hover_bg=BTN_BG_HOVER,
            command=self._lookup_zip_rate, padx=12, pady=4
        )
        self.zip_lookup_btn.pack(side="left", padx=(8, 0))
        self.lbl_zip_result = tk.Label(card, text="", bg=BG_CARD, fg=ACCENT2,
                                       font=self.font_small, anchor="w")
        self.lbl_zip_result.pack(anchor="w", pady=(0, 6))

        self._section_label(card, "Base Tax Rate (%)")
        self._make_entry(card, self.base_tax_rate_var, width=8)
        tk.Label(card, text="CA default ≈ 1.1%. Use zip lookup above to auto-fill.",
                 bg=BG_CARD, fg=FG_DIM, font=self.font_small).pack(anchor="w", pady=(0, 10))

        self._separator(card)

        # ── Notes / Address ──────────────────────────────────
        self._heading(card, "Notes / Address")
        tk.Label(card, text="Saved alongside results in the spreadsheet",
                 bg=BG_CARD, fg=FG_DIM, font=self.font_small).pack(anchor="w", pady=(0, 4))
        self._make_entry(card, self.notes_var, width=30, placeholder="e.g. 123 Main St, San Jose")

    # ── Result panel ─────────────────────────────────────────────────────

    def _build_result_panel(self, parent):
        outer = ttk.Frame(parent, style="Card.TFrame")
        outer.grid(row=0, column=1, sticky="nsew", padx=(10, 0))
        outer.rowconfigure(0, weight=1)
        outer.columnconfigure(0, weight=1)

        canvas = tk.Canvas(outer, bg=BG_CARD, highlightthickness=0, bd=0)
        scrollbar = ttk.Scrollbar(outer, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.grid(row=0, column=0, sticky="nsew")
        scrollbar.grid(row=0, column=1, sticky="ns")

        card = tk.Frame(canvas, bg=BG_CARD, padx=24, pady=24)
        card_window = canvas.create_window((0, 0), window=card, anchor="nw")

        def _on_card_configure(event):
            canvas.configure(scrollregion=canvas.bbox("all"))
        card.bind("<Configure>", _on_card_configure)
        def _on_canvas_configure(event):
            canvas.itemconfigure(card_window, width=event.width)
        canvas.bind("<Configure>", _on_canvas_configure)

        # ── Monthly Payment ──────────────────────────────────
        self._heading(card, "Your Estimated Payment")

        self.lbl_total = tk.Label(card, text="$0", bg=BG_CARD, fg=ACCENT,
                                  font=self.font_big, anchor="w")
        self.lbl_total.pack(anchor="w", pady=(4, 0))
        tk.Label(card, text="per month", bg=BG_CARD, fg=FG_DIM,
                 font=self.font_label).pack(anchor="w", pady=(0, 14))

        # ── Breakdown ────────────────────────────────────────
        self._separator(card)
        self._heading(card, "Breakdown")

        self.breakdown_frame = tk.Frame(card, bg=BG_CARD)
        self.breakdown_frame.pack(fill="x")

        self.breakdown_items: list[tuple[tk.Frame, tk.Label, tk.Label]] = []
        colors = [ACCENT, ACCENT2, ACCENT3, ACCENT4, ACCENT5, ACCENT6]
        labels = ["Principal & Interest", "Property Tax (Base)",
                  "Mello-Roos / Special Assess.", "Home Insurance",
                  "HOA Fees", "PMI"]
        for i, name in enumerate(labels):
            row = tk.Frame(self.breakdown_frame, bg=BG_CARD)
            row.pack(fill="x", pady=3)
            dot = tk.Frame(row, bg=colors[i % len(colors)], width=10, height=10)
            dot.pack(side="left", padx=(0, 8), pady=4)
            dot.pack_propagate(False)
            lbl_name = tk.Label(row, text=name, bg=BG_CARD, fg=FG, font=self.font_item)
            lbl_name.pack(side="left")
            lbl_val = tk.Label(row, text="$0", bg=BG_CARD, fg=FG_DIM, font=self.font_item)
            lbl_val.pack(side="right")
            self.breakdown_items.append((row, lbl_name, lbl_val))

        # Total cost
        self._separator(card)
        total_row = tk.Frame(card, bg=BG_CARD)
        total_row.pack(fill="x")
        tk.Label(total_row, text="Total Cost of Loan", bg=BG_CARD, fg=FG,
                 font=self.font_item).pack(side="left")
        self.lbl_total_cost = tk.Label(total_row, text="$0", bg=BG_CARD, fg=FG_DIM,
                                       font=self.font_item)
        self.lbl_total_cost.pack(side="right")

        # ── Analysis ─────────────────────────────────────────
        self._separator(card)
        self._heading(card, "Property Analysis")

        # Tax projection
        self.lbl_tax_projection = tk.Label(card, text="", bg=BG_CARD, fg=FG_DIM,
                                           font=self.font_small, anchor="w",
                                           wraplength=380, justify="left")
        self.lbl_tax_projection.pack(fill="x", pady=(0, 6))

        # Mello-Roos badge
        self.mello_badge = tk.Label(card, text="", font=self.font_badge,
                                    padx=12, pady=6, anchor="w")
        self.mello_badge.pack(fill="x", pady=(0, 2))
        self.mello_detail = tk.Label(card, text="", bg=BG_CARD, fg=FG_DIM,
                                     font=self.font_small, anchor="w",
                                     wraplength=380, justify="left")
        self.mello_detail.pack(fill="x", pady=(0, 6))

        # Insurance note
        self.lbl_ins_note = tk.Label(card, text="", bg=BG_CARD, fg=FG_DIM,
                                     font=self.font_small, anchor="w",
                                     wraplength=380, justify="left")
        self.lbl_ins_note.pack(fill="x", pady=(0, 6))

        # Cost per sqft
        sqft_header = tk.Frame(card, bg=BG_CARD)
        sqft_header.pack(fill="x", pady=(4, 0))
        tk.Label(sqft_header, text="Monthly Cost per Sqft", bg=BG_CARD,
                 fg=FG, font=self.font_item).pack(side="left")
        self.lbl_cost_per_sqft = tk.Label(sqft_header, text="—", bg=BG_CARD,
                                          fg=ACCENT, font=self.font_medium)
        self.lbl_cost_per_sqft.pack(side="right")
        self.lbl_sqft_hint = tk.Label(card, text="", bg=BG_CARD, fg=FG_DIM,
                                      font=self.font_small, anchor="w")
        self.lbl_sqft_hint.pack(fill="x", pady=(2, 0))

        # ── Save Button ──────────────────────────────────────
        self._separator(card)
        btn_frame = tk.Frame(card, bg=BG_CARD)
        btn_frame.pack(fill="x", pady=(4, 4))

        # Save button as flat label
        self.save_btn = self._make_flat_button(
            btn_frame, text="💾  Save to Spreadsheet", font=self.font_btn,
            bg=BTN_SAVE_BG, fg=BTN_FG, hover_bg=BTN_SAVE_HOVER,
            command=self._save_to_excel, padx=20, pady=10
        )
        self.save_btn.pack(fill="x")

        self.lbl_save_status = tk.Label(card, text="", bg=BG_CARD, fg=ACCENT2,
                                        font=self.font_small, anchor="w")
        self.lbl_save_status.pack(fill="x", pady=(4, 0))

        if not HAS_OPENPYXL:
            self.save_btn.config(state="disabled", text="Install openpyxl to save",
                                 fg=FG_DIM, cursor="arrow")
            # Unbind click if disabled (simulated)
            self.save_btn.unbind("<Button-1>")
            self.lbl_save_status.config(
                text="Run: pip install openpyxl", fg=ACCENT4)

    # ──────────────────────────────────────────────────────────────────────
    #  Widget helpers
    # ──────────────────────────────────────────────────────────────────────

    @staticmethod
    def _heading(parent, text):
        tk.Label(parent, text=text, bg=BG_CARD, fg=ACCENT,
                 font=("Helvetica Neue", 15, "bold")).pack(anchor="w", pady=(4, 10))

    @staticmethod
    def _section_label(parent, text):
        tk.Label(parent, text=text, bg=BG_CARD, fg=FG,
                 font=("Helvetica Neue", 12)).pack(anchor="w", pady=(6, 2))

    @staticmethod
    def _separator(parent):
        tk.Frame(parent, bg=BORDER, height=1).pack(fill="x", pady=10)

    def _make_entry(self, parent, var, width=14, placeholder="", pack_side=""):
        entry = tk.Entry(parent, textvariable=var, width=width,
                         bg=BG_ENTRY, fg=FG, insertbackground=FG,
                         font=self.font_entry, bd=0, highlightthickness=1,
                         highlightbackground=BORDER, highlightcolor=ACCENT,
                         relief="flat")
        if pack_side:
            entry.pack(side=pack_side, ipady=6, pady=(0, 6))
        else:
            entry.pack(anchor="w", ipady=6, pady=(0, 6))

        if placeholder and not var.get():
            entry.config(fg=FG_DIM)
            entry.insert(0, placeholder)
            def _focus_in(e):
                if entry.get() == placeholder:
                    entry.delete(0, "end")
                    entry.config(fg=FG)
            def _focus_out(e):
                if not entry.get().strip():
                    entry.config(fg=FG_DIM)
                    entry.insert(0, placeholder)
            entry.bind("<FocusIn>", _focus_in)
            entry.bind("<FocusOut>", _focus_out)
        return entry

    def _make_flat_button(self, parent, text, font, bg, fg, hover_bg, command, padx, pady):
        """Standard tk.Button background is ignored on macOS.
        Use a Label with bindings to simulate a flat button."""
        lbl = tk.Label(parent, text=text, font=font, bg=bg, fg=fg,
                       padx=padx, pady=pady, cursor="hand2")

        def _on_enter(e):
            if lbl["state"] != "disabled":
                lbl.config(bg=hover_bg)
        def _on_leave(e):
            if lbl["state"] != "disabled":
                lbl.config(bg=bg)
        def _on_click(e):
            if lbl["state"] != "disabled":
                command()

        lbl.bind("<Enter>", _on_enter)
        lbl.bind("<Leave>", _on_leave)
        lbl.bind("<Button-1>", _on_click)
        return lbl

    # ──────────────────────────────────────────────────────────────────────
    #  Slider ↔ Entry sync
    # ──────────────────────────────────────────────────────────────────────

    def _sync_slider_from_entry(self, *_):
        if self._syncing:
            return
        self._syncing = True
        try:
            price = safe_float(self.home_price_var)
            self._slider_var.set(max(50_000, min(2_000_000, price)))
        finally:
            self._syncing = False

    def _sync_entry_from_slider(self, *_):
        if self._syncing:
            return
        self._syncing = True
        try:
            snapped = int(round(self._slider_var.get() / 5_000) * 5_000)
            self.home_price_var.set(str(snapped))
        finally:
            self._syncing = False

    # ──────────────────────────────────────────────────────────────────────
    #  Zip code lookup
    # ──────────────────────────────────────────────────────────────────────

    def _lookup_zip_rate(self):
        zipcode = self.zipcode_var.get().strip()
        if not zipcode:
            self.lbl_zip_result.config(text="Enter a zip code first.", fg=ACCENT4)
            return
        result = lookup_tax_rate(zipcode)
        if result:
            rate, city = result
            self.base_tax_rate_var.set(str(rate))
            self.lbl_zip_result.config(
                text=f"✅ {city}: {rate}% effective tax rate", fg=ACCENT2)
        else:
            self.lbl_zip_result.config(
                text=f"Zip {zipcode} not in database. Enter rate manually.",
                fg=ACCENT6)

    # ──────────────────────────────────────────────────────────────────────
    #  Calculation
    # ──────────────────────────────────────────────────────────────────────

    _pending_after: str | None = None

    def _on_input_change(self, *_):
        if self._pending_after:
            self.after_cancel(self._pending_after)
        self._pending_after = self.after(80, self._recalculate)

    def _recalculate(self):
        self._pending_after = None
        home_price = safe_float(self.home_price_var)

        dp_raw = safe_float(self.down_pct_var)
        if self.down_mode_var.get() == "percent":
            down_payment = home_price * dp_raw / 100.0
            dp_pct = dp_raw
        else:
            down_payment = dp_raw
            dp_pct = (dp_raw / home_price * 100.0) if home_price else 0

        loan_amount  = max(home_price - down_payment, 0)
        annual_rate  = safe_float(self.rate_var) / 100.0
        term_years   = self.term_var.get()
        n_months     = term_years * 12
        monthly_rate = annual_rate / 12.0

        if monthly_rate > 0 and n_months > 0:
            pi = loan_amount * (monthly_rate * (1 + monthly_rate) ** n_months) \
                 / ((1 + monthly_rate) ** n_months - 1)
        elif n_months > 0:
            pi = loan_amount / n_months
        else:
            pi = 0

        # ── Tax ──────────────────────────────────────────────
        assessed_val   = safe_float(self.assessed_val_var)
        actual_tax     = safe_float(self.actual_tax_var)
        base_tax_rate  = safe_float(self.base_tax_rate_var) / 100.0
        mello_roos_annual = 0.0
        has_mello_data = assessed_val > 0 and actual_tax > 0

        if has_mello_data:
            expected_base = assessed_val * base_tax_rate
            excess = actual_tax - expected_base
            if excess >= 500:
                mello_roos_annual = excess
            projected_base_tax = home_price * base_tax_rate
            projected_total_tax = projected_base_tax + mello_roos_annual
        else:
            projected_base_tax = home_price * base_tax_rate
            projected_total_tax = projected_base_tax

        base_tax_mo   = projected_base_tax / 12.0
        mello_roos_mo = mello_roos_annual / 12.0

        # ── Insurance ────────────────────────────────────────
        ins_raw = self.insurance_var.get().strip()
        if ins_raw and ins_raw != "auto":
            insurance_annual = safe_float(self.insurance_var)
            ins_auto = False
        else:
            insurance_annual = estimate_ho6_insurance(home_price)
            ins_auto = True
        insurance_mo = insurance_annual / 12.0

        hoa_mo = safe_float(self.hoa_var)

        needs_pmi = dp_pct < 20
        if needs_pmi:
            pmi_mo = loan_amount * (safe_float(self.pmi_rate_var) / 100.0) / 12.0
            self.pmi_frame.pack(fill="x", pady=(0, 6))
        else:
            pmi_mo = 0
            self.pmi_frame.pack_forget()

        total_monthly = pi + base_tax_mo + mello_roos_mo + insurance_mo + hoa_mo + pmi_mo
        total_cost    = total_monthly * n_months

        # ── Cache for save ───────────────────────────────────
        sqft = safe_float(self.sqft_var)
        self._last_calc = {
            "home_price": home_price,
            "dp_pct": dp_pct,
            "down_payment": down_payment,
            "loan_amount": loan_amount,
            "rate": annual_rate * 100,
            "term": term_years,
            "sqft": sqft,
            "assessed_val": assessed_val,
            "actual_tax": actual_tax,
            "mello_roos_annual": mello_roos_annual,
            "projected_total_tax": projected_total_tax,
            "insurance_annual": insurance_annual,
            "hoa_mo": hoa_mo,
            "pmi_mo": pmi_mo,
            "pi": pi,
            "base_tax_mo": base_tax_mo,
            "mello_roos_mo": mello_roos_mo,
            "insurance_mo": insurance_mo,
            "total_monthly": total_monthly,
            "cost_per_sqft": total_monthly / sqft if sqft > 0 else 0,
            "total_cost": total_cost,
        }

        # ── Update labels ────────────────────────────────────
        self.lbl_total.config(text=fmt_currency(total_monthly))

        amounts = [pi, base_tax_mo, mello_roos_mo, insurance_mo, hoa_mo, pmi_mo]
        for (row_frame, _, lbl_val), amt in zip(self.breakdown_items, amounts):
            lbl_val.config(text=fmt_currency(amt))
            if amt <= 0:
                row_frame.pack_forget()
            else:
                row_frame.pack(in_=self.breakdown_frame, fill="x", pady=3)

        self.lbl_total_cost.config(text=fmt_currency_int(total_cost))

        if has_mello_data:
            self.lbl_tax_projection.config(
                text=f"Projected annual tax: {fmt_currency_int(projected_total_tax)} "
                     f"(base {fmt_currency_int(projected_base_tax)}"
                     f"{f' + MR {fmt_currency_int(mello_roos_annual)}' if mello_roos_annual > 0 else ''})")
        else:
            self.lbl_tax_projection.config(
                text=f"Est. tax: {fmt_currency_int(projected_base_tax)}/yr "
                     f"({base_tax_rate*100:.1f}% × purchase price). "
                     f"Enter assessed value & tax for Mello-Roos detection.")

        self._update_mello_badge(assessed_val, actual_tax, base_tax_rate, mello_roos_annual)

        if ins_auto:
            self.lbl_ins_note.config(
                text=f"🏢 Auto HO-6: {fmt_currency_int(insurance_annual)}/yr. "
                     f"Override by entering a value.")
        else:
            self.lbl_ins_note.config(text="")

        if sqft > 0:
            self.lbl_cost_per_sqft.config(text=fmt_currency(total_monthly / sqft))
            self.lbl_sqft_hint.config(text=f"{fmt_currency_int(total_monthly)} ÷ {int(sqft)} sqft")
        else:
            self.lbl_cost_per_sqft.config(text="—")
            self.lbl_sqft_hint.config(text="Enter sqft to calculate")

    # ──────────────────────────────────────────────────────────────────────
    #  Mello-Roos badge
    # ──────────────────────────────────────────────────────────────────────

    def _update_mello_badge(self, assessed_val, actual_tax, base_rate, mello_amount):
        if assessed_val <= 0 or actual_tax <= 0:
            self.mello_badge.config(
                text="ℹ️  Enter assessed value & tax to detect Mello-Roos",
                bg=BG_ENTRY, fg=FG_DIM)
            self.mello_detail.config(text="")
            return
        expected = assessed_val * base_rate
        if mello_amount >= 500:
            self.mello_badge.config(
                text=f"⚠️  Likely Mello-Roos: ~{fmt_currency_int(mello_amount)}/yr",
                bg=RED_BG, fg=RED_FG)
            self.mello_detail.config(
                text=f"Base on assessment ≈ {fmt_currency_int(expected)}/yr. "
                     f"Actual = {fmt_currency_int(actual_tax)}. "
                     f"Excess ~{fmt_currency_int(mello_amount)} added to projected tax.")
        else:
            self.mello_badge.config(text="✅  No Mello-Roos Detected",
                                    bg=GREEN_BG, fg=GREEN_FG)
            self.mello_detail.config(
                text=f"Tax ({fmt_currency_int(actual_tax)}/yr) consistent with "
                     f"base rate ({base_rate*100:.1f}%).")

    # ──────────────────────────────────────────────────────────────────────
    #  Save to Excel
    # ──────────────────────────────────────────────────────────────────────

    def _save_to_excel(self):
        if not HAS_OPENPYXL:
            messagebox.showerror("Missing dependency",
                                 "Install openpyxl:\n  pip install openpyxl")
            return

        # If no file chosen yet, ask user to pick one
        if not self._excel_path:
            default_name = "property_comparison.xlsx"
            path = filedialog.asksaveasfilename(
                title="Choose spreadsheet to save results",
                defaultextension=".xlsx",
                filetypes=[("Excel files", "*.xlsx")],
                initialfile=default_name,
            )
            if not path:
                return  # user cancelled
            self._excel_path = path

        c = self._last_calc
        notes = self.notes_var.get().strip()
        # clean placeholder text
        if notes.startswith("e.g."):
            notes = ""

        row_data = [
            datetime.datetime.now().strftime("%Y-%m-%d %H:%M"),
            notes,
            c.get("home_price", 0),
            round(c.get("dp_pct", 0), 2),
            round(c.get("down_payment", 0), 0),
            round(c.get("loan_amount", 0), 0),
            c.get("rate", 0),
            c.get("term", 0),
            c.get("sqft", 0) or "",
            c.get("assessed_val", 0) or "",
            c.get("actual_tax", 0) or "",
            round(c.get("mello_roos_annual", 0), 0) or "",
            round(c.get("projected_total_tax", 0), 0),
            round(c.get("insurance_annual", 0), 0),
            round(c.get("hoa_mo", 0), 2),
            round(c.get("pmi_mo", 0), 2),
            round(c.get("pi", 0), 2),
            round(c.get("base_tax_mo", 0) + c.get("mello_roos_mo", 0), 2),
            round(c.get("insurance_mo", 0), 2),
            round(c.get("total_monthly", 0), 2),
            round(c.get("cost_per_sqft", 0), 2) if c.get("cost_per_sqft") else "",
            round(c.get("total_cost", 0), 0),
        ]

        try:
            if os.path.exists(self._excel_path):
                wb = load_workbook(self._excel_path)
                ws = wb.active
            else:
                wb = Workbook()
                ws = wb.active
                ws.title = "Property Comparison"
                # Write header row with styling
                header_font = Font(bold=True, color="FFFFFF", size=11)
                header_fill = PatternFill(start_color="2D6A4F", end_color="2D6A4F",
                                          fill_type="solid")
                for col_idx, header in enumerate(EXCEL_HEADERS, 1):
                    cell = ws.cell(row=1, column=col_idx, value=header)
                    cell.font = header_font
                    cell.fill = header_fill
                    cell.alignment = Alignment(horizontal="center", wrap_text=True)
                # Set column widths
                widths = [16, 28, 14, 12, 14, 14, 12, 10, 8,
                          14, 14, 14, 14, 12, 10, 10, 12, 10, 12, 14, 12, 16]
                for i, w in enumerate(widths, 1):
                    ws.column_dimensions[chr(64 + i) if i <= 26
                                         else f"{'A'}{chr(64 + i - 26)}"
                                         ].width = w
                # Freeze header row
                ws.freeze_panes = "A2"

            ws.append(row_data)

            # Format data row: dark text, currency formatting, alternating bg
            row_num = ws.max_row
            data_font = Font(color="000000", size=11)
            currency_cols = [3, 5, 6, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22]
            for col_idx in range(1, len(EXCEL_HEADERS) + 1):
                cell = ws.cell(row=row_num, column=col_idx)
                cell.font = data_font
                if col_idx in currency_cols and isinstance(cell.value, (int, float)):
                    cell.number_format = '#,##0.00'
            # Alternating row colour
            if row_num % 2 == 0:
                light_fill = PatternFill(start_color="E8F0FE", end_color="E8F0FE",
                                         fill_type="solid")
                for col_idx in range(1, len(EXCEL_HEADERS) + 1):
                    ws.cell(row=row_num, column=col_idx).fill = light_fill

            wb.save(self._excel_path)

            count = ws.max_row - 1  # exclude header
            self.lbl_save_status.config(
                text=f"✅ Saved! {count} {'entry' if count == 1 else 'entries'} "
                     f"in {os.path.basename(self._excel_path)}",
                fg=ACCENT2)
        except PermissionError:
            messagebox.showerror("File locked",
                                 "Close the spreadsheet in Excel and try again.")
        except Exception as e:
            messagebox.showerror("Save error", str(e))


# ══════════════════════════════════════════════════════════════════════════
#  Entry point
# ══════════════════════════════════════════════════════════════════════════

if __name__ == "__main__":
    app = MortgageCalculator()
    app.mainloop()