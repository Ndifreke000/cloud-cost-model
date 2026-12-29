#!/usr/bin/env python3
"""Create the empty cost-benefit workbook: costs, benefits and analysis sheets."""

from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

TEMPLATE_NAME = "Enhanced_Cost_Benefit_Analysis_Naira.xlsx"

COST_SHEET = "Enhanced Cost Input"
BENEFIT_SHEET = "Enhanced Benefits"
ANALYSIS_SHEET = "Analysis & Summary"
YEARS = 5

# (section heading, name used on its total row, [(cost line, note), ...])
COST_SECTIONS = [
    ("IT RUNNING COSTS", "IT Running Costs", [
        ("Software as a Service (SaaS)", "Cloud subscriptions, SaaS tools"),
        ("Software Licenses (On-premise)", "Traditional software licenses"),
        ("Hosting Services", "Web hosting, application hosting"),
        ("Cloud Spend (Azure/AWS/GCP)", "Cloud infrastructure costs"),
        ("Support & Maintenance", "Vendor support contracts"),
        ("Data Centre Costs", "Physical data center expenses"),
        ("Hardware (Servers, Storage)", "Physical hardware costs"),
        ("Network Infrastructure", "Routers, switches, firewalls"),
    ]),
    ("PROFESSIONAL SERVICES", "Professional Services", [
        ("Contractors/Consultants", "External contractors"),
        ("Managed Services", "Outsourced IT services"),
        ("Implementation Partners", "System integrators"),
        ("Training & Certification", "Staff training costs"),
    ]),
    ("PEOPLE COSTS (FTE)", "People Costs", [
        ("IT Staff Salaries", "Full-time IT staff"),
        ("Business Staff Time", "Business users' time on IT (an estimate)"),
        ("Help Desk Support Staff", "Support team salaries"),
        ("Development Team", "Developers, testers"),
    ]),
    ("OPERATIONAL COSTS", "Operational Costs", [
        ("Power/Electricity (Servers)", "Server power consumption"),
        ("Generator & Diesel", "Backup power (Nigeria-specific)"),
        ("Cooling/AC for Server Rooms", "24/7 cooling costs"),
        ("Internet Connectivity", "ISP costs, redundancy"),
        ("Physical Security", "Guards, access control"),
        ("Backup & Recovery Systems", "Backup infrastructure"),
    ]),
    ("HIDDEN OPERATIONAL COSTS", "Hidden Costs", [
        ("Manual Workarounds", "Staff time on manual processes"),
        ("Duplicate Tools/Licenses", "Redundant software/tools"),
        ("Failed Change/Rework", "Cost of failed projects"),
        ("System Downtime Losses", "Revenue lost during outages"),
        ("Data Quality Issues", "Cost of poor data quality"),
    ]),
]

# (benefit, note, cost line that already holds the saving, or None)
# A benefit with a cost line is not added again. The rest are extra benefits.
BENEFITS = [
    ("Reduced System Downtime", "Less failures, better uptime", "System Downtime Losses"),
    ("Increased Staff Productivity", "Automation, efficiency gains", None),
    ("Lower Maintenance Costs", "Reduced manual maintenance", "Support & Maintenance"),
    ("Energy Savings (Power)", "Cloud vs on-premise power", "Power/Electricity (Servers)"),
    ("Eliminated Generator/Diesel Costs", "No more diesel expenses", "Generator & Diesel"),
    ("Reduced Cooling/AC Costs", "Less server room cooling", "Cooling/AC for Server Rooms"),
    ("Scalability Benefits", "Easier to scale resources", None),
    ("Faster Deployment/Time-to-Market", "Quicker project launches", None),
    ("Improved Security & Compliance", "Better security features", None),
    ("Remote Work Enablement", "Cloud accessibility", None),
    ("Reduced Manual Workarounds", "Automation of manual tasks", "Manual Workarounds"),
    ("Better Data Quality", "Improved data accuracy", "Data Quality Issues"),
    ("Disaster Recovery Improvements", "Better backup/recovery", "Backup & Recovery Systems"),
    ("Reduced Physical Security Costs", "Less on-premise security", "Physical Security"),
]
EXTRA = "Extra"
IN_COSTS = "In costs"


def _cost_layout():
    """Work out the sheet row of every cost line, section total and the grand total."""
    lines, totals, row = {}, {}, 2
    for _, name, items in COST_SECTIONS:
        row += 1  # section heading
        for line, _ in items:
            lines[line] = row
            row += 1
        totals[name] = row
        row += 1
    return lines, totals, row + 1  # one blank row before the grand total


COST_ROWS, SECTION_TOTAL_ROWS, GRAND_TOTAL_ROW = _cost_layout()
BENEFIT_ROWS = {name: row for row, (name, _, _) in enumerate(BENEFITS, start=2)}
BENEFIT_TOTAL_ROW = len(BENEFITS) + 2

NAIRA = '"₦"#,##0'
PERCENT = "#,##0.0%"
MONTHS = '0.0" months"'


def fill(colour):
    return PatternFill(start_color=colour, end_color=colour, fill_type="solid")


BLUE, SLATE, ORANGE = fill("4472C4"), fill("44546A"), fill("FF9900")
COST_FILL, BENEFIT_FILL = fill("FFE6E6"), fill("E6FFE6")
TOTAL_FILL, YELLOW = fill("D9E1F2"), fill("FFF2CC")
BOLD, WHITE_BOLD = Font(bold=True), Font(bold=True, color="FFFFFF", size=12)
THIN = Side(style="thin")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def paint(ws, row, columns, colour, font=None):
    for col in columns:
        ws[f"{col}{row}"].fill = colour
        if font:
            ws[f"{col}{row}"].font = font


def header_row(ws, row, titles):
    for col, title in enumerate(titles, start=1):
        cell = ws.cell(row, col, title)
        cell.fill, cell.font = BLUE, WHITE_BOLD
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def set_widths(ws, widths):
    for col, width in widths.items():
        ws.column_dimensions[col].width = width


def fit_to_page(ws):
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def create_cost_sheet(wb):
    ws = wb.create_sheet(COST_SHEET)
    header_row(ws, 1, ["Cost Category", "Sub-Category", "Legacy System Cost (Annual)",
                       "New Digital/Cloud Cost (Annual)", "Implementation Cost (One-time)", "Notes"])
    row = 2
    for heading, name, items in COST_SECTIONS:
        hidden = name == "Hidden Costs"
        ws[f"A{row}"] = heading
        paint(ws, row, "ABCDEF", ORANGE if hidden else SLATE, WHITE_BOLD)
        first, last = row + 1, row + len(items)
        for row, (line, note) in enumerate(items, start=first):
            ws[f"B{row}"], ws[f"F{row}"] = line, note
            for col in "CDE":
                ws[f"{col}{row}"] = 0
            if hidden:
                paint(ws, row, "AB", YELLOW)
        row = last + 1
        ws[f"A{row}"], ws[f"F{row}"] = f"{name} TOTAL", "Auto-calculated"
        for col in "CDE":
            ws[f"{col}{row}"] = f"=SUM({col}{first}:{col}{last})"
        paint(ws, row, "ABCDE", YELLOW if hidden else TOTAL_FILL, BOLD)
        row += 1

    ws[f"A{GRAND_TOTAL_ROW}"] = "GRAND TOTAL (All Costs)"
    ws[f"F{GRAND_TOTAL_ROW}"] = "Total of all categories"
    for col in "CDE":
        ws[f"{col}{GRAND_TOTAL_ROW}"] = "=" + "+".join(f"{col}{r}" for r in SECTION_TOTAL_ROWS.values())
    paint(ws, GRAND_TOTAL_ROW, "ABCDE", BLUE, WHITE_BOLD)

    for r in range(2, GRAND_TOTAL_ROW + 1):
        for col in "CDE":
            if ws[f"{col}{r}"].value is not None:
                ws[f"{col}{r}"].number_format = NAIRA
                ws[f"{col}{r}"].border = BORDER
    set_widths(ws, {"A": 30, "B": 35, "C": 28, "D": 32, "E": 30, "F": 40})
    ws.freeze_panes = "C2"
    fit_to_page(ws)


def create_benefits_sheet(wb):
    ws = wb.create_sheet(BENEFIT_SHEET)
    header_row(ws, 1, ["Benefit Category", "Annual Value", "Year 1", "Year 2", "Year 3", "Year 4",
                       "Year 5", "Notes", "Treatment", "Matching cost line",
                       "Saving already in cost sheet"])
    last = BENEFIT_TOTAL_ROW - 1
    for name, note, cost_line in BENEFITS:
        r = BENEFIT_ROWS[name]
        ws[f"A{r}"], ws[f"B{r}"], ws[f"H{r}"] = name, 0, note
        for col in "CDEFG":
            # Only extra benefits reach the yearly columns, so no saving is counted twice.
            ws[f"{col}{r}"] = f'=IF($I{r}="{EXTRA}",$B{r},0)'
        ws[f"I{r}"] = IN_COSTS if cost_line else EXTRA
        ws[f"J{r}"] = cost_line or "None"
        if cost_line:
            source = COST_ROWS[cost_line]
            ws[f"K{r}"] = f"='{COST_SHEET}'!C{source}-'{COST_SHEET}'!D{source}"
    r = BENEFIT_TOTAL_ROW
    ws[f"A{r}"], ws[f"H{r}"] = "TOTAL", "Year columns hold extra benefits only"
    for col in "BCDEFGK":
        ws[f"{col}{r}"] = f"=SUM({col}2:{col}{last})"
    ws[f"A{r + 1}"] = "Left out: already in the cost lines"
    ws[f"B{r + 1}"] = f"=B{r}-C{r}"

    for row in range(2, r + 2):
        total = row >= r
        if total:
            paint(ws, row, "A", TOTAL_FILL, BOLD)
        for col in "BCDEFGK":
            cell = ws[f"{col}{row}"]
            if cell.value is not None:
                cell.number_format, cell.border = NAIRA, BORDER
                cell.fill = TOTAL_FILL if total else BENEFIT_FILL
                if total:
                    cell.font = BOLD
    choice = DataValidation(type="list", formula1=f'"{EXTRA},{IN_COSTS}"', allow_blank=False)
    ws.add_data_validation(choice)
    choice.add(f"I2:I{last}")
    set_widths(ws, {"A": 35, **dict.fromkeys("BCDEFG", 18), "H": 36, "I": 12, "J": 30, "K": 20})
    ws.freeze_panes = "B2"
    fit_to_page(ws)


# Row numbers on the analysis sheet, also used by the dashboard.
METRIC_ROWS = {
    "Legacy cost over five years": 12,
    "Digital cost over five years, with setup": 13,
    "Extra benefits counted": 14,
    "Net gain": 15,
    "Setup cost (what was invested)": 16,
    "ROI (net gain / setup cost)": 17,
    "Cost reduction (cost saved / legacy cost)": 18,
    "Yearly gain once running": 19,
    "Payback time": 20,
}
METRIC_VIEWS = ["All cost lines (main result)", "Leaving out hidden costs", "Adding extra benefits"]


def create_analysis_sheet(wb):
    ws = wb.create_sheet(ANALYSIS_SHEET)
    header_row(ws, 1, ["Financial Analysis", "Year 0"] + [f"Year {n}" for n in range(1, YEARS + 1)])
    labels = ["Legacy System Costs", "New Digital/Cloud Costs", "Implementation Costs",
              "Net Saving on Costs (Legacy - Digital - Setup)", "Cumulative Saving on Costs",
              "Extra Benefits (not in cost lines)", "Net Saving with Extra Benefits",
              "Cumulative Saving with Extra Benefits"]
    fills = [COST_FILL] * 3 + [YELLOW] * 2 + [BENEFIT_FILL] + [YELLOW] * 2
    for row, (label, colour) in enumerate(zip(labels, fills), start=2):
        ws[f"A{row}"] = label
        ws[f"A{row}"].font = BOLD
        paint(ws, row, "BCDEFG", colour, BOLD if colour is YELLOW else None)

    total = GRAND_TOTAL_ROW
    previous = None
    for col in "BCDEFG":
        setup_year = col == "B"
        ws[f"{col}2"] = 0 if setup_year else f"='{COST_SHEET}'!C{total}"
        ws[f"{col}3"] = 0 if setup_year else f"='{COST_SHEET}'!D{total}"
        ws[f"{col}4"] = f"='{COST_SHEET}'!E{total}" if setup_year else 0
        ws[f"{col}5"] = f"={col}2-{col}3-{col}4"
        ws[f"{col}6"] = f"={col}5" if setup_year else f"={previous}6+{col}5"
        ws[f"{col}7"] = 0 if setup_year else f"='{BENEFIT_SHEET}'!{col}{BENEFIT_TOTAL_ROW}"
        ws[f"{col}8"] = f"={col}5+{col}7"
        ws[f"{col}9"] = f"={col}8" if setup_year else f"={previous}9+{col}8"
        previous = col
        for row in range(2, 10):
            ws[f"{col}{row}"].number_format, ws[f"{col}{row}"].border = NAIRA, BORDER

    for col, title in zip("ABCD", ["KEY METRICS"] + METRIC_VIEWS):
        cell = ws[f"{col}11"]
        cell.value, cell.fill, cell.font = title, SLATE, WHITE_BOLD
        cell.alignment = Alignment(vertical="center", wrap_text=True)

    hidden = SECTION_TOTAL_ROWS["Hidden Costs"]
    without = lambda col, year_row: f"=SUM(C{year_row}:G{year_row})-{YEARS}*'{COST_SHEET}'!{col}{hidden}"
    ws["B12"], ws["C12"], ws["D12"] = "=SUM(C2:G2)", without("C", 2), "=B12"
    ws["B13"], ws["C13"], ws["D13"] = "=SUM(C3:G3)+B4", without("D", 3) + "+B4", "=B13"
    ws["B14"], ws["C14"], ws["D14"] = 0, 0, "=SUM(C7:G7)"
    for col in "BCD":
        ws[f"{col}15"] = f"={col}12-{col}13+{col}14"
        ws[f"{col}16"] = "=B4"
        ws[f"{col}17"] = f'=IF({col}16=0,"No setup cost",{col}15/{col}16)'
        ws[f"{col}18"] = f'=IF({col}12=0,"No legacy cost",({col}12-{col}13)/{col}12)'
        ws[f"{col}19"] = f"=({col}15+{col}16)/{YEARS}"
        ws[f"{col}20"] = (f'=IF({col}16=0,"No setup cost",'
                          f'IF({col}19<=0,"Never",{col}16/{col}19*12))')
    for label, row in METRIC_ROWS.items():
        ws[f"A{row}"] = label
        ws[f"A{row}"].font = BOLD
        style = {17: PERCENT, 18: PERCENT, 20: MONTHS}.get(row, NAIRA)
        for col in "BCD":
            ws[f"{col}{row}"].number_format, ws[f"{col}{row}"].border = style, BORDER

    notes = [
        "HOW TO READ THIS",
        "Net gain = legacy cost - digital cost - setup cost, plus extra benefits in the last column only.",
        "ROI = net gain divided by the one-time setup cost. 100% means you got the setup cost back and the same again.",
        "Hidden costs are mostly estimates, such as staff time and lost revenue. The middle column shows the result without them.",
        "Extra benefits are softer estimates that no cost line covers. Treat the last column as the hopeful case.",
        "Payback assumes the full saving starts on the first day of Year 1. No discounting, inflation or exchange rate.",
    ]
    for row, note in enumerate(notes, start=22):
        ws[f"A{row}"] = note
    ws["A22"].font = BOLD
    set_widths(ws, {"A": 47, **dict.fromkeys("BCDEFG", 22)})
    ws.row_dimensions[11].height = 32
    fit_to_page(ws)


def create_template(folder="."):
    """Save the empty workbook in `folder` and return its path."""
    wb = Workbook()
    wb.remove(wb.active)
    create_cost_sheet(wb)
    create_benefits_sheet(wb)
    create_analysis_sheet(wb)
    path = Path(folder) / TEMPLATE_NAME
    wb.save(path)
    return path


if __name__ == "__main__":
    print(f"Saved {create_template()}")
