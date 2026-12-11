"""Build Edd's 'Rate Competitor' tab from the scraped rows.

The layout (areas, House of Fisher properties, competitor groups and which
Booking.com room names to use) lives in rate_competitor.json, so it can be
changed without rebuilding the exe.
"""
import json
from pathlib import Path

from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

SHEET_NAME = "Rate Competitor"

# Styling copied from Edd's sheet
MONEY = '_-"£"* #,##0.00_-;\\-"£"* #,##0.00_-;_-"£"* "-"??_-;_-@_-'
PERCENT = "0%"
THIN = Side(style="thin", color="FF000000")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
CENTRE = Alignment(horizontal="center", vertical="center")
AREA_FILL = PatternFill("solid", fgColor="FFD0CECE")
HOF_FILL = PatternFill("solid", fgColor="FFFBE2D5")
MISSING_FILL = PatternFill("solid", fgColor="FFF2F2F2")
GREEN = (Font(color="FF006100"), PatternFill(bgColor="FFC6EFCE"))
RED = (Font(color="FF9C0006"), PatternFill(bgColor="FFFFC7CE"))


def load_layout(path: Path):
    if not path.exists():
        return None
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def _norm(text):
    return " ".join(str(text).split()).casefold()


class PriceLookup:
    """Finds a price in the scraped rows by property name and preferred room names."""

    def __init__(self, rows):
        self.prices = {}
        for row in rows:
            if row.get("Price") is None or not row.get("Room Type"):
                continue
            key = (_norm(row["Property Title"]), _norm(row["Room Type"]))
            self.prices.setdefault(key, row["Price"])

    def find(self, prop, room_names):
        """Return (price, matched room name), or (None, None) if not found."""
        if not prop:
            return None, None
        for name in room_names:
            price = self.prices.get((_norm(prop), _norm(name)))
            if price is not None:
                return round(price), name
        return None, None


def _cell(ws, row, col, value=None, fill=None, fmt=None, bold=False, comment=None):
    c = ws.cell(row=row, column=col, value=value)
    c.border = BORDER
    c.alignment = CENTRE
    if fill:
        c.fill = fill
    if fmt:
        c.number_format = fmt
    if bold:
        c.font = Font(bold=True)
    if comment:
        from openpyxl.comments import Comment
        c.comment = Comment(comment, "Price scraper")
    return c


def add_rate_competitor_sheet(workbook, rows, layout, start, end):
    """Add the 'Rate Competitor' tab to an openpyxl workbook. Returns a list of warnings."""
    ws = workbook.create_sheet(SHEET_NAME, 0)  # first tab, so it opens on this
    lookup = PriceLookup(rows)
    warnings = []
    diff_cells = []

    ws["A1"] = f"Dates - {start:%d.%m.%y} - {end:%d.%m.%y}"
    ws["A1"].font = Font(bold=True, size=12)
    r = 3

    for area in layout["areas"]:
        _cell(ws, r, 1, area["name"], fill=AREA_FILL).font = Font(bold=True, size=14, color="FFFF0000")
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2 + len(area["hof"]) + 1)
        r += 1

        # House of Fisher properties: one block each, remembering where each room price is
        hof_cells = []  # per HOF property: {room label: "C5"}
        for hof in area["hof"]:
            _cell(ws, r, 1, hof["label"], fill=HOF_FILL)
            _cell(ws, r, 2, "RT", fill=HOF_FILL)
            _cell(ws, r, 3, "Price", fill=HOF_FILL)
            r += 1
            cells = {}
            for room_label, names in hof["rooms"].items():
                price, _ = lookup.find(hof["property"], names)
                if price is None:
                    warnings.append(f"{hof['label']} {room_label}: no price found")
                _cell(ws, r, 2, room_label, fill=HOF_FILL)
                _cell(ws, r, 3, price, fill=HOF_FILL, fmt=MONEY)
                cells[room_label] = f"C{r}"
                r += 1
            hof_cells.append(cells)
            r += 1

        # Competitor groups, compared against every HOF property in the area with that room
        for group in area["groups"]:
            compare = [(hof, cells[group["room"]]) for hof, cells in zip(area["hof"], hof_cells)
                       if group["room"] in cells]
            _cell(ws, r, 1, f"{group['room']} comparison", bold=True)
            _cell(ws, r, 2, "RT")
            _cell(ws, r, 3, "Price")
            for i, (hof, _) in enumerate(compare):
                heading = "Difference %" if len(compare) == 1 else f"Difference % {hof['short']}"
                _cell(ws, r, 4 + i, heading)
            r += 1
            for comp in group["competitors"]:
                price, matched = lookup.find(comp["property"], comp["rooms"])
                note = None
                if comp["property"] is None:
                    note = "Not in property_urls.json, so not scraped."
                elif price is None:
                    note = "No price found. Looked for: " + ", ".join(comp["rooms"])
                    warnings.append(f"{comp['label']} ({comp['room_label']}): no price found")
                _cell(ws, r, 1, comp["label"])
                _cell(ws, r, 2, comp["room_label"])
                _cell(ws, r, 3, price, fmt=MONEY, fill=MISSING_FILL if price is None else None, comment=note)
                for i, (_, hof_cell) in enumerate(compare):
                    formula = f'=IF(OR({hof_cell}="",C{r}=""),"",{hof_cell}/C{r}-1)'
                    c = _cell(ws, r, 4 + i, formula, fmt=PERCENT)
                    diff_cells.append(c.coordinate)
                r += 1
            r += 1
        r += 1

    # Green when House of Fisher is cheaper, red when it's dearer (as in Edd's sheet)
    if diff_cells:
        ranges = " ".join(diff_cells)
        font, fill = GREEN
        ws.conditional_formatting.add(ranges, CellIsRule(operator="lessThan", formula=["0"], font=font, fill=fill))
        font, fill = RED
        ws.conditional_formatting.add(ranges, CellIsRule(operator="greaterThan", formula=["0"], font=font, fill=fill))

    for col, width in zip("ABCDEF", (30.7, 23.6, 12.7, 17.4, 17.4, 17.4)):
        ws.column_dimensions[col].width = width
    ws.sheet_view.showGridLines = False
    # Print one page wide
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    return warnings
