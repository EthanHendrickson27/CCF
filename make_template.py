"""Create DrawerJob.xlsx - the input workbook (with example data and dropdowns)."""
import os
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.worksheet.datavalidation import DataValidation

wb = openpyxl.Workbook()
HDR = PatternFill("solid", fgColor="1F4E78")
INPUT = PatternFill("solid", fgColor="FFF2CC")


def sheet(name, headers, rows, widths=None, first=False):
    ws = wb.active if first else wb.create_sheet()
    ws.title = name
    ws.append(headers)
    for c in ws[1]:
        c.font, c.fill = Font(bold=True, color="FFFFFF"), HDR
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    for r in rows:
        ws.append(r)
    for i, h in enumerate(headers):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i + 1)].width = (widths or {}).get(h, 14)
    ws.freeze_panes = "A2"
    return ws


# ---------------- README
ws = wb.active
ws.title = "README"
for line in [
    "DRAWER LAYOUT JOB WORKBOOK   (all dimensions in INCHES)",
    "",
    "Settings : customer name for the run.",
    "Order    : which items and how many (item_id dropdown comes from the Items sheet).",
    "Drawers  : inside dimensions of each drawer + its insert type (dropdown from Offsets sheet).",
    "           Put 'flatware' in reserved_for to keep a drawer out of the dish layout.",
    "Items    : one row per scanned item. shape = round (diameter) | rect (width, depth) | keyhole (mugs).",
    "           keyhole = round body (diameter) + handle: handle_width across, handle_length = how far it sticks out PAST the body.",
    "           handle_dir = auto | right | left | front | back (every mug in a group points the same way).",
    "           stack_mode = balanced (5+5+4) | full (6+6+2, tallest stacks first) | auto (optimizer chooses). Blank = balanced.",
    "Order    also accepts stack_mode (overrides Items) and stack_pattern, an exact split like 6+6+2 (must add up to qty).",
    "           height_of_two = height of TWO items stacked (blank = not stackable). max_stack = most units per stack.",
    "Offsets  : one row per insert type. gap_min / wall_min are HARD minimums.",
    "           wall_rate / wall_max = soft rule pushing taller stacks away from walls.",
    "           grid_pitch > 0 snaps piece CENTERS to a grid (peg holes). 0 = free placement (foam).",
    "           grid_origin_x / _y = first grid point, measured from the drawer FRONT-LEFT inside corner.",
    "",
    "Coordinates in the results: origin = drawer FRONT-LEFT inside corner, X to the right, Y toward the back.",
    "Then run:  python run_job.py DrawerJob.xlsx",
]:
    ws.append([line])
ws["A1"].font = Font(bold=True, size=13)
ws.column_dimensions["A"].width = 110

sheet("Settings", ["setting", "value"], [["Customer", "Example_Customer"]], {"setting": 16, "value": 28})

sheet("Order", ["item_id", "qty", "max_stack_override", "stack_mode", "stack_pattern"], [
    ["DINNER_PLATE_A", 14, None, None, None],
    ["SALAD_PLATE_A", 14, None, "full", None],      # 'full' = tallest stacks first, e.g. 6+6+2 (uneven)
    ["BOWL_A", 14, None, None, None],
    ["MUG_A", 14, None, None, None],
    ["RAMEKIN_A", 8, None, None, None],
    ["PLATTER_A", 2, None, None, None]], {"item_id": 22, "stack_mode": 14, "stack_pattern": 14})

sheet("Drawers", ["drawer", "width", "depth", "height", "insert_type", "reserved_for"], [
    ["Deep-1", 30, 22, 9, "foam", None], ["Mid-2", 30, 22, 6, "peg", None],
    ["Shallow-3", 24, 20, 3.5, "foam", None], ["Flatware-4", 20, 18, 3, "foam", "flatware"]],
    {"drawer": 16, "insert_type": 14, "reserved_for": 14})

sheet("Items", ["item_id", "name", "kind", "shape", "diameter", "width", "depth", "handle_length",
                "handle_width", "handle_dir", "height", "height_of_two", "max_stack", "stack_mode"], [
    ["DINNER_PLATE_A", "Dinner plate", "plate", "round", 10.75, None, None, None, None, None, 1.0, 1.5, 7, None],
    ["SALAD_PLATE_A", "Salad plate", "plate", "round", 8.5, None, None, None, None, None, 0.8, 1.2, 7, None],
    ["BOWL_A", "Bowl", "bowl", "round", 6.5, None, None, None, None, None, 2.75, 3.75, 4, None],
    ["RAMEKIN_A", "Ramekin", "bowl", "round", 4.0, None, None, None, None, None, 1.8, 3.0, None, None],
    # keyhole = round body (diameter) + handle (handle_width wide, handle_length sticking out past the body)
    ["MUG_A", "Mug", "mug", "keyhole", 3.3, None, None, 1.2, 0.8, "auto", 3.9, None, None, None],
    ["PLATTER_A", "Serving platter", "misc", "rect", None, 15, 11, None, None, None, 1.2, 1.8, None, None]],
    {"item_id": 18, "name": 18, "handle_length": 14, "handle_width": 14, "handle_dir": 12, "stack_mode": 12})

ws = sheet("Offsets", ["insert_type", "gap_min", "wall_min", "wall_rate", "wall_max", "top_clearance",
                       "grid_pitch", "grid_origin_x", "grid_origin_y", "notes"], [
    ["foam", 0.5, 0.2, 0.05, 1.0, 0.5, 0, 0, 0, "PLACEHOLDER: only gap_min/wall_min are your numbers"],
    ["peg", 0.5, 0.2, 0.05, 1.0, 0.5, 1.0, 0.5, 0.5, "PLACEHOLDER: set the real peg-hole pitch/origin"]],
    {"insert_type": 14, "notes": 60})

# fill colour marks the editable cells
for w in wb.worksheets[2:]:
    for row in w.iter_rows(min_row=2):
        for c in row:
            c.fill = INPUT

# dropdowns
dv_it = DataValidation(type="list", formula1="=Offsets!$A$2:$A$20", allow_blank=True)
dv_item = DataValidation(type="list", formula1="=Items!$A$2:$A$500", allow_blank=True)
dv_shape = DataValidation(type="list", formula1='"round,rect,keyhole"', allow_blank=True)
wb["Drawers"].add_data_validation(dv_it); dv_it.add("E2:E50")
wb["Order"].add_data_validation(dv_item); dv_item.add("A2:A100")
wb["Items"].add_data_validation(dv_shape); dv_shape.add("D2:D500")
dv_hdir = DataValidation(type="list", formula1='"auto,right,left,front,back"', allow_blank=True)
dv_smode = DataValidation(type="list", formula1='"balanced,full,auto"', allow_blank=True)
dv_smode2 = DataValidation(type="list", formula1='"balanced,full,auto"', allow_blank=True)
wb["Items"].add_data_validation(dv_hdir); dv_hdir.add("J2:J500")
wb["Items"].add_data_validation(dv_smode); dv_smode.add("N2:N500")
wb["Order"].add_data_validation(dv_smode2); dv_smode2.add("D2:D100")

out = "DrawerJob_NEW.xlsx" if os.path.exists("DrawerJob.xlsx") else "DrawerJob.xlsx"
wb.save(out)          # never overwrites an existing DrawerJob.xlsx
print("wrote", out)