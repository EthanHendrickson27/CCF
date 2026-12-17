"""Result tables -> CSV + Excel, plus an accumulating folder for Power BI.

Coordinates in every table: origin = drawer FRONT-LEFT inside corner, X right, Y toward back, inches.
body_center_* = centre of the round body (the keyhole circle). center_* = centre of the whole footprint
(body + handle). For items without a handle they are the same point.
"""
import csv
import os
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

TABLES = ("pieces", "drawers", "groups", "offsets_used", "summary")


def assign_piece_ids(drawers, res):
    order = {d.name: i for i, d in enumerate(drawers)}
    for n, p in enumerate(sorted(res.placements,
                                 key=lambda p: (order[p.drawer], p.item, p.cx, p.cy)), start=1):
        p.piece_id = n


"""Result tables -> CSV + Excel, plus an accumulating folder for Power BI.

Coordinates: origin = drawer FRONT-LEFT inside corner, X right, Y toward back, inches.
 * *_from_insert_* columns use the INSERT's front-left corner instead (drawer corner + insert_fit_gap).
 * body_center_* = centre of the round body (keyhole circle / plate). center_* = centre of the whole
   footprint (body + handle). Items without a handle: same point.
 * cutout_* = the machined opening: item outline pushed out by cutout_offset.
"""
import csv
import math
import os
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

import optimizer as opt

TABLES = ("pieces", "drawers", "groups", "offsets_used", "summary")


def assign_piece_ids(drawers, res):
    order = {d.name: i for i, d in enumerate(drawers)}
    for n, p in enumerate(sorted(res.placements,
                                 key=lambda p: (order[p.drawer], p.item, p.cx, p.cy)), start=1):
        p.piece_id = n


# ------------------------------------------------------------------ true piece-to-piece distance
_DV = {"right": (1, 0), "left": (-1, 0), "front": (0, 1), "back": (0, -1)}


def _shape(p):
    """Piece outline as primitives in internal drawer coords: ('c', x, y, r) circles, ('r', x0, y0, x1, y1) rects."""
    cx, cy = p.x + p.w / 2, p.y + p.d / 2
    if p.keyhole and p.handle_dir:
        dx, dy = _DV[p.handle_dir]
        bx, by = cx - dx * p.handle_len / 2, cy - dy * p.handle_len / 2
        R, hw, L = p.body_d / 2, p.handle_w, p.body_d / 2 + p.handle_len
        if dx:
            x0, x1 = sorted((bx, bx + dx * L))
            hand = ("r", x0, by - hw / 2, x1, by + hw / 2)
        else:
            y0, y1 = sorted((by, by + dy * L))
            hand = ("r", bx - hw / 2, y0, bx + hw / 2, y1)
        return [("c", bx, by, R), hand]
    if p.round:
        return [("c", cx, cy, p.w / 2)]
    return [("r", p.x, p.y, p.x + p.w, p.y + p.d)]


def _prim_dist(a, b):
    if a[0] == "c" and b[0] == "c":
        return max(0.0, math.hypot(a[1] - b[1], a[2] - b[2]) - a[3] - b[3])
    if a[0] == "r" and b[0] == "r":
        dx = max(a[1] - b[3], b[1] - a[3], 0.0)
        dy = max(a[2] - b[4], b[2] - a[4], 0.0)
        return math.hypot(dx, dy)
    c, r = (a, b) if a[0] == "c" else (b, a)
    nx, ny = min(max(c[1], r[1]), r[3]), min(max(c[2], r[2]), r[4])
    return max(0.0, math.hypot(c[1] - nx, c[2] - ny) - c[3])


def piece_distance(p, q):
    """Shortest distance between the two piece OUTLINES (circle / keyhole / rectangle), inches."""
    return min(_prim_dist(a, b) for a in _shape(p) for b in _shape(q))


def build_tables(run_id, customer, stamp, drawers, items, id_by_item, res, errs):
    dmap = {d.name: d for d in drawers}
    T = {k: [] for k in TABLES}
    base = {"run_id": run_id, "customer": customer}

    for p in sorted(res.placements, key=lambda p: p.piece_id):
        d = dmap[p.drawer]
        o = d.offsets
        off, g = o.cutout_offset, o.insert_fit_gap
        y0, y1 = d.depth - (p.y + p.d), d.depth - p.y            # front-based
        base_z = o.item_floor                                   # bottom panel + bottom pocket
        top_z = base_z + p.stack_height
        insert_top = top_z + o.top_panel + o.pocket_depth         # + top pocket + top panel
        others = [q for q in res.placements if q.drawer == p.drawer and q is not p]
        nearest = min((piece_distance(p, q) for q in others), default="")
        nearest_cut = max(0.0, nearest - 2 * off) if nearest != "" else ""
        row = {**base, "piece_id": p.piece_id, "drawer": p.drawer,
               "insert_type": d.insert_type, "item_id": id_by_item[p.item], "item": p.item,
               "kind": p.kind, "shape": "keyhole" if p.keyhole else ("round" if p.round else "rect"),
               "stack_units": p.units, "stack_height_in": p.stack_height,
               "base_z_in": round(base_z, 3), "top_z_in": round(top_z, 3),
               "insert_top_z_in": round(insert_top, 3),
               "clearance_to_drawer_top_in": round(d.height - insert_top, 3),
               "nearest_piece_in": round(nearest, 3) if nearest != "" else "",
               "nearest_cutout_in": round(nearest_cut, 3) if nearest_cut != "" else "",
               "body_center_x_in": p.body_cx, "body_center_y_in": p.body_cy,
               "body_center_x_from_insert_in": round(p.body_cx - g, 3),
               "body_center_y_from_insert_in": round(p.body_cy - g, 3),
               "center_x_in": round(p.cx, 3), "center_y_in": round(p.cy, 3),
               "body_diameter_in": p.body_d if p.keyhole else "",
               "handle_width_in": p.handle_w if p.keyhole else "",
               "handle_length_in": p.handle_len if p.handle_len else "",
               "handle_direction": p.handle_dir, "rotated_90": int(p.rot90),
               "width_in": p.w, "depth_in": p.d,
               "cutout_width_in": round(p.w + 2 * off, 3), "cutout_depth_in": round(p.d + 2 * off, 3),
               "cutout_body_diameter_in": round(p.body_d + 2 * off, 3) if (p.keyhole or p.round) else "",
               "cutout_handle_slot_width_in": round(p.handle_w + 2 * off, 3) if p.keyhole else "",
               "cutout_inner_corner_radius_in": o.cutout_corner_radius,
               "x0_in": round(p.x, 3), "y0_in": round(y0, 3),
               "x1_in": round(p.x + p.w, 3), "y1_in": round(y1, 3)}
        T["pieces"].append(row)

    for d in drawers:
        o = d.offsets
        ps = [p for p in res.placements if p.drawer == d.name]
        ih = opt.insert_height(d)
        tallest = max((p.stack_height for p in ps), default=0.0)
        need = tallest + o.height_overhead if ps else 0.0
        gaps = [piece_distance(a, b) for k, a in enumerate(ps) for b in ps[k + 1:]]
        T["drawers"].append({**base, "drawer": d.name, "insert_type": d.insert_type,
                             "width_in": d.width, "depth_in": d.depth, "height_in": d.height,
                             "insert_width_in": round(d.width - 2 * o.insert_fit_gap, 3),
                             "insert_depth_in": round(d.depth - 2 * o.insert_fit_gap, 3),
                             # ---- height stack-up: stack + bottom panel + bottom pocket + top pocket + top panel
                             "top_clearance_in": o.top_clearance,
                             "insert_height_max_in": round(ih, 3),
                             "bottom_panel_in": o.bottom_panel, "top_panel_in": o.top_panel,
                             "pocket_depth_each_in": o.pocket_depth,
                             "height_overhead_in": round(o.height_overhead, 3),
                             "max_stack_height_in": round(ih - o.height_overhead, 3),
                             "item_floor_z_in": round(o.item_floor, 3),
                             "tallest_stack_in": round(tallest, 3),
                             "core_height_needed_in": round(tallest, 3),
                             "insert_height_needed_in": round(need, 3),
                             "height_headroom_in": round(ih - need, 3) if ps else "",
                             # ---- spacing check
                             "min_piece_gap_in": round(min(gaps), 3) if gaps else "",
                             "min_cutout_gap_in": round(max(0.0, min(gaps) - 2 * o.cutout_offset), 3) if gaps else "",
                             "required_gap_in": o.gap_min, "gap_measured_between": o.gap_basis,
                             "required_piece_gap_in": round(o.item_gap, 3),
                             "insert_corner_radius_in": o.insert_corner_radius,
                             "reserved_for": d.reserved_for or "", "floor_used_pct": res.utilization[d.name],
                             "pieces": len(ps), "units": sum(p.units for p in ps)})

    for b in res.blocks:
        d = dmap[b.drawer]
        o = d.offsets
        mw = min(b.wall_left, b.wall_right, b.wall_front, b.wall_back)
        T["groups"].append({**base, "drawer": b.drawer, "insert_type": d.insert_type,
                            "item": b.item, "stack_config": "+".join(map(str, b.stacks)),
                            "units": sum(b.stacks), "tallest_stack_in": b.max_stack_height,
                            "handle_direction": b.hdir, "rotated_90": int(b.rotated),
                            "preferred_wall_in": b.want_wall,
                            "preferred_wall_thickness_in": round(b.want_wall - o.insert_fit_gap - o.cutout_offset, 3),
                            "wall_left_in": b.wall_left, "wall_right_in": b.wall_right,
                            "wall_front_in": b.wall_front, "wall_back_in": b.wall_back,
                            "min_wall_in": mw,
                            "min_wall_thickness_in": round(mw - o.insert_fit_gap - o.cutout_offset, 3)})

    for name in sorted({d.insert_type for d in drawers}):
        o = dmap[next(d.name for d in drawers if d.insert_type == name)].offsets
        T["offsets_used"].append({**base, "insert_type": name, "gap_min": o.gap_min, "gap_basis": o.gap_basis,
                                  "insert_fit_gap": o.insert_fit_gap, "cutout_offset": o.cutout_offset,
                                  "wall_thickness_min": o.wall_thickness_min,
                                  "wall_thickness_std": o.wall_thickness_std,
                                  "tall_wall_rules": "; ".join(f">= {h}in: {t}in" for h, t in sorted(o.tall_wall_rules)),
                                  "top_clearance": o.top_clearance,
                                  "insert_corner_radius": o.insert_corner_radius,
                                  "cutout_corner_radius": o.cutout_corner_radius,
                                  "min_cutout_width": o.min_cutout_width,
                                  "bottom_panel": o.bottom_panel, "top_panel": o.top_panel,
                                  "pocket_depth": o.pocket_depth,
                                  "flatware_max_insert_height": o.flatware_max_insert_height,
                                  "grid_pitch": o.grid_pitch,
                                  "grid_origin_x": o.grid_origin_x, "grid_origin_y": o.grid_origin_y})

    T["summary"].append({**base, "run_time": stamp, "hard_rules": "PASS" if not errs else "FAIL: " + "; ".join(errs),
                         "units_unplaced": sum(res.unplaced.values()),
                         "unplaced_detail": "; ".join(f"{k} x{v}" for k, v in res.unplaced.items()),
                         "groups_split": len(res.split_groups), "split_detail": "; ".join(res.split_groups),
                         "drawers_used": len(res.drawers_used), "wall_shortfall_in": res.shortfall,
                         "notes": "; ".join(res.notes)})
    return T


def write_csvs(T, folder):
    os.makedirs(folder, exist_ok=True)
    for k, rows in T.items():
        if rows:
            with open(os.path.join(folder, f"{k}.csv"), "w", newline="", encoding="utf-8-sig") as f:
                w = csv.DictWriter(f, fieldnames=list(rows[0]))
                w.writeheader()
                w.writerows(rows)


def append_powerbi(T, folder, run_id):
    """Fixed-name CSVs that grow with every run (re-running a job replaces its own rows)."""
    os.makedirs(folder, exist_ok=True)
    for k, rows in T.items():
        if not rows:
            continue
        path = os.path.join(folder, f"{k}.csv")
        keep = []
        if os.path.exists(path):
            with open(path, newline="", encoding="utf-8-sig") as f:
                old = list(csv.DictReader(f))
            # if the table's columns changed since the last run, start that file fresh
            if old and set(old[0]) == set(rows[0]):
                keep = [r for r in old if r["run_id"] != run_id]
        with open(path, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.DictWriter(f, fieldnames=list(rows[0]))
            w.writeheader()
            w.writerows(keep + rows)


def write_xlsx(T, path):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for k, rows in T.items():
        if not rows:
            continue
        ws = wb.create_sheet(k)
        cols = list(rows[0])
        ws.append(cols)
        for c in ws[1]:
            c.font, c.fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1F4E78")
        for r in rows:
            ws.append([r[c] for c in cols])
        for i, c in enumerate(cols, start=1):
            ws.column_dimensions[get_column_letter(i)].width = max(12, min(30, len(c) + 3))
        ws.freeze_panes = "A2"
    wb.save(path)