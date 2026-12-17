""""Read the job workbook (Excel) -> optimizer objects. Reports ALL input problems at once."""
import re
import sys
import openpyxl
import optimizer as opt

OFFSET_FIELDS = ["gap_min", "insert_fit_gap", "cutout_offset", "wall_thickness_min", "wall_thickness_std",
                 "top_clearance", "insert_corner_radius", "cutout_corner_radius", "min_cutout_width",
                 "bottom_panel", "top_panel", "pocket_depth", "flatware_max_insert_height",
                 "grid_pitch", "grid_origin_x", "grid_origin_y"]
ORIENT_MODES = ("together", "mixed")
HANDLE_DIRS = ("auto", "right", "left", "front", "back")
STACK_MODES = ("balanced", "full", "auto")


def _rows(ws):
    it = ws.iter_rows(values_only=True)
    header = [str(h).strip().lower() if h is not None else "" for h in next(it)]
    for n, row in enumerate(it, start=2):
        if row[0] is None or str(row[0]).strip() == "":
            continue
        yield n, {h: v for h, v in zip(header, row) if h}


def _num(v):
    if v is None or str(v).strip() == "":
        return None
    return float(v)


def _pattern(v):
    """'6+6+2' or '6,6,2' -> [6, 6, 2]; blank -> None."""
    if v is None or str(v).strip() == "":
        return None
    parts = [p for p in re.split(r"[+,;\s]+", str(v).strip()) if p]
    return [int(float(p)) for p in parts]


def load_workbook_job(path, overrides=None):
    """overrides = {"peg": {"grid_pitch": 1.0}, ...} replaces values read from the Offsets sheet."""
    wb = openpyxl.load_workbook(path, data_only=True)
    errors = []

    def err(sheet, row, msg):
        errors.append(f"{sheet} row {row}: {msg}")

    # ---- Settings
    customer = "Customer"
    for row in wb["Settings"].iter_rows(values_only=True):
        if row[0] and str(row[0]).strip().lower() == "customer" and row[1]:
            customer = str(row[1]).strip()

    # ---- Offsets (per insert type)
    for n, r in _rows(wb["Offsets"]):
        kw = {}
        for f in OFFSET_FIELDS:
            try:
                v = _num(r.get(f))
                if v is None and f == "pocket_depth":
                    v = _num(r.get("panel_recess"))      # old column name
            except ValueError:
                err("Offsets", n, f"{f} is not a number")
                continue
            if v is not None:
                kw[f] = v
        gb = str(r.get("gap_basis") or "cutout").strip().lower()
        if gb not in ("cutout", "item"):
            err("Offsets", n, 'gap_basis must be "cutout" or "item"')
            gb = "cutout"
        kw["gap_basis"] = gb
        opt.INSERT_TYPES[str(r["insert_type"]).strip().lower()] = opt.Offsets(**kw)

    # ---- TallStackWalls: thicker wall for tall plate / bowl stacks (per insert type)
    if "TallStackWalls" in wb.sheetnames:
        for n, r in _rows(wb["TallStackWalls"]):
            name = str(r["insert_type"]).strip().lower()
            if name not in opt.INSERT_TYPES:
                err("TallStackWalls", n, f'insert_type "{name}" is not on the Offsets sheet')
                continue
            try:
                opt.INSERT_TYPES[name].tall_wall_rules.append(
                    (float(r["stack_height_from"]), float(r["wall_thickness"])))
            except (TypeError, ValueError, KeyError):
                err("TallStackWalls", n, "needs numeric stack_height_from and wall_thickness")

    for name, vals in (overrides or {}).items():
        if name not in opt.INSERT_TYPES:
            errors.append(f'overrides: insert type "{name}" is not on the Offsets sheet')
            continue
        valid = OFFSET_FIELDS + ["tall_wall_rules", "gap_basis"]
        bad = [k for k in vals if k not in valid]
        if bad:
            errors.append(f"overrides for {name}: unknown setting(s) {bad}; valid: {valid}")
            continue
        for k, v in vals.items():
            setattr(opt.INSERT_TYPES[name], k,
                    [tuple(x) for x in v] if k == "tall_wall_rules" else (str(v) if k == "gap_basis" else float(v)))

    # ---- Drawers
    drawers = []
    for n, r in _rows(wb["Drawers"]):
        it = str(r.get("insert_type") or "").strip().lower()
        if it not in opt.INSERT_TYPES:
            err("Drawers", n, f'insert_type "{it}" is not on the Offsets sheet')
            continue
        try:
            w, d, h = float(r["width"]), float(r["depth"]), float(r["height"])
        except (TypeError, ValueError):
            err("Drawers", n, "width / depth / height must be numbers (inches)")
            continue
        res = r.get("reserved_for")
        drawers.append(opt.Drawer(str(r["drawer"]).strip(), w, d, h, insert_type=it,
                                  reserved_for=str(res).strip().lower() if res else None))

    # ---- Items catalog
    catalog = {}
    for n, r in _rows(wb["Items"]):
        cid = str(r["item_id"]).strip()
        try:
            shape = str(r.get("shape") or "").strip().lower()
            height = _num(r.get("height"))
            if shape not in ("round", "rect", "keyhole") or not height:
                raise ValueError("needs shape (round / rect / keyhole) and height")
            hdir = str(r.get("handle_dir") or "auto").strip().lower()
            if hdir not in HANDLE_DIRS:
                raise ValueError(f"handle_dir must be one of {HANDLE_DIRS}")
            smode = str(r.get("stack_mode") or "balanced").strip().lower()
            if smode not in STACK_MODES:
                raise ValueError(f"stack_mode must be one of {STACK_MODES}")
            omode = str(r.get("orient_mode") or "together").strip().lower()
            if omode not in ORIENT_MODES:
                raise ValueError(f"orient_mode must be one of {ORIENT_MODES}")
            handle = _num(r.get("handle_length")) or _num(r.get("handle")) or 0.0   # 'handle' = old column name
            hw = _num(r.get("handle_width")) or 0.0
            c = dict(name=str(r.get("name") or cid).strip(), kind=str(r.get("kind") or "misc").strip().lower(),
                     shape=shape, height=height, handle=handle, hw=hw, hdir=hdir,
                     kw=dict(height_of_two=_num(r.get("height_of_two")),
                             max_stack=int(_num(r.get("max_stack")) or 99), stack_mode=smode,
                             orient_mode=omode))
            if shape in ("round", "keyhole"):
                dia = _num(r.get("diameter"))
                if not dia:
                    raise ValueError(f"{shape} item needs diameter (the body diameter)")
                c["dia"] = dia
            if shape == "keyhole" and not (handle > 0 and hw > 0):
                raise ValueError("keyhole needs handle_length and handle_width")
            if shape == "rect":
                w, d = _num(r.get("width")), _num(r.get("depth"))
                if not (w and d):
                    raise ValueError("rect item needs width and depth")
                c["w"], c["d"] = w, d
            catalog[cid] = c
        except (ValueError, TypeError) as e:
            err("Items", n, f"{cid}: {e}")

    # ---- Order
    items, id_by_item = {}, {}
    for n, r in _rows(wb["Order"]):
        cid = str(r["item_id"]).strip()
        if cid not in catalog:
            err("Order", n, f'item_id "{cid}" is not on the Items sheet')
            continue
        try:
            qty = int(float(r["qty"]))
        except (TypeError, ValueError):
            err("Order", n, "qty must be a whole number")
            continue
        c = catalog[cid]
        kw = dict(c["kw"])
        ov = _num(r.get("max_stack_override"))
        if ov:
            kw["max_stack"] = int(ov)
        sm = str(r.get("stack_mode") or "").strip().lower()
        if sm:
            if sm not in STACK_MODES:
                err("Order", n, f"stack_mode must be one of {STACK_MODES}")
                continue
            kw["stack_mode"] = sm
        om = str(r.get("orient_mode") or "").strip().lower()
        if om:
            if om not in ORIENT_MODES:
                err("Order", n, f"orient_mode must be one of {ORIENT_MODES}")
                continue
            kw["orient_mode"] = om
        try:
            pat = _pattern(r.get("stack_pattern"))
        except ValueError:
            err("Order", n, "stack_pattern must look like 6+6+2")
            continue
        if pat and sum(pat) != qty:
            err("Order", n, f"stack_pattern {'+'.join(map(str, pat))} adds up to {sum(pat)} but qty is {qty}")
            continue
        if c["name"] in items:          # same item on two lines: add quantities, drop any exact pattern
            qty += items[c["name"]].qty
            pat = None
        kw["stack_pattern"] = pat
        name = c["name"]
        if c["shape"] == "round":
            it = opt.Item.round_item(name, c["kind"], c["dia"], c["height"], qty, **kw)
        elif c["shape"] == "keyhole":
            it = opt.Item.keyhole_item(name, c["kind"], c["dia"], c["handle"], c["hw"], c["height"], qty,
                                       handle_dir=c["hdir"], **kw)
        else:
            it = opt.Item(name, c["kind"], c["w"], c["d"], c["height"], qty, handle=c["handle"],
                          handle_width=c["hw"], handle_dir=c["hdir"], **kw)
        items[name] = it
        id_by_item[name] = cid

    if not drawers:
        errors.append("Drawers sheet has no usable rows")
    if not items:
        errors.append("Order sheet has no usable rows")
    if errors:
        sys.exit("Please fix these problems in the workbook:\n  " + "\n  ".join(errors))
    return customer, drawers, items, id_by_item