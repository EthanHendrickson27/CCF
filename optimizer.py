"""
Drawer insert optimizer core   (ALL DIMENSIONS IN INCHES)
-------------------------------------------------------
Packs customer dish groups ("14 x dinner plate") into a set of drawers.

Design standards (set per insert type, so foam and peg each have their own profile):
  HARD  gap_min               0.5"    minimum distance between any two parts - measured between their
                                      CUTOUT outlines (gap_basis = "cutout") or the items (gap_basis = "item")
  HARD  wall_thickness_min    0.41"   web between a cutout edge and the insert edge (std 0.50")
        cutout_offset         0.125"  cutout outline sits this far outside the item
        insert_fit_gap        0.055"  insert edge stays this far inside the drawer wall (each side)
  => hard item-to-drawer-wall distance = fit gap + wall thickness min + cutout offset
  SOFT  tall plate/bowl stacks on foam get a thicker wall (0.70" / 0.80") - see tall_wall_rules
        top_clearance         0.25"   safe clearance below the drawer's max height
        TOTAL insert height = stack height + bottom panel + top panel + a machining pocket top and bottom
                              (0.062 + 0.062 + 0.027 + 0.027); it must stay <= drawer height - top_clearance
        flatware inserts are capped at 2.5" tall

Like items stay together: each group becomes one contiguous block of pockets,
kept in a single drawer unless nothing can hold it.

Objective (lexicographic, lower = better):
  units that don't fit > groups split across drawers > total wall-offset shortfall
  > drawers used > (more consolidated free space)

Used by run_job.py. Not meant to be run directly.
"""
from __future__ import annotations
import math
import random
from dataclasses import dataclass, field
from typing import Optional

EPS = 1e-6

# direction a handle points, in internal drawer coords (x = right, y grows toward the FRONT)
DIRV = {"": (0, 0), "right": (1, 0), "left": (-1, 0), "front": (0, 1), "back": (0, -1)}


# =============================================================== inputs
@dataclass
class Offsets:
    gap_min: float = 0.5               # HARD: minimum distance between any two parts
    gap_basis: str = "cutout"          # "cutout": gap_min is measured between CUTOUT outlines (items end up
                                       #           gap_min + 2*cutout_offset apart); "item": between the items
    insert_fit_gap: float = 0.055      # insert edge to drawer wall, each side
    cutout_offset: float = 0.125       # cutout outline offset from the item (plates, bowls, flatware ...)
    wall_thickness_min: float = 0.41   # HARD: cutout edge to insert edge (absolute smallest)
    wall_thickness_std: float = 0.50   # standard cutout-edge-to-insert-edge thickness (preferred)
    tall_wall_rules: list = field(default_factory=list)   # [(stack_height_from, wall_thickness)] plates/bowls
    top_clearance: float = 0.25        # safe clearance below the drawer's max height
    insert_corner_radius: float = 0.125   # outside corner radius of the insert
    cutout_corner_radius: float = 0.25    # inside corner radius of cutouts
    min_cutout_width: float = 0.38     # smallest cutout dimension (flatware knife blade)
    bottom_panel: float = 0.0          # laminate panel under the core (0.062); ADDED to the total height
    top_panel: float = 0.0             # laminate panel over the core (0.062); ADDED to the total height
    pocket_depth: float = 0.0          # machining pocket (0.027), one on top AND one on the bottom; ADDED to the height
    flatware_max_insert_height: float = 2.5
    grid_pitch: float = 0.0     # >0: piece CENTERS snap to a grid of this spacing (e.g. peg holes)
    grid_origin_x: float = 0.0  # where the grid starts, measured from drawer front-left corner
    grid_origin_y: float = 0.0

    @property
    def item_gap(self) -> float:
        """Hard minimum distance between two ITEM outlines (what the packer enforces)."""
        return self.gap_min + (2 * self.cutout_offset if self.gap_basis == "cutout" else 0.0)

    @property
    def height_overhead(self) -> float:
        """Height added around the item stack: bottom panel + bottom pocket + top pocket + top panel."""
        return self.bottom_panel + self.top_panel + 2 * self.pocket_depth

    @property
    def item_floor(self) -> float:
        """Height of the item floor above the drawer floor (bottom panel + bottom pocket)."""
        return self.bottom_panel + self.pocket_depth

    @property
    def wall_min(self) -> float:
        """HARD minimum distance from an item to the DRAWER wall."""
        return self.insert_fit_gap + self.wall_thickness_min + self.cutout_offset

    def want(self, stack_h: float, kind: str = "") -> float:
        """Preferred item-to-drawer-wall distance for a block whose tallest stack is stack_h."""
        t = self.wall_thickness_std
        if kind in ("plate", "bowl"):
            for h0, th in sorted(self.tall_wall_rules):
                if stack_h >= h0 - EPS:
                    t = th
        return max(t, self.wall_thickness_min) + self.insert_fit_gap + self.cutout_offset


# Offset profiles per insert style. These defaults are overwritten by the Offsets and
# TallStackWalls sheets in DrawerJob.xlsx every run (excel_io.py), so edit the numbers THERE.
INSERT_TYPES = {
    "foam": Offsets(bottom_panel=0.062, top_panel=0.062, pocket_depth=0.027,
                    tall_wall_rules=[(3.0, 0.70), (5.0, 0.80)]),
    "peg": Offsets(bottom_panel=0.062, top_panel=0.062, pocket_depth=0.027),   # no tall-stack wall rule
}


@dataclass
class Drawer:
    name: str
    width: float                 # inner X, inches
    depth: float                 # inner Y, inches
    height: float                # inner usable Z, inches
    insert_type: str = "foam"        # "foam" | "peg" (any key in INSERT_TYPES)
    reserved_for: Optional[str] = None   # e.g. "flatware": only that kind goes here; dishes never do
    offsets: Optional[Offsets] = None

    def __post_init__(self):
        if self.offsets is None:
            self.offsets = INSERT_TYPES[self.insert_type]


@dataclass
class Item:
    name: str
    kind: str                    # plate | bowl | mug | misc | flatware ...
    width: float                 # diameter for round items
    depth: float                 # diameter for round items
    height: float                # single-unit height
    qty: int = 1
    height_of_two: Optional[float] = None   # height of 2 stacked; None = not stackable
    max_stack: int = 99          # ergonomic/customer cap on units per stack
    handle: float = 0.0          # handle LENGTH: how far it sticks out past the body
    rotatable: bool = True
    allowed_drawers: Optional[list[str]] = None
    round: bool = False
    keyhole: bool = False        # circular body + rectangular handle (mugs)
    handle_width: float = 0.0    # keyhole handle width (0 = treat the handle as full body width)
    handle_dir: str = "auto"     # auto | right | left | front | back  (all pieces in a group match)
    stack_mode: str = "balanced" # balanced (5/5/4) | full (6/6/2 - tallest stacks first) | auto (search decides)
    stack_pattern: Optional[list[int]] = None   # exact stack sizes, e.g. [6, 6, 2]; must add up to qty
    orient_mode: str = "together"   # together = every piece in the group faces the same way
                                    # mixed    = turn some 90 deg ONLY if that is needed to fit the group in one drawer

    @classmethod
    def round_item(cls, name, kind, diameter, height, qty, height_of_two=None, **kw):
        return cls(name, kind, diameter, diameter, height, qty,
                   height_of_two=height_of_two, round=True, **kw)

    @classmethod
    def keyhole_item(cls, name, kind, diameter, handle_length, handle_width, height, qty,
                     height_of_two=None, **kw):
        """Circle of `diameter` + a handle `handle_width` wide sticking out `handle_length` past the body."""
        return cls(name, kind, diameter, max(diameter, handle_width), height, qty,
                   height_of_two=height_of_two, handle=handle_length, keyhole=True,
                   handle_width=handle_width, **kw)

    @property
    def pitch(self) -> float:
        return (self.height_of_two - self.height) if self.height_of_two else 0.0

    def footprint(self) -> tuple[float, float]:
        return self.width + self.handle, self.depth

    def stack_height(self, n: int) -> float:
        return self.height + (n - 1) * self.pitch


def all_orientations(it: Item):
    """The two footprint orientations an item can take: [(rotated?, handle direction), ...]."""
    fw, fd = it.footprint()
    if it.handle > 0:
        a = it.handle_dir if it.handle_dir in ("right", "left") else "right"
        b = it.handle_dir if it.handle_dir in ("front", "back") else "back"
        return [(False, a), (True, b)]
    if abs(fw - fd) > EPS:
        return [(False, ""), (True, "")]
    return [(False, "")]


def orientations(it: Item):
    """Orientations allowed for a block of this item (respects handle_dir and rotatable)."""
    al = all_orientations(it)
    if it.handle > 0 and it.handle_dir in ("front", "back"):
        return [al[1]]
    if it.handle > 0 and it.handle_dir in ("right", "left"):
        return [al[0]]
    return al if it.rotatable else [al[0]]


def make_sizes(qty: int, cap: int, extra: int, how: str) -> list[int]:
    """Split qty into stacks of at most cap. 'full' = tallest stacks first (uneven), else balanced."""
    if how == "full":
        full, rem = divmod(qty, cap)
        return [cap] * full + ([rem] if rem else [])
    k = min(qty, math.ceil(qty / cap) + extra)
    return balanced(qty, k)


# =============================================================== packer
class MaxRects:
    def __init__(self, w: float, h: float):
        self.w, self.h = w, h
        self.free = [(0.0, 0.0, w, h)]
        self.used = 0.0

    def copy(self) -> "MaxRects":
        m = MaxRects.__new__(MaxRects)
        m.w, m.h, m.free, m.used = self.w, self.h, list(self.free), self.used
        return m

    @staticmethod
    def _align(v, grid_phase):
        if not grid_phase:
            return v
        g, phase = grid_phase
        return phase + math.ceil((v - phase) / g - EPS) * g

    def place(self, w: float, h: float, ax=None, ay=None):
        """ax / ay = (grid, phase): force the rect origin onto  phase + k*grid  along that axis."""
        best = None
        for fx, fy, fw, fh in self.free:
            x, y = self._align(fx, ax), self._align(fy, ay)
            if x + w <= fx + fw + EPS and y + h <= fy + fh + EPS:
                rw, rh = fx + fw - x, fy + fh - y
                score = (min(rw - w, rh - h), max(rw - w, rh - h))
                if best is None or score < best[0]:
                    best = (score, x, y)
        if best is None:
            return None
        score, x, y = best
        self._split(x, y, w, h)
        self.used += w * h
        return x, y, score

    def _split(self, x, y, w, h):
        new = []
        for fx, fy, fw, fh in self.free:
            if x >= fx + fw - EPS or x + w <= fx + EPS or y >= fy + fh - EPS or y + h <= fy + EPS:
                new.append((fx, fy, fw, fh))
                continue
            if x > fx:
                new.append((fx, fy, x - fx, fh))
            if x + w < fx + fw:
                new.append((x + w, fy, fx + fw - x - w, fh))
            if y > fy:
                new.append((fx, fy, fw, y - fy))
            if y + h < fy + fh:
                new.append((fx, y + h, fw, fy + fh - y - h))
        pruned = []
        for i, a in enumerate(new):
            dominated = False
            for j, b in enumerate(new):
                if i != j and (b[0] <= a[0] + EPS and b[1] <= a[1] + EPS and
                               b[0] + b[2] >= a[0] + a[2] - EPS and b[1] + b[3] >= a[1] + a[3] - EPS):
                    if a != b or j < i:
                        dominated = True
                        break
            if not dominated:
                pruned.append(a)
        self.free = pruned

    def largest_free(self) -> float:
        return max((w * h for _, _, w, h in self.free), default=0.0)


# =============================================================== helpers
def insert_height(d: Drawer) -> float:
    """Tallest the insert (and any stack standing in it) may be: drawer height minus the safe clearance,
    and never over the flatware limit in a flatware drawer."""
    h = d.height - d.offsets.top_clearance
    if d.reserved_for == "flatware":
        h = min(h, d.offsets.flatware_max_insert_height)
    return h


def stack_cap(it: Item, d: Drawer) -> int:
    """Max units per stack: the stack plus panels and pockets must fit under the insert height limit."""
    max_h = insert_height(d) - d.offsets.height_overhead
    if it.height > max_h + EPS:
        return 0
    if it.pitch <= 0:
        return 1
    return max(1, min(it.max_stack, int((max_h - it.height) // it.pitch + EPS) + 1))


def balanced(qty: int, k: int) -> list[int]:
    base, rem = divmod(qty, k)
    return [base + 1] * rem + [base] * (k - rem)


def grid_shapes(k: int):
    out = []
    for r in range(1, k + 1):
        c = math.ceil(k / r)
        if r * c == k or r * c - k < min(r, c):
            out.append((r, c))
    return out


@dataclass
class Block:
    item: Item
    drawer: Drawer
    sizes: list[int]
    rows: int
    cols: int
    cw: float            # item footprint as oriented in the grid
    cd: float
    x: float             # actual item extent, drawer coords (inches)
    y: float
    w: float
    h: float
    want: float          # preferred wall offset for this block
    rot: bool = False    # True = items turned 90 deg about Z (matters for mugs / non-round)
    pitch_x: float = 0.0  # centre-to-centre spacing between cells
    pitch_y: float = 0.0
    hdir: str = ""       # handle direction for this block ("" = no handle)

    def shortfall(self) -> float:
        d = self.drawer
        return (max(0, self.want - self.x) + max(0, self.want - (d.width - self.x - self.w)) +
                max(0, self.want - self.y) + max(0, self.want - (d.depth - self.y - self.h)))


@dataclass
class Candidate:
    drawer: Drawer
    sizes: list[int]
    rows: int
    cols: int
    cw: float
    cd: float
    bw: float
    bd: float
    px: float
    py: float
    fit: tuple
    after: MaxRects
    left: float
    rot: bool = False
    pitch_x: float = 0.0
    pitch_y: float = 0.0
    hdir: str = ""


def new_packer(d: Drawer) -> MaxRects:
    o = d.offsets
    # each packed rect carries one gap_min on its far side, so add one back to the region
    return MaxRects(d.width - 2 * o.wall_min + o.item_gap, d.depth - 2 * o.wall_min + o.item_gap)


def candidates(it: Item, d: Drawer, packer: MaxRects, sizes: list[int], orients=None) -> list[Candidate]:
    o = d.offsets
    g = o.grid_pitch
    fw, fd = it.footprint()
    md = max(0.0, o.min_cutout_width - 2 * o.cutout_offset)      # cutouts can't be narrower than min_cutout_width
    fw, fd = max(fw, md), max(fd, md)
    k = len(sizes)
    out = []
    for rot, hdir in (orients or orientations(it)):
        cw, cd = (fd, fw) if rot else (fw, fd)
        dx, dy = DIRV[hdir]
        px_pitch, py_pitch = cw + o.item_gap, cd + o.item_gap
        if g > 0:   # centre-to-centre spacing must be a whole number of grid steps
            px_pitch = math.ceil(px_pitch / g - EPS) * g
            py_pitch = math.ceil(py_pitch / g - EPS) * g
        for r, c in grid_shapes(k):
            bw = (c - 1) * px_pitch + cw
            bd = (r - 1) * py_pitch + cd
            ax = ay = None
            if g > 0:   # the BODY centre (keyhole circle centre) is what lands on the grid
                off_x = cw / 2 - dx * it.handle / 2
                off_y = cd / 2 - dy * it.handle / 2
                ax = (g, o.grid_origin_x - o.wall_min - off_x)
                ay = (g, (d.depth - o.grid_origin_y) - o.wall_min - off_y)   # grid y is measured from the FRONT
            trial = packer.copy()
            pos = trial.place(bw + o.item_gap, bd + o.item_gap, ax, ay)
            if pos:
                left = packer.w * packer.h - packer.used - (bw + o.item_gap) * (bd + o.item_gap)
                out.append(Candidate(d, sizes, r, c, cw, cd, bw, bd,
                                     pos[0] + o.wall_min, pos[1] + o.wall_min, pos[2], trial, left,
                                     rot, px_pitch, py_pitch, hdir))
    return out


def mixed_pair(it: Item, d: Drawer, packer: MaxRects, sizes: list[int]):
    """Two blocks in ONE drawer with different orientations (most pieces in the first block).
    Returns (block1, block2, total_area) or None."""
    al = all_orientations(it)
    if len(al) < 2 or len(sizes) < 2:
        return None
    area = lambda c: c.bw * c.bd
    best = None
    for first, second in (al, al[::-1]):
        for k1 in range(len(sizes) - 1, 0, -1):            # as many as possible in the first orientation
            found = None
            for c1 in sorted(candidates(it, d, packer, sizes[:k1], [first]), key=lambda c: (area(c), c.fit))[:4]:
                c2s = candidates(it, d, c1.after, sizes[k1:], [second])
                if c2s:
                    c2 = min(c2s, key=lambda c: (area(c), c.fit))
                    found = (c1, c2, area(c1) + area(c2))
                    break
            if found:
                if best is None or found[2] < best[2]:
                    best = found
                break
    return best


# =============================================================== relaxation (soft wall offsets)
def _slide(b: Block, blocks: list[Block], axis: int) -> bool:
    d, o = b.drawer, b.drawer.offsets
    W = d.width if axis == 0 else d.depth
    pos = b.x if axis == 0 else b.y
    size = b.w if axis == 0 else b.h
    lo, hi = o.wall_min, W - o.wall_min - size
    for q in blocks:
        if q is b:
            continue
        if axis == 0:
            sep_other = max(q.y - (b.y + b.h), b.y - (q.y + q.h))
            qa, qs = q.x, q.w
        else:
            sep_other = max(q.x - (b.x + b.w), b.x - (q.x + q.w))
            qa, qs = q.y, q.h
        if sep_other >= o.item_gap - EPS:
            continue
        if qa + qs <= pos + EPS:
            lo = max(lo, qa + qs + o.item_gap)
        elif qa >= pos + size - EPS:
            hi = min(hi, qa - o.item_gap - size)
    g = o.grid_pitch
    if g > 0:   # only whole grid steps keep the centres on the grid
        lo = pos + math.ceil((lo - pos) / g - EPS) * g
        hi = pos + math.floor((hi - pos) / g + EPS) * g
    if lo > hi + EPS:
        return False
    want = b.want

    def viol(p):
        return max(0, want - p) + max(0, want - (W - p - size))

    def clamp(p):
        if g > 0:
            p = pos + round((p - pos) / g) * g
        return min(max(p, lo), hi)
    cands = [pos, lo, hi, clamp(want), clamp(W - size - want), clamp((W - size) / 2)]
    best = min(cands, key=lambda p: (round(viol(p), 6), abs(p - pos)))
    if abs(best - pos) > 1e-9:
        if axis == 0:
            b.x = best
        else:
            b.y = best
        return True
    return False


def relax(blocks: list[Block]):
    order = sorted(blocks, key=lambda b: -b.want)
    for _ in range(5):
        moved = False
        for b in order:
            for axis in (0, 1):
                moved |= _slide(b, blocks, axis)
        if not moved:
            break


# =============================================================== results
@dataclass
class Placement:
    item: str
    kind: str
    drawer: str
    x: float            # item/pocket extent, drawer coords, inches
    y: float
    w: float
    d: float
    units: int
    stack_height: float
    round: bool
    rot90: bool = False  # item turned 90 deg about Z
    cx: float = 0.0      # centre of the piece's footprint, from drawer FRONT-LEFT corner
    cy: float = 0.0
    piece_id: int = 0    # assigned by the runner so picture and tables match
    keyhole: bool = False
    handle_dir: str = ""     # right | left | front | back ("" = no handle)
    body_d: float = 0.0      # body diameter (keyhole) / body width
    handle_w: float = 0.0
    handle_len: float = 0.0
    body_cx: float = 0.0     # centre of the BODY (circle) from drawer FRONT-LEFT corner; = cx if no handle
    body_cy: float = 0.0


@dataclass
class BlockInfo:
    item: str
    drawer: str
    stacks: list[int]
    max_stack_height: float
    want_wall: float
    wall_left: float
    wall_right: float
    wall_front: float
    wall_back: float
    hdir: str = ""
    rotated: bool = False


@dataclass
class Result:
    placements: list[Placement]
    blocks: list[BlockInfo]
    unplaced: dict[str, int]
    split_groups: list[str]
    drawers_used: list[str]
    utilization: dict[str, float]
    shortfall: float
    key: tuple
    notes: list = field(default_factory=list)


# =============================================================== one layout
def build_layout(drawers, items, order, extra, mode, smode=None) -> Result:
    smode = smode or [0] * len(items)
    reserved_kinds = {d.reserved_for for d in drawers if d.reserved_for}
    packers = {d.name: new_packer(d) for d in drawers}
    blocks: list[Block] = []
    unplaced: dict[str, int] = {}
    split: list[str] = []
    notes: list[str] = []

    def commit(it: Item, c: Candidate):
        packers[c.drawer.name] = c.after
        o = c.drawer.offsets
        tallest = it.stack_height(max(c.sizes))
        blocks.append(Block(it, c.drawer, c.sizes, c.rows, c.cols, c.cw, c.cd,
                            c.px, c.py, c.bw, c.bd, o.want(tallest, it.kind), c.rot,
                            c.pitch_x, c.pitch_y, c.hdir))

    for gi in order:
        it = items[gi]
        how = it.stack_mode if it.stack_mode != "auto" else ("full" if smode[gi] else "balanced")
        remaining = it.qty
        used_in = set()
        elig = [d for d in drawers
                if (not it.allowed_drawers or d.name in it.allowed_drawers)
                and d.reserved_for == (it.kind if it.kind in reserved_kinds else None)
                and stack_cap(it, d) > 0]

        def whole_candidates(pattern):
            out = []
            for d in elig:
                cap = stack_cap(it, d)
                if pattern:
                    if max(pattern) > cap:
                        continue
                    sizes = list(pattern)
                else:
                    sizes = make_sizes(remaining, cap, extra[gi], how)
                out.extend(candidates(it, d, packers[d.name], sizes))
            return out

        whole = []
        if it.stack_pattern and sum(it.stack_pattern) == it.qty:
            whole = whole_candidates(it.stack_pattern)
            if not whole:
                notes.append(f"{it.name}: stack pattern {'+'.join(map(str, it.stack_pattern))} "
                             f"did not fit any drawer; automatic stacking used instead")
        if not whole:
            whole = whole_candidates(None)
        if whole:
            area = lambda c: round(c.bw * c.bd, 3)
            key = (lambda c: (area(c), c.left, c.fit)) if mode[gi] == 0 else \
                  (lambda c: (c.left, area(c), c.fit))
            cand = min(whole, key=key)
            commit(it, cand)
            used_in.add(cand.drawer.name)
            remaining = 0
        elif it.orient_mode == "mixed":        # one aligned block does not fit: turn some pieces to fit them all
            best_pair = None
            for d in elig:
                cap = stack_cap(it, d)
                if it.stack_pattern and sum(it.stack_pattern) == it.qty and max(it.stack_pattern) <= cap:
                    sizes = list(it.stack_pattern)
                else:
                    sizes = make_sizes(remaining, cap, extra[gi], how)
                pair = mixed_pair(it, d, packers[d.name], sizes)
                if pair and (best_pair is None or pair[2] < best_pair[2]):
                    best_pair = pair
            if best_pair:
                c1, c2, _ = best_pair
                commit(it, c1)
                commit(it, c2)
                used_in.add(c1.drawer.name)
                remaining = 0
                n1, n2 = sum(c1.sizes), sum(c2.sizes)
                notes.append(f"{it.name}: {n1} facing {c1.hdir or 'one way'} and {n2} turned to "
                             f"{c2.hdir or 'the other way'} so all fit in {c1.drawer.name}")

        first_orient = None

        def find_best(orients):
            best = None
            for d in elig:
                cap = stack_cap(it, d)
                for k in range(math.ceil(remaining / cap), 0, -1):
                    units = min(remaining, k * cap)
                    sizes = make_sizes(units, cap, 0, "full") if how == "full" else balanced(units, k)
                    cs = candidates(it, d, packers[d.name], sizes, orients)
                    if cs:
                        c = min(cs, key=lambda c: c.bw * c.bd)
                        if best is None or units > best[0]:
                            best = (units, c)
                        break
            return best

        while remaining > 0:
            restrict = [first_orient] if (first_orient and it.orient_mode == "together") else None
            best = find_best(restrict)
            if best is None and restrict:       # could not keep the same orientation: allow any, and say so
                best = find_best(None)
                if best:
                    notes.append(f"{it.name}: could not keep every piece facing the same way")
            if best is None:
                unplaced[it.name] = remaining
                break
            commit(it, best[1])
            if first_orient is None:
                first_orient = (best[1].rot, best[1].hdir)
            used_in.add(best[1].drawer.name)
            remaining -= best[0]
        if len(used_in) > 1:
            split.append(it.name)

    # soft wall offsets: slide blocks within the slack that remains
    for d in drawers:
        relax([b for b in blocks if b.drawer is d])

    placements, infos, area_used = [], [], {d.name: 0.0 for d in drawers}
    shortfall = 0.0
    for b in blocks:
        o, d = b.drawer.offsets, b.drawer
        shortfall += b.shortfall()
        area_used[d.name] += sum(
            b.item.footprint()[0] * b.item.footprint()[1] for _ in b.sizes)
        dx, dy = DIRV[b.hdir]
        hl = b.item.handle
        i = 0
        for r in range(b.rows):
            for c in range(b.cols):
                if i >= len(b.sizes):
                    break
                n = b.sizes[i]
                x0 = b.x + c * b.pitch_x
                y0 = b.y + r * b.pitch_y
                cxi, cyi = x0 + b.cw / 2, y0 + b.cd / 2                  # footprint centre (internal y)
                bxi, byi = cxi - dx * hl / 2, cyi - dy * hl / 2          # body centre
                placements.append(Placement(
                    b.item.name, b.item.kind, d.name,
                    round(x0, 3), round(y0, 3), round(b.cw, 3), round(b.cd, 3), n,
                    round(b.item.stack_height(n), 3), b.item.round, b.rot,
                    round(cxi, 3), round(d.depth - cyi, 3), 0,
                    b.item.keyhole, b.hdir, b.item.width, b.item.handle_width, hl,
                    round(bxi, 3), round(d.depth - byi, 3)))
                i += 1
        infos.append(BlockInfo(b.item.name, d.name, b.sizes, round(b.item.stack_height(max(b.sizes)), 2),
                               round(b.want, 2), round(b.x, 2), round(d.width - b.x - b.w, 2),
                               round(d.depth - b.y - b.h, 2), round(b.y, 2), b.hdir, b.rot))   # front, back

    util = {d.name: round(100 * area_used[d.name] / (d.width * d.depth), 1) for d in drawers}
    reserved = {d.name for d in drawers if d.reserved_for}
    used = [n for n, u in util.items() if u > 0 and n not in reserved]
    key = (sum(unplaced.values()), len(split), round(shortfall, 2), len(used),
           -round(sum(p.largest_free() for p in packers.values()), 1))
    return Result(placements, infos, unplaced, split, used, util, round(shortfall, 2), key, notes)


# =============================================================== search
def optimize(drawers: list[Drawer], items: list[Item], iterations: int = 600, seed: int = 1) -> Result:
    rng = random.Random(seed)
    n = len(items)
    area = lambda i: items[i].qty * items[i].footprint()[0] * items[i].footprint()[1]
    order = sorted(range(n), key=lambda i: -area(i))
    extra, mode, smode = [0] * n, [0] * n, [0] * n
    best = build_layout(drawers, items, order, extra, mode, smode)
    cur = (order, extra, mode, smode, best)
    for _ in range(iterations):
        o, e, m, sm, r = cur
        o, e, m, sm = o[:], e[:], m[:], sm[:]
        move = rng.random()
        if move < 0.40 and n > 1:
            a, b = rng.sample(range(n), 2)
            o[a], o[b] = o[b], o[a]
        elif move < 0.60:
            e[rng.randrange(n)] = rng.choice([0, 0, 1, 2])
        elif move < 0.80:
            m[rng.randrange(n)] ^= 1
        else:
            sm[rng.randrange(n)] ^= 1          # only matters for items with stack_mode = auto
        cand = build_layout(drawers, items, o, e, m, sm)
        if cand.key <= r.key:
            cur = (o, e, m, sm, cand)
            if cand.key < best.key:
                best = cand
    return best


# =============================================================== validation
def validate(drawers: list[Drawer], items: list[Item], res: Result) -> list[str]:
    """Independent check of every hard rule on the final item-level layout."""
    errs = []
    dmap = {d.name: d for d in drawers}
    by_d: dict[str, list[Placement]] = {}
    for p in res.placements:
        by_d.setdefault(p.drawer, []).append(p)
    for name, ps in by_d.items():
        d, o = dmap[name], dmap[name].offsets
        for p in ps:
            if min(p.x, p.y, d.width - p.x - p.w, d.depth - p.y - p.d) < o.wall_min - 1e-3:
                errs.append(f"{name}: {p.item} violates wall_min")
            if o.height_overhead + p.stack_height > insert_height(d) + 1e-3:
                errs.append(f"{name}: {p.item} stack + panels + pockets too tall for the insert / clearance")
            if min(p.w, p.d) + 2 * o.cutout_offset < o.min_cutout_width - 1e-3:
                errs.append(f"{name}: {p.item} cutout narrower than min_cutout_width")
            if p.keyhole and p.handle_w + 2 * o.cutout_offset < o.min_cutout_width - 1e-3:
                errs.append(f"{name}: {p.item} handle slot narrower than min_cutout_width")
        for i in range(len(ps)):
            for j in range(i + 1, len(ps)):
                a, b = ps[i], ps[j]
                sx = max(a.x - (b.x + b.w), b.x - (a.x + a.w))
                sy = max(a.y - (b.y + b.d), b.y - (a.y + a.d))
                if max(sx, sy) < o.item_gap - 1e-3:
                    errs.append(f"{name}: {a.item} / {b.item} closer than the minimum gap")
    for p in res.placements:
        o = dmap[p.drawer].offsets
        if o.grid_pitch > 0:
            for c, org in ((p.body_cx, o.grid_origin_x), (p.body_cy, o.grid_origin_y)):
                r = (c - org) / o.grid_pitch
                if abs(r - round(r)) * o.grid_pitch > 1e-3:
                    errs.append(f"{p.drawer}: {p.item} centre not on peg grid")
    placed = {}
    for p in res.placements:
        placed[p.item] = placed.get(p.item, 0) + p.units
    for it in items:
        if placed.get(it.name, 0) + res.unplaced.get(it.name, 0) != it.qty:
            errs.append(f"{it.name}: quantity mismatch")
    return errs