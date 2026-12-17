"""Layout picture for the customer / designer (matplotlib -> PNG).

Draws the DRAWER outline, the INSERT outline (inset by insert_fit_gap, rounded corners),
the machined CUTOUTS (item outline pushed out by cutout_offset) and the items inside them.
"""
# Uses the Figure API directly (no pyplot), so importing this in a Jupyter notebook
# never changes the notebook's own matplotlib backend or open figures.
import math
from matplotlib.figure import Figure
from matplotlib.patches import Circle, Rectangle, Polygon, FancyBboxPatch

PALETTE = ["#8ecae6", "#ffb703", "#a7c957", "#e5989b", "#b8b8ff", "#f4a261", "#90be6d", "#cdb4db"]
DIRV = {"right": (1, 0), "left": (-1, 0), "front": (0, 1), "back": (0, -1)}   # internal coords, y grows toward FRONT


def keyhole_points(bx, by, R, hw, hl, direction, n=48):
    """Outline of a keyhole: circle (radius R) + handle (width hw, sticking out hl past the circle)."""
    dx, dy = DIRV[direction]
    a = math.asin(min(1.0, (hw / 2) / R))
    pts = [(R * math.cos(a + (2 * math.pi - 2 * a) * k / n), R * math.sin(a + (2 * math.pi - 2 * a) * k / n))
           for k in range(n + 1)]                           # long way round the body, away from the handle
    pts += [(R + hl, -hw / 2), (R + hl, hw / 2)]            # handle end
    return [(bx + u * dx - v * dy, by + u * dy + v * dx) for u, v in pts]


def render_layout(drawers, res, path, title="", show_coords=False):
    names = sorted({p.item for p in res.placements})
    color = {n: PALETTE[i % len(PALETTE)] for i, n in enumerate(names)}
    n = len(drawers)
    ncols = 2 if n >= 3 else 1
    nrows = -(-n // ncols)
    max_w = max(d.width for d in drawers)
    max_d = max(d.depth for d in drawers)
    S = 0.17                                   # figure inches per drawer inch
    fig = Figure(figsize=(ncols * (max_w + 3) * S + 0.5, nrows * (max_d + 6) * S + 1.6))
    axes = fig.subplots(nrows, ncols, squeeze=False)
    flat = [ax for row in axes for ax in row]
    for ax in flat[n:]:
        ax.axis("off")
    for ax, d in zip(flat, drawers):
        o = d.offsets
        off, g = o.cutout_offset, o.insert_fit_gap
        ax.set_xlim(-1, max_w + 1)
        ax.set_ylim(max_d + 1.5, -3.5)         # y down
        ax.set_aspect("equal")
        ax.axis("off")
        ax.add_patch(Rectangle((0, 0), d.width, d.depth, fc="#ffffff", ec="#222", lw=2))             # drawer
        ax.add_patch(FancyBboxPatch((g, g), d.width - 2 * g, d.depth - 2 * g, fc="#f1efe9", ec="#8a8478",
                                    lw=1, boxstyle=f"round,pad=0,rounding_size={o.insert_corner_radius}"))  # insert
        tag = f"{d.insert_type}" + (f", reserved: {d.reserved_for}" if d.reserved_for else "")
        ax.text(0, -1.4, f'{d.name}  {d.width}"x{d.depth}"x{d.height}" [{tag}]  floor {res.utilization[d.name]}%',
                fontsize=8, weight="bold")
        for p in (q for q in res.placements if q.drawer == d.name):
            lx, ly = p.x + p.w / 2, p.y + p.d / 2              # label position (footprint centre)
            if p.keyhole and p.handle_dir:
                dx, dy = DIRV[p.handle_dir]
                bx, by = lx - dx * p.handle_len / 2, ly - dy * p.handle_len / 2
                R = p.body_d / 2
                ax.add_patch(Polygon(keyhole_points(bx, by, R + off, p.handle_w + 2 * off, p.handle_len + off,
                                                    p.handle_dir), closed=True, fc=color[p.item], alpha=0.45,
                                     ec="#222", lw=0.8))                       # machined cutout
                ax.add_patch(Polygon(keyhole_points(bx, by, R, p.handle_w, p.handle_len, p.handle_dir),
                                     closed=True, fc=color[p.item], ec="#222", lw=0.8))   # the mug
                lx, ly = bx, by                                  # label on the body
            elif p.round:
                ax.add_patch(Circle((lx, ly), p.w / 2 + off, fc=color[p.item], alpha=0.45, ec="#222", lw=0.8))
                ax.add_patch(Circle((lx, ly), p.w / 2, fc=color[p.item], ec="#222", lw=0.8))
            else:
                ax.add_patch(FancyBboxPatch((p.x - off, p.y - off), p.w + 2 * off, p.d + 2 * off,
                                            fc=color[p.item], alpha=0.45, ec="#222", lw=0.8,
                                            boxstyle=f"round,pad=0,rounding_size={o.cutout_corner_radius}"))
                ax.add_patch(Rectangle((p.x, p.y), p.w, p.d, fc=color[p.item], ec="#222", lw=0.8))
            label = f"#{p.piece_id}\nx{p.units}"
            if show_coords:
                label += f"\n({p.body_cx:.1f},{p.body_cy:.1f})"
            ax.text(lx, ly, label, ha="center", va="center",
                    fontsize=7 if show_coords else 8, weight="bold", linespacing=1.1)
        ax.text(d.width / 2, d.depth + 1.2, "FRONT", ha="center", fontsize=7, color="#666")
        ax.text(d.width / 2, -0.4, "BACK", ha="center", fontsize=7, color="#666")
    handles = [Rectangle((0, 0), 1, 1, fc=color[n_], ec="#222") for n_ in names]
    fig.legend(handles, names, loc="lower center", ncol=min(len(names), 6), fontsize=9, frameon=False)
    fig.suptitle(title or "Drawer layout", fontsize=13, weight="bold")
    fig.text(0.99, 0.985, "#n = piece ID   xN = units in that stack   (x,y) = body centre from drawer front-left corner   "
                          "light ring = cutout offset",
             ha="right", fontsize=7, color="#666")
    fig.tight_layout(rect=(0, 0.04, 1, 0.97))
    fig.savefig(path, dpi=130)