"""
Run a customer job from the Excel workbook.

From a notebook / Python:
    from run_job import run_job
    run = run_job("DrawerJob.xlsx", overrides={"peg": {"grid_pitch": 1.0}})

From a terminal:
    python run_job.py DrawerJob.xlsx [--coords] [--out output] [--iterations 600]

Creates   <out>/<run_id>/   with  layout.png, results.xlsx and CSVs
and updates  <out>/_powerbi/   (fixed-name CSVs that accumulate every run).
"""
import argparse
import os
from dataclasses import dataclass
from datetime import datetime

import optimizer as opt
from excel_io import load_workbook_job
from render import render_layout
from results_io import assign_piece_ids, build_tables, write_csvs, append_powerbi, write_xlsx

HERE = os.path.dirname(os.path.abspath(__file__))


@dataclass
class Run:
    run_id: str
    run_dir: str
    png_path: str
    result: object          # optimizer.Result
    tables: dict            # name -> list of row dicts (pieces, drawers, groups, offsets_used, summary)
    errors: list            # hard-rule violations (empty = PASS)
    drawers: list
    items: dict


def run_job(workbook="DrawerJob.xlsx", out=None, iterations=600, coords=True,
            overrides=None, save_powerbi=True, seed=1, save_files=True):
    out = out or os.path.join(HERE, "output")
    customer, drawers, items, id_by_item = load_workbook_job(workbook, overrides)
    item_list = list(items.values())
    res = opt.optimize(drawers, item_list, iterations=iterations, seed=seed)
    errs = opt.validate(drawers, item_list, res)
    assign_piece_ids(drawers, res)

    stamp = datetime.now()
    safe = "".join(c if c.isalnum() or c in "-_" else "_" for c in customer)
    run_id = f"{safe}_{stamp:%Y%m%d_%H%M%S}"
    T = build_tables(run_id, customer, f"{stamp:%Y-%m-%d %H:%M:%S}", drawers, items, id_by_item, res, errs)
    run_dir = png = None
    if save_files:                      # save_files=False -> compute only (fast what-if runs)
        run_dir = os.path.join(out, run_id)
        os.makedirs(run_dir, exist_ok=True)
        png = os.path.join(run_dir, "layout.png")
        render_layout(drawers, res, png, title=f"{customer} - drawer layout", show_coords=coords)
        write_csvs(T, run_dir)
        write_xlsx(T, os.path.join(run_dir, "results.xlsx"))
        if save_powerbi:
            append_powerbi(T, os.path.join(out, "_powerbi"), run_id)
    return Run(run_id, run_dir, png, res, T, errs, drawers, items)


def print_summary(run: Run):
    s = run.tables["summary"][0]
    print(f"{s['customer']}: hard rules {s['hard_rules']} | unplaced {s['units_unplaced']} | "
          f"split groups {s['groups_split']} | wall shortfall {s['wall_shortfall_in']} in")
    print(f"{'ID':>3} {'drawer':10}{'item':16}{'units':>5}{'center x':>10}{'center y':>10}")
    for r in run.tables["pieces"]:
        print(f"{r['piece_id']:>3} {r['drawer']:10}{r['item']:16}{r['stack_units']:>5}"
              f"{r['body_center_x_in']:>9}\"{r['body_center_y_in']:>9}\"")
    if s.get("notes"):
        print(f"\nNotes: {s['notes']}")
    if run.run_dir:
        print(f"\nSaved to {run.run_dir}")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("workbook", nargs="?", default="DrawerJob.xlsx")
    ap.add_argument("--out", default=None)
    ap.add_argument("--iterations", type=int, default=600)
    ap.add_argument("--coords", action="store_true", help="print centre coordinates on the picture")
    a = ap.parse_args()
    print_summary(run_job(a.workbook, a.out, a.iterations, a.coords))


if __name__ == "__main__":
    main()