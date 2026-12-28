"""Runs both steps and writes the finished workbook."""
import os
import shutil
import sys

import duckdb

import pivots
import workbook

if __name__ == "__main__":
    here = os.path.join(workbook.ROOT, "output")
    out = sys.argv[1] if len(sys.argv) > 1 else os.path.join(here, "performance_package.xlsx")
    con = duckdb.connect(os.path.join(here, "contact_center.duckdb"), read_only=True)
    workbook.build(con, out)
    pivots.add(con, out)
    print("Wrote", out)
