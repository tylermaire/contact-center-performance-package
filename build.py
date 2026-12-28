"""Builds the database from the raw files and prints the checks.  Usage: python build.py

If data/raw is empty, the simulated raw files are made first. That takes about ten seconds.
"""
import glob
import os
import subprocess
import sys

import duckdb

os.chdir(os.path.dirname(os.path.abspath(__file__)))


def build(path="output/contact_center.duckdb"):
    if not os.path.exists("data/raw/contact_records.parquet"):
        subprocess.run([sys.executable, "simulate/make_data.py"], check=True)
    os.makedirs("output", exist_ok=True)
    if os.path.exists(path):
        os.remove(path)
    con = duckdb.connect(path)
    for name in sorted(glob.glob("sql/*.sql")):
        con.execute(open(name, encoding="utf-8").read())
        print("ran", name)
    bad = 0
    for number, name, passed in con.execute("select * from checks order by number").fetchall():
        print(f"  {'pass' if passed else 'FAIL'}  {number:2d}  {name}")
        bad += not passed
    print("rejected:", con.execute("select reject_reason, count(*) from rejected_contacts group by 1 order by 2 desc").fetchall(),
          "| waits set to zero:", con.execute("select count(*) from contacts where clock_fixed").fetchone()[0])
    if bad:
        sys.exit(f"{bad} check(s) failed. Reports were not built.")
    return con


if __name__ == "__main__":
    build()
