# -*- coding: utf-8 -*-
"""Compare PowerPoint COM table metrics (from inspect_ppt_table_rows.ps1) against payload design.

Usage: python table_height_check.py <metrics.txt> <payload.json> --out checks.json
The metrics file may be UTF-16 LE (PowerShell Tee-Object default) or UTF-8.
"""
import argparse
import json
import os
import re
import sys


def read_text(path):
    b = open(path, "rb").read()
    if b[:2] == b"\xff\xfe" or b[:2] == b"\xfe\xff":
        return b.decode("utf-16")
    if b[:3] == b"\xef\xbb\xbf":
        return b[3:].decode("utf-8")
    return b.decode("utf-8", errors="replace")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("metrics"); ap.add_argument("payload"); ap.add_argument("--out")
    args = ap.parse_args()
    text = read_text(args.metrics)
    tables = {}; cur = None
    for line in text.splitlines():
        line = line.strip()
        m = re.match(r"table (\S+) top=([\d.]+) height=([\d.]+) left=([\d.]+) width=([\d.]+)", line)
        if m:
            cur = m.group(1)
            tables[cur] = {"top": float(m.group(2)), "height": float(m.group(3)),
                           "left": float(m.group(4)), "width": float(m.group(5))}
            continue
        if line.startswith("heights=") and cur:
            tables[cur]["heights"] = [float(x) for x in line.split("=", 1)[1].split(",")]
    payload = json.load(open(args.payload, encoding="utf-8"))
    checks = {}; allok = True
    for t in payload["tables"]:
        m = tables.get(t["name"])
        if not m:
            print("MISSING", t["name"]); allok = False; continue
        des = [float(x) for x in t["row_heights_pt"]]
        got = m.get("heights", [])
        if len(des) != len(got):
            md = 999.0
        else:
            md = max((abs(a - b) for a, b in zip(des, got)), default=0.0)
        dh = abs(sum(des) - m["height"])
        dw = abs(sum(t["column_widths_pt"]) - m["width"])
        dtop = abs(t["bbox_pt"][1] - m["top"])
        dleft = abs(t["bbox_pt"][0] - m["left"])
        ok = (len(des) == len(got) and md <= 0.01 and dh <= 0.02 and dw <= 0.05
              and dtop <= 0.02 and dleft <= 0.02)
        allok = allok and ok
        checks[t["name"]] = {"page": t.get("page"), "rows": len(des),
                             "max_row_diff_pt": round(md, 3),
                             "design_height_pt": round(sum(des), 3),
                             "measured_height_pt": round(m["height"], 3),
                             "height_diff_pt": round(dh, 4),
                             "max_column_width_diff_pt": round(dw, 4),
                             "ok": ok}
        print(t["name"], "rows", len(des), "maxdiff", round(md, 3),
              "design", round(sum(des), 3), "measured", m["height"], "ok", ok)
    out = {"tables": len(checks), "all_ok": allok, "height_checks": checks}
    if args.out:
        open(args.out, "w", encoding="utf-8").write(json.dumps(out, ensure_ascii=False, indent=2) + "\n")
    print("ALL_OK", allok)
    sys.exit(0 if allok else 1)


if __name__ == "__main__":
    main()
