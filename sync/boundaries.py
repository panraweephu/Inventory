#!/usr/bin/env python3
"""
One-off: cuts the subdistrict (tambon / khwaeng) polygons for Bangkok, Nonthaburi and Pathum Thani out of the public
OCHA COD-AB Thailand shapefile and writes sync/boundaries.json for build.py. Public government data, no company data.

    # download tha_admin_boundaries.shp.zip from https://data.humdata.org/dataset/cod-ab-tha and unzip tha_admin3.*
    python3 Inventory/sync/boundaries.py /path/to/tha_admin3.shp

Needs: pip3 install pyshp shapely
"""
import json
import sys
from pathlib import Path

import shapefile
from shapely.geometry import mapping, shape

PROVINCES = {"TH10", "TH12", "TH13"}  # Bangkok, Nonthaburi, Pathum Thani
OUT = Path(__file__).resolve().parent / "boundaries.json"


def main(shp):
    out = []
    for sr in shapefile.Reader(shp, encoding="utf-8").iterShapeRecords():
        rec = sr.record.as_dict()
        if rec["adm1_pcode"] not in PROVINCES:
            continue
        g = shape(sr.shape.__geo_interface__).simplify(0.00008, preserve_topology=True)  # ~9 m
        out.append({"code": rec["adm3_pcode"], "d": rec["adm2_name1"], "s": rec["adm3_name1"], "g": mapping(g)})
    assert out, "no subdistricts found for the three provinces"
    OUT.write_text(json.dumps(out, ensure_ascii=False, separators=(",", ":")), encoding="utf-8")
    print(f"{len(out)} subdistricts -> {OUT} ({OUT.stat().st_size / 1e6:.1f} MB)")


if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else "tha_admin3.shp")
