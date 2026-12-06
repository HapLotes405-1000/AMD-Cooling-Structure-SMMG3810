# -*- coding: utf-8 -*-
"""Team data for the roadshow deck: what is already measured, and what the report side still delivers.

team_results.csv   one row per value; leave "value" blank until the number exists.
                   The deck shows a plain grey slot for a blank value and never invents one.
topology_sweep_results.csv   the 1D topology sweep (98 candidates), copied unchanged from
                   final_project/topology_sweep_results.csv.  Every number on slide 3 is
                   computed here from those rows.
"""
import csv
import os

BASE = os.path.dirname(os.path.abspath(__file__))
RESULTS = os.path.join(BASE, "team_results.csv")
SWEEP = os.path.join(BASE, "data", "topology_sweep_results.csv")

SOLID_KEYS = ("R_solid_h30", "R_solid_h50", "R_solid_h80")
FAMILIES = [("A", "Straight fins"), ("C", "Segmented fins"), ("B", "Pin array"), ("D", "Lattice")]

# The 100-pin array that was actually run in the coupled model before the freeze.
# Source: team run, 65 W, inlet 2.2 m/s, no gravity; T_base,avg = 421.20 K.
PIN100 = {"label": "100-pin array",
          "T_base": 421.20,      # K, from the team run
          "T_in": 298.15,        # K
          "P": 65.0,             # W
          "pins": 100, "pin": (2.0, 2.0, 20.0),
          "volume_mm3": 11200.0,  # 100 x 2 x 2 x 20 pins + 40 x 40 x 2 base
          "stl": os.path.join(BASE, "assets", "variants", "pin100_lower.stl")}
PIN100["R"] = (PIN100["T_base"] - PIN100["T_in"]) / PIN100["P"]
PIN100["mass_g"] = PIN100["volume_mm3"] * 8.0e-3
PIN100["rho_rel"] = PIN100["mass_g"] / 512.0   # course definition: m / 512 g


def load_results():
    """key -> value, blank values stay ''."""
    out = {}
    if os.path.exists(RESULTS):
        with open(RESULTS, encoding="utf-8-sig") as handle:
            for row in csv.DictReader(handle):
                out[row["key"].strip()] = (row.get("value") or "").strip()
    return out


def solid_values(res):
    """R_hs at h = 30 / 50 / 80 from the separate solid model, or None until all three exist."""
    vals = [res.get(k, "") for k in SOLID_KEYS]
    return [float(v) for v in vals] if all(vals) else None


def photo_path(res):
    name = res.get("part_photo", "")
    path = os.path.join(BASE, name) if name else ""
    return path if path and os.path.isfile(path) else None


def candidate_summary():
    """Best printable candidate of each family.

    Rule, applied identically to every family: among the rows marked printable and not
    eliminated, take the lowest R_hs; a tie goes to the lower mass.
    """
    with open(SWEEP, encoding="utf-8-sig") as handle:
        rows = list(csv.DictReader(handle))
    families = []
    for key, name in FAMILIES:
        own = [r for r in rows if r["拓扑"].strip() == key]
        ok = [r for r in own if r["可打印"].strip() == "Y" and r["淘汰"].strip() == "N"]
        best = min(ok, key=lambda r: (float(r["R_hs"]), float(r["质量[g]"]))) if ok else None
        families.append({"key": key, "name": name, "n": len(own), "n_ok": len(ok), "best": best})
    base = float(families[0]["best"]["R_hs"])
    for f in families:
        f["r"] = float(f["best"]["R_hs"])
        f["mass"] = float(f["best"]["质量[g]"])
        f["rel"] = f["r"] / base
    return {"rows": len(rows), "families": families}


def missing(res):
    """Human-readable list of the values still blank in team_results.csv.

    The h = 30 / 50 / 80 item is not listed: the instructor answered in writing on
    2026-12-06 that a model coupling heat transfer in solid and fluid needs no
    h-value check, so those three keys were retired from the CSV.
    """
    out = []
    if not res.get("flow_through_fin_pct"):
        out.append("flow_through_fin_pct (slide 4: 92 x 92 mm flow split)")
    if not res.get("mass_measured_g"):
        out.append("mass_measured_g (slides 2, 7, 8: weighed mass)")
    if photo_path(res) is None:
        out.append("part_photo (slide 7: photo of the printed part)")
    return out
