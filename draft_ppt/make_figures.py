# -*- coding: utf-8 -*-
"""Figures for the roadshow deck, drawn only from report values (Draft v1.2) and team data.

Geometry (report §1, L13): 13 fins 1.0 x 40 x 26 mm, pitch 3.167 mm, gap 2.167 mm,
2.0 mm base, 2.0 mm land ring with a 36 x 36 mm opening, 30 mm total height.
Results (report §2.3, §3.1, §3.2): Table 2 at 88 W; 1.606 K/W and 402.55 K at 65 W;
1D h-trend 2.07 / 1.53 / 1.19 at h = 30 / 50 / 80; 15.7 Pa (L1) and 17.2 Pa (41 x 41 case).
Process window (report §4, Fig. 6).  Topology screen: computed from
data/topology_sweep_results.csv through team_data.py.  Values the report side has not
delivered yet (team_results.csv) are read here too; a blank value simply leaves its
series out.

Each figure is sized to its place on the slide, so 1 pt here is 1 pt there, and no
label goes below 11 pt.
"""
import os

import matplotlib
import numpy as np

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
from matplotlib.patches import Circle, FancyArrowPatch, FancyBboxPatch, Rectangle  # noqa: E402

import team_data  # noqa: E402

BASE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(BASE, "assets", "gen")
os.makedirs(OUT, exist_ok=True)

plt.rcParams.update({
    "font.family": "Arial", "font.size": 13,
    "mathtext.fontset": "custom", "mathtext.rm": "Arial",
    "mathtext.it": "Arial:italic", "mathtext.bf": "Arial:bold",
    "axes.edgecolor": "#737B84", "axes.labelcolor": "#24364A",
    "xtick.color": "#24364A", "ytick.color": "#24364A",
    "axes.spines.top": False, "axes.spines.right": False,
    "savefig.dpi": 220,
})

NAVY, RED, ORANGE, BLUE = "#24364A", "#A84A3F", "#C87137", "#4A7BA6"
STEEL, DARKSTEEL, GREEN, GREY = "#8A98A8", "#5C6B7A", "#4F8A6B", "#737B84"
PITCH = 38.0 / 12.0          # 3.167 mm fin pitch


def save(fig, name):
    path = os.path.join(OUT, name)
    fig.savefig(path, bbox_inches="tight", pad_inches=0.04, facecolor="white")
    plt.close(fig)
    print("wrote", name)


# ---- geometry of the printed part -----------------------------------------
def draw_section(ax):
    """y-z section: 2 mm base, 13 fins 26 mm tall, land ring 2 mm at z = 28..30."""
    ax.add_patch(Rectangle((0, 0), 40, 2, fc=DARKSTEEL, ec=NAVY, lw=1.0, zorder=3))
    for i in range(13):
        ax.add_patch(Rectangle((0.5 + i * PITCH, 2), 1.0, 26, fc=STEEL, ec=NAVY, lw=0.5, zorder=3))
    for y0 in (0.0, 38.0):
        ax.add_patch(Rectangle((y0, 28), 2, 2, fc=NAVY, ec=NAVY, lw=0.8, zorder=4))


def draw_top(ax):
    """x-y top view; the tint shows the open area inside the 36 x 36 opening."""
    ax.add_patch(Rectangle((0, 0), 40, 40, fc="#F3D9C6", ec=NAVY, lw=1.0, zorder=1))
    for i in range(13):
        ax.add_patch(Rectangle((0, 0.5 + i * PITCH), 40, 1.0, fc=STEEL, ec=NAVY, lw=0.4, zorder=2))
    for x0, y0, w, h in ((0, 0, 2, 40), (38, 0, 2, 40), (0, 0, 40, 2), (0, 38, 40, 2)):
        ax.add_patch(Rectangle((x0, y0), w, h, fc=DARKSTEEL, ec=NAVY, lw=0.5, zorder=3))


# ---- P6: temperature gauge and resistance ----------------------------------
def fig_gauge():
    fig, (ax, ax2) = plt.subplots(2, 1, figsize=(6.9, 4.05), gridspec_kw={"height_ratios": [1.35, 1]})
    fig.subplots_adjust(hspace=0.75)
    ax.set_xlim(20, 232)
    ax.set_ylim(-0.75, 2.75)
    ax.add_patch(Rectangle((25, 0), 70, 0.5, fc=GREEN, alpha=0.32, ec="none"))
    ax.add_patch(Rectangle((95, 0), 133, 0.5, fc=RED, alpha=0.24, ec="none"))
    ax.axvline(95, color=RED, lw=1.8, ls="--", zorder=3)
    ax.text(95, -0.16, "95 °C throttle limit", ha="center", va="top", color=RED, fontsize=13, fontweight="bold")
    ax.text(25, -0.16, "25 °C air in", ha="left", va="top", color=NAVY, fontsize=12)
    ax.text(60, 0.60, "allowable: 70 K", ha="center", va="bottom", color=GREEN, fontsize=13)
    ax.scatter([129.4], [0.25], s=170, color=NAVY, zorder=5)
    ax.scatter([163.7], [0.25], s=170, color=RED, zorder=5, marker="s")
    ax.annotate("", xy=(95, 0.88), xytext=(129.4, 0.88),
                arrowprops=dict(arrowstyle="<->", color=RED, lw=1.4))
    ax.text(112.2, 0.98, "+34.4 K", ha="center", va="bottom", color=RED, fontsize=14, fontweight="bold")
    ax.text(131, 2.30, "65 W → 129.4 °C", ha="left", va="center", color=NAVY, fontsize=18, fontweight="bold")
    ax.text(131, 1.80, "base average, not the CPU temperature", ha="left", va="center", color=NAVY, fontsize=12)
    ax.annotate("88 W peak → 163.7 °C", xy=(165.5, 0.42), xytext=(228, 1.02), ha="right", va="center",
                color=RED, fontsize=14, fontweight="bold",
                arrowprops=dict(arrowstyle="-", color=RED, lw=1.0))
    ax.set_yticks([])
    ax.set_xticks([25, 50, 75, 95, 125, 150, 175, 200, 225])
    ax.tick_params(axis="x", labelsize=12)
    ax.spines["left"].set_visible(False)
    ax.set_xlabel("Base average temperature T (°C), L1 CHT on the fine mesh", fontsize=12.5)

    labels = ["Target for 95 °C\n(95 − 25) / 65", "Heat sink\nL1 CHT, 65 W"]
    ax2.barh(labels, [1.077, 1.606], color=[GREEN, RED], height=0.55)
    ax2.text(1.077 + 0.03, 0, "1.077 K/W", va="center", fontsize=14, color=NAVY)
    ax2.text(1.606 + 0.03, 1, "1.606 K/W", va="center", fontsize=15, color=RED, fontweight="bold")
    ax2.text(1.606 + 0.03, 0.62, "1.49× the target", va="center", fontsize=13, color=RED)
    ax2.set_xlim(0, 2.35)
    ax2.set_ylim(-0.55, 1.75)
    ax2.tick_params(labelsize=12)
    ax2.set_xlabel("Heat-sink body thermal resistance R (K/W)", fontsize=12.5)
    save(fig, "gauge.png")


# ---- P2: section and top view of the printed part --------------------------
def fig_section():
    fig, ax = plt.subplots(figsize=(3.85, 2.1))
    draw_section(ax)
    ax.set_xlim(-9, 56)
    ax.set_ylim(-7, 40)
    ax.set_aspect("equal")
    ax.axis("off")
    ax.annotate("", xy=(0, 32.8), xytext=(38, 32.8), arrowprops=dict(arrowstyle="<->", color=ORANGE, lw=1.2))
    ax.text(19, 36.4, "36 × 36 mm top inlet", ha="center", va="center", fontsize=11.5, color=ORANGE, fontweight="bold")
    ax.text(20, -4.6, "2 mm base", ha="center", va="center", fontsize=11.5, color=NAVY)
    ax.annotate("", xy=(43.2, 0), xytext=(43.2, 30), arrowprops=dict(arrowstyle="<->", color=NAVY, lw=1.1))
    ax.text(49.5, 15, "30 mm\nhigh", ha="center", va="center", fontsize=11.5, color=NAVY, fontweight="bold")
    ax.text(21, 15.5, "13 straight fins\n1.0 mm thick,\n26 mm tall", ha="center", va="center", fontsize=10,
            color=NAVY, bbox=dict(boxstyle="round,pad=0.25", fc="white", ec="none"))
    ax.text(-1.4, 29, "land", ha="right", va="center", fontsize=10, color=NAVY)
    save(fig, "section_ours.png")


def fig_top():
    fig, ax = plt.subplots(figsize=(2.3, 2.3))
    draw_top(ax)
    ax.set_xlim(-6, 46)
    ax.set_ylim(-9, 49)
    ax.set_aspect("equal")
    ax.axis("off")
    ax.text(20, 20, "36 × 36 mm\nopening", ha="center", va="center", fontsize=12, color=NAVY,
            fontweight="bold", zorder=6, linespacing=1.25,
            bbox=dict(boxstyle="round,pad=0.2", fc="white", ec="none", alpha=0.92))
    ax.text(20, -5.0, "12 open channels", ha="center", va="center", fontsize=11.5, color=NAVY)
    ax.annotate("land ring, 2 mm", xy=(39, 39.4), xytext=(27, 46.6), fontsize=11.5, color=NAVY, ha="center",
                arrowprops=dict(arrowstyle="-", color=NAVY, lw=0.7))
    save(fig, "top_ours.png")


# ---- P3: topology screen, computed from the 1D sweep rows ------------------
def fig_candidates(summary):
    fam = summary["families"]
    fig, ax = plt.subplots(figsize=(6.10, 3.30))
    xs = list(range(len(fam)))
    ax.bar(xs, [f["rel"] for f in fam], color=[NAVY, BLUE, STEEL, "#AEB8C2"], width=0.62)
    for x, f in zip(xs, fam):
        ax.text(x, f["rel"] + 0.035, "%.2f\n%.0f g" % (f["rel"], f["mass"]), ha="center", va="bottom",
                fontsize=13, fontweight="bold", color=NAVY, linespacing=1.25)
    ax.set_xticks(xs)
    ax.set_xticklabels(["%s\n%d screened" % (f["name"].replace(" ", "\n"), f["n"]) for f in fam],
                       fontsize=12, linespacing=1.3)
    ax.set_ylim(0, 2.05)
    ax.set_yticks([0.0, 0.5, 1.0, 1.5, 2.0])
    ax.set_ylabel("Heat-sink resistance R\nrelative to straight fins", fontsize=13)
    ax.tick_params(labelsize=12)
    save(fig, "candidates.png")


# ---- P3: the pin variant that was run and dropped (team run, 65 W, 2.2 m/s) ----
def fig_variant(pin, finished_r=1.606, target=1.077):
    """Two bars: the straight-fin design that was printed and the 100-pin array that was run
    in the same coupled model before the freeze and came out worse."""
    fig, ax = plt.subplots(figsize=(5.88, 3.30))
    names = ["Straight fins\n(printed)", "%d-pin array\n(run, dropped)" % pin["pins"]]
    values = [finished_r, pin["R"]]
    colours = [NAVY, STEEL]
    xs = [0, 1]
    ax.bar(xs, values, color=colours, width=0.55)
    for x, v in zip(xs, values):
        ax.text(x, v + 0.045, "%.3f" % v, ha="center", va="bottom", fontsize=15, fontweight="bold", color=NAVY)
    ax.axhline(target, color=GREEN, lw=1.4, ls="--", label="95 °C target: %.3f K/W" % target)
    ax.legend(loc="upper left", fontsize=11.5, frameon=False, handlelength=1.6, borderaxespad=0.2)
    ax.set_xlim(-0.62, 1.62)
    ax.annotate("", xy=(0.5, pin["R"]), xytext=(0.5, finished_r),
                arrowprops=dict(arrowstyle="<->", color=RED, lw=1.6))
    ax.text(0.58, (pin["R"] + finished_r) / 2.0, "+%.1f%%" % ((pin["R"] / finished_r - 1) * 100),
            color=RED, fontsize=15, fontweight="bold", va="center")
    ax.set_xticks(xs)
    ax.set_xticklabels(names, fontsize=12, linespacing=1.35)
    ax.set_ylim(0, 2.35)
    ax.set_ylabel("Heat-sink resistance R (K/W)", fontsize=13)
    ax.tick_params(labelsize=12)
    ax.spines["bottom"].set_visible(False)
    save(fig, "variant.png")


# ---- P3: convection trend (report §3.1, 1D estimate) + solid-model check ---
def fig_htrend(res):
    h, r = [30, 50, 80], [2.07, 1.53, 1.19]
    fig, ax = plt.subplots(figsize=(5.88, 3.30))
    ax.axhline(1.077, color=GREEN, lw=1.4, ls="--", label="95 °C target: 1.077 K/W")
    ax.plot(h, r, "-o", color=NAVY, lw=2.0, ms=8, label="1D estimate")
    for x, y in zip(h, r):
        ax.annotate("%.2f" % y, (x, y), xytext=(0, 9), textcoords="offset points", ha="center",
                    fontsize=13, fontweight="bold", color=NAVY)
    solid = team_data.solid_values(res)
    if solid:
        ax.scatter(h, solid, s=110, color=ORANGE, marker="s", zorder=6, label="Solid model (COMSOL)")
        for x, y in zip(h, solid):
            ax.annotate("%.2f" % y, (x, y), xytext=(0, -20), textcoords="offset points", ha="center",
                        fontsize=13, fontweight="bold", color=ORANGE)
    ax.set_xlim(15, 95)
    ax.set_ylim(0.9, 2.55)
    ax.set_xticks(h)
    ax.set_xticklabels(["30", "50 (baseline)", "80"])
    ax.set_xlabel("Convection coefficient h (W/(m²·K))", fontsize=13)
    ax.set_ylabel("Heat-sink resistance R (K/W)", fontsize=13)
    ax.tick_params(labelsize=12)
    ax.legend(loc="upper right", fontsize=12, frameon=False)
    save(fig, "htrend.png")


# ---- P8: our prediction against what the rig measures (course §3) -----------
def fig_compare():
    fig, ax = plt.subplots(figsize=(6.13, 1.70))
    ax.set_xlim(0, 100)
    ax.set_ylim(0, 28)
    ax.axis("off")
    style = dict(boxstyle="round,pad=0.5,rounding_size=1.5", lw=1.4)
    ax.add_patch(FancyBboxPatch((1, 3), 36, 21, fc="#E6EEF5", ec=NAVY, **style))
    ax.add_patch(FancyBboxPatch((63, 3), 36, 21, fc="#E4EFE9", ec=GREEN, **style))
    ax.text(19, 19.6, "OUR PREDICTION", ha="center", va="center", fontsize=11.5, color=NAVY, fontweight="bold")
    ax.text(19, 13.4, "$R_{hs}$ = 1.606 K/W", ha="center", va="center", fontsize=15, color=NAVY, fontweight="bold")
    ax.text(19, 7.2, "sink body alone, 65 W", ha="center", va="center", fontsize=11, color=NAVY)
    ax.add_patch(FancyArrowPatch((41.5, 13.4), (58.5, 13.4), arrowstyle="-|>", mutation_scale=22, lw=2.0, color=GREY))
    ax.text(50, 21.0, "after\nthe talks", ha="center", va="center", fontsize=11, color=GREY, fontweight="bold",
            linespacing=1.25)
    ax.text(81, 19.6, "RIG RESULT", ha="center", va="center", fontsize=11.5, color=GREEN, fontweight="bold")
    ax.text(81, 13.4, "$R_{eff}$", ha="center", va="center", fontsize=15, color=GREEN, fontweight="bold")
    ax.text(81, 7.2, "whole system, final 60 s", ha="center", va="center", fontsize=11, color=GREEN)
    save(fig, "compare.png")


# ---- P4: CHT model boundaries ----------------------------------------------
def fig_domain():
    fig, ax = plt.subplots(figsize=(6.05, 4.1))
    ax.add_patch(Rectangle((0, 2), 40, 28, fc="#E6EEF5", ec=NAVY, lw=1.2, ls=(0, (4, 3))))
    ax.add_patch(Rectangle((0, 0), 40, 2, fc=DARKSTEEL, ec=NAVY, lw=1.0))
    ax.add_patch(Rectangle((0, -1.8), 40, 1.8, fc=RED, ec=RED, lw=0.8))
    for x0 in (0, 38):
        ax.add_patch(Rectangle((x0, 28), 2, 2, fc=NAVY, ec=NAVY))
    for x in (10, 20, 30):
        ax.add_patch(FancyArrowPatch((x, 40.5), (x, 29.4), arrowstyle="-|>", mutation_scale=20, lw=2.4, color=ORANGE))
    for x0, x1 in ((4, -7.5), (36, 47.5)):
        ax.add_patch(FancyArrowPatch((x0, 7), (x1, 7), arrowstyle="-|>", mutation_scale=20, lw=2.4, color=BLUE))
    for p0, p1 in (((11, 26), (5, 10)), ((29, 26), (35, 10))):
        ax.add_patch(FancyArrowPatch(p0, p1, arrowstyle="-|>", mutation_scale=15, lw=1.8, color=BLUE,
                                     connectionstyle="arc3,rad=0.35"))
    ax.set_xlim(-14, 54)
    ax.set_ylim(-10.5, 48.5)
    ax.set_aspect("equal")
    ax.axis("off")
    ax.text(20, 45.2, "Inlet: 2.2 m/s, 25 °C   (40 × 40 mm face above the sink)",
            ha="center", va="center", fontsize=13, color=ORANGE, fontweight="bold")
    ax.text(-10.5, 10.8, "0 Pa", ha="center", va="center", fontsize=13, color=BLUE, fontweight="bold")
    ax.text(50, 10.8, "0 Pa", ha="center", va="center", fontsize=13, color=BLUE, fontweight="bold")
    ax.text(20, -6.2, "65 W on the 40 × 40 mm contact face", ha="center", va="center",
            fontsize=13, color=RED, fontweight="bold")
    ax.annotate("land ring", xy=(1, 28.4), xytext=(-11.5, 35.5), fontsize=12, color=NAVY, ha="center",
                arrowprops=dict(arrowstyle="-", color=NAVY, lw=0.8))
    ax.annotate("2 mm base", xy=(40.6, 1), xytext=(49, 1), fontsize=12, color=NAVY, va="center", ha="center",
                arrowprops=dict(arrowstyle="-", color=NAVY, lw=0.8))
    ax.text(20, 19, "air", ha="center", va="center", fontsize=12, color=BLUE)
    save(fig, "domain.png")


# ---- P4: pressure drop (report §3.2, redrawn from the same two points) -----
def fig_dp():
    v = np.linspace(0.25, 3.8, 300)
    fig, ax = plt.subplots(figsize=(6.1, 3.8))
    ax.plot(v, 17.2 * (v / 2.2) ** 2, "--", color=GREY, lw=1.7,
            label="1D line through the 41 × 41 point")
    ax.scatter([2.2], [15.7], s=130, color=BLUE, zorder=5, label="L1: 40 × 40 mm inlet")
    ax.scatter([2.2], [17.2], s=120, color=RED, marker="s", zorder=5, label="41 × 41 mm inlet")
    ax.annotate("15.7 Pa", (2.2, 15.7), xytext=(14, -20), textcoords="offset points",
                color=BLUE, fontsize=15, fontweight="bold")
    ax.annotate("17.2 Pa", (2.2, 17.2), xytext=(14, 6), textcoords="offset points",
                color=RED, fontsize=15, fontweight="bold")
    ax.set_xlim(0.2, 3.8)
    ax.set_ylim(0, 44)
    ax.set_xlabel("Inlet velocity v (m/s)", fontsize=13)
    ax.set_ylabel("Pressure drop Δp (Pa)", fontsize=13)
    ax.tick_params(labelsize=12)
    ax.legend(loc="upper left", fontsize=12, frameon=False)
    fig.text(0.99, -0.05, "40 CFM fan point: not modelled", ha="right", fontsize=12, color=GREY)
    save(fig, "dp.png")


# ---- P5: mesh check (report Table 2, 88 W) ---------------------------------
def fig_mesh():
    n = [319600, 1029017, 4851517]
    r = [1.4268, 1.5061, 1.5757]
    from matplotlib.ticker import NullFormatter, NullLocator
    fig, ax = plt.subplots(figsize=(5.81, 2.90))
    ax.axhspan(r[2] * 0.98, r[2] * 1.02, color=GREEN, alpha=0.20, lw=0)
    ax.plot(n, r, "-o", color=NAVY, lw=2.2, ms=9, zorder=4)
    ax.set_xscale("log")
    ax.set_xlim(1.7e5, 9.2e6)
    ax.set_ylim(1.38, 1.67)
    ax.set_xticks(n)
    ax.set_xticklabels(["319,600", "1,029,017", "4,851,517"])
    ax.xaxis.set_minor_locator(NullLocator())
    ax.xaxis.set_minor_formatter(NullFormatter())
    ax.set_yticks([1.40, 1.45, 1.50, 1.55, 1.60])
    ax.set_xlabel("Elements, coarse → medium → fine", fontsize=13)
    ax.set_ylabel("Heat-sink resistance\nat 88 W (K/W)", fontsize=13)
    ax.tick_params(labelsize=12)
    for x, y in zip(n, r):
        ax.annotate("%.4f" % y, (x, y), xytext=(0, -19), textcoords="offset points",
                    ha="center", fontsize=13, color=NAVY, fontweight="bold")
    ax.text(np.sqrt(n[0] * n[1]), (r[0] + r[1]) / 2 + 0.022, "+5.27%", ha="center", fontsize=14.5,
            color=RED, fontweight="bold")
    ax.text(np.sqrt(n[1] * n[2]), r[2] * 1.02 + 0.016, "+4.42%", ha="center", fontsize=14.5,
            color=RED, fontweight="bold")
    ax.text(1.85e5, r[2], "±2% of the fine value", ha="left", va="center", fontsize=12, color=GREEN)
    save(fig, "mesh.png")


# ---- spare (not on a slide): fan face against the top opening --------------
def fig_footprint():
    fig, ax = plt.subplots(figsize=(4.3, 3.9))
    ax.add_patch(Rectangle((-26, -26), 92, 92, fc="#DCE8F3", ec=ORANGE, lw=2.0, ls=(0, (5, 3)), zorder=0))
    ax.add_patch(Circle((20, 20), 20.5, fc="#AEB8C2", ec=GREY, lw=0.8, alpha=0.8, zorder=1))
    ax.add_patch(Circle((20, 20), 16.5, fc="#7E8B98", ec=GREY, lw=0.8, zorder=2))
    draw_top(ax)
    ax.text(20, 20, "hub", ha="center", va="center", fontsize=12, color="white", fontweight="bold", zorder=6)
    ax.set_xlim(-40, 104)
    ax.set_ylim(-42, 86)
    ax.set_aspect("equal")
    ax.axis("off")
    ax.text(20, 74, "fan face 92 × 92 mm", ha="center", va="center", fontsize=12.5, color=ORANGE, fontweight="bold")
    ax.text(-13.5, 20, "sink 40 × 40 mm", ha="center", va="center", fontsize=11, color=NAVY, rotation=90)
    ax.text(20, -33.5, "hub Ø33–41 mm, assumed", ha="center", va="center", fontsize=11, color=NAVY)
    ax.annotate("net open\n≈ 900 mm²", xy=(37.5, 37.5), xytext=(85, 56), fontsize=12.5, color=RED,
                fontweight="bold", ha="center", arrowprops=dict(arrowstyle="-", color=RED, lw=1.1))
    save(fig, "footprint.png")


# ---- P7: process window (report §4, Fig. 6 redrawn) ------------------------
def fig_window():
    v = np.linspace(200, 1600, 200)
    th = 0.03 * 0.10                       # layer x hatch, mm^2
    fig, ax = plt.subplots(figsize=(5.7, 3.75))
    ax.fill_between(v, 60.0 * v * th, 100.0 * v * th, color=BLUE, alpha=0.16, lw=0)
    ax.plot(v, 60.0 * v * th, "--", color=BLUE, lw=1.8)
    ax.plot(v, 100.0 * v * th, color=BLUE, lw=1.8)
    ax.scatter([1000], [200], s=190, color=RED, zorder=5, ec=DARKSTEEL, lw=1.2)
    ax.annotate("This build\n200 W · 1000 mm/s\nE = 66.7 J/mm³", xy=(1012, 196), xytext=(1150, 100),
                fontsize=13.5, color=RED, fontweight="bold", ha="center", linespacing=1.4,
                arrowprops=dict(arrowstyle="-|>", color=RED, lw=1.4))
    ax.text(1250, 285, "316L literature window\nE ≈ 60–100 J/mm³", ha="center", va="center",
            fontsize=12.5, color=BLUE, fontweight="bold")
    ax.text(1590, 327, "E = 100", ha="right", va="bottom", fontsize=12, color=BLUE)
    ax.text(1590, 183, "E = 60", ha="right", va="top", fontsize=12, color=BLUE)
    ax.text(760, 45, "below the window: lack-of-fusion risk", ha="center", va="center", fontsize=12, color=GREY)
    ax.set_xlim(200, 1600)
    ax.set_ylim(0, 375)
    ax.set_xlabel("Scan speed v (mm/s)", fontsize=13)
    ax.set_ylabel("Laser power P (W)", fontsize=13)
    ax.tick_params(labelsize=12)
    save(fig, "window.png")


# ---- P7: two points to inspect on the printed part (report §5) -------------
def fig_defects():
    # (ii) y-z section: fin tips 2 mm below the land top leave a 36 x 36 x 2 mm cavity
    fig, ax = plt.subplots(figsize=(2.0, 1.75))
    draw_section(ax)
    ax.add_patch(Rectangle((2, 28), 36, 2, fc=RED, alpha=0.6, ec=RED, lw=0.8, zorder=5))
    ax.set_xlim(0, 40)
    ax.set_ylim(0, 31)
    ax.set_aspect("equal")
    ax.axis("off")
    save(fig, "cavity_section.png")

    # (i) x-y top view: the land bridges every fin gap at its two ends
    fig, ax = plt.subplots(figsize=(1.9, 1.9))
    draw_top(ax)
    for j in range(12):
        for x0 in (0, 38):
            a2 = Rectangle((x0, 1.5 + j * PITCH), 2, PITCH - 1.0, fc=RED, ec="none", zorder=4)
            ax.add_patch(a2)
    ax.set_xlim(0, 40)
    ax.set_ylim(0, 40)
    ax.set_aspect("equal")
    ax.axis("off")
    save(fig, "bridge_top.png")


if __name__ == "__main__":
    res = team_data.load_results()
    fig_gauge()
    fig_section()
    fig_top()
    fig_candidates(team_data.candidate_summary())
    fig_variant(team_data.PIN100)
    fig_htrend(res)
    fig_compare()
    fig_domain()
    fig_dp()
    fig_mesh()
    fig_footprint()
    fig_window()
    fig_defects()
