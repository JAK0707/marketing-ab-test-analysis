"""Step 4 - matplotlib charts -> docs/charts/*.png. Titles are built from the data."""
from __future__ import annotations

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
import numpy as np  # noqa: E402
from matplotlib.colors import LinearSegmentedColormap  # noqa: E402
from statsmodels.stats.proportion import proportion_confint  # noqa: E402

from common import (ADS_BUCKETS, ALPHA, ASSUMED_CPM_INR, ASSUMED_REVENUE_PER_CONV_INR,  # noqa: E402
                    CHARTS_DIR, DAY_ORDER, SENSITIVITY_CPM, STATS_JSON, ensure_dirs, fmt_p,
                    load_clean, read_json, roi_scenario)

# Validated reference palette (categorical slots 1-4) + text inks + blue sequential ramp
AD, PSA = "#257de0", "#f47230"
SERIES = ["#257de0", "#f47230", "#00b894", "#f2a600"]
TEXT, TEXT2, GRID = "#191919", "#666666", "#e6e6e6"
SEQ_BLUE = ["#cce3fd", "#9dc8f7", "#6aabf1", "#338ced", "#2370cd", "#1757ac", "#0e3d7e"]

plt.rcParams.update({
    "font.family": "DejaVu Sans", "font.size": 10, "text.color": TEXT,
    "axes.edgecolor": GRID, "axes.labelcolor": TEXT2, "axes.titlesize": 12.5,
    "axes.titleweight": "bold", "axes.titlelocation": "left", "axes.spines.top": False,
    "axes.spines.right": False, "axes.grid": True, "grid.color": GRID, "grid.linewidth": 0.8,
    "xtick.color": TEXT2, "ytick.color": TEXT2, "figure.dpi": 110, "savefig.dpi": 160,
    "savefig.bbox": "tight", "figure.facecolor": "white",
})


def subtitle(ax, text: str) -> None:
    ax.text(0, 1.02, text, transform=ax.transAxes, fontsize=9.5, color=TEXT2, va="bottom")


def wilson(x: int, n: int):
    lo, hi = proportion_confint(x, n, alpha=ALPHA, method="wilson")
    return lo, hi


def chart_group(st: dict) -> None:
    g = st["groups"]
    z = st["ztest"]
    fig, ax = plt.subplots(figsize=(8.6, 4.8))
    names = ["Ad (treatment)", "PSA (control)"]
    rates = np.array([g["ad"]["rate"], g["psa"]["rate"]]) * 100
    los = np.array([g["ad"]["ci"][0], g["psa"]["ci"][0]]) * 100
    his = np.array([g["ad"]["ci"][1], g["psa"]["ci"][1]]) * 100
    ax.bar(names, rates, color=[AD, PSA], width=0.5, zorder=2)
    ax.errorbar(names, rates, yerr=[rates - los, his - rates], fmt="none", ecolor=TEXT, capsize=6, lw=1.4, zorder=3)
    for i, (r, h, key) in enumerate(zip(rates, his, ["ad", "psa"])):
        ax.text(i, h + 0.06, f"{r:.2f}%\n{g[key]['conversions']:,} of {g[key]['users']:,}", ha="center",
                va="bottom", fontsize=9.5, color=TEXT)
    ax.set_ylim(0, his.max() * 1.35)
    ax.set_ylabel("Conversion rate (%)")
    ax.grid(axis="x", visible=False)
    ax.set_title(f"Ads lift conversion by {z['rel_lift'] * 100:.0f}% over the PSA control "
                 f"(+{z['abs_lift'] * 100:.2f} pp, p {fmt_p(z['p_value'])})", pad=26)
    subtitle(ax, f"Conversion rate by test group with 95% Wilson confidence intervals; "
                 f"lift 95% CI +{z['abs_ci'][0] * 100:.2f} to +{z['abs_ci'][1] * 100:.2f} pp")
    fig.savefig(CHARTS_DIR / "conversion_by_group.png")
    plt.close(fig)


def chart_buckets(df, st: dict) -> None:
    labels = [b[0] for b in ADS_BUCKETS]
    agg = df.groupby(["ads_bucket", "test_group"])["converted_int"].agg(["sum", "count"])
    x = np.arange(len(labels))
    w = 0.38
    fig, ax = plt.subplots(figsize=(9, 5))
    for off, grp, col, name in [(-w / 2, "ad", AD, "Ad"), (w / 2, "psa", PSA, "PSA")]:
        r, lo, hi = [], [], []
        for b in labels:
            s, n = agg.loc[(b, grp), "sum"], agg.loc[(b, grp), "count"]
            l, h = wilson(s, n)
            r.append(s / n * 100), lo.append(l * 100), hi.append(h * 100)
        r, lo, hi = map(np.array, (r, lo, hi))
        ax.bar(x + off, r, width=w - 0.03, color=col, label=name, zorder=2)
        ax.errorbar(x + off, r, yerr=[r - lo, hi - r], fmt="none", ecolor=TEXT2, capsize=3, lw=1, zorder=3)
    ticks = []
    for b, row in zip(labels, st["stratified"]["rows"]):
        sig = row["p_value"] < ALPHA
        ticks.append(f"{b}\n{row['abs_lift'] * 100:+.2f} pp" + ("" if sig else " (n.s.)"))
    ax.set_xticks(x, ticks)
    for t, row in zip(ax.get_xticklabels(), st["stratified"]["rows"]):
        if row["p_value"] < ALPHA:
            t.set_color(TEXT)
            t.set_fontweight("bold")
    ax.set_xlabel("Total ads seen (bucket) and ad-minus-PSA lift")
    ax.set_ylabel("Conversion rate (%)")
    ax.set_ylim(0, None)
    ax.grid(axis="x", visible=False)
    ax.legend(frameon=False, loc="upper left")
    sig = st["stratified"]["sig_positive_buckets"]
    first, last = sig[0].split("-")[0], sig[-1].split("-")[-1].rstrip("+")
    ax.set_title(f"The ad only beats the PSA for users who saw {first}-{last} ads", pad=26)
    subtitle(ax, "Conversion rate by exposure bucket and group (95% Wilson CIs); "
                 "n.s. = lift not significant at the 5% level")
    ax.text(0, -0.22, "Conversion rises with exposure in BOTH groups: heavier browsers see more ads and buy more "
             "(correlation, not causation).", fontsize=8.5, color=TEXT2,
            transform=ax.transAxes, va="top")
    fig.savefig(CHARTS_DIR / "conversion_by_ads_bucket.png")
    plt.close(fig)


def chart_heatmap(df) -> None:
    ad = df[df["test_group"] == "ad"]
    days = sorted(DAY_ORDER, key=DAY_ORDER.get)
    piv = ad.pivot_table(index="most_ads_day", columns="most_ads_hour", values="converted_int", aggfunc="mean")
    piv = piv.reindex(days) * 100
    cnt = ad.pivot_table(index="most_ads_day", columns="most_ads_hour", values="converted_int", aggfunc="count").reindex(days)
    min_n = 300
    piv = piv.where(cnt >= min_n)  # hide unstable cells (few users)
    cmap = LinearSegmentedColormap.from_list("seq_blue", SEQ_BLUE)
    cmap.set_bad("#efefef")
    fig, ax = plt.subplots(figsize=(11, 4.2))
    im = ax.imshow(np.ma.masked_invalid(piv.values), cmap=cmap, aspect="auto", vmin=0)
    ax.set_xticks(range(24), [str(h) for h in range(24)])
    ax.set_yticks(range(7), [d[:3] for d in days])
    ax.set_xlabel("Hour of day when the user saw the most ads")
    ax.grid(False)
    for s in ax.spines.values():
        s.set_visible(False)
    ax.set_xticks(np.arange(-0.5, 24, 1), minor=True)
    ax.set_yticks(np.arange(-0.5, 7, 1), minor=True)
    ax.grid(which="minor", color="white", linewidth=2)
    ax.tick_params(which="minor", length=0)
    # label only the top 3 slots with >= 1,000 users (selective direct labels)
    stacked = piv.stack().dropna()
    eligible = stacked[cnt.stack() >= 1000].sort_values(ascending=False).head(3)
    for (day, hour), v in eligible.items():
        ax.text(hour, days.index(day), f"{v:.1f}", ha="center", va="center", fontsize=8, color="white",
                fontweight="bold")
    cb = fig.colorbar(im, ax=ax, fraction=0.025, pad=0.01)
    cb.set_label("Conversion rate (%)", color=TEXT2)
    cb.outline.set_visible(False)
    top = eligible.index[0]
    by_day = ad.groupby("most_ads_day")["converted_int"].mean().sort_values(ascending=False)
    ax.set_title(f"Ad-group conversion is highest on {by_day.index[0]}s and {by_day.index[1]}s; best slot "
                 f"{top[0]} {top[1]}:00 ({eligible.iloc[0]:.1f}%)", pad=26)
    subtitle(ax, "Conversion rate (%) by day x hour of peak ad exposure, ad group. Labelled: top 3 slots with "
                 ">= 1,000 users; grey = fewer than {min_n} users. Observational, not randomised.".format(min_n=min_n))
    fig.savefig(CHARTS_DIR / "day_hour_heatmap.png")
    plt.close(fig)


def chart_roi(st: dict) -> None:
    n = st["groups"]["ad"]["users"]
    avg_ads = st["avg_ads_ad_group"]
    lift = st["ztest"]["abs_lift"]
    rev = np.linspace(300, 1200, 91)
    fig, ax = plt.subplots(figsize=(9, 5))
    ax.axhline(0, color=TEXT2, lw=1)
    for cpm, col in zip(SENSITIVITY_CPM, SERIES):
        roi = np.array([roi_scenario(n, avg_ads, lift, cpm, r)["roi"] for r in rev]) * 100
        ax.plot(rev, roi, color=col, lw=2)
        be = roi_scenario(n, avg_ads, lift, cpm, 1)["breakeven_revenue_per_conversion"]
        ax.plot([be], [0], "o", ms=8, color=col, markeredgecolor="white", markeredgewidth=2, zorder=4)
        ax.text(rev[-1] + 15, roi[-1], f"CPM ₹{cpm}", va="center", fontsize=9, color=TEXT)
    d = roi_scenario(n, avg_ads, lift)
    ax.plot([ASSUMED_REVENUE_PER_CONV_INR], [d["roi"] * 100], "o", ms=10, color=TEXT, zorder=5)
    ax.annotate(f"Default scenario: ROI {d['roi'] * 100:.0f}%\n(CPM ₹{ASSUMED_CPM_INR:.0f}, "
                f"₹{ASSUMED_REVENUE_PER_CONV_INR:.0f}/conversion)",
                (ASSUMED_REVENUE_PER_CONV_INR, d["roi"] * 100), xytext=(-150, 40), textcoords="offset points",
                fontsize=9, color=TEXT, arrowprops=dict(arrowstyle="-", color=TEXT2))
    ax.set_xlim(rev[0], rev[-1] + 100)
    ax.set_xlabel("ASSUMED revenue per conversion (₹)")
    ax.set_ylabel("Scenario ROI on ad spend (%)")
    ax.set_title(f"Under the default assumptions the campaign breaks even at "
                 f"₹{d['breakeven_revenue_per_conversion']:,.0f} revenue per conversion", pad=26)
    subtitle(ax, f"Scenario ROI = (incremental revenue - ad cost) / ad cost, using the measured lift "
                 f"(+{lift * 100:.2f} pp). Dots on the 0 line = break-even. Costs/revenue are ASSUMPTIONS.")
    fig.savefig(CHARTS_DIR / "roi_sensitivity.png")
    plt.close(fig)


def main() -> None:
    ensure_dirs()
    df = load_clean()
    st = read_json(STATS_JSON)
    chart_group(st)
    chart_buckets(df, st)
    chart_heatmap(df)
    chart_roi(st)
    print(f"[charts] wrote 4 PNGs to {CHARTS_DIR.relative_to(CHARTS_DIR.parents[1])}")


if __name__ == "__main__":
    main()
