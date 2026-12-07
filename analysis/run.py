"""Sauna occupancy analysis for kiuas-ledger snapshot data.

Usage (from the repo root):
    python analysis/run.py                      # reads data/, writes analysis/output/
    python analysis/run.py --data data --out analysis/output

Writes sauna_analysis_YYYY-MM-DD.xlsx (formula-driven summary tabs over a derived
Sessions table) and sauna_summary_YYYY-MM-DD.md. If Excel is installed (Windows),
the workbook is recalculated through Excel so cached values are present.
"""
import argparse, glob, json, os, re, sys
from datetime import date, datetime
import numpy as np
import pandas as pd

# ---------------------------------------------------------------- config
# Kingston comparables. Add new Kingston-area venues here (venue name as in src/venues.mjs).
NEARBY = ["Temz Floating Saunas", "Pulse Club", "Hotdrop", "The Cabin Sauna", "Saunature Spa", "Outpost"]
FLOATING = ["Temz Floating Saunas"]
# Venues excluded from pooled London figures (still reported on their own rows).
POOL_EXCLUDE = {
    "Sweheat": "Acuity omits sold-out start times and capacity (12) is assumed, so final occupancy is biased low and uncertain.",
    "Sauna & Plunge": "Rolling 30-minute appointment slots; a 60-minute booking appears in two slots, so slot counts and booked x price double count.",
}
# Non-sauna venues scraped for other purposes (Skuna's boat products, for GoBoat). Dropped at load,
# so they never enter any sauna figure.
NOT_SAUNA = ["Skuna Boats"]
EXCLUDE_NAME = re.compile(r"member|private|closed|cancel|booking system changed|maintenance|wgm event", re.I)
MAX_FINAL_LEAD = 720          # minutes; a "final" observation older than this is not trusted
CURVE_POINTS = [("7d", 10080), ("3d", 4320), ("1d", 1440), ("6h", 360), ("1h", 60)]
FIRST_SEEN_MIN = 8640         # the scraper's window is ~7 days, so "7d" uses the first sighting if made >= 6 days out
DAYPARTS = [("Early (<09:00)", 0, 9), ("Morning (09-12)", 9, 12), ("Afternoon (12-17)", 12, 17), ("Evening (17+)", 17, 24)]
WD = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]


def load(data_dir):
    files = sorted(glob.glob(os.path.join(data_dir, "snapshots-*.csv")))
    if not files:
        sys.exit(f"No snapshots-*.csv in {data_dir}")
    df = pd.concat([pd.read_csv(f, dtype={"session_id": str}, encoding="utf-8", encoding_errors="replace") for f in files], ignore_index=True)
    df = df[~df.venue.isin(NOT_SAUNA)].copy()
    df["ts"] = pd.to_datetime(df.scraped_at_utc, utc=True)
    return df, files


def coverage(df):
    runs = df.groupby("ts").agg(rows=("venue", "size"), venue_sites=("site", lambda s: df.loc[s.index, ["venue", "site"]].drop_duplicates().shape[0]))
    runs["day"] = runs.index.tz_convert("Europe/London").date
    day = runs.groupby("day").agg(runs=("rows", "size"), rows=("rows", "sum"), min_venue_sites=("venue_sites", "min"), max_venue_sites=("venue_sites", "max")).reset_index()
    typical = day.runs.median()
    day["flag"] = np.where(day.runs < 0.75 * typical, "THIN: fewer runs than usual", "")
    ven = df.groupby(["venue", "site", "platform"]).agg(rows=("ts", "size"), first_scrape=("ts", "min"), last_scrape=("ts", "max"), runs=("ts", "nunique")).reset_index()
    last = df.ts.max()
    ven["status"] = np.where(ven.last_scrape < last - pd.Timedelta(days=1), "STOPPED before end of data", "active")
    for c in ["first_scrape", "last_scrape"]:
        ven[c] = ven[c].dt.tz_convert("Europe/London").dt.tz_localize(None)
    return day, ven


def derive_sessions(df):
    log = []
    df = df.copy()
    df["name"] = df["name"].fillna("").str.replace(r"\s*\d+/\d+\s*$", "", regex=True).str.replace(r"^\d+/\d+", "", regex=True).str.strip()
    df.loc[df.name.isin(["$undefined", ""]), "name"] = "(unnamed)"
    df["start"] = pd.to_datetime(df.date + " " + df.start_local).dt.tz_localize("Europe/London", ambiguous="NaT", nonexistent="NaT")
    # Session key: session_id, except where a venue-site's ids are unstable across runs.
    nat = ["venue", "site", "date", "start_local", "name"]
    ids = df.groupby(["venue", "site"] + nat[2:]).session_id.nunique().reset_index()
    unstable = ids.groupby(["venue", "site"]).session_id.apply(lambda s: (s > 1).mean())
    unstable_sites = set(unstable[unstable > 0.2].index)
    df["key_mode"] = [("natural" if (v, s) in unstable_sites else "id") for v, s in zip(df.venue, df.site)]
    df["skey"] = np.where(df.key_mode == "natural", df.venue + "|" + df.site + "|" + df.date + "|" + df.start_local + "|" + df.name,
                          df.venue + "|" + df.site + "|" + df.session_id)
    for v, s in unstable_sites:
        log.append({"venue": v, "site": s, "issue": "session_id unstable across runs",
                    "handling": f"keyed on venue+site+date+start+name instead ({unstable[(v, s)]:.0%} of start times had >1 id)"})
    df = df.sort_values(["skey", "ts"]).drop_duplicates(["skey", "ts"], keep="last")

    last = df.ts.max()
    pre = df[df.minutes_to_start >= 0]
    fin = pre.loc[pre.groupby("skey").minutes_to_start.idxmin()].copy()
    post = df[(df.minutes_to_start < 0) & (df.minutes_to_start >= -120)]
    post = post.loc[post.groupby("skey").minutes_to_start.idxmax(), ["skey", "booked"]].rename(columns={"booked": "post_start_booked"})
    fin = fin.merge(post, on="skey", how="left")
    # price: fill from the same session's other observations, then venue-site + name + day type median
    pmax = df.groupby("skey").price.max()
    fin["price_source"] = np.where(fin.price.notna(), "final row", "")
    fill = fin.skey.map(pmax)
    m = fin.price.isna() & fill.notna()
    fin.loc[m, "price"] = fill[m]; fin.loc[m, "price_source"] = "earlier row, same session"
    fin["day_type"] = np.where(fin.start.dt.day_of_week >= 5, "Weekend", "Weekday")
    med = fin.groupby(["venue", "site", "name", "day_type"]).price.transform("median")
    m = fin.price.isna() & med.notna()
    fin.loc[m, "price"] = med[m]; fin.loc[m, "price_source"] = "median of same product"

    n0 = len(fin)
    reasons = pd.Series("", index=fin.index)
    reasons[fin.start > last] = "not yet happened"
    reasons[(reasons == "") & fin.start.isna()] = "bad start time"
    reasons[(reasons == "") & (fin.capacity.isna() | (fin.capacity <= 0))] = "capacity <= 0 or missing"
    reasons[(reasons == "") & fin.name.str.contains(EXCLUDE_NAME)] = "members-only / private / closed / placeholder"
    reasons[(reasons == "") & (fin.capacity <= 1)] = "capacity 1 (private hire)"
    reasons[(reasons == "") & (fin.minutes_to_start > MAX_FINAL_LEAD)] = f"last pre-start observation > {MAX_FINAL_LEAD // 60}h before start"
    fin["excluded_reason"] = reasons
    excl = fin[fin.excluded_reason != ""].groupby(["venue", "site", "excluded_reason"]).size().rename("sessions").reset_index()
    s = fin[fin.excluded_reason == ""].copy()

    # Sweheat: sessions that vanish from later runs before they start are probably sold out (Acuity hides full times)
    s["vanished"] = 0
    sw = df[df.venue == "Sweheat"]
    if len(sw):
        swruns = np.sort(sw.ts.unique())
        lastseen = sw.groupby("skey").ts.max()
        msk = s.venue == "Sweheat"
        s.loc[msk, "vanished"] = [int(((swruns > lastseen[k]) & (swruns < st)).sum() > 0) for k, st in zip(s.loc[msk, "skey"], s.loc[msk, "start"])]
        log.append({"venue": "Sweheat", "site": "Royal Docks", "issue": "Acuity omits sold-out times; capacity 12 is assumed",
                    "handling": f"{int(s.loc[msk, 'vanished'].sum())} sessions vanished before start; occupancy_adj treats them as full. Excluded from pooled London figures."})
    log.append({"venue": "Sauna & Plunge", "site": "Shoreditch", "issue": "rolling 30-min appointment slots; 60-min bookings count twice",
                "handling": "Occupancy kept as seat-time utilisation (booked/6 per slot is valid). Excluded from pooled figures, revenue and supply counts."})

    s["booked_raw"] = s.booked
    s["booked_c"] = s[["booked", "capacity"]].min(axis=1).clip(lower=0)
    s["occupancy"] = s.booked_c / s.capacity
    s["occupancy_adj"] = np.where(s.vanished == 1, 1.0, s.occupancy)
    s["sold_out"] = (s.booked >= s.capacity).astype(int)
    s.loc[s.vanished == 1, "sold_out_adj"] = 1
    s["sold_out_adj"] = s.sold_out_adj.fillna(s.sold_out).astype(int)
    s["below25"] = (s.occupancy < 0.25).astype(int)
    # overlapping starts of the same product (30-min grids): counts and revenue would double count
    s["end"] = s.start + pd.to_timedelta(s.duration_min, unit="m")
    s = s.sort_values(["venue", "site", "name", "start"])
    g = s.groupby(["venue", "site", "name", "date"])
    prev_end = g.end.shift(1); next_start = g.start.shift(-1)
    s["overlapping"] = (((prev_end > s.start) | (next_start < s.end)) | (s.venue == "Sauna & Plunge")).astype(int)
    # Only platforms whose "booked" is people present across a half-hour grid double count (Periode grids, Momence
    # appointments). Staggered starts elsewhere (Saunos, Sauna Social Club) are separate cohorts and are fine.
    s["grid"] = ((s.overlapping == 1) & s.platform.isin(["periode", "momence"])).astype(int)
    s["revenue"] = np.where((s.grid == 0) & s.price.notna(), s.booked_c * s.price, np.nan)
    post_c = s.post_start_booked.fillna(s.booked).clip(lower=0)
    s["occupancy_post"] = np.minimum(np.maximum(post_c, 0), s.capacity) / s.capacity
    s["pooled"] = (~s.venue.isin(POOL_EXCLUDE)).astype(int)
    s["nearby"] = s.venue.isin(NEARBY).astype(int)
    s["floating"] = s.venue.isin(FLOATING).astype(int)
    st = s.start.dt.tz_localize(None)
    s["date_d"] = st.dt.normalize()
    s["week"] = (st - pd.to_timedelta(st.dt.day_of_week, unit="D")).dt.normalize()
    s["weekday"] = st.dt.day_of_week.map(dict(enumerate(WD)))
    s["weekday_num"] = st.dt.day_of_week + 1
    s["hour"] = st.dt.hour
    s["daypart"] = pd.cut(s.hour, [p[1] for p in DAYPARTS] + [24], right=False, labels=[p[0] for p in DAYPARTS]).astype(str)
    s["venue_site"] = s.venue + " - " + s.site

    # booking curves (linear interpolation of booked vs lead time, per session)
    obs = df[(df.minutes_to_start >= 0) & df.skey.isin(s.skey)][["skey", "minutes_to_start", "booked"]].sort_values(["skey", "minutes_to_start"])
    curves = {}
    for k, grp in obs.groupby("skey", sort=False):
        x = grp.minutes_to_start.to_numpy(float); y = grp.booked.to_numpy(float)
        row = {}
        for lab, T in CURVE_POINTS:
            if lab == "7d":
                ok = x.max() >= FIRST_SEEN_MIN
                row[lab] = (y[-1] if ok else np.nan)
            else:
                ok = x.min() <= T <= x.max()
                row[lab] = float(np.interp(T, x, y)) if ok else np.nan
        curves[k] = row
    cv = pd.DataFrame.from_dict(curves, orient="index")
    for lab, _ in CURVE_POINTS:
        s["b_" + lab] = s.skey.map(cv[lab])
        s["v_" + lab] = s["b_" + lab].notna().astype(int)
    s = s.sort_values(["venue", "site", "start"]).reset_index(drop=True)
    stats = {"final_rows": n0, "kept": len(s)}
    return s, excl, pd.DataFrame(log), stats


def full_weeks(s, day_cov):
    """Mon-Sun weeks in which all 7 days have normal scrape coverage (not flagged THIN)."""
    ok = set(pd.to_datetime(day_cov.loc[day_cov.flag == "", "day"]))
    out = []
    for w in sorted(s.week.unique()):
        w = pd.Timestamp(w)
        if all((w + pd.Timedelta(days=i)) in ok for i in range(7)):
            out.append(w)
    return out


# ---------------------------------------------------------------- pandas reference numbers (for the markdown and for checking Excel)
def summarise(s, weeks):
    by = s.groupby("venue_site")
    vs = pd.DataFrame({
        "sessions": by.size(), "pooled": by.pooled.first(), "nearby": by.nearby.first(),
        "avg_occ": by.occupancy.mean(), "median_occ": by.occupancy.median(),
        "seat_occ": by.booked_c.sum() / by.capacity.sum(),
        "sold_out": by.sold_out.mean(), "below25": by.below25.mean(),
        "avg_occ_adj": by.occupancy_adj.mean(), "sold_out_adj": by.sold_out_adj.mean(),
        "price_mean": by.price.mean(), "price_median": by.price.median(),
        "cap_median": by.capacity.median(),
    })
    fw = s[s.week.isin(weeks)]
    vs["sessions_per_full_week"] = fw.groupby("venue_site").size().reindex(vs.index) / len(weeks)
    vs["revenue_per_full_week"] = fw.groupby("venue_site").revenue.sum(min_count=1).reindex(vs.index) / len(weeks)
    vs.loc[by.grid.sum() > 0.1 * by.size(), "revenue_per_full_week"] = np.nan
    vs["avg_occ_post"] = by.occupancy_post.mean()
    return vs


def curve_table(s, mask):
    out = {}
    for lab, _ in CURVE_POINTS:
        d = s[mask & (s["v_" + lab] == 1)]
        out[lab] = d["b_" + lab].sum() / d.booked_c.sum() if d.booked_c.sum() else np.nan
    return out

# ---------------------------------------------------------------- optional cross-check: Womble's Temz workbook
WOMBLE_READ_MIN = 11 * 60 + 17   # Womble scrapes once a day at about 11:17 GMT


def womble_check(path, df, s):
    """Compare a Womble Temz demand workbook (sheets 'Sessions' and 'All readings') with the scraped Temz sessions.

    The workbook is a cross-check only: it is never merged into the Sessions table (every Womble session is already
    in the scraped data, read later and more often). Returns a dict of tables for the Womble_Check tab and summary."""
    ws = pd.read_excel(path, sheet_name="Sessions")
    wr = pd.read_excel(path, sheet_name="All readings")
    ws = ws[ws.Capacity > 1].copy()                        # drop private bookings (capacity 1)
    ws["st"] = ws.Start.astype(str).str[:5]; ws["d"] = pd.to_datetime(ws.Date).dt.strftime("%Y-%m-%d")
    t = s[s.venue.isin(FLOATING)].copy()
    t["st"] = t.start_local.astype(str).str[:5]
    t = t.sort_values("minutes_to_start").drop_duplicates(["site", "date", "st"])
    m = ws.merge(t[["site", "date", "st", "booked", "capacity", "price", "name"]], left_on=["Site", "d", "st"],
                 right_on=["site", "date", "st"], how="left")
    matched = m[m.booked.notna()].copy()
    matched["after"] = matched.st >= "11:17"
    matched["diff"] = matched.booked - matched["Final booked"]
    # scraped reading closest to Womble's 11:17 reading on the session day (within 90 minutes)
    r = df[df.venue.isin(FLOATING)].copy()
    loc = r.ts.dt.tz_convert("Europe/London")
    r = r[loc.dt.strftime("%Y-%m-%d") == r.date]
    r["gap"] = (r.ts.dt.hour * 60 + r.ts.dt.minute - WOMBLE_READ_MIN).abs()
    r["st"] = r.start_local.astype(str).str[:5]
    near = r[r.gap <= 90].sort_values("gap").drop_duplicates(["site", "date", "st"])
    same = ws.merge(near[["site", "date", "st", "booked"]], left_on=["Site", "d", "st"], right_on=["site", "date", "st"])
    # why unmatched Womble sessions are not in the kept scraped sessions
    raw = df[df.venue.isin(FLOATING)].copy(); raw["st"] = raw.start_local.astype(str).str[:5]
    pre = raw[raw.minutes_to_start >= 0].groupby(["site", "date", "st"]).minutes_to_start.min()
    um = m[m.booked.isna()]
    why = []
    for k in zip(um.Site, um.d, um.st):
        if k not in pre.index:
            why.append("not in the scraped data")
        elif pd.Timestamp(f"{k[1]} {k[2]}", tz="Europe/London") > df.ts.max():
            why.append("not yet happened at the last scrape")
        elif pre[k] > MAX_FINAL_LEAD:
            why.append(f"scraped, but excluded: last pre-start reading > {MAX_FINAL_LEAD // 60}h before start")
        else:
            why.append("scraped, but excluded by another rule (see QA)")
    why = pd.Series(why, dtype=object).value_counts()

    def seg(g, label):
        n = len(g)
        return {"Segment": label, "Sessions": n,
                "Womble fill": g["Final booked"].sum() / g.Capacity.sum() if n else np.nan,
                "Scraped fill (last pre-start reading)": g.booked.sum() / g.capacity.sum() if n else np.nan,
                "Womble sold out": (g["Sold out"] == "Yes").mean() if n else np.nan,
                "Scraped sold out": (g.booked >= g.capacity).mean() if n else np.nan}
    rows = []
    for site in ["Teddington", "Hampton Court", None]:
        g0 = matched if site is None else matched[matched.Site == site]
        nm = site or "Both sites"
        rows += [seg(g0, f"{nm}: all"), seg(g0[~g0.after], f"{nm}: starts before 11:17"), seg(g0[g0.after], f"{nm}: starts 11:17 or later")]
    fills = pd.DataFrame(rows)
    fills["Scraped / Womble"] = fills["Scraped fill (last pre-start reading)"] / fills["Womble fill"]
    price = matched.groupby(["Site", "Price band"]).agg(sessions=("price", "size"), womble_list=("List price", "median"),
                                                        scraped_median=("price", "median")).reset_index()
    ran = wr["Already run"] == "Yes"
    facts = [
        ("Womble workbook", os.path.basename(path)),
        ("Womble sessions (capacity > 1)", len(ws)),
        ("Session dates", f"{ws.d.min()} to {ws.d.max()}"),
        ("Womble scrapes", int(wr["Scrape #"].nunique())),
        ("Matched to a scraped session (site, date, start)", len(matched)),
        ("Womble sessions with no kept scraped session", int(m.booked.isna().sum())),
        *[(f"... {k}", int(v)) for k, v in why.items()],
        ("Capacity disagreements", int((matched.capacity != matched.Capacity).sum())),
        ("Same-time readings compared (scrape within 90 min of 11:17, same day)", len(same)),
        ("Same-time readings with identical booked count", float((same.booked == same["Final booked"]).mean()) if len(same) else np.nan),
        ("Matched sessions where scraped final > Womble", int((matched["diff"] > 0).sum())),
        ("Matched sessions where scraped final < Womble", int((matched["diff"] < 0).sum())),
        ("Womble readings taken after the session started", int(ran.sum())),
        ("... of which shown as full", float(((ran) & (wr.Booked >= wr.Capacity)).sum() / max(1, ran.sum()))),
    ]
    disagree = matched[matched["diff"] != 0][["Site", "d", "st", "name", "Capacity", "Final booked", "booked", "diff"]]
    return {"facts": facts, "fills": fills, "price": price, "disagree": disagree.sort_values(["Site", "d", "st"])}


# ---------------------------------------------------------------- Excel
def build_workbook(path, s, excl, log, day_cov, ven_cov, weeks, meta, wchk=None):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.formatting.rule import ColorScaleRule
    from openpyxl.workbook.defined_name import DefinedName
    from openpyxl.worksheet.formula import ArrayFormula
    from openpyxl.utils import get_column_letter as L
    from openpyxl.comments import Comment

    F = "Arial"
    H = Font(name=F, bold=True, color="FFFFFF"); HF = PatternFill("solid", fgColor="1F3A4D")
    B = Font(name=F, bold=True); N = Font(name=F); BLUE = Font(name=F, color="0000FF"); TITLE = Font(name=F, bold=True, size=14)
    NOTE = Font(name=F, italic=True, color="555555", size=9); YEL = PatternFill("solid", fgColor="FFFF00")
    GREY = PatternFill("solid", fgColor="EEF2F5")
    PCT, GBP, INT, DEC = "0.0%;-0.0%;-", '"£"#,##0.00;-"£"#,##0.00;-', "#,##0;-#,##0;-", "0.0"
    wb = Workbook()

    def header(ws, r, c0, labels, widths=None):
        for i, lab in enumerate(labels):
            c = ws.cell(r, c0 + i, lab); c.font = H; c.fill = HF; c.alignment = Alignment(wrap_text=True, vertical="center")
        if widths:
            for i, w in enumerate(widths):
                ws.column_dimensions[L(c0 + i)].width = w

    def title(ws, text, sub=None):
        ws["A1"] = text; ws["A1"].font = TITLE
        if sub:
            ws["A2"] = sub; ws["A2"].font = NOTE

    def fontall(ws):
        for row in ws.iter_rows():
            for c in row:
                if c.font is None or c.font.name != F:
                    c.font = Font(name=F, bold=c.font.b if c.font else False, italic=c.font.i if c.font else False, color=c.font.color if c.font else None, size=c.font.sz if c.font else 10)

    # ---- README
    ws = wb.active; ws.title = "README"
    title(ws, "London sauna occupancy analysis (kiuas-ledger data)")
    lines = [
        ("Generated", meta["generated"]), ("Source", meta["source"]), ("Snapshot files", meta["files"]),
        ("Scrape range (UTC)", meta["scrape_range"]), ("Raw rows", meta["rows"]), ("Sessions derived / kept", f"{meta['final_rows']} / {meta['kept']}"),
        ("Full weeks used for weekly figures", ", ".join(w.strftime("%d %b") for w in weeks)),
        ("", ""),
        ("METHOD", ""),
        ("Final occupancy", "Row with the smallest non-negative minutes_to_start per session. Git only holds a run every ~2 hours, so 'final' is typically ~75 min before start (median); bookings after that are missed (see QA tab for the size of that gap)."),
        ("Stale finals", f"Sessions whose last pre-start observation was more than {MAX_FINAL_LEAD // 60}h before start are excluded (venue stopped being scraped, or late cron)."),
        ("Occupancy", "min(booked, capacity) / capacity. Overbooked sessions (booked > capacity, seen at Community Sauna) are capped at 100%."),
        ("Exclusions", "capacity <= 0 or missing; capacity 1 (private hire); names containing member / private / closed / cancel / maintenance / 'booking system changed'."),
        ("Sweheat", POOL_EXCLUDE["Sweheat"] + " Shown on its own row with an adjusted figure (vanished sessions = sold out)."),
        ("Sauna & Plunge", POOL_EXCLUDE["Sauna & Plunge"] + " Its occupancy is kept as seat-time utilisation."),
        ("Overlapping sessions", "'overlapping' = 1 where the same product's sessions overlap in time. 'grid' = 1 where that comes from a half-hour grid whose 'booked' counts people present across slots (Community Sauna on Periode, Sauna & Plunge on Momence): booked x price would double count, so revenue is blank there, and venue weekly revenue shows n/a when over 10% of sessions are grid. Staggered starts elsewhere (Saunos, Sauna Social Club) are separate cohorts and keep their revenue."),
        ("Pooled vs venue-equal", "'London pooled' weights every session equally, so big multi-session venues (Community Sauna) dominate. 'Venue-equal average' averages the per-venue figures; it is the better guide to a typical venue."),
        ("Price", "Standard one-person list price from the API, only from 19 Oct 2026 and only for some platforms. Missing on a session's final row (e.g. Temz hides price when full) it is filled from the same session's earlier rows, then the same product's median. Revenue = booked x list price: an UPPER BOUND, since members, credits, packs and free community sessions pay less."),
        ("Booking curve", "Booked at each lead time, linearly interpolated between observations, divided by final booked, summed across sessions (ratio of sums). '7d' is the first sighting when made at least 6 days out (the scraper window is ~7 days)."),
        ("Weekdays / hours", "London local start time."),
        ("", ""),
        ("TABS", ""),
        ("Coverage", "Scrape runs per day and per venue; thin days flagged."),
        ("Sessions", "Raw derived session table. Every summary tab is formulas over this table (named ranges s_*)."),
        ("Venues", "Occupancy, sold out, <25% full, price, revenue and supply per venue, plus pooled and venue-equal rows."),
        ("Heatmap", "Occupancy by weekday x hour for London pooled, Kingston-area comparables and each Temz site; sample counts alongside."),
        ("Weekly", "Occupancy by week per venue and for a constant venue panel."),
        ("Price_Revenue", "Price per seat and implied gross revenue per session and per full week."),
        ("Booking_Curve", "Share of final bookings already made at 7d / 3d / 1d / 6h / 1h."),
        ("Supply", "Capacity distribution and sessions offered per week."),
        ("Kingston_Comps", "Nearby venues vs London, by day part."),
        ("Benchmark", "Session platform 2026 UK benchmark vs this data."),
        ("Model_Inputs", "Suggested inputs for a Kingston floating-sauna model, low/base/high."),
        ("QA", "Exclusions and data-quality log."),
        ("Womble_Check", "Only when run with --womble: Womble's once-a-day Temz workbook compared with the scraped Temz sessions. A cross-check, not merged into Sessions."),
    ]
    for i, (a, b) in enumerate(lines, start=3):
        ws.cell(i, 1, a).font = B; ws.cell(i, 2, b).font = N; ws.cell(i, 2).alignment = Alignment(wrap_text=True, vertical="top")
    ws.column_dimensions["A"].width = 30; ws.column_dimensions["B"].width = 120

    # ---- Coverage
    ws = wb.create_sheet("Coverage")
    title(ws, "Scrape coverage", "Git commits one run about every 2 hours (9 a day from 26 Oct). Days with fewer runs than usual are flagged THIN.")
    header(ws, 4, 1, ["Day (London)", "Runs committed", "Rows", "Min venue-sites in a run", "Max venue-sites in a run", "Flag"], [14, 10, 10, 12, 12, 32])
    for i, r in enumerate(day_cov.itertuples(), start=5):
        ws.cell(i, 1, r.day).number_format = "ddd dd mmm yyyy"
        ws.cell(i, 2, r.runs); ws.cell(i, 3, r.rows).number_format = INT; ws.cell(i, 4, r.min_venue_sites); ws.cell(i, 5, r.max_venue_sites); ws.cell(i, 6, r.flag)
    c0 = 8
    header(ws, 4, c0, ["Venue", "Site", "Platform", "Rows", "Runs", "First scrape", "Last scrape", "Status"], [24, 22, 16, 9, 7, 16, 16, 26])
    for i, r in enumerate(ven_cov.itertuples(), start=5):
        vals = [r.venue, r.site, r.platform, r.rows, r.runs, r.first_scrape, r.last_scrape, r.status]
        for j, v in enumerate(vals):
            c = ws.cell(i, c0 + j, v)
            if j in (5, 6): c.number_format = "dd mmm hh:mm"
    ws.freeze_panes = "A5"

    # ---- Sessions
    ws = wb.create_sheet("Sessions")
    cols = [("venue_site", "venue_site", 30, None), ("venue", "venue", 22, None), ("site", "site", 18, None), ("platform", "platform", 14, None),
            ("session_id", "session_id", 14, None), ("name", "name", 30, None), ("date", "date_d", 11, "yyyy-mm-dd"), ("week", "week", 11, "yyyy-mm-dd"),
            ("weekday", "weekday", 8, None), ("weekday_num", "weekday_num", 8, None), ("hour", "hour", 6, None), ("daypart", "daypart", 16, None),
            ("day_type", "day_type", 9, None), ("duration_min", "duration_min", 8, None), ("capacity", "capacity", 8, None),
            ("booked", "booked_c", 8, None), ("booked_raw", "booked_raw", 8, None), ("occupancy", "occupancy", 9, PCT),
            ("occupancy_adj", "occupancy_adj", 9, PCT), ("sold_out", "sold_out", 7, None), ("sold_out_adj", "sold_out_adj", 7, None),
            ("below25", "below25", 7, None), ("price", "price", 8, GBP), ("price_source", "price_source", 20, None), ("revenue", "revenue", 9, GBP),
            ("final_lead_min", "minutes_to_start", 8, None), ("post_start_booked", "post_start_booked", 8, None), ("occupancy_post", "occupancy_post", 9, PCT),
            ("overlapping", "overlapping", 7, None), ("grid", "grid", 5, None),
            ("pooled", "pooled", 7, None), ("nearby", "nearby", 7, None), ("floating", "floating", 7, None), ("vanished", "vanished", 7, None)]
    for lab, _ in CURVE_POINTS:
        cols += [("b_" + lab, "b_" + lab, 7, "0.0"), ("v_" + lab, "v_" + lab, 5, None)]
    header(ws, 1, 1, [c[0] for c in cols], [c[2] for c in cols])
    n = len(s)
    for j, (lab, src, w, fmt) in enumerate(cols, start=1):
        vals = s[src].tolist()
        for i, v in enumerate(vals, start=2):
            if isinstance(v, float) and np.isnan(v): v = None
            elif isinstance(v, (pd.Timestamp,)): v = v.to_pydatetime()
            elif isinstance(v, (np.integer,)): v = int(v)
            elif isinstance(v, (np.floating,)): v = float(v)
            c = ws.cell(i, j, v)
            if fmt: c.number_format = fmt
        rng = f"Sessions!${L(j)}$2:${L(j)}${n + 1}"
        wb.defined_names["s_" + lab] = DefinedName("s_" + lab, attr_text=rng)
    ws.freeze_panes = "B2"; ws.auto_filter.ref = f"A1:{L(len(cols))}{n + 1}"

    vsites = s.groupby("venue_site").agg(venue=("venue", "first"), pooled=("pooled", "first"), nearby=("nearby", "first")).reset_index()
    vsites = vsites.sort_values(["nearby", "venue_site"], ascending=[False, True]).reset_index(drop=True)
    nv = len(vsites)

    # ---- Venues
    ws = wb.create_sheet("Venues")
    title(ws, "Per-venue occupancy (formulas over Sessions)", "Pooled = included in London pooled figures (Sweheat and Sauna & Plunge are not). Nearby = Kingston-area comparables.")
    hdr = ["Venue - site", "Pooled", "Nearby", "Sessions", "Avg occupancy", "Median occupancy", "Seat-weighted occupancy", "% sold out", "% below 25% full",
           "Avg occupancy (Sweheat adj.)", "% sold out (Sweheat adj.)", "Median capacity", "Avg list price £", "Sessions / full week", "Gross revenue / full week £",
           "Avg occupancy incl. post-start row"]
    header(ws, 4, 1, hdr, [34, 7, 7, 9, 10, 10, 10, 9, 9, 11, 11, 9, 9, 10, 12, 12])
    ws["P3"] = "Sensitivity: uses the first row up to 2h after start where one exists (catches last-hour bookings)."; ws["P3"].font = NOTE
    nw = len(weeks)
    ws["Q4"] = "Full weeks"; ws["Q4"].font = B
    ws["R4"] = nw; ws["R4"].font = BLUE
    ws["R4"].comment = Comment("Number of complete Mon-Sun weeks with normal scrape coverage (see README). Hardcoded from the data.", "analysis")
    ws["Q5"] = "First full week"; ws["R5"] = weeks[0].to_pydatetime(); ws["R5"].number_format = "yyyy-mm-dd"; ws["R5"].font = BLUE
    ws["Q6"] = "Last full week"; ws["R6"] = weeks[-1].to_pydatetime(); ws["R6"].number_format = "yyyy-mm-dd"; ws["R6"].font = BLUE
    r0 = 5
    for i, v in vsites.iterrows():
        r = r0 + i; a = f"$A{r}"
        ws.cell(r, 1, v.venue_site); ws.cell(r, 2, int(v.pooled)); ws.cell(r, 3, int(v.nearby))
        f = {
            4: f"=COUNTIFS(s_venue_site,{a})",
            5: f"=AVERAGEIFS(s_occupancy,s_venue_site,{a})",
            7: f"=SUMIFS(s_booked,s_venue_site,{a})/SUMIFS(s_capacity,s_venue_site,{a})",
            8: f"=COUNTIFS(s_venue_site,{a},s_sold_out,1)/D{r}",
            9: f"=COUNTIFS(s_venue_site,{a},s_below25,1)/D{r}",
            10: f"=AVERAGEIFS(s_occupancy_adj,s_venue_site,{a})",
            11: f"=COUNTIFS(s_venue_site,{a},s_sold_out_adj,1)/D{r}",
            13: f'=IFERROR(AVERAGEIFS(s_price,s_venue_site,{a}),"n/a")',
            14: f"=COUNTIFS(s_venue_site,{a},s_week,\">=\"&$R$5,s_week,\"<=\"&$R$6)/$R$4",
            15: f'=IF(COUNTIFS(s_venue_site,{a},s_grid,1)>0.1*D{r},"n/a (half-hour grid)",IF(COUNTIFS(s_venue_site,{a},s_revenue,">=0")=0,"n/a",SUMIFS(s_revenue,s_venue_site,{a},s_week,">="&$R$5,s_week,"<="&$R$6)/$R$4))',
            16: f"=AVERAGEIFS(s_occupancy_post,s_venue_site,{a})",
        }
        for c, fx in f.items():
            ws.cell(r, c, fx)
        ws.cell(r, 6).value = ArrayFormula(f"F{r}", f"=MEDIAN(IF(s_venue_site={a},s_occupancy))")
        ws.cell(r, 12).value = ArrayFormula(f"L{r}", f"=MEDIAN(IF(s_venue_site={a},s_capacity))")
    rl = r0 + nv - 1
    rp, re_, rn = rl + 2, rl + 3, rl + 4
    ws.cell(rp, 1, "London pooled (all included sessions)").font = B
    ws.cell(rp, 4, "=COUNTIFS(s_pooled,1)"); ws.cell(rp, 5, "=AVERAGEIFS(s_occupancy,s_pooled,1)")
    ws.cell(rp, 6).value = ArrayFormula(f"F{rp}", "=MEDIAN(IF(s_pooled=1,s_occupancy))")
    ws.cell(rp, 7, "=SUMIFS(s_booked,s_pooled,1)/SUMIFS(s_capacity,s_pooled,1)")
    ws.cell(rp, 8, f"=COUNTIFS(s_pooled,1,s_sold_out,1)/D{rp}"); ws.cell(rp, 9, f"=COUNTIFS(s_pooled,1,s_below25,1)/D{rp}")
    ws.cell(rp, 13, "=AVERAGEIFS(s_price,s_pooled,1)"); ws.cell(rp, 16, "=AVERAGEIFS(s_occupancy_post,s_pooled,1)")
    ws.cell(re_, 1, "Venue-equal average (pooled venues)").font = B
    for c in [5, 6, 7, 8, 9, 13, 14, 16]:
        col = L(c)
        ws.cell(re_, c, f'=AVERAGEIFS({col}{r0}:{col}{rl},$B{r0}:$B{rl},1)' if c != 13 else f'=AVERAGEIFS({col}{r0}:{col}{rl},$B{r0}:$B{rl},1,{col}{r0}:{col}{rl},">0")')
    ws.cell(rn, 1, "Nearby comparables (venue-equal)").font = B
    for c in [5, 6, 7, 8, 9, 13, 14, 16]:
        col = L(c)
        ws.cell(rn, c, f'=AVERAGEIFS({col}{r0}:{col}{rl},$C{r0}:$C{rl},1)' if c != 13 else f'=AVERAGEIFS({col}{r0}:{col}{rl},$C{r0}:$C{rl},1,{col}{r0}:{col}{rl},">0")')
    for r in range(r0, rn + 1):
        for c, fm in [(4, INT), (5, PCT), (6, PCT), (7, PCT), (8, PCT), (9, PCT), (10, PCT), (11, PCT), (12, "0"), (13, GBP), (14, DEC), (15, '"£"#,##0'), (16, PCT)]:
            ws.cell(r, c).number_format = fm
        if r >= rp:
            for c in range(1, 17): ws.cell(r, c).fill = GREY
    ws.freeze_panes = "B5"
    venues_rows = (r0, rl, rp, re_, rn)

    # ---- Heatmap
    ws = wb.create_sheet("Heatmap")
    title(ws, "Average occupancy by weekday x start hour", "Blank = no sessions. Check the count grid to the right before trusting a cell: under ~10 sessions is thin.")
    hours = list(range(int(s.hour.min()), int(s.hour.max()) + 1))
    blocks = [("London pooled", "s_pooled,1"), ("Kingston-area comparables (" + ", ".join(NEARBY) + ")", "s_nearby,1")]
    for vsn in sorted(s[s.nearby == 1].venue_site.unique()):
        blocks.append((vsn, f's_venue_site,"{vsn}"'))
    r = 4
    cc = len(hours) + 3
    for lab, crit in blocks:
        ws.cell(r, 1, lab).font = B; ws.cell(r, cc, "Session count").font = B
        for j, h in enumerate(hours):
            ws.cell(r + 1, 2 + j, h).font = B; ws.cell(r + 1, cc + 1 + j, h).font = B
        for i, wd in enumerate(WD):
            rr = r + 2 + i
            ws.cell(rr, 1, wd).font = B; ws.cell(rr, cc, wd).font = B
            for j, h in enumerate(hours):
                hc = f"{L(2 + j)}${r + 1}"
                c = ws.cell(rr, 2 + j, f'=IFERROR(AVERAGEIFS(s_occupancy,{crit},s_weekday,$A{rr},s_hour,{hc}),"")'); c.number_format = "0%"
                c2 = ws.cell(rr, cc + 1 + j, f"=COUNTIFS({crit},s_weekday,$A{rr},s_hour,{L(cc + 1 + j)}${r + 1})"); c2.number_format = "0;-0;"
        ws.conditional_formatting.add(f"B{r + 2}:{L(1 + len(hours))}{r + 8}", ColorScaleRule(start_type="num", start_value=0, start_color="F7FBFF", mid_type="num", mid_value=0.5, mid_color="FDAE61", end_type="num", end_value=1, end_color="B2182B"))
        r += 11
    for j in range(2, cc + len(hours) + 2):
        ws.column_dimensions[L(j)].width = 5.5
    ws.column_dimensions["A"].width = 12

    # ---- Weekly
    ws = wb.create_sheet("Weekly")
    allweeks = sorted(s.week.unique())
    title(ws, "Average occupancy by week (week starting Monday)", "First and last weeks are partial / thin (see Coverage). 'Panel' venues have sessions in every full week, so the panel row is not distorted by venues joining or dropping out.")
    header(ws, 4, 1, ["Venue - site", "Pooled", "In panel"] + [pd.Timestamp(w).strftime("%d %b") for w in allweeks], [34, 7, 8] + [9] * len(allweeks))
    for j, w in enumerate(allweeks):
        c = ws.cell(3, 4 + j, pd.Timestamp(w).to_pydatetime()); c.number_format = "yyyy-mm-dd"; c.font = NOTE
        ws.cell(2, 4 + j, "full" if w in weeks else "partial").font = NOTE
    fwc = [4 + j for j, w in enumerate(allweeks) if w in weeks]
    for i, v in vsites.iterrows():
        r = 5 + i
        ws.cell(r, 1, v.venue_site); ws.cell(r, 2, int(v.pooled))
        for j in range(len(allweeks)):
            c = ws.cell(r, 4 + j, f'=IFERROR(AVERAGEIFS(s_occupancy,s_venue_site,$A{r},s_week,{L(4 + j)}$3),"")'); c.number_format = "0%"
        ws.cell(r, 3, "=IF(AND(B{r}=1,".format(r=r) + ",".join(f'{L(c)}{r}<>""' for c in fwc) + "),1,0)")
    rl2 = 4 + nv
    rows_ = [("Panel average (venue-equal)", "$C$5:$C${0},1".format(rl2)), ("All pooled venues (venue-equal)", "$B$5:$B${0},1".format(rl2))]
    for k, (lab, crit) in enumerate(rows_):
        r = rl2 + 2 + k; ws.cell(r, 1, lab).font = B
        for j in range(len(allweeks)):
            col = L(4 + j)
            c = ws.cell(r, 4 + j, f'=IFERROR(AVERAGEIFS({col}$5:{col}${rl2},{crit}),"")'); c.number_format = "0.0%"; c.fill = GREY
    r = rl2 + 4; ws.cell(r, 1, "London pooled (session-weighted)").font = B
    for j in range(len(allweeks)):
        c = ws.cell(r, 4 + j, f'=IFERROR(AVERAGEIFS(s_occupancy,s_pooled,1,s_week,{L(4 + j)}$3),"")'); c.number_format = "0.0%"; c.fill = GREY
    ws.conditional_formatting.add(f"D5:{L(3 + len(allweeks))}{rl2}", ColorScaleRule(start_type="num", start_value=0, start_color="F7FBFF", end_type="num", end_value=1, end_color="B2182B"))
    ws.freeze_panes = "D5"

    # ---- Price_Revenue
    ws = wb.create_sheet("Price_Revenue")
    title(ws, "Price per seat and implied gross revenue", "Revenue = min(booked, capacity) x standard list price. Upper bound: ignores memberships, credits, packs, discounts and free sessions. Blank/n/a where the platform exposes no price or sessions overlap.")
    hdr = ["Venue - site", "Pooled", "Sessions with price", "Avg list price £", "Median list price £", "Min £", "Max £", "Avg revenue / session £", "Avg booked / session"] + ["Rev. wk " + pd.Timestamp(w).strftime("%d %b") for w in weeks] + ["Avg / full week £"]
    header(ws, 4, 1, hdr, [34, 7, 9, 9, 9, 7, 7, 10, 9] + [10] * len(weeks) + [11])
    for j, w in enumerate(weeks):
        c = ws.cell(3, 10 + j, pd.Timestamp(w).to_pydatetime()); c.number_format = "yyyy-mm-dd"; c.font = NOTE
    for i, v in vsites.iterrows():
        r = 5 + i; a = f"$A{r}"
        ws.cell(r, 1, v.venue_site); ws.cell(r, 2, int(v.pooled))
        ws.cell(r, 3, f'=COUNTIFS(s_venue_site,{a},s_price,">=0")')
        ws.cell(r, 4, f'=IF(C{r}=0,"n/a",AVERAGEIFS(s_price,s_venue_site,{a}))')
        ws.cell(r, 5).value = ArrayFormula(f"E{r}", f'=IF(C{r}=0,"n/a",MEDIAN(IF((s_venue_site={a})*(s_price<>""),s_price)))')
        ws.cell(r, 6).value = ArrayFormula(f"F{r}", f'=IF(C{r}=0,"n/a",MIN(IF((s_venue_site={a})*(s_price<>""),s_price)))')
        ws.cell(r, 7, f'=IF(C{r}=0,"n/a",_xlfn.MAXIFS(s_price,s_venue_site,{a}))')
        ws.cell(r, 8, f'=IFERROR(AVERAGEIFS(s_revenue,s_venue_site,{a}),"n/a")')
        ws.cell(r, 9, f"=AVERAGEIFS(s_booked,s_venue_site,{a})")
        for j in range(len(weeks)):
            ws.cell(r, 10 + j, f'=IF(OR(COUNTIFS(s_venue_site,{a},s_revenue,">=0")=0,COUNTIFS(s_venue_site,{a},s_grid,1)>0.1*COUNTIFS(s_venue_site,{a})),"n/a",SUMIFS(s_revenue,s_venue_site,{a},s_week,{L(10 + j)}$3))')
        lc = 10 + len(weeks)
        ws.cell(r, lc, f'=IFERROR(AVERAGE({L(10)}{r}:{L(lc - 1)}{r}),"n/a")')
        for c, fm in [(3, INT), (4, GBP), (5, GBP), (6, GBP), (7, GBP), (8, GBP), (9, DEC)] + [(10 + j, '"£"#,##0') for j in range(len(weeks) + 1)]:
            ws.cell(r, c).number_format = fm
    r = 6 + nv; ws.cell(r, 1, "London pooled").font = B
    ws.cell(r, 3, '=COUNTIFS(s_pooled,1,s_price,">=0")'); ws.cell(r, 4, "=AVERAGEIFS(s_price,s_pooled,1)")
    ws.cell(r, 5).value = ArrayFormula(f"E{r}", '=MEDIAN(IF((s_pooled=1)*(s_price<>""),s_price))')
    ws.cell(r, 8, "=AVERAGEIFS(s_revenue,s_pooled,1)")
    ws.cell(r + 1, 1, "Pooled, standard sessions only (price £5-£40)").font = B
    ws.cell(r + 1, 4, '=AVERAGEIFS(s_price,s_pooled,1,s_price,">=5",s_price,"<=40")')
    ws.cell(r + 1, 5).value = ArrayFormula(f"E{r + 1}", '=MEDIAN(IF((s_pooled=1)*(s_price>=5)*(s_price<=40)*(s_price<>""),s_price))')
    for rr in (r, r + 1):
        for c, fm in [(3, INT), (4, GBP), (5, GBP), (8, GBP)]:
            ws.cell(rr, c).number_format = fm; ws.cell(rr, c).fill = GREY
    ws.freeze_panes = "B5"

    # ---- Booking curve
    ws = wb.create_sheet("Booking_Curve")
    title(ws, "Share of final bookings already made at each lead time", "Ratio of sums: booked at lead time / final booked, over sessions observed at that lead time. 7d = first sighting at least 6 days out. Low share at 1d = demand is last-minute.")
    labs = [p[0] for p in CURVE_POINTS]
    header(ws, 4, 1, ["Venue - site", "Pooled"] + [f"% booked at {l}" for l in labs] + [f"Sessions used ({l})" for l in labs], [34, 7] + [10] * 5 + [9] * 5)
    for i, v in vsites.iterrows():
        r = 5 + i; a = f"$A{r}"
        ws.cell(r, 1, v.venue_site); ws.cell(r, 2, int(v.pooled))
        for j, l in enumerate(labs):
            c = ws.cell(r, 3 + j, f'=IFERROR(SUMIFS(s_b_{l},s_venue_site,{a},s_v_{l},1)/SUMIFS(s_booked,s_venue_site,{a},s_v_{l},1),"")'); c.number_format = "0%"
            ws.cell(r, 8 + j, f"=COUNTIFS(s_venue_site,{a},s_v_{l},1)").number_format = INT
    for k, (lab, crit) in enumerate([("London pooled", "s_pooled,1"), ("Kingston-area comparables", "s_nearby,1"), ("Temz (floating)", "s_floating,1")]):
        r = 6 + nv + k; ws.cell(r, 1, lab).font = B
        for j, l in enumerate(labs):
            c = ws.cell(r, 3 + j, f'=IFERROR(SUMIFS(s_b_{l},{crit},s_v_{l},1)/SUMIFS(s_booked,{crit},s_v_{l},1),"")'); c.number_format = "0%"; c.fill = GREY
            ws.cell(r, 8 + j, f"=COUNTIFS({crit},s_v_{l},1)").number_format = INT
    ws.conditional_formatting.add(f"C5:G{8 + nv}", ColorScaleRule(start_type="num", start_value=0, start_color="FFFFFF", end_type="num", end_value=1, end_color="2C7FB8"))
    ws.freeze_panes = "C5"

    # ---- Supply
    ws = wb.create_sheet("Supply")
    title(ws, "Supply: session capacity and sessions offered", "Sessions/week counts all kept sessions; for overlapping 30-minute grids (Community Sauna weekends/Hackney Wick, Sauna & Plunge) these are start times, not distinct sessions.")
    bins = [(1, 6), (7, 10), (11, 15), (16, 20), (21, 30), (31, 50), (51, 999)]
    hdr = ["Venue - site", "Overlapping grid?"] + [f"cap {a}-{b}" if b < 999 else f"cap {a}+" for a, b in bins] + ["Wk " + pd.Timestamp(w).strftime("%d %b") for w in weeks] + ["Avg sessions / full week", "Avg seats / full week"]
    header(ws, 4, 1, hdr, [34, 9] + [7] * len(bins) + [8] * len(weeks) + [10, 10])
    w0 = 3 + len(bins)
    for j, w in enumerate(weeks):
        c = ws.cell(3, w0 + j, pd.Timestamp(w).to_pydatetime()); c.number_format = "yyyy-mm-dd"; c.font = NOTE
    for i, v in vsites.iterrows():
        r = 5 + i; a = f"$A{r}"
        ws.cell(r, 1, v.venue_site)
        ws.cell(r, 2, f'=IF(COUNTIFS(s_venue_site,{a},s_overlapping,1)>0,"yes","no")')
        for j, (lo, hi) in enumerate(bins):
            ws.cell(r, 3 + j, f'=COUNTIFS(s_venue_site,{a},s_capacity,">={lo}",s_capacity,"<={hi}")').number_format = INT
        for j in range(len(weeks)):
            ws.cell(r, w0 + j, f"=COUNTIFS(s_venue_site,{a},s_week,{L(w0 + j)}$3)").number_format = INT
        lc = w0 + len(weeks)
        ws.cell(r, lc, f"=AVERAGE({L(w0)}{r}:{L(lc - 1)}{r})").number_format = DEC
        ws.cell(r, lc + 1, f'=SUMIFS(s_capacity,s_venue_site,{a},s_week,">="&{L(w0)}$3,s_week,"<="&{L(lc - 1)}$3)/{len(weeks)}').number_format = INT
    r = 6 + nv; ws.cell(r, 1, "All venues").font = B
    for j in range(len(bins)):
        col = L(3 + j); ws.cell(r, 3 + j, f"=SUM({col}5:{col}{4 + nv})").number_format = INT
    ws.freeze_panes = "B5"

    # ---- Kingston comps
    ws = wb.create_sheet("Kingston_Comps")
    title(ws, "Kingston-area comparables vs London", "Temz (Teddington, Hampton Court) is the direct comparable: 6-seat floating saunas within ~4 km of Kingston, 50-minute sessions. Pulse, Hotdrop and Cabin are land-based SW London.")
    segs = [("London pooled", "s_pooled,1"), ("Kingston-area comparables", "s_nearby,1"), ("Temz (both sites)", "s_floating,1")]
    for vsn in sorted(s[s.nearby == 1].venue_site.unique()):
        segs.append((vsn, f's_venue_site,"{vsn}"'))
    hdr = ["Segment", "Sessions", "Avg occupancy", "% sold out", "% below 25%", "Avg list price £", "Weekday avg occ", "Weekend avg occ"]
    header(ws, 4, 1, hdr, [40, 9, 10, 9, 9, 10, 10, 10])
    for i, (lab, crit) in enumerate(segs):
        r = 5 + i
        ws.cell(r, 1, lab).font = B if i < 3 else N
        ws.cell(r, 2, f"=COUNTIFS({crit})").number_format = INT
        ws.cell(r, 3, f"=AVERAGEIFS(s_occupancy,{crit})").number_format = PCT
        ws.cell(r, 4, f"=COUNTIFS({crit},s_sold_out,1)/B{r}").number_format = PCT
        ws.cell(r, 5, f"=COUNTIFS({crit},s_below25,1)/B{r}").number_format = PCT
        ws.cell(r, 6, f'=IFERROR(AVERAGEIFS(s_price,{crit}),"n/a")').number_format = GBP
        ws.cell(r, 7, f'=IFERROR(AVERAGEIFS(s_occupancy,{crit},s_day_type,"Weekday"),"")').number_format = PCT
        ws.cell(r, 8, f'=IFERROR(AVERAGEIFS(s_occupancy,{crit},s_day_type,"Weekend"),"")').number_format = PCT
    r = 7 + len(segs)
    ws.cell(r, 1, "Average occupancy by day part (sessions in brackets to the right)").font = B
    dps = [p[0] for p in DAYPARTS]
    combos = [(dt, dp) for dt in ["Weekday", "Weekend"] for dp in dps]
    header(ws, r + 1, 1, ["Segment"] + [f"{dt} {dp}" for dt, dp in combos] + [f"n {dt} {dp}" for dt, dp in combos])
    ws.row_dimensions[r + 1].height = 45
    dprow = r + 1
    for i, (lab, crit) in enumerate(segs):
        rr = dprow + 1 + i; ws.cell(rr, 1, lab)
        for j, (dt, dp) in enumerate(combos):
            ws.cell(rr, 2 + j, f'=IFERROR(AVERAGEIFS(s_occupancy,{crit},s_day_type,"{dt}",s_daypart,"{dp}"),"")').number_format = "0%"
            ws.cell(rr, 2 + len(combos) + j, f'=COUNTIFS({crit},s_day_type,"{dt}",s_daypart,"{dp}")').number_format = INT
    for j in range(2, 2 + 2 * len(combos)):
        ws.column_dimensions[L(j)].width = 11
    kc = {"dprow": dprow, "segs": segs, "combos": combos}

    # ---- Benchmark
    ws = wb.create_sheet("Benchmark")
    title(ws, "Session platform 2026 UK benchmark vs this London data", "Benchmark figures (blue) were supplied by the user from the Session platform's published 2026 UK benchmark; not independently verified here.")
    header(ws, 4, 1, ["Metric", "Session UK benchmark", "London pooled (session-weighted)", "London venue-equal", "Kingston-area comps", "Temz"], [36, 14, 16, 14, 14, 12])
    vr0, vrl = venues_rows[0], venues_rows[1]
    rowsb = [
        ("Average occupancy", 1 / 3, "=AVERAGEIFS(s_occupancy,s_pooled,1)", f"=Venues!E{venues_rows[3]}", "=AVERAGEIFS(s_occupancy,s_nearby,1)", "=AVERAGEIFS(s_occupancy,s_floating,1)"),
        ("Sunday occupancy", 0.41, '=AVERAGEIFS(s_occupancy,s_pooled,1,s_weekday,"Sun")', None, '=AVERAGEIFS(s_occupancy,s_nearby,1,s_weekday,"Sun")', '=AVERAGEIFS(s_occupancy,s_floating,1,s_weekday,"Sun")'),
        ("Friday occupancy", 0.28, '=AVERAGEIFS(s_occupancy,s_pooled,1,s_weekday,"Fri")', None, '=AVERAGEIFS(s_occupancy,s_nearby,1,s_weekday,"Fri")', '=AVERAGEIFS(s_occupancy,s_floating,1,s_weekday,"Fri")'),
        ("% sessions sold out", 0.07, "=COUNTIFS(s_pooled,1,s_sold_out,1)/COUNTIFS(s_pooled,1)", f"=Venues!H{venues_rows[3]}", "=COUNTIFS(s_nearby,1,s_sold_out,1)/COUNTIFS(s_nearby,1)", "=COUNTIFS(s_floating,1,s_sold_out,1)/COUNTIFS(s_floating,1)"),
        ("Typical seat price £ (median)", 15, None, None, None, None),
    ]
    for i, (lab, bm, *fx) in enumerate(rowsb):
        r = 5 + i
        ws.cell(r, 1, lab); c = ws.cell(r, 2, bm); c.font = BLUE
        c.number_format = "0.0%" if bm < 1 else GBP
        for j, f in enumerate(fx):
            if f: ws.cell(r, 3 + j, f).number_format = "0.0%"
    r = 9
    ws.cell(r, 3).value = ArrayFormula(f"C{r}", '=MEDIAN(IF((s_pooled=1)*(s_price<>""),s_price))'); ws.cell(r, 3).number_format = GBP
    ws.cell(r, 5).value = ArrayFormula(f"E{r}", '=MEDIAN(IF((s_nearby=1)*(s_price<>""),s_price))'); ws.cell(r, 5).number_format = GBP
    ws.cell(r, 6).value = ArrayFormula(f"F{r}", '=MEDIAN(IF((s_floating=1)*(s_price<>""),s_price))'); ws.cell(r, 6).number_format = GBP
    ws.cell(11, 1, "Occupancy by weekday").font = B
    header(ws, 12, 1, ["Weekday", "London pooled", "Kingston-area comps", "Temz", "Pooled sold-out %"])
    for i, wd in enumerate(WD):
        r = 13 + i; ws.cell(r, 1, wd)
        ws.cell(r, 2, f'=AVERAGEIFS(s_occupancy,s_pooled,1,s_weekday,A{r})').number_format = "0.0%"
        ws.cell(r, 3, f'=AVERAGEIFS(s_occupancy,s_nearby,1,s_weekday,A{r})').number_format = "0.0%"
        ws.cell(r, 4, f'=IFERROR(AVERAGEIFS(s_occupancy,s_floating,1,s_weekday,A{r}),"closed")').number_format = "0.0%"
        ws.cell(r, 5, f'=COUNTIFS(s_pooled,1,s_weekday,A{r},s_sold_out,1)/COUNTIFS(s_pooled,1,s_weekday,A{r})').number_format = "0.0%"
    ws.cell(5, 2).comment = Comment("Source: user-supplied summary of Session platform 2026 UK benchmark (typical sauna about one third full).", "analysis")

    # ---- Model inputs
    ws = wb.create_sheet("Model_Inputs")
    title(ws, "Suggested model inputs: single ~6-seat floating sauna, Kingston", "Base occupancy = Temz observed (formula) x a new-entrant haircut (blue input). Low/high are multipliers on base (blue). Yellow = key assumptions to review. Oct-Dec data only: peak season; summer is not observed.")
    ws["A4"] = "New-entrant haircut vs Temz (year 1)"; ws["B4"] = 0.80; ws["B4"].font = BLUE; ws["B4"].fill = YEL; ws["B4"].number_format = "0%"
    ws["C4"] = "Judgement: Temz is established with two sites and a following; a new single sauna in Kingston should not assume parity in year 1."
    ws["A5"] = "Low case multiplier on base"; ws["B5"] = 0.65; ws["B5"].font = BLUE; ws["B5"].fill = YEL; ws["B5"].number_format = "0%"
    ws["C5"] = "Judgement: roughly the London venue-equal average for a slow ramp / summer trough."
    ws["A6"] = "High case multiplier on base"; ws["B6"] = 1.20; ws["B6"].font = BLUE; ws["B6"].fill = YEL; ws["B6"].number_format = "0%"
    ws["C6"] = "Judgement: Temz-level occupancy (base / haircut = 1.25) capped by the sell-out ceiling."
    ws["A7"] = "Occupancy ceiling"; ws["B7"] = 0.95; ws["B7"].font = BLUE; ws["B7"].number_format = "0%"
    header(ws, 9, 1, ["Day part", "Temz observed", "Temz sessions (n)", "London pooled", "Low", "Base", "High", "Confidence"], [34, 12, 10, 12, 10, 10, 10, 40])
    seg_temz = "s_floating,1"
    conf = {"Weekday": "moderate", "Weekend": "moderate"}
    for i, (dt, dp) in enumerate(combos):
        r = 10 + i
        ws.cell(r, 1, f"{dt} {dp}")
        ws.cell(r, 2, f'=IFERROR(AVERAGEIFS(s_occupancy,{seg_temz},s_day_type,"{dt}",s_daypart,"{dp}"),"")').number_format = "0%"
        ws.cell(r, 3, f'=COUNTIFS({seg_temz},s_day_type,"{dt}",s_daypart,"{dp}")')
        ws.cell(r, 4, f'=IFERROR(AVERAGEIFS(s_occupancy,s_pooled,1,s_day_type,"{dt}",s_daypart,"{dp}"),"")').number_format = "0%"
        ws.cell(r, 6, f'=IF(B{r}="","",MIN($B$7,B{r}*$B$4))').number_format = "0%"
        ws.cell(r, 5, f'=IF(F{r}="","",F{r}*$B$5)').number_format = "0%"
        ws.cell(r, 7, f'=IF(F{r}="","",MIN($B$7,F{r}*$B$6))').number_format = "0%"
        ws.cell(r, 8, f'=IF(C{r}<30,"low (fewer than 30 Temz sessions)",IF(C{r}<100,"moderate","moderate (6 weeks, peak season only)"))')
    r = 10 + len(combos)
    ws.cell(r, 1, "All sessions").font = B
    ws.cell(r, 2, f"=AVERAGEIFS(s_occupancy,{seg_temz})").number_format = "0%"
    ws.cell(r, 3, f"=COUNTIFS({seg_temz})")
    ws.cell(r, 4, "=AVERAGEIFS(s_occupancy,s_pooled,1)").number_format = "0%"
    ws.cell(r, 6, f"=MIN($B$7,B{r}*$B$4)").number_format = "0%"; ws.cell(r, 5, f"=F{r}*$B$5").number_format = "0%"; ws.cell(r, 7, f"=MIN($B$7,F{r}*$B$6)").number_format = "0%"
    pr = r + 2
    header(ws, pr, 1, ["Price per seat (50-60 min)", "Observed", "", "", "Low", "Base", "High", "Confidence"])
    ws.cell(pr + 1, 1, "Temz median list price")
    ws.cell(pr + 1, 2).value = ArrayFormula(f"B{pr + 1}", '=MEDIAN(IF((s_floating=1)*(s_price<>""),s_price))'); ws.cell(pr + 1, 2).number_format = GBP
    ws.cell(pr + 2, 1, "Temz peak list price")
    ws.cell(pr + 2, 2, '=_xlfn.MAXIFS(s_price,s_floating,1,s_name,"Peak Sauna Session")').number_format = GBP
    ws.cell(pr + 3, 1, "London pooled median, standard sessions £5-£40")
    ws.cell(pr + 3, 2).value = ArrayFormula(f"B{pr + 3}", '=MEDIAN(IF((s_pooled=1)*(s_price>=5)*(s_price<=40)*(s_price<>""),s_price))'); ws.cell(pr + 3, 2).number_format = GBP
    ws.cell(pr + 4, 1, "Average achieved price per seat (blended)")
    for c, v in [(5, 14), (6, 18), (7, 22)]:
        x = ws.cell(pr + 4, c, v); x.font = BLUE; x.fill = YEL; x.number_format = GBP
    ws.cell(pr + 4, 8, "moderate: list prices are observed; achieved yield after members, packs and offers is not")
    ws.cell(pr + 5, 1, "Note").font = B
    ws.cell(pr + 5, 2, "Low/base/high price inputs are judgement (blue), anchored on the observed prices above. Achieved yield is typically below list once memberships, packs, bring-a-friend and off-peak discounts are included.").font = NOTE

    # ---- QA
    ws = wb.create_sheet("QA")
    title(ws, "Exclusions and data-quality log")
    header(ws, 3, 1, ["Venue", "Site", "Excluded because", "Sessions"], [24, 24, 50, 10])
    for i, r in enumerate(excl.itertuples(), start=4):
        ws.cell(i, 1, r.venue); ws.cell(i, 2, r.site); ws.cell(i, 3, r.excluded_reason); ws.cell(i, 4, r.sessions)
    r = 6 + len(excl)
    header(ws, r, 1, ["Venue", "Site", "Issue", "Handling"])
    for i, x in enumerate(log.itertuples(), start=r + 1):
        ws.cell(i, 1, x.venue); ws.cell(i, 2, x.site); ws.cell(i, 3, x.issue); ws.cell(i, 4, x.handling)
    r = r + 2 + len(log)
    ws.cell(r, 1, "Late-booking gap (final pre-start row vs first row up to 2h after start)").font = B
    header(ws, r + 1, 1, ["Measure", "Value"])
    ws.cell(r + 2, 1, "Sessions with a post-start row"); ws.cell(r + 2, 2, '=COUNTIFS(s_post_start_booked,">=0")')
    ws.cell(r + 3, 1, "Booked at final pre-start row (those sessions)"); ws.cell(r + 3, 2, '=SUMIFS(s_booked,s_post_start_booked,">=0")')
    ws.cell(r + 4, 1, "Booked at first post-start row"); ws.cell(r + 4, 2, "=SUM(s_post_start_booked)")
    ws.cell(r + 5, 1, "Uplift missed by the 'final' definition"); c = ws.cell(r + 5, 2, f"=B{r + 4}/B{r + 3}-1"); c.number_format = "0.0%"
    ws.cell(r + 6, 1, "Median final lead time (minutes)"); ws.cell(r + 6, 2).value = ArrayFormula(f"B{r + 6}", "=MEDIAN(s_final_lead_min)")
    ws.column_dimensions["D"].width = 100

    # ---- Womble_Check (optional, static values)
    if wchk:
        ws = wb.create_sheet("Womble_Check")
        title(ws, "Cross-check: Womble's Temz workbook vs the scraped Temz data",
              "Static values (not formulas). Womble reads once a day at about 11:17, so sessions later that day miss bookings made after its reading. The scraped figure is the last reading before start.")
        header(ws, 4, 1, ["Check", "Value"], [62, 22])
        for i, (k, v) in enumerate(wchk["facts"], start=5):
            ws.cell(i, 1, k); c = ws.cell(i, 2, v)
            if isinstance(v, float): c.number_format = "0.0%"
        r = 6 + len(wchk["facts"])
        f = wchk["fills"]
        header(ws, r, 1, list(f.columns), [62, 22, 14, 16, 14, 14, 14])
        for i, row in enumerate(f.itertuples(index=False), start=r + 1):
            for j, v in enumerate(row, start=1):
                c = ws.cell(i, j, None if (isinstance(v, float) and np.isnan(v)) else v)
                if j >= 3: c.number_format = "0.00" if j == len(row) else "0.0%"
        r = r + 2 + len(f)
        pr = wchk["price"]
        header(ws, r, 1, ["Site", "Price band", "Sessions", "Womble list price", "Scraped median price"])
        for i, row in enumerate(pr.itertuples(index=False), start=r + 1):
            for j, v in enumerate(row, start=1):
                ws.cell(i, j, None if (isinstance(v, float) and np.isnan(v)) else v)
        r = r + 2 + len(pr)
        ws.cell(r, 1, "Sessions where the two final counts differ").font = B
        dg = wchk["disagree"]
        header(ws, r + 1, 1, ["Site", "Date", "Start", "Scraped name", "Capacity", "Womble final", "Scraped final", "Scraped - Womble"])
        for i, row in enumerate(dg.itertuples(index=False), start=r + 2):
            for j, v in enumerate(row, start=1):
                ws.cell(i, j, v)

    for w in wb.worksheets:
        if w.title != "Sessions":
            fontall(w)
    wb.save(path)
    return kc


def excel_recalc(path):
    """Recalculate through Excel (Windows COM) so cached values are stored. Returns True on success."""
    if os.name != "nt":
        return False
    import subprocess
    ps = f"""
$ErrorActionPreference='Stop'
function Invoke-Retry([scriptblock]$b) {{ for ($i=0; $i -lt 600; $i++) {{ try {{ return & $b }} catch {{ if ($_.Exception.HResult -eq -2147418111 -or $_.Exception.Message -match '0x80010001|0x8001010A') {{ Start-Sleep -Milliseconds 500 }} else {{ throw }} }} }}; throw 'Excel stayed busy' }}
$x = New-Object -ComObject Excel.Application; $x.Visible=$false; $x.DisplayAlerts=$false
try {{
  $wb = Invoke-Retry {{ $x.Workbooks.Open('{os.path.abspath(path)}') }}
  Invoke-Retry {{ $x.CalculateFull() }} | Out-Null
  while ((Invoke-Retry {{ $x.CalculationState }}) -ne 0) {{ Start-Sleep -Milliseconds 500 }}
  Invoke-Retry {{ $wb.Save() }} | Out-Null
  Invoke-Retry {{ $wb.Close($true) }} | Out-Null
}} finally {{ $x.Quit(); [System.Runtime.InteropServices.Marshal]::ReleaseComObject($x) | Out-Null }}
"""
    r = subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", ps], capture_output=True, text=True, timeout=900)
    if r.returncode != 0:
        print("Excel recalc failed:", r.stderr[:500]); return False
    return True


def check_errors(path):
    from openpyxl import load_workbook
    wb = load_workbook(path, data_only=True)
    errs = []
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value in ("#DIV/0!", "#N/A", "#NAME?", "#VALUE!", "#REF!", "#NUM!", "#NULL!", "#CALC!", "#SPILL!"):
                    errs.append(f"{ws.title}!{c.coordinate}={c.value}")
    return errs


# ---------------------------------------------------------------- markdown
def pct(x):
    return "n/a" if x is None or (isinstance(x, float) and np.isnan(x)) else f"{x:.0%}"


def write_markdown(path, s, vs, weeks, day_cov, ven_cov, meta, excl, wchk=None):
    pooled = s[s.pooled == 1]; near = s[s.nearby == 1]; temz = s[s.floating == 1]
    ve = vs[vs.pooled == 1]
    cur_p = curve_table(s, s.pooled == 1); cur_n = curve_table(s, s.nearby == 1); cur_t = curve_table(s, s.floating == 1)
    wk = s[s.week.isin(weeks)]
    panel = [v for v in vs.index if vs.loc[v, "pooled"] == 1 and all(((wk.venue_site == v) & (wk.week == w)).any() for w in weeks)]
    trend = wk[wk.venue_site.isin(panel)].groupby(["week", "venue_site"]).occupancy.mean().groupby("week").mean()
    wd = pooled.groupby("weekday").occupancy.mean().reindex(WD)
    std = pooled[(pooled.price >= 5) & (pooled.price <= 40)]
    dp = lambda d: d.groupby(["day_type", "daypart"]).occupancy.agg(["mean", "size"])
    tdp = dp(temz); pdp = dp(pooled)
    thin = day_cov[day_cov.flag != ""]
    stopped = ven_cov[ven_cov.status != "active"]
    L = []
    w = L.append
    w(f"# London sauna occupancy: summary ({meta['generated']})\n")
    w(f"Data: kiuas-ledger snapshots, {meta['scrape_range']}. {meta['rows']:,} rows, {meta['kept']:,} sessions kept after exclusions. Only about 6 weeks, all in autumn/early winter (peak sauna season).\n")
    w("## Data quality (read this first)\n")
    w(f"- Git holds one scrape about every 2 hours, so 'final' occupancy is measured a median of {int(s.minutes_to_start.median())} minutes before start. Sessions that fill in the last hour are understated. Sessions seen again after start show {s.post_start_booked.sum() / s.loc[s.post_start_booked.notna(), 'booked_c'].sum() - 1:+.1%} more bookings in aggregate.")
    w(f"- Thin days: {', '.join(str(d) for d in thin.day)}. The first week (19 to 25 Oct) had 3 to 6 committed runs a day; treat it with caution. Weekly figures use full weeks only ({weeks[0]:%d %b} to {weeks[-1] + pd.Timedelta(days=6):%d %b}).")
    w(f"- Venues that stopped being scraped before the end: {', '.join(f'{r.venue} {r.site} (last {r.last_scrape:%d %b})' for r in stopped.itertuples())}. Pulse Club's LegitFit page now says the booking system changed, so the existing adapter no longer covers it.")
    w("- Sweheat and Sauna & Plunge are excluded from pooled figures (see README tab). Members-only, private hire and placeholder sessions are excluded everywhere.")
    w("- Revenue is booked x list price: an upper bound. Eight venues expose no price at all (Arc, Arvo, Hotdrop, Old Kent Road, Pulse, Revitalise, Saunos, The Cabin).\n")
    w("## London headline\n")
    w(f"- Average occupancy: **{pooled.occupancy.mean():.0%}** pooled (session-weighted), **{ve.avg_occ.mean():.0%}** venue-equal; median session {pooled.occupancy.median():.0%}. Confidence: high for this period.")
    w(f"- Sold out: {pooled.sold_out.mean():.1%} of sessions pooled, {ve.sold_out.mean():.1%} venue-equal. Below 25% full: {pooled.below25.mean():.0%} pooled, {ve.below25.mean():.0%} venue-equal.")
    w(f"- By weekday (pooled): " + ", ".join(f"{d} {wd[d]:.0%}" for d in WD) + ".")
    w(f"- Constant-panel trend ({len(panel)} venues, full weeks): " + ", ".join(f"w/c {k:%d %b} {v:.0%}" for k, v in trend.items()) + ". Confidence: low (4 to 5 weeks is too short to separate trend from noise and events like London Sauna Week).")
    w(f"- List price, standard sessions (£5 to £40): median £{std.price.median():.2f}, mean £{std.price.mean():.2f}.")
    w(f"- Booking curve (pooled, share of final bookings already made): " + ", ".join(f"{k} {v:.0%}" for k, v in cur_p.items()) + ".\n")
    w("## Venues\n")
    w("| Venue - site | Sessions | Avg occ | Median | Sold out | <25% | Avg price | Sessions/wk | Gross rev/wk |")
    w("|---|---|---|---|---|---|---|---|---|")
    for v, r in vs.sort_values("avg_occ", ascending=False).iterrows():
        tag = "" if r.pooled else " (not pooled)"
        rev = "n/a" if np.isnan(r.revenue_per_full_week) else f"£{r.revenue_per_full_week:,.0f}"
        pr = "n/a" if np.isnan(r.price_mean) else f"£{r.price_mean:.2f}"
        w(f"| {v}{tag} | {int(r.sessions)} | {r.avg_occ:.0%} | {r.median_occ:.0%} | {r.sold_out:.0%} | {r.below25:.0%} | {pr} | {r.sessions_per_full_week:.0f} | {rev} |")
    sw = vs.loc[vs.index.str.startswith("Sweheat")]
    if len(sw):
        w(f"\nSweheat adjusted (sessions that vanished before start counted as full): {sw.avg_occ_adj.iloc[0]:.0%} average, {sw.sold_out_adj.iloc[0]:.0%} sold out. Confidence: low.\n")
    w("## Kingston-area comparables\n")
    w(f"- Temz (floating, 6 seats, 50 min, Teddington + Hampton Court): average occupancy **{temz.occupancy.mean():.0%}**, sold out {temz.sold_out.mean():.0%}, below 25% full {temz.below25.mean():.0%}, median list price £{temz.price.median():.2f}. That is far above the London average.")
    for v in sorted(near.venue_site.unique()):
        x = near[near.venue_site == v]
        w(f"  - {v}: {x.occupancy.mean():.0%} avg, {x.sold_out.mean():.0%} sold out, n={len(x)}")
    w(f"- Kingston-area group (venue-equal): {vs[vs.nearby == 1].avg_occ.mean():.0%} vs London venue-equal {ve.avg_occ.mean():.0%}.")
    w(f"- Temz booking curve: " + ", ".join(f"{k} {v:.0%}" for k, v in cur_t.items()) + ". Kingston-area group: " + ", ".join(f"{k} {v:.0%}" for k, v in cur_n.items()) + ".")
    w("- Why Temz differs: 6 seats (small rooms fill; a 2-person booking is a third of the session), novelty of a floating sauna on the river, few seats in a large affluent catchment, and peak-season data. Small capacity mechanically raises occupancy and sell-out rates versus 20 to 50 seat community saunas, so do not compare Temz's sold-out % with London's directly.\n")
    w("## Versus the Session platform 2026 UK benchmark\n")
    w(f"| Metric | Session UK | London pooled | London venue-equal | Temz |\n|---|---|---|---|---|")
    w(f"| Average occupancy | 33% | {pooled.occupancy.mean():.0%} | {ve.avg_occ.mean():.0%} | {temz.occupancy.mean():.0%} |")
    w(f"| Sunday | 41% | {wd['Sun']:.0%} | | {temz[temz.weekday == 'Sun'].occupancy.mean():.0%} |")
    w(f"| Friday | 28% | {wd['Fri']:.0%} | | {temz[temz.weekday == 'Fri'].occupancy.mean():.0%} |")
    w(f"| % sold out | 7% | {pooled.sold_out.mean():.1%} | {ve.sold_out.mean():.1%} | {temz.sold_out.mean():.0%} |")
    w(f"| Seat price | £15 | £{std.price.median():.2f} (std sessions) | | £{temz.price.median():.2f} |\n")
    sun_best = wd.idxmax(); low_day = wd.idxmin()
    w(f"- **Average occupancy: disagrees.** London runs at {pooled.occupancy.mean():.0%} vs the UK 33%. Reasons: (1) these 24 pooled sites are London's busiest, most established venues with public booking APIs, not a random UK sample; (2) the data covers late October to early December only, the peak of the sauna season; if the benchmark is a full-year figure it averages in the summer trough (I have not verified its period); (3) Community Sauna's five sites run 72% to 89% and pull the average up (they are 5 of the pooled rows and {s[(s.pooled == 1) & (s.venue == 'Community Sauna Baths')].shape[0] / len(pooled):.0%} of pooled sessions).")
    w(f"- **Weekend peak: agrees on direction, not level.** Sunday is the fullest day here too ({wd['Sun']:.0%}), followed by Saturday ({wd['Sat']:.0%}).")
    w(f"- **Friday quietest: disagrees.** In London the quietest day is {low_day} ({wd[low_day]:.0%}); Friday ({wd['Fri']:.0%}) is the busiest weekday, driven by Friday evenings. Tuesday to Thursday daytime is the soft spot.")
    w(f"- **Sell-outs: disagrees.** {pooled.sold_out.mean():.0%} of pooled sessions sell out vs 7%. Mostly Community Sauna, Lowlu Kentish Town, Saunos and Temz; median-venue sell-out is much lower ({ve.sold_out.median():.0%}).")
    w(f"- **Price: agrees.** Median standard-session list price £{std.price.median():.2f} vs £15. Temz charges £20 off-peak and £25 peak, a premium for the floating format.\n")
    w("## Inputs for your financial model\n")
    w("Base = Temz observed occupancy x 0.80 new-entrant haircut. Low = base x 0.65. High = base x 1.20 (about Temz's own level). Capped at 95%. These multipliers are my judgement; edit them on the Model_Inputs tab.\n")
    w("| Day type | Day part | Temz observed (n) | Low | Base | High | Confidence |\n|---|---|---|---|---|---|---|")
    for (dt, d), r in tdp.iterrows():
        base = min(0.95, r["mean"] * 0.8)
        n = int(r["size"])
        conf = "low" if n < 30 else "moderate"
        w(f"| {dt} | {d} | {r['mean']:.0%} ({n}) | {base * 0.65:.0%} | {base:.0%} | {min(0.95, base * 1.2):.0%} | {conf} |")
    base_all = temz.occupancy.mean() * 0.8
    w(f"| All | All | {temz.occupancy.mean():.0%} ({len(temz)}) | {base_all * 0.65:.0%} | {base_all:.0%} | {min(.95, base_all * 1.2):.0%} | moderate |\n")
    w("Confidence is never better than moderate: six weeks of peak-season data from one competitor (two sites). Annualise with a seasonal curve; summer occupancy is not observed in this data and is likely well below these figures (confidence on any summer figure: low).\n")
    w("| Price per seat (50-60 min) | Low | Base | High | Confidence |\n|---|---|---|---|---|")
    w(f"| Achieved average (after offers, packs, bring-a-friend) | £14 | £18 | £22 | moderate |\n")
    w(f"Anchors: Temz list £20 off-peak / £25 peak; London standard-session median £{std.price.median():.2f}; Session UK typical £15. 'Accessible' positioning plus offers suggests a £15 to £20 headline with an achieved average around £18. Achieved yield is not observable in this data (list prices only).\n")
    w(f"Other inputs worth taking: Temz runs about {vs.loc[vs.index.str.startswith('Temz'), 'sessions_per_full_week'].mean():.0f} sessions a week per site (50 min sessions; no Tuesday sessions appear in the data); only {cur_t['1d']:.0%} of Temz's final bookings are made by the day before, so about {1 - cur_t['1d']:.0%} arrive on the day; last-hour bookings add only 2% to 8% at Temz, so its figures are not understated much.\n")
    w("### Reference: occupancy by day part\n")
    w("| Day type | Day part | Temz avg | Temz n | London pooled avg | London n |\n|---|---|---|---|---|---|")
    for (dt, d), r in tdp.iterrows():
        p = pdp.loc[(dt, d)] if (dt, d) in pdp.index else None
        w(f"| {dt} | {d} | {r['mean']:.0%} | {int(r['size'])} | {pct(p['mean']) if p is not None else 'n/a'} | {int(p['size']) if p is not None else 0} |")
    if wchk:
        fx = dict(wchk["facts"]); f = wchk["fills"].set_index("Segment")
        a, b_ = f.loc["Both sites: starts before 11:17"], f.loc["Both sites: starts 11:17 or later"]
        w("## Cross-check: Womble's Temz workbook\n")
        w(f"{fx['Womble sessions (capacity > 1)']} Womble sessions ({fx['Session dates']}); {fx['Matched to a scraped session (site, date, start)']} match a scraped session, {fx['Womble sessions with no kept scraped session']} do not (see the Womble_Check tab for why). Capacity disagreements: {fx['Capacity disagreements']}. Where both read at about the same time on the day, the booked counts are identical {pct(fx['Same-time readings with identical booked count'])} of the time ({fx['Same-time readings compared (scrape within 90 min of 11:17, same day)']} sessions). Womble adds no sessions, so it is used as a check, not merged (confidence in the agreement: high).\n")
        w(f"- Sessions starting before 11:17: Womble fill {pct(a['Womble fill'])} vs scraped {pct(a['Scraped fill (last pre-start reading)'])} ({a['Sessions']:.0f} sessions). " + ("They agree across both sites; by site the gap is wider (see tab)." if abs(a['Scraped / Womble'] - 1) < 0.05 else "They do not agree closely; see the tab."))
        w(f"- Sessions starting 11:17 or later: Womble fill {pct(b_['Womble fill'])} vs scraped {pct(b_['Scraped fill (last pre-start reading)'])} ({b_['Sessions']:.0f} sessions). Womble misses bookings made after its reading, so its realised figures for these sessions are floors by about {b_['Scraped / Womble'] - 1:.0%} (confidence: high for Nov 2026, one month only).\n")
    open(path, "w", encoding="utf-8").write("\n".join(L) + "\n")
    return {"tdp": tdp, "pdp": pdp, "cur_p": cur_p, "cur_t": cur_t, "cur_n": cur_n, "trend": trend, "wd": wd, "panel": panel}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--data", default="data"); ap.add_argument("--out", default=os.path.join("analysis", "output"))
    ap.add_argument("--no-recalc", action="store_true")
    ap.add_argument("--womble", help="optional Womble Temz demand workbook (.xlsx) to cross-check against; keep it local, do not commit it")
    a = ap.parse_args()
    os.makedirs(a.out, exist_ok=True)
    df, files = load(a.data)
    day_cov, ven_cov = coverage(df)
    s, excl, log, stats = derive_sessions(df)
    weeks = full_weeks(s, day_cov)
    today = date.today().isoformat()
    meta = {"generated": today, "source": "https://github.com/c-mccabe/kiuas-ledger (data/snapshots-*.csv)", "files": ", ".join(os.path.basename(f) for f in files),
            "scrape_range": f"{df.ts.min():%Y-%m-%d %H:%M} to {df.ts.max():%Y-%m-%d %H:%M} UTC", "rows": len(df), **stats}
    vs = summarise(s, weeks)
    wchk = womble_check(a.womble, df, s) if a.womble else None
    xlsx = os.path.join(a.out, f"sauna_analysis_{today}.xlsx")
    md = os.path.join(a.out, f"sauna_summary_{today}.md")
    build_workbook(xlsx, s, excl, log, day_cov, ven_cov, weeks, meta, wchk)
    ref = write_markdown(md, s, vs, weeks, day_cov, ven_cov, meta, excl, wchk)
    vs.to_csv(os.path.join(a.out, f"venue_summary_{today}.csv"))
    if not a.no_recalc and excel_recalc(xlsx):
        errs = check_errors(xlsx)
        print("Excel recalculated;", "formula errors: " + ", ".join(errs[:20]) if errs else "no formula errors")
    print("Wrote", xlsx); print("Wrote", md)
    return s, vs, ref


if __name__ == "__main__":
    main()
