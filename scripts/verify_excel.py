"""Step 6 - verify the workbook's formulas.

LibreOffice is not required. The script evaluates every formula itself with a small
evaluator that supports the functions the workbook uses (it reports whether LibreOffice
is installed, but does not depend on it). It flags #REF!/#NAME?/#DIV/0!/#VALUE! style
failures, post-2007 functions missing Excel's _xlfn. prefix, references to empty cells and
broken chart / data-validation ranges, then compares key outputs with values recomputed
independently in pandas / statsmodels.
"""
from __future__ import annotations

import ast
import math
import re
import shutil
import sys

import numpy as np
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string, get_column_letter
from scipy import stats

from common import (ADS_BUCKETS, DAY_ORDER, DOCS_DIR, SENSITIVITY_CPM, SENSITIVITY_REVENUE, STATS_JSON, WORKBOOK,
                    load_clean, read_json, roi_scenario, write_json, PROC_DIR)

REF_RE = re.compile(
    r"(?<![A-Za-z0-9_.\"'])(?:(?P<sheet>[A-Za-z_][A-Za-z0-9_]*|'[^']+')!)?"
    r"\$?(?P<c1>[A-Z]{1,3})\$?(?P<r1>\d+)(?::\$?(?P<c2>[A-Z]{1,3})\$?(?P<r2>\d+))?(?![A-Za-z0-9_(])")
SUPPORTED = {"SUM", "SQRT", "ABS", "EXP", "IF", "NORM_S_DIST", "NORM_S_INV", "XLOOKUP", "INDEX", "MATCH",
             "RANK", "SUMIF", "MAX", "MIN"}


class LazyIf(ast.NodeTransformer):
    """Excel's IF only evaluates the branch it takes: rewrite IF(c, a, b) as `a if c else b`."""

    def visit_Call(self, node):
        self.generic_visit(node)
        if isinstance(node.func, ast.Name) and node.func.id == "IF":
            args = node.args + [ast.Constant(False)] * (3 - len(node.args))
            return ast.IfExp(test=args[0], body=args[1], orelse=args[2])
        return node


class XLError(Exception):
    def __init__(self, code: str, detail: str = ""):
        super().__init__(f"{code} {detail}")
        self.code = code


class Evaluator:
    def __init__(self, wb):
        self.wb = wb
        self.cache: dict[tuple[str, str], object] = {}
        self.empty_refs: list[str] = []
        self.names = {}
        for name, dn in wb.defined_names.items():
            sheet, ref = dn.attr_text.split("!")
            self.names[name] = (sheet.strip("'"), ref.replace("$", ""))
        self.current: list[str] = []

    # -- cell access -----------------------------------------------------
    def cell(self, sheet: str, ref: str):
        key = (sheet, ref)
        if key in self.cache:
            return self.cache[key]
        if sheet not in self.wb.sheetnames:
            raise XLError("#REF!", f"sheet {sheet} missing")
        v = self.wb[sheet][ref].value
        if isinstance(v, str) and v.startswith("="):
            v = self.eval_formula(sheet, ref, v)
        elif v is None:
            src = self.current[-1] if self.current else "?"
            self.empty_refs.append(f"{src} -> {sheet}!{ref}")
            v = 0
        self.cache[key] = v
        return v

    def rng(self, sheet: str, a: str, b: str):
        m1, m2 = re.match(r"([A-Z]+)(\d+)", a), re.match(r"([A-Z]+)(\d+)", b)
        c1, r1 = column_index_from_string(m1[1]), int(m1[2])
        c2, r2 = column_index_from_string(m2[1]), int(m2[2])
        return [self.cell(sheet, f"{get_column_letter(c)}{r}") for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)]

    # -- translation -----------------------------------------------------
    def translate(self, sheet: str, formula: str) -> str:
        body = formula[1:]
        # Post-2007 functions must carry Excel's _xlfn. prefix in the file, else Excel shows #NAME?
        bare = re.search(r"(?<!_xlfn\.)\b(XLOOKUP|XMATCH|NORM\.S\.DIST|NORM\.S\.INV|IFS|CONCAT|TEXTJOIN)\(", body)
        if bare:
            raise XLError("#NAME?", f"{bare[1]} written without the _xlfn. prefix")
        parts = re.split(r'("(?:[^"]|"")*")', body)
        out = []
        for i, p in enumerate(parts):
            if i % 2 == 1:  # string literal
                out.append(p)
                continue
            p = p.replace("_xlfn.", "")
            p = p.replace("NORM.S.DIST", "NORM_S_DIST").replace("NORM.S.INV", "NORM_S_INV")
            for name, (sh, ref) in self.names.items():
                p = re.sub(rf"\b{name}\b", f"__C('{sh}','{ref}')", p)

            def sub_ref(m):
                sh = (m["sheet"] or sheet).strip("'")
                a = f"{m['c1']}{m['r1']}"
                if m["c2"]:
                    return f"__R('{sh}','{a}','{m['c2']}{m['r2']}')"
                return f"__C('{sh}','{a}')"

            p = REF_RE.sub(sub_ref, p)
            p = p.replace("^", "**").replace("<>", "!=")
            p = re.sub(r"(?<![<>!=])=(?!=)", "==", p)
            p = re.sub(r"\bTRUE\b", "True", p)
            p = re.sub(r"\bFALSE\b", "False", p)
            for fn in re.findall(r"\b([A-Z][A-Z0-9_]*)\s*\(", p):
                if fn not in SUPPORTED:
                    raise XLError("#NAME?", f"unsupported/unknown function {fn}")
            out.append(p)
        return "".join(out)

    def eval_formula(self, sheet: str, ref: str, formula: str):
        self.current.append(f"{sheet}!{ref}")
        try:
            expr = self.translate(sheet, formula)
            env = self.env()
            try:
                tree = LazyIf().visit(ast.parse(expr, mode="eval"))
                code = compile(ast.fix_missing_locations(tree), "<formula>", "eval")
                return eval(code, {"__builtins__": {}}, env)  # noqa: S307 - our own workbook
            except ZeroDivisionError as e:
                raise XLError("#DIV/0!", str(e))
            except XLError:
                raise
            except NameError as e:
                raise XLError("#NAME?", str(e))
            except Exception as e:  # noqa: BLE001
                raise XLError("#VALUE!", f"{type(e).__name__}: {e}")
        finally:
            self.current.pop()

    def env(self):
        def flat(args):
            for a in args:
                if isinstance(a, list):
                    yield from a
                else:
                    yield a

        def nums(args):
            return [x for x in flat(args) if isinstance(x, (int, float)) and not isinstance(x, bool)]

        def xlookup(v, look, ret, nf=None):
            for k, r in zip(look, ret):
                if k == v:
                    return r
            if nf is None:
                raise XLError("#N/A")
            return nf

        def match(v, look, mode=1):
            if mode != 0:
                raise XLError("#VALUE!", "only exact MATCH supported")
            for i, k in enumerate(look, start=1):
                if k == v:
                    return i
            raise XLError("#N/A")

        def index(r, i, j=None):
            if not 1 <= i <= len(r):
                raise XLError("#REF!", "INDEX out of range")
            return r[int(i) - 1]

        def rank(x, r):
            return 1 + sum(1 for v in nums([r]) if v > x)

        def sumif(r, crit, s):
            return sum(sv for rv, sv in zip(r, s) if rv == crit and isinstance(sv, (int, float)))

        def sqrt(x):
            if x < 0:
                raise XLError("#NUM!")
            return math.sqrt(x)

        return {
            "__C": self.cell, "__R": self.rng,
            "SUM": lambda *a: sum(nums(a)), "SQRT": sqrt, "ABS": abs, "EXP": math.exp,
            "IF": lambda c, a, b=False: a if c else b,
            "NORM_S_DIST": lambda x, cum: stats.norm.cdf(x) if cum else stats.norm.pdf(x),
            "NORM_S_INV": lambda p: stats.norm.ppf(p),
            "XLOOKUP": xlookup, "INDEX": index, "MATCH": match, "RANK": rank, "SUMIF": sumif,
            "MAX": lambda *a: max(nums(a)), "MIN": lambda *a: min(nums(a)),
        }


def libreoffice() -> str | None:
    for exe in ("soffice", "libreoffice", r"C:\Program Files\LibreOffice\program\soffice.exe"):
        p = shutil.which(exe) or (exe if exe.endswith(".exe") and __import__("os").path.exists(exe) else None)
        if p:
            return p
    return None


def check_charts_and_validation(wb, ev: Evaluator, problems: list[str]) -> int:
    n = 0
    for ws in wb.worksheets:
        for ch in getattr(ws, "_charts", []):
            for s in ch.series:
                for ref in (s.val.numRef.f if s.val and s.val.numRef else None,
                            (s.cat.numRef or s.cat.strRef).f if s.cat else None,
                            s.tx.strRef.f if s.tx and s.tx.strRef else None):
                    if not ref:
                        continue
                    n += 1
                    sh, rg = ref.replace("$", "").split("!")
                    sh = sh.strip("'")
                    a, b = (rg.split(":") + [rg])[:2]
                    vals = ev.rng(sh, a, b)
                    if any(isinstance(v, str) and v.startswith("#") for v in vals):
                        problems.append(f"chart on {ws.title} references error cells {ref}")
        for dv in ws.data_validations.dataValidation:
            n += 1
            f = dv.formula1.lstrip("=").replace("$", "")
            a, b = f.split(":")
            vals = ev.rng(ws.title, a, b)
            if not all(isinstance(v, str) and v for v in vals):
                problems.append(f"data validation list on {ws.title} has blank/non-text items")
    return n


def main() -> dict:
    lo = libreoffice()
    method = "python-evaluator"
    if lo:
        print(f"[verify] LibreOffice found at {lo}; it could be used for recalculation, but the Python evaluator "
              "is run either way for a consistent check.")
    else:
        print("[verify] LibreOffice not found -> evaluating every formula in Python and recomputing key values in pandas.")

    wb = load_workbook(WORKBOOK)
    ev = Evaluator(wb)
    errors: list[str] = []
    n_formulas = 0
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    n_formulas += 1
                    try:
                        ev.cell(ws.title, c.coordinate)
                    except XLError as e:
                        errors.append(f"{ws.title}!{c.coordinate}: {e} | {c.value}")
    problems: list[str] = []
    n_refs = check_charts_and_validation(wb, ev, problems)

    # ---------- independent recomputation in pandas / statsmodels ----------
    df = load_clean()
    st = read_json(STATS_JSON)
    def V(s, r):
        try:
            return ev.cell(s, r)
        except XLError as e:
            return e.code
    checks: list[tuple[str, float, float]] = []
    g = df.groupby("test_group")["converted_int"].agg(["mean", "sum", "count"])
    checks += [
        ("Summary ad rate", V("Summary_by_Group", "E5"), g.loc["ad", "mean"]),
        ("Summary psa rate", V("Summary_by_Group", "E6"), g.loc["psa", "mean"]),
        ("Summary abs lift", V("Summary_by_Group", "B10"), g.loc["ad", "mean"] - g.loc["psa", "mean"]),
        ("Summary relative lift", V("Summary_by_Group", "B11"), st["ztest"]["rel_lift"]),
        ("Summary z", V("Summary_by_Group", "B14"), st["ztest"]["z"]),
        ("Summary p-value", V("Summary_by_Group", "B15"), st["ztest"]["p_value"]),
        ("Summary abs CI low", V("Summary_by_Group", "B19"), st["ztest"]["abs_ci"][0]),
        ("Summary abs CI high", V("Summary_by_Group", "B20"), st["ztest"]["abs_ci"][1]),
        ("Summary rel CI low", V("Summary_by_Group", "B22"), st["ztest"]["rel_ci"][0]),
        ("Summary rel CI high", V("Summary_by_Group", "B23"), st["ztest"]["rel_ci"][1]),
        ("Total users", V("Summary_by_Group", "B7"), len(df)),
    ]
    ad = df[df["test_group"] == "ad"]
    psa = df[df["test_group"] == "psa"]
    days = sorted(DAY_ORDER, key=DAY_ORDER.get)
    for i, d in enumerate(days, start=5):
        checks.append((f"By_Day ad rate {d}", V("By_Day", f"E{i}"), ad.loc[ad.most_ads_day == d, "converted_int"].mean()))
        checks.append((f"By_Day psa rate {d}", V("By_Day", f"H{i}"), psa.loc[psa.most_ads_day == d, "converted_int"].mean()))
    checks.append(("By_Day XLOOKUP (Monday) ad rate", V("By_Day", "O6"), ad.loc[ad.most_ads_day == "Monday", "converted_int"].mean()))
    checks.append(("By_Day INDEX/MATCH = XLOOKUP", V("By_Day", "O11"), V("By_Day", "O6")))
    ranks = ad.groupby("most_ads_day")["converted_int"].mean().rank(ascending=False)
    checks.append(("By_Day RANK (Monday)", V("By_Day", "O10"), ranks["Monday"]))
    for h in range(24):
        checks.append((f"By_Hour ad rate {h}", V("By_Hour", f"E{5 + h}"), ad.loc[ad.most_ads_hour == h, "converted_int"].mean()))
    for i, lab in enumerate(["night", "morning", "afternoon", "evening"], start=5):
        checks.append((f"By_Hour daypart users {lab}", V("By_Hour", f"O{i}"), (ad.daypart == lab).sum()))
    cum = df.groupby("ads_bucket_order")["converted_int"].sum().cumsum() / df["converted_int"].sum()
    for i, (lab, _, _) in enumerate(ADS_BUCKETS, start=5):
        checks.append((f"By_Ads_Bucket ad rate {lab}", V("By_Ads_Bucket", f"E{i}"), ad.loc[ad.ads_bucket == lab, "converted_int"].mean()))
        checks.append((f"By_Ads_Bucket cum share conv {lab}", V("By_Ads_Bucket", f"T{i}"), cum.iloc[i - 5]))
    roi = roi_scenario(int(g.loc["ad", "count"]), ad["total_ads"].mean(), g.loc["ad", "mean"] - g.loc["psa", "mean"])
    checks += [
        ("ROI ad cost", V("ROI_Scenario", "B9"), roi["ad_cost"]),
        ("ROI incremental conversions", V("ROI_Scenario", "B11"), roi["incremental_conversions"]),
        ("ROI incremental revenue", V("ROI_Scenario", "B13"), roi["incremental_revenue"]),
        ("ROI", V("ROI_Scenario", "B15"), roi["roi"]),
        ("ROI break-even revenue/conversion", V("ROI_Scenario", "B16"), roi["breakeven_revenue_per_conversion"]),
        ("Dashboard ROI tile", V("Dashboard", "N5"), roi["roi"]),
        ("Dashboard p-value tile", V("Dashboard", "L5"), st["ztest"]["p_value"]),
    ]
    for i, cpm in enumerate(SENSITIVITY_CPM, start=24):
        for c, rev in zip("BCDE", SENSITIVITY_REVENUE):
            r = roi_scenario(int(g.loc["ad", "count"]), ad["total_ads"].mean(),
                             g.loc["ad", "mean"] - g.loc["psa", "mean"], cpm, rev)
            checks.append((f"Sensitivity ROI CPM {cpm} / rev {rev}", V("ROI_Scenario", f"{c}{i}"), r["roi"]))

    mismatches = []
    for name, got, exp in checks:
        ok = isinstance(got, (int, float)) and math.isclose(float(got), float(exp), rel_tol=1e-6, abs_tol=1e-12)
        if not ok:
            mismatches.append(f"{name}: workbook={got} expected={exp}")

    report = {
        "method": method,
        "libreoffice_available": bool(lo),
        "formulas_evaluated": n_formulas,
        "formula_errors": errors,
        "empty_cell_references": sorted(set(ev.empty_refs)),
        "chart_and_validation_refs_checked": n_refs,
        "chart_or_validation_problems": problems,
        "value_checks": len(checks),
        "value_mismatches": mismatches,
        "key_values": {
            "ad_rate": V("Summary_by_Group", "E5"), "psa_rate": V("Summary_by_Group", "E6"),
            "abs_lift": V("Summary_by_Group", "B10"), "p_value": V("Summary_by_Group", "B15"),
            "roi": V("ROI_Scenario", "B15"), "breakeven": V("ROI_Scenario", "B16"),
        },
    }
    write_json(PROC_DIR / "excel_verification.json", report)
    status = "PASS" if not (errors or mismatches or problems or report["empty_cell_references"]) else "FAIL"
    print(f"[verify] {status}: {n_formulas} formulas evaluated, {len(errors)} errors, "
          f"{len(report['empty_cell_references'])} empty-cell refs, {n_refs} chart/validation refs checked, "
          f"{len(checks)} values cross-checked vs pandas, {len(mismatches)} mismatches")
    for line in errors[:20] + mismatches[:20] + problems[:20] + report["empty_cell_references"][:20]:
        print("   ", line)
    if status != "PASS":
        sys.exit(1)
    return report


if __name__ == "__main__":
    main()
