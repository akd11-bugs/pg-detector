"""Excel workbook for a pg_detector run: Summary (live counts + chart), Leads (with outreach tracking), Rejected."""
import os
from datetime import datetime
from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

FONT = "Arial"
HEAD = dict(font=Font(name=FONT, bold=True, color="FFFFFF"), fill=PatternFill("solid", fgColor="1F3864"))
OUTREACH = ["Not contacted", "Contacted", "Replied", "Meeting booked", "Not interested", "Bad contact"]
VERDICT_FILL = {"RAZORPAY": "C6EFCE", "RAZORPAY_WEAK": "E2EFDA", "UNKNOWN_CHECKOUT_LAYER": "FFEB9C"}
LEAD_COLS = [  # (header, width)
    ("Domain", 26), ("Verdict", 24), ("Best email", 30), ("Other emails", 34), ("Phones", 30),
    ("Outreach status", 17), ("Notes", 30), ("Why", 44), ("Proof (what matched)", 60), ("Proof found at", 40),
    ("Platform", 11), ("Category", 13), ("Products", 10), ("ICP notes", 34), ("Scanned (UTC)", 19)]
REJ_COLS = [("Domain", 26), ("Status", 20), ("Reason", 50), ("Platform", 11), ("Category", 13),
            ("Products", 10), ("Sells abroad", 12), ("Error", 50), ("Scanned (UTC)", 19)]
PROOF_ORDER = ["razorpay", "razorpay_magic", "razorpay_weak", "gokwik", "shiprocket_fastrr", "simpl"]
REASONS = [("Shopify / WooCommerce", "*platform_excluded*"), ("Not clearly India-only", "*weak_india*"),
           ("Sells internationally", "*sells_internationally*"), ("Too many products (1,000+)", "*large_catalog*"),
           ("Big-brand blocklist", "*big_brand*")]


def txt(v):
    return ILLEGAL_CHARACTERS_RE.sub("", v) if isinstance(v, str) else v


def header(ws, cols):
    for i, (name, width) in enumerate(cols, 1):
        c = ws.cell(row=1, column=i, value=name)
        c.font, c.fill = HEAD["font"], HEAD["fill"]
        c.alignment = Alignment(vertical="center", wrap_text=True)
        ws.column_dimensions[c.column_letter].width = width
    ws.freeze_panes = "B2"
    ws.row_dimensions[1].height = 30


def link(cell, url):
    cell.hyperlink, cell.font = url, Font(name=FONT, color="0563C1", underline="single")


def previous_outreach(path):
    """Keep what people typed in Outreach status / Notes when the workbook is rebuilt."""
    if not os.path.exists(path):
        return {}
    try:
        ws = load_workbook(path, read_only=True)["Leads"]
        return {r[0]: (r[5], r[6]) for r in ws.iter_rows(min_row=2, values_only=True) if r and r[0]}
    except Exception:
        return {}  # unreadable old file: start fresh rather than fail the run


def write_xlsx(results, path, lead_verdicts):
    kept = previous_outreach(path)
    leads = [r for r in results if r.get("priority") in lead_verdicts]
    rest = [r for r in results if r not in leads]
    wb = Workbook()
    summary = wb.active
    summary.title = "Summary"

    # ---- Leads ----
    ws = wb.create_sheet("Leads")
    header(ws, LEAD_COLS)
    for n, r in enumerate(leads, 2):
        ev = r.get("evidence") or {}
        proof = next((ev[k] for k in PROOF_ORDER if k in ev), {})
        emails, status_notes = r.get("emails") or [], kept.get(r["domain"], (None, None))
        row = [r["domain"], r["priority"], emails[0] if emails else "", ", ".join(emails[1:]),
               ", ".join(r.get("phones") or []), status_notes[0] or "Not contacted", status_notes[1] or "",
               r.get("priority_meaning", ""), proof.get("snippet", ""), proof.get("source", ""),
               r.get("platform", ""), r.get("category", ""), r.get("shopify_products"),
               "; ".join(r.get("icp_reasons") or []), r.get("scanned_at", "")[:19].replace("T", " ")]
        for i, v in enumerate(row, 1):
            c = ws.cell(row=n, column=i, value=txt(v))
            c.font, c.alignment = Font(name=FONT), Alignment(vertical="top", wrap_text=i in (8, 9, 14))
        link(ws.cell(row=n, column=1), f"https://{r['domain']}")
        if emails:
            link(ws.cell(row=n, column=3), f"mailto:{emails[0]}")
        if proof.get("source", "").startswith("http"):
            link(ws.cell(row=n, column=10), proof["source"])
    last = max(len(leads) + 1, 2)
    ws.auto_filter.ref = f"A1:O{last}"
    for verdict, color in VERDICT_FILL.items():
        ws.conditional_formatting.add(f"B2:B{last}", FormulaRule(formula=[f'$B2="{verdict}"'],
                                      fill=PatternFill("solid", fgColor=color)))
    dv = DataValidation(type="list", formula1='"' + ",".join(OUTREACH) + '"', allow_blank=True)
    dv.add(f"F2:F{max(last, 1000)}")
    ws.add_data_validation(dv)

    # ---- Rejected ----
    rj = wb.create_sheet("Rejected")
    header(rj, REJ_COLS)
    for n, r in enumerate(rest, 2):
        status = r["icp_status"] if r["icp_status"] != "QUALIFIED" else r["priority"]
        row = [r["domain"], status, "; ".join(r.get("icp_reasons") or []) or r.get("priority_meaning", ""),
               r.get("platform", ""), r.get("category", ""), r.get("shopify_products"),
               "Yes" if r.get("export_recon_candidate") else "", r.get("error", ""),
               r.get("scanned_at", "")[:19].replace("T", " ")]
        for i, v in enumerate(row, 1):
            c = rj.cell(row=n, column=i, value=txt(v))
            c.font, c.alignment = Font(name=FONT), Alignment(vertical="top", wrap_text=i in (3, 8))
        link(rj.cell(row=n, column=1), f"https://{r['domain']}")
    rj.auto_filter.ref = f"A1:I{max(len(rest) + 1, 2)}"

    # ---- Summary: every number is a formula over the Leads / Rejected sheets ----
    s = summary
    s.column_dimensions["A"].width, s.column_dimensions["B"].width = 38, 14
    s["A1"] = "Razorpay lead scan"
    s["A1"].font = Font(name=FONT, bold=True, size=16)
    s["A2"] = f"Built {datetime.now():%d %b %Y %H:%M} from {len(results)} domains"
    s["A2"].font = Font(name=FONT, italic=True, color="595959")

    def table(top, title, rows):
        s.cell(row=top, column=1, value=title).font = Font(name=FONT, bold=True, color="FFFFFF")
        s.cell(row=top, column=2, value="Count").font = Font(name=FONT, bold=True, color="FFFFFF")
        for col in (1, 2):
            s.cell(row=top, column=col).fill = HEAD["fill"]
        for i, (label, formula) in enumerate(rows, top + 1):
            s.cell(row=i, column=1, value=label).font = Font(name=FONT)
            c = s.cell(row=i, column=2, value=formula)
            c.font, c.number_format = Font(name=FONT), "#,##0"
        return top + 1, top + len(rows)

    v1, v2 = table(4, "Leads by verdict", [
        ("Razorpay confirmed", '=COUNTIF(Leads!B:B,"RAZORPAY")'),
        ("Razorpay mentioned (check by hand)", '=COUNTIF(Leads!B:B,"RAZORPAY_WEAK")'),
        ("Checkout layer hides gateway", '=COUNTIF(Leads!B:B,"UNKNOWN_CHECKOUT_LAYER")')])
    t = v2 + 1
    s.cell(row=t, column=1, value="Total leads").font = Font(name=FONT, bold=True)
    c = s.cell(row=t, column=2, value=f"=SUM(B{v1}:B{v2})")
    c.font, c.number_format = Font(name=FONT, bold=True), "#,##0"

    table(t + 2, "Contact coverage (leads)", [
        ("With an email", '=COUNTIF(Leads!C:C,"?*")'),
        ("With a phone", '=COUNTIF(Leads!E:E,"?*")'),
        ("With neither", '=COUNTIFS(Leads!C:C,"",Leads!E:E,"",Leads!A:A,"?*")')])
    table(t + 7, "Outreach progress", [(o, f'=COUNTIF(Leads!F:F,"{o}")') for o in OUTREACH])
    r0 = t + 7 + len(OUTREACH) + 2
    table(r0, "Not leads", [
        ("Qualified, but no Razorpay found", '=COUNTIF(Rejected!B:B,"NOT_RAZORPAY")'),
        ("Disqualified", '=COUNTIF(Rejected!B:B,"DISQUALIFIED")'),
        ("Unreachable", '=COUNTIF(Rejected!B:B,"UNREACHABLE")'),
        ("Blocked by robots.txt", '=COUNTIF(Rejected!B:B,"ROBOTS_DISALLOWED")')])
    table(r0 + 6, "Why disqualified (a domain can have several)",
          [(label, f'=COUNTIF(Rejected!C:C,"{pat}")') for label, pat in REASONS])

    g = r0 + 6 + len(REASONS) + 2
    s.cell(row=g, column=1, value="How to use").font = Font(name=FONT, bold=True)
    for i, line in enumerate([
            "Leads tab: work top to bottom. Click a domain or email to open it.",
            "Edit only the Outreach status (dropdown) and Notes columns, e.g. 'Contacted' + 'emailed founder 12 Dec'.",
            "Both columns are kept by domain when the script rebuilds this file.",
            "Proof shows the exact page text that matched, so any verdict can be checked."], g + 1):
        s.cell(row=i, column=1, value=line).font = Font(name=FONT, color="595959")

    chart = BarChart()
    chart.type, chart.style, chart.roundedCorners = "bar", 10, False
    chart.title, chart.legend = "Leads by verdict", None
    chart.title.overlay = False
    chart.add_data(Reference(s, min_col=2, min_row=v1, max_row=v2), titles_from_data=False)
    chart.set_categories(Reference(s, min_col=1, min_row=v1, max_row=v2))
    chart.x_axis.delete = chart.y_axis.delete = False
    chart.height, chart.width = 6, 14
    s.add_chart(chart, "D4")

    wb.save(path)
