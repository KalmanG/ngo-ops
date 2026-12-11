#!/usr/bin/env python3
"""Build a board-ready nonprofit operating budget workbook (.xlsx).

Tabs: Cover, Assumptions, Budget (monthly, cash + in-kind, by function),
Summary (board one-pager + compliance checks), In-Kind Log, Volunteer Hours,
Chart of Accounts, Review Notes.

Usage:
  python3 scripts/build_budget_workbook.py --profile hcf      --out HCF_FY27_Budget.xlsx
  python3 scripts/build_budget_workbook.py --profile template --out playbook/finance/nonprofit-budget-template.xlsx

All amounts flow from the Assumptions tab, so the board can change an input
and every total updates. Upload the .xlsx to Google Drive and open it as a
Google Sheet to share it.
"""
import argparse, csv, os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter as L

MONEY = '$#,##0;($#,##0);"-"'
PCT = '0%'
YELLOW = PatternFill("solid", fgColor="FFF2CC")
HEAD = PatternFill("solid", fgColor="1F3864")
SECTION = PatternFill("solid", fgColor="D9E1F2")
TOTAL = PatternFill("solid", fgColor="EDEDED")
INKIND = PatternFill("solid", fgColor="E2EFDA")
WHITE_B = Font(bold=True, color="FFFFFF")
B = Font(bold=True)
BLUE = Font(color="0000FF")
THIN = Side(style="thin", color="999999")
TOPLINE = Border(top=THIN)

HERE = os.path.dirname(os.path.abspath(__file__))

# ---------------------------------------------------------------- profiles
# month index: 0 = first month of fiscal year (Jul for a June-30 FYE)
PROFILES = {
 "hcf": {
  "org": "Health Culture Foundation Inc. (HCF)",
  "fy": "FY27", "fy_label": "Fiscal year July 1, 2026 – June 30, 2027",
  "first_month": (2026, 7),
  "status": "DRAFT v2 for board approval — prepared 2026-12-11",
  "assumptions": [
   # key, label, value, fmt, account, note
   ("start_cash", "Opening cash balance (bank account not yet open)", 0, MONEY, "1000", "No bank account as of Dec 2026, so FY27 starts at $0."),
   ("seed_gift", "Seed gift from Agnes (Jan 2027) — amount TBD", 3000, MONEY, "4110", "Placeholder. Kalman (2026-12-11): Agnes will likely give the seed gift. It pays filing fees and insurance before outside revenue arrives. Summary tab shows the minimum seed this plan needs to keep cash above $0."),
   ("other_board", "Other directors' giving (total, Feb 2027)", 0, MONEY, "4110", "Optional. Funders often ask whether 100% of the board gives; any amount counts."),
   ("indiv_month", "Individual donations per month (Feb–Jun 2027)", 200, MONEY, "4100", "Placeholder: small online/recurring gifts once a donation page is live."),
   ("sam_appeal", "Sleep Awareness Month appeal (Feb–Mar 2027)", 1500, MONEY, "4100", "Placeholder; split 1/3 Feb, 2/3 Mar."),
   ("grant", "Foundation grant (May 2027)", 2500, MONEY, "4130", "Placeholder from the Sleep Possible grants pipeline. Most funders need the IRS determination letter first, so nothing is budgeted before May. Replace with confirmed awards only."),
   ("event_rev", "Event revenue (in-person Boston event, Mar 2027)", 500, MONEY, "4260", "Placeholder (tickets/sponsorship)."),
   ("fee_1023", "IRS Form 1023-EZ user fee", 275, MONEY, "5950", "IRS user fee; confirm on Pay.gov before filing. File by 2027-04-24 for retroactive exemption."),
   ("fee_soc_ar", "MA SOC nonprofit annual report fee (each)", 15, MONEY, "5950", "sec.state.ma.us fee schedule ($15, c.180). 2025 and 2026 reports are both unfiled."),
   ("soc_ar_count", "Late annual reports to file now", 2, "0", "", "2025 + 2026. Next regular report is due Nov 2027 (FY28)."),
   ("fee_amend", "MA Articles of Amendment fee", 15, MONEY, "5950", "Adds 501(c)(3) purpose + dissolution clauses (confirm with counsel)."),
   ("fee_ag_init", "MA AG charity initial registration fee", 100, MONEY, "5950", "Form PC instructions: $100. Every MA-organized charity must register (c.12 §8E), so register now, not only after revenue passes $5k."),
   ("fee_pc", "MA AG Form PC annual filing fee (revenue < $100k)", 35, MONEY, "5950", "Form PC instructions fee table."),
   ("ins_do", "D&O (+EPL) insurance premium (annual)", 1000, MONEY, "5930", "Placeholder. Insurance review (orgs/hcf/insurance.md) recommends $1M D&O/EPL now via an independent MA broker; D&O + GL about $1,300–2,200/yr; board premium cap up to $2,500."),
   ("ins_gl", "General liability insurance (annual)", 500, MONEY, "5930", "Placeholder; needed before the in-person event. May be cheaper bundled with D&O."),
   ("ins_vol", "Volunteer/intern accident insurance (annual)", 150, MONEY, "5930", "Placeholder; interns and volunteers are unpaid."),
   ("sw_month", "Accounting software per month (from Feb 2027)", 30, MONEY, "5800", "Placeholder for QuickBooks Online or Aplos. Nonprofit discounts (e.g. TechSoup) usually need the determination letter."),
   ("proc_pct", "Online payment processing fee (% of online gifts)", 0.03, PCT, "5410", "Typical card fees ~2.2–3%; some platforms are fee-free with optional donor tips."),
   ("online_share", "Share of donations given online", 0.5, PCT, "", "Drives processing fees."),
   ("postage_month", "Postage, printing, acknowledgment letters per month (Feb–Jun)", 10, MONEY, "5520", ""),
   ("mtg_cost", "Board meeting incidental cost (per meeting)", 25, MONEY, "5970", "3 meetings left in FY27 (Jan, Apr, Jun)."),
   ("sam_cost", "Sleep Awareness Month program costs (Mar 2027)", 1500, MONEY, "5110", "Moved from Nov 2026 (no bank account then). Confirm the campaign month."),
   ("content_month", "SleepLiteracy content/production per month (Jan–Jun)", 100, MONEY, "5140", ""),
   ("ssw_cost", "Student Sleep Week program costs (Apr 2027)", 250, MONEY, "5110", "Placeholder; confirm timing."),
   ("event_cost", "In-person event costs (Mar 2027)", 300, MONEY, "5400", "Venue/materials."),
   ("contingency_pct", "Contingency (% of cash expenses)", 0.10, PCT, "5990", ""),
   ("domain_reimb", "Domain registration fees reimbursed to Viv at cost (related party)", 40, MONEY, "5810", "Revised Viv agreement §6.3: HCF reimburses documented registration/renewal fees at cost, not a condition of transfer; Viv may instead donate them. Placeholder ~$20/domain × 2. Approved by a disinterested signer."),
   ("viv_hours", "Viv Web Solutions donated dev/support hours per month", 8, "0", "4171", "Placeholder. Viv agreement §10 requires an annual statement (hours × standard rate) within 30 days of June 30; ask for monthly summaries so the books stay current."),
   ("viv_rate", "Fair value hourly rate for web dev (Viv's standard rate to unrelated clients)", 100, MONEY, "4171", "Placeholder: use Viv's published or invoiced rate to unrelated clients, documented."),
   ("viv_prog_share", "Share of Viv services for program websites", 0.8, PCT, "", "SleepLiteracy + Sleep Awareness Month sites = program; HCF org site/admin = management."),
   ("viv_hosting", "Viv donated hosting per month (both sites)", 40, MONEY, "4172", "Placeholder: fair value of an equivalent managed hosting plan. Viv's annual in-kind statement (agreement §10) gives the actual figure."),
   ("probono_legal", "Pro bono legal services (fair value)", 0, MONEY, "4171", "Record if Lawyers Clearinghouse or similar reviews the Articles amendment; use attorney's normal rate."),
  ],
  # line specs: (label, account, function, type, {month_idx: formula using {key}} or callable)
  "lines": "default",
  "inkind_examples": [
   ("2026-07-31", "Viv Web Solutions LLC", "Yes — owned by Managing Director", "SleepLiteracy site development (EXAMPLE — replace with actuals)", "Specialized services", "", 8, "=@viv_rate", "Viv standard hourly rate to unrelated clients", "Program"),
   ("2026-07-31", "Viv Web Solutions LLC", "Yes — owned by Managing Director", "Hosting + domains, both sites, July (EXAMPLE)", "Use of facilities/hosting", "", 1, "=@viv_hosting", "Comparable retail hosting plan + domain fees", "Program"),
  ],
 },
 "template": {
  "org": "[ORGANIZATION NAME]",
  "fy": "FY[YY]", "fy_label": "Fiscal year [start] – [end]",
  "first_month": (2026, 7),
  "status": "TEMPLATE — replace yellow cells",
  "assumptions": None,  # filled below from hcf with zeros for org-specific amounts
  "lines": "default",
  "inkind_examples": [],
 },
}
_generic_keep = {"fee_1023", "fee_soc_ar", "fee_amend", "fee_ag_init", "fee_pc", "proc_pct", "online_share", "contingency_pct", "viv_prog_share", "soc_ar_count"}
_rename = {
 "viv_hours": "Related-party donated professional service hours per month",
 "viv_rate": "Fair value hourly rate for donated professional services",
 "viv_prog_share": "Share of donated services used for programs",
 "viv_hosting": "Donated hosting/software/facilities per month (fair value)",
 "domain_reimb": "Cash reimbursement to related party (needs disinterested approval)",
 "seed_gift": "Seed gift from a founder/board member", "sam_cost": "Flagship program costs", "sam_appeal": "Campaign appeal revenue",
 "content_month": "Website content/production per month", "ssw_cost": "Second program costs",
}
PROFILES["template"]["assumptions"] = [
 (k, _rename.get(k, lbl.replace("Viv Web Solutions", "Related-party").replace(" (Jan 2027 seed gift)", " (seed gift)")),
  (v if k in _generic_keep else 0), f, a, ("" if k not in _generic_keep else n))
 for (k, lbl, v, f, a, n) in PROFILES["hcf"]["assumptions"]]


def month_labels(first):
    y, m = first
    out = []
    for i in range(12):
        mm = (m - 1 + i) % 12 + 1
        yy = y + (m - 1 + i) // 12
        out.append(f"{['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'][mm-1]}-{str(yy)[2:]}")
    return out

# months for a Jul FY: 6=Jan 7=Feb 8=Mar 9=Apr 10=May 11=Jun
JAN, FEB, MAR, APR, MAY, JUN = 6, 7, 8, 9, 10, 11
SPRING = range(FEB, JUN + 1)


def default_lines(profile):
    hcf = profile == "hcf"
    n = lambda a, b: a if hcf else b
    R = []  # (section header) or (label, acct, function, type, {m: expr})
    R.append(("SECTION", "REVENUE — cash"))
    R.append((n("Seed gift — Agnes", "Seed gift (founder/board member)"), "4110", "", "Revenue-Cash", {JAN: "{seed_gift}"}))
    R.append(("Other board giving", "4110", "", "Revenue-Cash", {FEB: "{other_board}"}))
    R.append(("Individual donations", "4100", "", "Revenue-Cash", {m: "{indiv_month}" for m in SPRING}))
    R.append((n("Sleep Awareness Month appeal", "Campaign appeal"), "4100", "", "Revenue-Cash", {FEB: "{sam_appeal}/3", MAR: "{sam_appeal}*2/3"}))
    R.append(("Foundation grants", "4130", "", "Revenue-Cash", {MAY: "{grant}"}))
    R.append(("Event revenue", "4260", "", "Revenue-Cash", {MAR: "{event_rev}"}))
    R.append(("TOTAL", "Total cash revenue", "Revenue-Cash"))
    R.append(("SECTION", "EXPENSES — cash: filings & compliance"))
    R.append(("MA annual reports (late 2025 + 2026)" if hcf else "State annual report(s)", "5950", "Management & General", "Expense-Cash", {JAN: "{fee_soc_ar}*{soc_ar_count}"}))
    R.append(("MA Articles of Amendment", "5950", "Management & General", "Expense-Cash", {JAN: "{fee_amend}"}))
    R.append(("IRS Form 1023-EZ user fee", "5950", "Management & General", "Expense-Cash", {FEB: "{fee_1023}"}))
    R.append(("MA AG registration + Form PC", "5950", "Management & General", "Expense-Cash", {JAN: "{fee_ag_init}+{fee_pc}"}))
    R.append(("SECTION", "EXPENSES — cash: insurance & admin"))
    R.append(("D&O insurance", "5930", "Management & General", "Expense-Cash", {FEB: "{ins_do}"}))
    R.append(("General liability insurance", "5930", "Management & General", "Expense-Cash", {MAR: "{ins_gl}"}))
    R.append(("Volunteer/intern accident insurance", "5930", "Management & General", "Expense-Cash", {FEB: "{ins_vol}"}))
    R.append(("Accounting software", "5800", "Management & General", "Expense-Cash", {m: "{sw_month}" for m in SPRING}))
    R.append(("Postage, printing, acknowledgments", "5520", "Management & General", "Expense-Cash", {m: "{postage_month}" for m in SPRING}))
    R.append(("Online payment processing fees", "5410", "Fundraising", "Expense-Cash", "PROC"))
    R.append(("Domain fees reimbursed at cost to related party", "5810", "Program", "Expense-Cash", {FEB: "{domain_reimb}"}))
    R.append(("SECTION", "EXPENSES — cash: governance"))
    R.append(("Board meeting incidentals", "5970", "Management & General", "Expense-Cash", {JAN: "{mtg_cost}", APR: "{mtg_cost}", JUN: "{mtg_cost}"}))
    R.append(("SECTION", "EXPENSES — cash: programs & fundraising"))
    R.append((n("Sleep Awareness Month", "Flagship program"), "5110", "Program", "Expense-Cash", {MAR: "{sam_cost}"}))
    R.append((n("SleepLiteracy content/production", "Website content"), "5140", "Program", "Expense-Cash", {m: "{content_month}" for m in range(JAN, JUN + 1)}))
    R.append((n("Student Sleep Week", "Second program"), "5110", "Program", "Expense-Cash", {APR: "{ssw_cost}"}))
    R.append(("In-person event costs", "5400", "Fundraising", "Expense-Cash", {MAR: "{event_cost}"}))
    R.append(("Contingency", "5990", "Management & General", "Expense-Cash", "CONT"))
    R.append(("TOTAL", "Total cash expenses", "Expense-Cash"))
    R.append(("SECTION", "IN-KIND (non-cash) — recorded as both revenue and expense, net $0"))
    R.append((n("Donated web dev/support — Viv (program sites)", "Donated professional services (program)"), "4171", "Program", "Expense-InKind", {m: "{viv_hours}*{viv_rate}*{viv_prog_share}" for m in range(12)}))
    R.append((n("Donated web dev/support — Viv (org site/admin)", "Donated professional services (admin)"), "4171", "Management & General", "Expense-InKind", {m: "{viv_hours}*{viv_rate}*(1-{viv_prog_share})" for m in range(12)}))
    R.append((n("Donated hosting — Viv", "Donated hosting/software/facilities"), "4172", "Program", "Expense-InKind", {m: "{viv_hosting}" for m in range(12)}))
    R.append(("Pro bono legal services", "4171", "Management & General", "Expense-InKind", {MAR: "{probono_legal}"}))
    R.append(("TOTAL", "Total in-kind expenses", "Expense-InKind"))
    R.append(("INKIND_REV", "In-kind contributions (revenue, 4170)", "Revenue-InKind"))
    return R


def build(profile, out):
    P = PROFILES[profile]
    wb = Workbook()
    months = month_labels(P["first_month"])

    # ---------- Cover
    cv = wb.active; cv.title = "Cover"
    # ---------- Assumptions
    A = wb.create_sheet("Assumptions")
    A["A1"] = f"{P['org']} — {P['fy']} budget assumptions"; A["A1"].font = Font(bold=True, size=14)
    A["A2"] = "Yellow cells are inputs. Every amount on the Budget tab is calculated from this tab."
    hdr = ["Assumption", "Value", "Account", "Notes / source"]
    for i, h in enumerate(hdr, 1):
        c = A.cell(row=4, column=i, value=h); c.font = WHITE_B; c.fill = HEAD
    ref = {}
    for r, (k, lbl, v, fmt, acct, note) in enumerate(P["assumptions"], start=5):
        A.cell(row=r, column=1, value=lbl)
        c = A.cell(row=r, column=2, value=v); c.fill = YELLOW; c.font = BLUE; c.number_format = fmt
        A.cell(row=r, column=3, value=acct)
        A.cell(row=r, column=4, value=note).alignment = Alignment(wrap_text=True, vertical="top")
        ref[k] = f"Assumptions!$B${r}"
    for col, w in zip("ABCD", (62, 12, 10, 90)):
        A.column_dimensions[col].width = w
    A.freeze_panes = "A5"

    def f(expr):
        return "=" + expr.format(**ref)

    # ---------- Budget
    S = wb.create_sheet("Budget")
    S["A1"] = f"{P['org']} — {P['fy']} operating budget"; S["A1"].font = Font(bold=True, size=14)
    S["A2"] = f"{P['fy_label']}  ·  {P['status']}"
    heads = ["Line item", "Account", "Function", "Type"] + months + ["FY total", "Basis"]
    for i, h in enumerate(heads, 1):
        c = S.cell(row=4, column=i, value=h); c.font = WHITE_B; c.fill = HEAD; c.alignment = Alignment(horizontal="center", wrap_text=True)
    MC = [L(5 + i) for i in range(12)]  # month columns E..P
    TOT = "Q"
    row = 5
    lines = default_lines(profile)
    rows_by_type = {}
    don_rows, cash_exp_rows_noncont = [], []
    proc_row = cont_row = None
    totals = {}
    for spec in lines:
        if spec[0] == "SECTION":
            row += 1 if row > 5 else 0
            c = S.cell(row=row, column=1, value=spec[1]); c.font = B
            for col in range(1, 18): S.cell(row=row, column=col).fill = SECTION
            row += 1; continue
        if spec[0] == "TOTAL":
            _, label, typ = spec
            S.cell(row=row, column=1, value=label).font = B
            S.cell(row=row, column=4, value="Total")
            for j, mc in enumerate(MC + [TOT]):
                c = S.cell(row=row, column=5 + j, value=f'=SUMIFS({mc}$5:{mc}${row-1},$D$5:$D${row-1},"{typ}")')
                c.number_format = MONEY; c.font = B; c.fill = TOTAL; c.border = TOPLINE
            S.cell(row=row, column=1).fill = TOTAL
            totals[typ] = row
            row += 2; continue
        if spec[0] == "INKIND_REV":
            _, label, typ = spec
            S.cell(row=row, column=1, value=label).font = B
            S.cell(row=row, column=2, value="4170"); S.cell(row=row, column=4, value=typ)
            for j, mc in enumerate(MC + [TOT]):
                c = S.cell(row=row, column=5 + j, value=f"={mc}{totals['Expense-InKind']}")
                c.number_format = MONEY; c.fill = INKIND; c.font = B
            S.cell(row=row, column=18, value="Equal to in-kind expenses: donated services are recognized as contribution revenue and as the matching expense.")
            totals[typ] = row
            row += 2; continue
        label, acct, func, typ, months_spec = spec
        S.cell(row=row, column=1, value=label)
        S.cell(row=row, column=2, value=acct)
        S.cell(row=row, column=3, value=func)
        S.cell(row=row, column=4, value=typ)
        if months_spec == "PROC":
            proc_row = row
        elif months_spec == "CONT":
            cont_row = row
        else:
            for m, expr in months_spec.items():
                S.cell(row=row, column=5 + m, value=f(expr)).number_format = MONEY
            if typ == "Expense-Cash":
                cash_exp_rows_noncont.append(row)
            if acct == "4100":
                don_rows.append(row)
        for j in range(12):
            S.cell(row=row, column=5 + j).number_format = MONEY
        c = S.cell(row=row, column=17, value=f"=SUM(E{row}:P{row})"); c.number_format = MONEY; c.font = B
        if typ.endswith("InKind"):
            for col in range(1, 18): S.cell(row=row, column=col).fill = INKIND
        rows_by_type.setdefault(typ, []).append(row)
        row += 1
    # processing fees and contingency formulas
    for j, mc in enumerate(MC):
        don = "+".join(f"{mc}{r}" for r in don_rows) + (f"+{mc}{[r for r in rows_by_type['Revenue-Cash'] if S.cell(row=r, column=1).value=='Event revenue'][0]}")
        S[f"{mc}{proc_row}"] = f"=({don})*{ref['online_share']}*{ref['proc_pct']}"
        cash_rows = cash_exp_rows_noncont + [proc_row]
        S[f"{mc}{cont_row}"] = f"=({'+'.join(f'{mc}{r}' for r in cash_rows)})*{ref['contingency_pct']}"
        S[f"{mc}{proc_row}"].number_format = MONEY; S[f"{mc}{cont_row}"].number_format = MONEY
    # bottom lines
    row += 0
    S.cell(row=row, column=1, value="BOTTOM LINE").font = B
    for col in range(1, 18): S.cell(row=row, column=col).fill = SECTION
    row += 1
    rc, ec, ri, ei = totals["Revenue-Cash"], totals["Expense-Cash"], totals["Revenue-InKind"], totals["Expense-InKind"]
    bl = [
      ("Net cash surplus / (deficit)", lambda c: f"={c}{rc}-{c}{ec}"),
      ("Total revenue incl. in-kind (GAAP)", lambda c: f"={c}{rc}+{c}{ri}"),
      ("Total expenses incl. in-kind (GAAP)", lambda c: f"={c}{ec}+{c}{ei}"),
      ("Change in net assets (GAAP)", lambda c: f"=({c}{rc}+{c}{ri})-({c}{ec}+{c}{ei})"),
    ]
    blrows = {}
    for label, fn in bl:
        S.cell(row=row, column=1, value=label).font = B
        for j, mc in enumerate(MC + [TOT]):
            c = S.cell(row=row, column=5 + j, value=fn(mc)); c.number_format = MONEY; c.font = B
        blrows[label] = row; row += 1
    S.cell(row=row, column=1, value="Ending cash balance (cumulative)").font = B
    netr = blrows["Net cash surplus / (deficit)"]
    for j, mc in enumerate(MC):
        prev = ref["start_cash"] if j == 0 else f"{MC[j-1]}{row}"
        c = S.cell(row=row, column=5 + j, value=f"={prev}+{mc}{netr}"); c.number_format = MONEY; c.font = B; c.fill = TOTAL
    cashrow = row
    row += 2
    S.cell(row=row, column=1, value="Notes: Cash lines show money in and out of the bank account. In-kind lines (green) are donated services recorded at fair value (ASC 958-605); they raise revenue and expense equally and do not change cash. Donated services are NOT counted as gross receipts on Form 990/990-N or in the Form 1023-EZ $50,000 test. Jul–Dec 2026 show no cash activity because HCF had no bank account; any costs volunteers paid personally should be reimbursed with receipts after the account opens, or documented as a donation.")
    S.cell(row=row, column=1).alignment = Alignment(wrap_text=True, vertical="top")
    S.merge_cells(start_row=row, start_column=1, end_row=row, end_column=17); S.row_dimensions[row].height = 75
    S.column_dimensions["A"].width = 46; S.column_dimensions["B"].width = 8; S.column_dimensions["C"].width = 20; S.column_dimensions["D"].width = 14
    for mc in MC: S.column_dimensions[mc].width = 9
    S.column_dimensions["Q"].width = 11; S.column_dimensions["R"].width = 50
    S.freeze_panes = "E5"

    # ---------- Summary
    M = wb.create_sheet("Summary")
    M["A1"] = f"{P['org']} — {P['fy']} budget summary for the board"; M["A1"].font = Font(bold=True, size=14)
    M["A2"] = P["status"]
    def head(r, labels):
        for i, h in enumerate(labels, 1):
            c = M.cell(row=r, column=i, value=h); c.font = WHITE_B; c.fill = HEAD
    head(4, ["Revenue", "FY total", "% of total"])
    rev_items = [("Seed gift & board giving", "4110"), ("Individual donations & appeals", "4100"), ("Foundation grants", "4130"), ("Event revenue", "4260")]
    r = 5
    first = r
    for label, acct in rev_items:
        M.cell(row=r, column=1, value=label)
        M.cell(row=r, column=2, value=f'=SUMIFS(Budget!$Q:$Q,Budget!$B:$B,"{acct}",Budget!$D:$D,"Revenue-Cash")').number_format = MONEY
        r += 1
    M.cell(row=r, column=1, value="Total cash revenue").font = B
    M.cell(row=r, column=2, value=f"=Budget!Q{rc}").number_format = MONEY; M.cell(row=r, column=2).font = B
    cash_rev_cell = f"B{r}"; r += 1
    M.cell(row=r, column=1, value="In-kind contributions (donated services, non-cash)")
    M.cell(row=r, column=2, value=f"=Budget!Q{ri}").number_format = MONEY
    ik_cell = f"B{r}"; r += 1
    M.cell(row=r, column=1, value="Total revenue incl. in-kind").font = B
    M.cell(row=r, column=2, value=f"={cash_rev_cell}+{ik_cell}").number_format = MONEY; M.cell(row=r, column=2).font = B
    tot_rev_cell = f"B{r}"
    for rr in range(first, r + 1):
        M.cell(row=rr, column=3, value=f"=IF({tot_rev_cell}=0,0,B{rr}/{tot_rev_cell})").number_format = PCT
    r += 2
    head(r, ["Expenses by function", "Cash", "In-kind", "Total", "% of total"]); r += 1
    f0 = r
    for func in ["Program", "Management & General", "Fundraising"]:
        M.cell(row=r, column=1, value=func)
        M.cell(row=r, column=2, value=f'=SUMIFS(Budget!$Q:$Q,Budget!$C:$C,"{func}",Budget!$D:$D,"Expense-Cash")').number_format = MONEY
        M.cell(row=r, column=3, value=f'=SUMIFS(Budget!$Q:$Q,Budget!$C:$C,"{func}",Budget!$D:$D,"Expense-InKind")').number_format = MONEY
        M.cell(row=r, column=4, value=f"=B{r}+C{r}").number_format = MONEY
        r += 1
    M.cell(row=r, column=1, value="Total expenses").font = B
    for col in "BCD":
        M[f"{col}{r}"] = f"=SUM({col}{f0}:{col}{r-1})"; M[f"{col}{r}"].number_format = MONEY; M[f"{col}{r}"].font = B
    te = r
    for rr in range(f0, r + 1):
        M.cell(row=rr, column=5, value=f"=IF($D${te}=0,0,D{rr}/$D${te})").number_format = PCT
    r += 2
    head(r, ["Bottom line", "FY total"]); r += 1
    M.cell(row=r, column=1, value="Net cash surplus / (deficit)"); M.cell(row=r, column=2, value=f"=Budget!Q{netr}").number_format = MONEY; r += 1
    M.cell(row=r, column=1, value="Ending cash, June 30"); M.cell(row=r, column=2, value=f"=Budget!P{cashrow}").number_format = MONEY; r += 1
    M.cell(row=r, column=1, value="Lowest month-end cash balance (from the seed month on)"); M.cell(row=r, column=2, value=f"=MIN(Budget!K{cashrow}:P{cashrow})").number_format = MONEY; low = r; r += 1
    M.cell(row=r, column=1, value="Minimum seed gift this plan needs (cash stays ≥ $0)"); M.cell(row=r, column=2, value=f"=MAX(0,{ref['seed_gift']}-B{low})").number_format = MONEY; r += 1
    M.cell(row=r, column=1, value="Months of cash expenses held at year end"); M.cell(row=r, column=2, value=f"=IF(Budget!Q{ec}=0,0,Budget!P{cashrow}/(Budget!Q{ec}/12))").number_format = "0.0"; r += 2
    head(r, ["Checks", "Value", "Result", "Why it matters"]); r += 1
    checks = [
      ("Cash never goes negative", f"=B{low}", f'=IF(B{low}>=0,"OK","FIX: raise the seed gift or delay spending")', "The organization cannot spend money it does not have; the seed gift must cover early filings and insurance."),
      ("Form 1023-EZ: projected annual gross receipts ≤ $50,000", f"={cash_rev_cell}", f'=IF({cash_rev_cell}<=50000,"OK — eligible","Over: use full Form 1023")', "Cash receipts only; donated services are excluded from gross receipts."),
      ("Form 990-N: gross receipts normally ≤ $50,000", f"={cash_rev_cell}", f'=IF({cash_rev_cell}<=50000,"OK — 990-N","File 990-EZ/990")', "Annual IRS filing, due the 15th day of the 5th month after year end."),
      ("MA AG charity registration (budgeted in January)", f"={cash_rev_cell}", '="Register now"', "MA AG says every charity organized in MA must register (c.12 §8E); the $5,000 rule is only a solicitation exemption. Initial fee $100 + Form PC $35 (revenue < $100k)."),
      ("Related-party share of all revenue (in-kind from Viv)" if profile == "hcf" else "Related-party share of all revenue", f"=IF({tot_rev_cell}=0,0,{ik_cell}/{tot_rev_cell})", '=IF(B{r}>0.5,"Disclose prominently; diversify support","OK")', "Related-party in-kind must be approved by disinterested directors under the COI policy and disclosed (Form 990 Sch. L if filing 990/990-EZ)."),
      ("Program share of total expenses", f"=IF($D${te}=0,0,D{f0}/$D${te})", '=IF(B{r}>=0.65,"OK — ≥65%","Below common 65% benchmark")', "Watchdogs and funders look at program vs overhead."),
    ]
    for label, val, res, why in checks:
        M.cell(row=r, column=1, value=label)
        c = M.cell(row=r, column=2, value=val); c.number_format = PCT if "share" in label else MONEY
        M.cell(row=r, column=3, value=res.replace("{r}", str(r))).font = B
        M.cell(row=r, column=4, value=why).alignment = Alignment(wrap_text=True)
        r += 1
    r += 1
    M.cell(row=r, column=1, value="Board approval").font = B; r += 1
    M.cell(row=r, column=1, value="Approved by the Board of Directors on: ____________   Vote: ___ for / ___ against / ___ abstain   Recused (related party): ____________")
    r += 1
    M.cell(row=r, column=1, value="Clerk/Secretary signature: ____________________")
    for col, w in zip("ABCDE", (62, 14, 30, 70, 10)): M.column_dimensions[col].width = w

    # ---------- In-Kind Log
    K = wb.create_sheet("In-Kind Log")
    K["A1"] = "In-kind contributions log (one row per gift or per month of recurring services)"; K["A1"].font = Font(bold=True, size=13)
    K["A2"] = "Record when received. Fair value = what the organization would otherwise pay an unrelated provider. Acknowledgment letters describe the gift but do NOT state a dollar value."
    kh = ["Date received", "Donor", "Related party?", "Description", "Category", "Program / function", "Quantity or hours", "Unit value / rate", "Fair value", "Valuation method & evidence", "Recognize on books?", "GL account", "Donor restriction", "Acknowledgment sent (date)", "Evidence link (timesheet/invoice/quote)", "Approved by (if related party)"]
    for i, h in enumerate(kh, 1):
        c = K.cell(row=4, column=i, value=h); c.font = WHITE_B; c.fill = HEAD; c.alignment = Alignment(wrap_text=True)
    for rr in range(5, 205):
        K.cell(row=rr, column=9, value=f'=IF(OR(G{rr}="",H{rr}=""),"",G{rr}*H{rr})').number_format = MONEY
        K.cell(row=rr, column=11, value=f'=IF(E{rr}="","",IF(E{rr}="General volunteer time","No — track hours only","Yes"))')
        K.cell(row=rr, column=12, value=f'=IF(E{rr}="","",IFERROR(VLOOKUP(E{rr},{{"Specialized services","4171";"Use of facilities/hosting","4172";"Goods/materials","4173";"General volunteer time","—"}},2,FALSE),""))')
        K.cell(row=rr, column=8).number_format = MONEY
    for i, ex in enumerate(P["inkind_examples"]):
        rr = 5 + i
        date, donor, rel, desc, cat, _, qty, unit, method, func = ex
        for col, v in ((1, date), (2, donor), (3, rel), (4, desc), (5, cat), (6, func), (7, qty), (10, method)):
            K.cell(row=rr, column=col, value=v)
        key = unit.replace("=@", "")
        K.cell(row=rr, column=8, value=f"={ref[key]}").number_format = MONEY
    dv = DataValidation(type="list", formula1='"Specialized services,Use of facilities/hosting,Goods/materials,General volunteer time"', allow_blank=True)
    K.add_data_validation(dv); dv.add("E5:E204")
    dv2 = DataValidation(type="list", formula1='"Program,Management & General,Fundraising"', allow_blank=True)
    K.add_data_validation(dv2); dv2.add("F5:F204")
    K.cell(row=4, column=18, value="Totals").font = B
    K.cell(row=5, column=18, value="Recognized in-kind (fair value)")
    K.cell(row=5, column=19, value='=SUMIFS(I5:I204,K5:K204,"Yes")').number_format = MONEY
    K.cell(row=6, column=18, value="…of which related party")
    K.cell(row=6, column=19, value='=SUMIFS(I5:I204,K5:K204,"Yes",C5:C204,"Yes*")').number_format = MONEY
    for i, w in enumerate([12, 24, 16, 40, 22, 20, 10, 11, 11, 34, 16, 9, 14, 14, 30, 22, 3, 30, 12], 1):
        K.column_dimensions[L(i)].width = w
    K.freeze_panes = "A5"

    # ---------- Volunteer hours
    V = wb.create_sheet("Volunteer Hours")
    V["A1"] = "Volunteer & intern hours (tracked, not recorded as revenue unless the work needs specialized skills the org would otherwise buy)"; V["A1"].font = Font(bold=True, size=13)
    vh = ["Week ending", "Volunteer", "Role", "Program / function", "Hours", "Activity", "Specialized skill the org would otherwise buy? (Y/N)", "Notes"]
    for i, h in enumerate(vh, 1):
        c = V.cell(row=3, column=i, value=h); c.font = WHITE_B; c.fill = HEAD; c.alignment = Alignment(wrap_text=True)
    V["J3"] = "Total hours"; V["J3"].font = B; V["K3"] = "=SUM(E4:E1000)"
    V["J4"] = "Distinct volunteers (990 Part I line 6)"; V["K4"] = '=IFERROR(COUNTA(UNIQUE(FILTER(B4:B1000,B4:B1000<>""))),0)'
    for i, w in enumerate([12, 22, 18, 20, 8, 40, 20, 30, 2, 34, 10], 1): V.column_dimensions[L(i)].width = w
    V.freeze_panes = "A4"

    # ---------- Chart of accounts
    C = wb.create_sheet("Chart of Accounts")
    C["A1"] = "Chart of accounts (small nonprofit) — use with classes: Program / Management & General / Fundraising"; C["A1"].font = Font(bold=True, size=13)
    with open(os.path.join(HERE, "..", "playbook", "finance", "chart-of-accounts.csv")) as fh:
        rows = list(csv.reader(fh))
    for i, rowv in enumerate(rows):
        for j, v in enumerate(rowv):
            c = C.cell(row=3 + i, column=1 + j, value=v)
            if i == 0: c.font = WHITE_B; c.fill = HEAD
    for col, w in zip("ABCDE", (8, 44, 22, 26, 70)): C.column_dimensions[col].width = w
    C.freeze_panes = "A4"

    # ---------- Review notes (HCF only)
    if profile == "hcf":
        Rn = wb.create_sheet("Review Notes")
        Rn["A1"] = "What changed from the July 2026 draft (HCF_Year1_Operating_Budget)"; Rn["A1"].font = Font(bold=True, size=13)
        notes = [
         ("Timing", "The draft spread revenue and spending across Jul–Dec 2026, but HCF had no bank account, so none of it happened. v2 shows $0 cash for Jul–Dec and re-phases activity from Jan 2027, when the account is expected to open."),
         ("Revenue mismatch", "Assumptions said $12,000 gross receipts; the budget tab totalled $11,500. v2 uses one set of inputs feeding every tab."),
         ("Grants before determination", "The draft booked $2,000 of grants in Nov 2026. Most funders need the IRS determination letter. v2 budgets one $2,500 grant in May 2027, after the 1023-EZ is filed (determinations usually take weeks, not months). Replace with confirmed awards only."),
         ("Missing in-kind", "Viv Web Solutions' donated development and hosting showed as '-' with no value. Donated services that need specialized skills must be recorded at fair value as both revenue and expense (ASC 958-605), presented separately (ASU 2020-07). v2 adds them in green, and an In-Kind Log tab."),
         ("Related party", "Viv is owned by the Managing Director. v2 flags all Viv lines and budgets $40 for reimbursing domain registration fees at cost under the revised Viv agreement §6.3 (the old draft held the domains until an unset reimbursement). Approval by disinterested directors, Managing Director recused."),
         ("Missing compliance costs", "Added: late MA annual reports for 2025 and 2026 ($15 each), Articles of Amendment ($15), MA AG initial registration ($100) plus Form PC ($35), now in January because every MA charity must register. The draft had one $18 annual report."),
         ("Missing insurance", "D&O raised to $1,000 (D&O/EPL per the insurance review) and added general liability ($500, before the in-person event) and volunteer/intern accident cover ($150). Placeholders until broker quotes; total stays under the suggested $2,500 premium cap."),
         ("Processing fees & acknowledgments", "Added card processing fees on online gifts and postage/printing for donor acknowledgment letters."),
         ("Functional expenses", "Every line now has a function (Program / Management & General / Fundraising), which Form 990 and funders ask for. Summary shows program share."),
         ("Cash flow", "Added a running cash balance. Early filings and insurance come before outside revenue, so the January seed gift (expected from Agnes) is what keeps cash above zero. The Summary shows the minimum seed needed."),
         ("Contingency", "Changed from a flat $25/month to 10% of cash expenses."),
         ("Chart of accounts", "Trimmed the 80-account list (payroll, depreciation, rent etc. not needed yet) and split in-kind into 4171 services / 4172 facilities & hosting / 4173 goods."),
         ("Still to confirm", "Viv hours and standard rate; insurance quotes; Sleep Awareness Month and Student Sleep Week months; amount of Agnes's seed gift; whether Google Workspace is in HCF's name."),
        ]
        for i, (k, v) in enumerate(notes, start=3):
            Rn.cell(row=i, column=1, value=k).font = B
            c = Rn.cell(row=i, column=2, value=v); c.alignment = Alignment(wrap_text=True, vertical="top")
            Rn.cell(row=i, column=1).alignment = Alignment(vertical="top")
        Rn.column_dimensions["A"].width = 28; Rn.column_dimensions["B"].width = 120

    # ---------- Cover content
    cv["A1"] = P["org"]; cv["A1"].font = Font(bold=True, size=16)
    cv["A2"] = f"{P['fy']} Operating Budget — {P['fy_label']}"; cv["A2"].font = Font(bold=True, size=12)
    cv["A3"] = P["status"]
    lines_cover = [
      ("Summary", "One-page view for the board: revenue, expenses by function, cash, compliance checks, approval line."),
      ("Budget", "Monthly detail. White = cash in/out of the bank account. Green = donated (in-kind) services at fair value."),
      ("Assumptions", "All inputs (yellow). Change these, not the Budget tab."),
      ("In-Kind Log", "Record donated services/goods as received. Feeds year-end books and donor acknowledgments."),
      ("Volunteer Hours", "Track volunteer and intern time (for grant reports and Form 990)."),
      ("Chart of Accounts", "Accounts to set up in the bookkeeping system."),
    ] + ([("Review Notes", "What changed from the July 2026 draft and what is still to confirm.")] if profile == "hcf" else [])
    for i, (t, d) in enumerate(lines_cover, start=5):
        cv.cell(row=i, column=1, value=t).font = B; cv.cell(row=i, column=2, value=d)
    cv.column_dimensions["A"].width = 20; cv.column_dimensions["B"].width = 110
    cv.cell(row=5 + len(lines_cover) + 1, column=1, value="Not legal or tax advice. Have a CPA review the in-kind valuation and related-party treatment.").font = Font(italic=True)
    order = ["Cover", "Summary", "Budget", "Assumptions", "In-Kind Log", "Volunteer Hours", "Chart of Accounts", "Review Notes"]
    wb._sheets.sort(key=lambda ws: order.index(ws.title))
    wb.active = 0
    wb.save(out)
    print("wrote", out)


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--profile", default="template", choices=PROFILES)
    ap.add_argument("--out", required=True)
    a = ap.parse_args()
    build(a.profile, a.out)
