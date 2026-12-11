# Recurring compliance calendar (generic)

FYE = fiscal year end. Dates below are for a US 501(c)(3); state rows are Massachusetts examples — swap for your state.

| When | What | Who files | Notes |
|---|---|---|---|
| Within 27 months of formation | IRS Form 1023 / 1023-EZ | Officer | Filing within 27 months makes exemption retroactive to formation date. |
| 15th day of 5th month after FYE | IRS Form 990-N / 990-EZ / 990 | Treasurer | 990-N if gross receipts normally ≤ $50k. 6-month extension (Form 8868) not available for 990-N. Three missed years = automatic revocation. |
| Once, on organizing in MA | MA AG initial charity registration | Treasurer | $100 + Schedule A-2 ($50) before first FYE, or + Form PC fee after. Guide: `playbook/filings/ma-ag-registration.md` |
| 15th day of 5th month after FYE | MA AG Form PC (annual) | Treasurer | Fee tiered by revenue ($35 under $100k). Attach 990 if gross support ≥ $25k. Two officers sign. |
| Nov 1 every year | MA Secretary of the Commonwealth annual report (Ch. 180) | Clerk (signed by an officer) | $15 + ~$3.50 online. Two missed years → default notice → charter revocation after 90 days. Guide: `playbook/filings/ma-annual-report.md` |
| After IRS determination | MA DOR sales tax exemption (ST-2) | Treasurer | MassTaxConnect; valid 10 years. Guide: `playbook/filings/ma-dor.md` |
| Within 30 days of change | Certificate of Change of Directors/Officers (MA SOC) | Clerk | Whenever officers/directors change. |
| Annually (first board meeting of FY) | Board approves budget; COI disclosures signed; officers elected/confirmed | Board / Secretary | |
| Quarterly | Board meeting + minutes; financials to board | Secretary / Treasurer | Funders often ask for last 3 meetings' minutes. |
| Monthly | Bank reconciliation; bookkeeping close | Treasurer / bookkeeper | |
| Annually | Insurance renewals (D&O, general liability) | Treasurer | |
| Annually | Domain, website, software renewals | Ops | |
| Jan 31 | 1099-NEC to contractors paid ≥ $600 (threshold rises to $2,000 for payments after 2025 — confirm) | Treasurer | |
| Whenever gifts ≥ $250 received | Written acknowledgment to donor | Development | Required for donor's deduction. |

To get these into a calendar app, list an org's dated deadlines in `orgs/<org>/deadlines.yaml` and run `python3 scripts/make_ics.py orgs/<org>/deadlines.yaml -o orgs/<org>/compliance.ics`, then import the `.ics` file (Google Calendar: Settings > Import & export).
