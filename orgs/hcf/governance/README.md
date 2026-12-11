# HCF governance package (draft, December 2026)

Everything the board needs to adopt in one signing round: By-laws, Articles of Amendment, five policies, and the omnibus written consent that adopts them and fixes the board, officers and filings. **Nothing here is adopted yet.** Not legal advice: have counsel review, especially the items under "Questions for counsel".

## Files

| File | What it is | Source |
|---|---|---|
| [`written-consent.md`](written-consent.md) | Omnibus consent in two parts (Part 1: people on the Articles seat the board; Part 2: new board acts) | hand-written |
| [`bylaws.md`](bylaws.md) | Revised By-laws (Exhibit A) | rendered from `playbook/templates/bylaws.md` |
| [`articles-of-amendment-501c3.md`](articles-of-amendment-501c3.md) | 501(c)(3) purpose, no-members and dissolution amendment (Exhibit G) | rendered |
| [`conflict-of-interest-policy.md`](conflict-of-interest-policy.md) | IRS-sample-based COI policy + Schedule 1 (Kalman / Viv) + annual statement (Exhibit B) | rendered |
| [`whistleblower-policy.md`](whistleblower-policy.md) | Exhibit C | rendered |
| [`document-retention-policy.md`](document-retention-policy.md) | Exhibit D | rendered |
| [`gift-acceptance-policy.md`](gift-acceptance-policy.md) | Exhibit E, incl. in-kind and related-party gifts | rendered |
| [`expense-reimbursement-policy.md`](expense-reimbursement-policy.md) | Exhibit F: accountable plan + spending limits | rendered |
| [`vars.yaml`](vars.yaml) | HCF values for the rendered files | edit, then `python3 scripts/render_governance.py orgs/hcf` |

## What changed from the January 2025 draft By-laws

1. Exact legal name "Health Culture Foundation Inc."; street address taken out of the By-laws.
2. Copied climate language ("environmental science, climate policy, renewable energy") replaced with HCF-relevant skills.
3. Directors: 3–10 seats, **4 now**, two classes, **2-year staggered terms** (Class A ends April 2027, Class B April 2028), **holdover until a successor is elected**, **no term limits** (9-year cap removed).
4. Automatic resignation after 2 missed meetings replaced by an optional board vote after 3 unexcused absences (matters for a director abroad).
5. Five mandatory standing committees made optional.
6. Vice-President made optional; President cannot also be Clerk or Treasurer.
7. "Executive Director … ex officio Director" replaced with a Managing/Executive Director who is **not** a director, can be a volunteer, and leaves the room on his own matters.
8. Fiscal year contradiction fixed (draft said both June 30 and December 31): **June 30**.
9. "Restated" wording removed; adoption date of March 26, 2024 (before incorporation) replaced; ratification of all acts since January 24, 2025 added.
10. Added: 501(c)(3) limitation and dissolution language, electronic/e-mail written consent, minimum three meetings a year, no loans to insiders, public-disclosure duty, Clerk duty to keep state filings current, 7-day notice for By-law amendments.

## Signing order

1. **Kalman** settles the open decisions below and updates `vars.yaml` / `written-consent.md`.
2. Counsel review (at least the Articles of Amendment and the two-part consent).
3. **Part 1** signed by Agnes, Roxana and Balint (e-signature is fine; Roxana can sign from Hungary).
4. **Part 2** signed by all four directors. Kalman signs only the COI disclosure (Exhibit J), not the consent.
5. Clerk files signed copies in Drive (Legal / nonprofit) and everyone signs the annual COI statement.
6. File: 2025 + 2026 annual reports → certificate of change → Articles of Amendment → Form 1023-EZ (**by April 24, 2027**).

## Open decisions (for Kalman / the board)

| # | Decision | Where it lands | Proposed |
|---|---|---|---|
| 1 | Does Roxana stay as a director? | Consent 1.4/1.5 | Either works. If she stays, Class A with Jon. If not, Adam Weinberg (or another candidate) takes the seat and she signs Part 1 including her resignation. |
| 2 | Treasurer: Balint (needs his OK) or Roxana | Consent 2.1, policies | Balint, since the bank and signing need someone in the US. |
| 3 | Jon's full legal name | Consent, Articles of Amendment | — |
| 4 | Is any director a Family Member of Kalman or connected to Viv? | Consent 2.5, COI Schedule 1 | Disclose now; that director abstains from 2.2 and 2.6–2.9. |
| 5 | Viv's exact legal name, and a fair-value estimate of its in-kind services per year | COI Schedule 1, consent 2.6 | — |
| 6 | Bank, accounting system, insurance premium cap | Consent 2.11–2.13 | — |
| 7 | Spending limits ($500 / $2,500), large-gift threshold ($5,000), pre-approval ($100), meal cap ($75) | `vars.yaml` | Sized to the $11.5k FY27 budget; change if they feel wrong. |
| 8 | Keep Agnes as resident agent at her home address, or use a registered-agent service | Consent 2.14 | Home address is public record; a service costs roughly $100–300/yr. |
| 9 | Anonymous whistleblower channel | Whistleblower policy | A Google Form in HCF's Workspace sent to the President and one other director. |

## Questions for counsel

1. Articles Art. III says HCF has "one class of members", but no members were ever admitted. Can the directors adopt the amendment (two-thirds of directors, "no members")? Is any members' vote or ratification needed first?
2. Who are the "directors then in office" today: only Roxana (the sole director on the state record), or everyone named on the Articles? Part 1 is written to be signed by all three named people to cover both readings.
3. Is the dissolution clause needed in Massachusetts, or does state law satisfy it? (It is included either way.)
4. Confirm the director-exculpation paragraph (d) of the Articles of Amendment, or drop it.
5. Missed annual reports for 2025 and 2026: any revival or penalty steps before filing the amendment?
6. Form 990-N for FY2025 and FY2026 before determination: file or not (CPA question).
