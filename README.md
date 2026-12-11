# ngo-ops

Reusable operating system for small US 501(c)(3) nonprofits: checklists, templates, a compliance calendar, and a simple way to turn checklists into GitHub issues so the work can be tracked and checked off.

The first organization run through it is **Health Culture Foundation Inc. (HCF)** — see [`orgs/hcf/`](orgs/hcf/).

## Layout

| Path | What it is |
|---|---|
| `playbook/checklists/` | Generic, reusable checklists by workstream (formation, IRS exemption, state compliance, governance, policies, finance, insurance, contracts, fundraising, people, records, impact reporting). |
| `playbook/templates/` | Fill-in-the-blank documents: board agenda, minutes, written consent, COI policy, whistleblower, document retention, gift acceptance, board impact deck outline. |
| `playbook/templates/agreements/` | Volunteer (+ intern addendum), contractor, partner MOU, in-kind services, related-party approval. |
| `playbook/insurance/` | Insurance guide: coverages, typical costs, policy checklist, what applications ask. |
| `playbook/compliance-calendar.md` | Recurring federal/state deadlines, expressed relative to fiscal year end. |
| `playbook/filings/` | Step-by-step filing guides: MA annual report, Form 1023-EZ, MA AG registration / Form PC, IRS 990 series, MA DOR. |
| `orgs/<org>/` | One folder per nonprofit: status map (done vs missing), its own calendar, workstreams, source-document index, and `issues.yaml` (the trackable checklist). |
| `scripts/make_ics.py` | Turns an org's `deadlines.yaml` into an `.ics` file for Google Calendar / Outlook. |
| `scripts/create_issues.py` | Creates labels + GitHub issues from an org's `issues.yaml`. Idempotent (skips titles that already exist). |

## How to onboard a new nonprofit

1. Copy `orgs/_template/` to `orgs/<short-name>/`.
2. Walk each file in `playbook/checklists/` and mark items `[x]` done, `[ ]` open, or `[~]` needs verification, with a link to evidence.
3. Write the open items into `orgs/<short-name>/issues.yaml`.
4. Run `python3 scripts/create_issues.py orgs/<short-name>/issues.yaml --repo OWNER/ngo-ops`.
5. Put the dated deadlines into the org's `compliance-calendar.md` (and a shared calendar).

## Status conventions

- `[x]` done, with evidence link
- `[~]` reported done but not verified against an official record
- `[ ]` open
- **Needs signature / decision / filing** are labels on issues so the person who must act can filter for them.

> Not legal or tax advice. Items marked *confirm with counsel/CPA* should be checked by a professional.
