#!/usr/bin/env python3
"""Build an .ics calendar from an org's deadlines.yaml so deadlines can be imported into Google Calendar.

Usage: python3 scripts/make_ics.py orgs/hcf/deadlines.yaml -o orgs/hcf/compliance.ics
deadlines.yaml format:
  org: hcf
  name: Health Culture Foundation
  deadlines:
    - date: 2027-04-24          # all-day event
      title: "File Form 1023-EZ"
      details: "..."
      remind_days: [30, 7]      # optional alarms
      yearly: true              # optional, repeats every year
"""
import argparse, datetime as dt, hashlib
import yaml

def esc(s):
    return str(s).replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,").replace("\n", "\\n")

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("yaml_path")
    ap.add_argument("-o", "--out", required=True)
    a = ap.parse_args()
    data = yaml.safe_load(open(a.yaml_path))
    org = data.get("org", "org")
    stamp = dt.datetime.now(dt.timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    out = ["BEGIN:VCALENDAR", "VERSION:2.0", f"PRODID:-//ngo-ops//{org}//EN",
           f"X-WR-CALNAME:{esc(data.get('name', org))} compliance", "CALSCALE:GREGORIAN"]
    for d in data["deadlines"]:
        day = d["date"] if isinstance(d["date"], dt.date) else dt.date.fromisoformat(str(d["date"]))
        uid = hashlib.sha1(f"{org}|{day}|{d['title']}".encode()).hexdigest()[:16]
        out += ["BEGIN:VEVENT", f"UID:{uid}@ngo-ops", f"DTSTAMP:{stamp}",
                f"DTSTART;VALUE=DATE:{day:%Y%m%d}",
                f"DTEND;VALUE=DATE:{day + dt.timedelta(days=1):%Y%m%d}",
                f"SUMMARY:{esc(d['title'])}"]
        if d.get("details"):
            out.append(f"DESCRIPTION:{esc(d['details'])}")
        if d.get("yearly"):
            out.append("RRULE:FREQ=YEARLY")
        for n in d.get("remind_days", []):
            out += ["BEGIN:VALARM", "ACTION:DISPLAY", f"DESCRIPTION:{esc(d['title'])}",
                    f"TRIGGER:-P{int(n)}D", "END:VALARM"]
        out.append("END:VEVENT")
    out.append("END:VCALENDAR")
    with open(a.out, "w", newline="") as f:
        f.write("\r\n".join(out) + "\r\n")
    print(f"wrote {len(data['deadlines'])} events to {a.out}")

if __name__ == "__main__":
    main()
