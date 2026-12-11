#!/usr/bin/env python3
"""Render governance templates for one org.

Fills {{KEY}} placeholders in playbook/templates/<name>.md with values from
orgs/<org>/governance/vars.yaml and writes orgs/<org>/governance/<name>.md.
Placeholders with no value are left visible so gaps are obvious.

Usage: python3 scripts/render_governance.py orgs/hcf [--only bylaws,whistleblower-policy]
Needs: PyYAML.
"""
import argparse, pathlib, re, sys
import yaml

ROOT = pathlib.Path(__file__).resolve().parent.parent
TEMPLATES = ROOT / "playbook" / "templates"


def strip_template_note(text):
    # Drop the leading "> **Template...**" blockquote meant for template users.
    lines = text.splitlines(keepends=True)
    out, i = [], 0
    while i < len(lines):
        if lines[i].startswith("> **Template"):
            while i < len(lines) and lines[i].startswith(">"):
                i += 1
            while i < len(lines) and not lines[i].strip():
                i += 1  # drop blank lines after the note
            continue
        out.append(lines[i])
        i += 1
    return "".join(out)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("org_dir")
    ap.add_argument("--only", default="")
    a = ap.parse_args()
    org = (ROOT / a.org_dir).resolve()
    cfg = yaml.safe_load((org / "governance" / "vars.yaml").read_text())
    values = {k: str(v).rstrip("\n") for k, v in (cfg.get("vars") or {}).items()}
    names = cfg.get("render") or []
    if a.only:
        names = [n for n in names if n in a.only.split(",")]
    missing_all = set()
    for name in names:
        text = (TEMPLATES / f"{name}.md").read_text()
        text = strip_template_note(text)
        header = cfg.get("header", "").format(template=name)
        out = re.sub(r"\{\{(\w+)\}\}",
                     lambda m: values.get(m.group(1), m.group(0)), text)
        missing = set(re.findall(r"\{\{(\w+)\}\}", out))
        missing_all |= missing
        (org / "governance" / f"{name}.md").write_text(header.rstrip("\n") + "\n\n" + out)
        print(f"wrote governance/{name}.md" + (f"  (unfilled: {', '.join(sorted(missing))})" if missing else ""))
    return 0


if __name__ == "__main__":
    sys.exit(main())
