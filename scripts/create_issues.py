#!/usr/bin/env python3
"""Create labels, milestones and issues from an org's issues.yaml. Idempotent by title.

Usage: python3 scripts/create_issues.py orgs/hcf/issues.yaml --repo OWNER/REPO
Needs: gh CLI authenticated, PyYAML (pip install pyyaml).
"""
import argparse, json, subprocess, sys
import yaml

COLORS = {"ws": "1d76db", "needs": "d93f0b", "priority": "b60205"}

def gh(*args, data=None):
    cmd = ["gh", "api", *args]
    if data is not None:
        cmd += ["--input", "-"]
    r = subprocess.run(cmd, input=json.dumps(data) if data is not None else None,
                       capture_output=True, text=True)
    if r.returncode != 0:
        raise RuntimeError(r.stderr or r.stdout)
    return json.loads(r.stdout) if r.stdout.strip() else None

def paged(path):
    out, page = [], 1
    while True:
        sep = "&" if "?" in path else "?"
        batch = gh(f"{path}{sep}per_page=100&page={page}")
        out += batch
        if len(batch) < 100:
            return out
        page += 1

def main():
    p = argparse.ArgumentParser()
    p.add_argument("file"); p.add_argument("--repo", required=True)
    a = p.parse_args()
    spec = yaml.safe_load(open(a.file))
    base = f"repos/{a.repo}"

    labels = {l["name"] for l in paged(f"{base}/labels")}
    wanted = {l for i in spec["issues"] for l in i.get("labels", [])} | {f"org:{spec['org']}"}
    for name in sorted(wanted - labels):
        gh("-X", "POST", f"{base}/labels",
           data={"name": name, "color": COLORS.get(name.split(":")[0], "c5def5")})
        print("label", name)

    ms = {m["title"]: m["number"] for m in paged(f"{base}/milestones?state=all")}
    for m in spec.get("milestones", []):
        if m["title"] not in ms:
            d = {"title": m["title"]}
            if m.get("due_on"):
                d["due_on"] = m["due_on"] + "T23:59:59Z"
            ms[m["title"]] = gh("-X", "POST", f"{base}/milestones", data=d)["number"]
            print("milestone", m["title"])

    existing = {i["title"] for i in paged(f"{base}/issues?state=all") if "pull_request" not in i}
    for i in spec["issues"]:
        if i["title"] in existing:
            continue
        d = {"title": i["title"], "body": i.get("body", ""),
             "labels": i.get("labels", []) + [f"org:{spec['org']}"]}
        if i.get("milestone"):
            d["milestone"] = ms[i["milestone"]]
        n = gh("-X", "POST", f"{base}/issues", data=d)["number"]
        print(f"#{n} {i['title']}")

if __name__ == "__main__":
    sys.exit(main())
