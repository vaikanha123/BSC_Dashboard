"""build_workhub_public.py -- the public, business-only WorkHub page (workhub.html at the repo root).

Same layout as Vaibhav's private WorkHub (followups/workhub.py) but with public=True: sales MTD vs target,
regions, stores behind / leading, NPS and fit, Project Elevate. It never reads the private follow-up state or
feed (emails, Slack, calendar, automations), because this repo and its GitHub Pages site are public.

The page only changes when the data does (no time-of-day stamp), so rebuilding it every hour does not create
empty commits.

Usage (repo root):  python scripts/build_workhub_public.py [--out workhub.html]
"""
import argparse
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "followups"))
import workhub  # noqa: E402


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default=os.path.join(ROOT, "workhub.html"))
    args = ap.parse_args()
    page = workhub.render({"items": {}}, None, ROOT, public=True)
    old = open(args.out, encoding="utf-8").read() if os.path.exists(args.out) else None
    if page == old:
        print("workhub.html unchanged")
        return
    with open(args.out, "w", encoding="utf-8") as f:
        f.write(page)
    print(f"wrote {args.out}")


if __name__ == "__main__":
    main()
