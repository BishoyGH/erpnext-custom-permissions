"""Turns plans.yml into permission rows. No Frappe import, so CI and the site share it.
`site` provides: exists(doctype, name), meta(doctype), ref_doctype(report)."""
import os
import yaml

def load():
    with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "plans.yml")) as f:
        return yaml.safe_load(f)

def link_fields(site, doctype, seen=None):
    seen = set() if seen is None else seen
    if doctype in seen:
        return
    seen.add(doctype)
    for f in site.meta(doctype).fields:
        if f.fieldtype == "Link":
            yield f, doctype
        elif f.fieldtype in ("Table", "Table MultiSelect"):
            yield from link_fields(site, f.options, seen)

def full_access(meta):
    p = ["read", "write", "create"]
    if not meta.issingle:
        p += ["delete", "report", "export", "print", "email", "share"]
    if meta.is_submittable:
        p += ["submit", "cancel", "amend"]
    return p

def resolve(site, config):
    """Returns (rows, missing). Each row is what one plan adds on top of the lower ones."""
    plans = list(config["plans"])
    sold_in = {d: i for i, p in enumerate(plans) for d in config["plans"][p]["doctypes"]}
    not_sold, never = set(config["not_sold"]), set(config["never_grant"])
    rows, missing, have, sources = [], [], set(), []

    def add(plan, kind, name, access, why):
        rows.append({"plan": plan, "type": kind, "name": name, "access": access, "why": why})

    for i, plan in enumerate(plans):
        cfg = config["plans"][plan]
        for dt in cfg["doctypes"]:
            if site.exists("DocType", dt):
                add(plan, "DocType", dt, full_access(site.meta(dt)), "In plan")
                have.add(dt)
                sources.append(dt)
            else:
                missing.append(f"DocType: {dt}")
        needed = {}
        for dt in cfg["lookups"]:
            if dt not in have and site.exists("DocType", dt):
                needed[dt] = ["Listed lookup"]
        for source in sources:  # includes lower plans: a skipped link opens once its target is sold
            for f, parent in link_fields(site, source):
                target = f.options
                if target in have or target in never or not site.exists("DocType", target):
                    continue
                meta = site.meta(target)
                if meta.istable or meta.issingle:
                    continue
                if not f.reqd and (f.hidden or f.read_only or target in not_sold or sold_in.get(target, i) > i):
                    continue
                why = f"{'Required' if f.reqd else 'Optional'} link: {parent}.{f.fieldname}"
                if why not in needed.setdefault(target, []):
                    needed[target].append(why)
        for dt, why in sorted(needed.items()):
            add(plan, "DocType", dt, ["select", "read"], "; ".join(why[:3]))
            have.add(dt)
        for report in cfg["reports"]:
            if site.exists("Report", report):
                add(plan, "Report", report, ["view"], "In plan")
                add(plan, "DocType", site.ref_doctype(report), ["read", "report"], f"Needed by report: {report}")
            else:
                missing.append(f"Report: {report}")
        for page in cfg["pages"]:
            if site.exists("Page", page):
                add(plan, "Page", page, ["view"], "In plan")
            else:
                missing.append(f"Page: {page}")
    return rows, missing
