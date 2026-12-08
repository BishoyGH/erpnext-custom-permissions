"""Builds the Data Import files (dist/import/) and a review workbook (dist/permissions.xlsx).
    python build_excel.py SOURCE_DIR
"""
import glob, json, os, sys
from types import SimpleNamespace
from openpyxl import Workbook
from openpyxl.styles import Font
from resolve import load, resolve

class Meta(SimpleNamespace):
    def __getattr__(self, key):
        return 0

class Source:
    def __init__(self, root):
        self.docs = {}
        for path in glob.glob(f"{root}/*/**/*.json", recursive=True):
            parts = path.split("/")
            if len(parts) > 3 and parts[-3] in ("doctype", "report", "page"):
                with open(path) as f:
                    d = json.load(f)
                if isinstance(d, dict) and d.get("doctype") in ("DocType", "Report", "Page"):
                    self.docs[d["doctype"], d["name"]] = d

    def exists(self, doctype, name):
        return (doctype, name) in self.docs

    def meta(self, name):
        d = self.docs["DocType", name]
        return Meta(fields=[Meta(**f) for f in d.get("fields", [])],
                    **{k: d.get(k, 0) for k in ("istable", "issingle", "is_submittable")})

    def ref_doctype(self, report):
        return self.docs["Report", report]["ref_doctype"]

PTYPES = ["select", "read", "write", "create", "delete", "submit", "cancel", "amend",
          "report", "export", "import", "share", "print", "email"]

def save(path, header, rows):
    """One plain sheet, field names as headers: the layout Data Import expects."""
    wb = Workbook()
    wb.active.append(header)
    for row in rows:
        wb.active.append(row)
    wb.save(path)

def child_rows(parents):
    """[(parent values, child values)] to rows; parent columns stay blank after the first row."""
    for parent, children in parents:
        for i, child in enumerate(children):
            yield (parent if i == 0 else [None] * len(parent)) + [child]

def permission_types(source):
    """version-16 added "mask"; take it only where Custom DocPerm has the column."""
    fields = {f.fieldname for f in source.meta("Custom DocPerm").fields}
    return [t for t in PTYPES + ["mask"] if t in fields]

def docperm_rows(source, rows):
    """Custom DocPerm REPLACES a doctype's standard permissions, so those are copied in too."""
    grants = {}
    for r in rows:
        if r["type"] == "DocType":
            grants.setdefault(r["name"], {}).setdefault(f"Plan {r['plan']}", set()).update(r["access"])
    ptypes = permission_types(source)
    out = []
    for doctype, roles in sorted(grants.items()):
        for p in source.docs["DocType", doctype].get("permissions", []):
            out.append([doctype, p["role"], p.get("permlevel", 0), p.get("if_owner", 0)]
                       + [int(p.get(t, 0)) for t in ptypes])
        for role, access in sorted(roles.items()):
            out.append([doctype, role, 0, 0] + [int(t in access) for t in ptypes])
    return out

def custom_role_docs(source, rows):
    """Reports and pages. Skips those with no standard roles: adding one would lock everyone else out."""
    wanted = {}
    for r in rows:
        if r["type"] in ("Report", "Page"):
            wanted.setdefault((r["type"], r["name"]), []).append(f"Plan {r['plan']}")
    for (kind, name), roles in sorted(wanted.items()):
        standard = [x["role"] for x in source.docs[kind, name].get("roles", [])]
        if standard:
            ref = source.ref_doctype(name) if kind == "Report" else None
            parent = [name if kind == "Report" else None, name if kind == "Page" else None, ref]
            yield parent, list(dict.fromkeys(standard + roles))

def modules(root):
    found = []
    for path in sorted(glob.glob(f"{root}/*/*/modules.txt")):
        with open(path) as f:
            found += [line.strip() for line in f if line.strip()]
    return found

def import_files(root, source, config, rows, out):
    os.makedirs(out, exist_ok=True)
    plans = list(config["plans"])
    names = [f"Plan {p}" for p in plans]
    save(f"{out}/1_role.xlsx", ["role_name", "desk_access"], [[n, 1] for n in names])
    save(f"{out}/2_custom_docperm.xlsx", ["parent", "role", "permlevel", "if_owner"] + permission_types(source),
         docperm_rows(source, rows))
    save(f"{out}/3_custom_role.xlsx", ["report", "page", "ref_doctype", "roles.role"],
         child_rows(custom_role_docs(source, rows)))
    save(f"{out}/4_role_profile.xlsx", ["role_profile", "roles.role"],
         child_rows(([n], names[: i + 1]) for i, n in enumerate(names)))
    all_modules = modules(root)
    blocked = []
    for i, name in enumerate(names):
        shown = {m for p in plans[: i + 1] for m in config["plans"][p]["modules"]}
        blocked.append(([name], [m for m in all_modules if m not in shown]))
    save(f"{out}/5_module_profile.xlsx", ["module_profile_name", "block_modules.module"], child_rows(blocked))

def sheet(wb, title, header, rows):
    ws = wb.create_sheet(title)
    ws.append(header)
    for row in rows:
        ws.append(row)
    for cell in ws[1]:
        cell.font = Font(bold=True)
    ws.freeze_panes = "B2"
    ws.auto_filter.ref = ws.dimensions
    for col in ws.columns:
        ws.column_dimensions[col[0].column_letter].width = min(max(len(str(c.value or "")) for c in col) + 2, 80)

def main(root):
    config = load()
    plans = list(config["plans"])
    source = Source(root)
    rows, missing = resolve(source, config)
    import_files(root, source, config, rows, "dist/import")
    wb = Workbook()
    wb.remove(wb.active)
    for kind in ("DocType", "Report", "Page"):
        matrix = {}
        for r in rows:
            if r["type"] != kind:
                continue
            # a plan's role stays with every higher plan
            for plan in plans[plans.index(r["plan"]):]:
                matrix.setdefault(r["name"], {}).setdefault(plan, set()).update(r["access"])
        level = lambda a: "" if not a else "Full" if "write" in a else "Yes" if "view" in a else "Read"
        sheet(wb, f"{kind}s", [kind] + plans,
              [[name] + [level(v.get(p)) for p in plans] for name, v in sorted(matrix.items())])
    sheet(wb, "Why", ["Name", "Type", "Added in plan", "Access", "Reason"],
          [[r["name"], r["type"], r["plan"], ", ".join(r["access"]), r["why"]] for r in rows])
    sheet(wb, "Not found", ["Item"], [[m] for m in missing])
    wb.save("dist/permissions.xlsx")
    print(f"dist/: {len(rows)} rows, not found: {missing}")

if __name__ == "__main__":
    main(sys.argv[1].rstrip("/"))
