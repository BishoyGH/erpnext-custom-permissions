"""Imports the five Excel files in order, using Frappe's Data Import. See README.md.

Frappe's web Data Import refuses Role Profile and Module Profile, and version 15's
`bench data-import` cannot read .xlsx, hence this script.
"""
import os
import frappe
from openpyxl import load_workbook
from frappe.core.doctype.data_import import importer

FILES = [("1_role", "Role"), ("2_custom_docperm", "Custom DocPerm"), ("3_custom_role", "Custom Role"),
         ("4_role_profile", "Role Profile"), ("5_module_profile", "Module Profile")]

def documents(path):
    """A row with only the child column filled belongs to the record above it."""
    rows = list(load_workbook(path).active.iter_rows(values_only=True))
    multi = any("." in str(h) for h in rows[0])
    return sum(1 for r in rows[1:] if not multi or any(v is not None for v in r[:-1]))

def run(folder):
    folder = os.path.abspath(os.path.expanduser(folder))
    if frappe.db.exists("Role", "Plan Essential"):
        print("Plan roles already exist: nothing imported. Importing twice would duplicate permission rows.")
        return

    def read_file(self, path):  # read bytes, not text, so .xlsx works
        with open(path, "rb") as f:
            return f.read(), "xlsx"

    original = importer.ImportFile.read_file
    importer.ImportFile.read_file = read_file
    try:
        for name, doctype in FILES:
            before = frappe.db.count(doctype)
            data_import = frappe.new_doc("Data Import")
            data_import.import_type = "Insert New Records"
            # a unique name, or the importer takes earlier files' log rows for this one's
            data_import.name = f"plan-{name}-{frappe.generate_hash(length=8)}"
            importer.Importer(doctype, data_import=data_import, file_path=f"{folder}/{name}.xlsx",
                              console=True).import_data()
            frappe.db.commit()
            created = frappe.db.count(doctype) - before
            expected = documents(f"{folder}/{name}.xlsx")
            print(f"\n{name}: {created} of {expected} {doctype} records created")
            if created != expected:
                print("Stopped. Restore your backup, fix the errors listed above, and run again.")
                return
    finally:
        importer.ImportFile.read_file = original
        frappe.clear_cache()
