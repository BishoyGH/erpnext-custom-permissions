# erpnext-custom-permissions

Generates Excel files that import DocType, report and page permissions for four cumulative plans
(Essential, Advanced, Corporate, Premium) into ERPNext. No financial data is stored here.

## 1. Generate the files

1. In `.github/workflows/excel.yml`, set `OPTIONAL_APPS` to the optional apps your site has
   (`hrms`, `crm`, both, or `""`).
2. GitHub: **Actions** > **Build import files** > latest run > **Artifacts**, then download
   `erpnext-permissions-version-15` or `-version-16`, matching your site. Do not mix them.

| In the download | Content |
|---|---|
| `import/1_role.xlsx` | The four roles |
| `import/2_custom_docperm.xlsx` | DocType permissions |
| `import/3_custom_role.xlsx` | Report and page access |
| `import/4_role_profile.xlsx` | Role profiles |
| `import/5_module_profile.xlsx` | Module profiles |
| `permissions.xlsx` | For review only, not imported: who gets what and why |

## 2. Import into your site

Use a fresh site, or one where permissions were never customised. Try on staging first.

> `2_custom_docperm.xlsx` also contains the standard permissions, because custom permissions
> replace them for a DocType. On a customised site this can restore access you had removed.

1. Back up: `bench --site SITE backup`
2. On the server, clone this repo to `~/erpnext-custom-permissions` and put the downloaded
   `import` folder at `~/import`.
3. From the bench folder: `bench --site SITE console`
4. In the console:

       import sys, os
       sys.path.insert(0, os.path.expanduser("~/erpnext-custom-permissions"))
       import import_to_site
       import_to_site.run("~/import")

Each line should read like `4 of 4 Role records created`. The script stops at the first short count,
and does nothing if the plan roles already exist.

Why a script: the web Data Import refuses Role Profile and Module Profile, and
`bench data-import` cannot read `.xlsx`.

## 3. Assign users

On each User set **Role Profile** (version 16: **Role Profiles**, add one) and **Module Profile**
to their `Plan ...`.
Do not add standard roles such as Accounts User or System Manager.

## Changing a plan

Edit `plans.yml` and push. Importing does not update an existing setup: restore to a state
without the plan permissions, or make the change by hand in Role Permissions Manager.

## Limits

- Dependencies come from link fields, plus entries under `lookups` for checks made in code.
- The files are built from the app sources, so your custom fields and apps are not included.
- Roles cannot enforce user, storage or transaction limits.

## Run locally

`pip install pyyaml openpyxl`, clone the apps into one folder, then `python build_excel.py THAT_FOLDER`.
