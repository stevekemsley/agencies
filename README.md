# Outside agencies - Gloucestershire

A guide for staff to outside agencies that support children and families in Gloucestershire.

| File | What it is |
|---|---|
| `Outside agencies - Gloucestershire.docx` | The guide: triage steps, "what's the need?", one card per service, a page for families. Opens as a Google Doc on Drive. |
| `Outside agencies - Gloucestershire.xlsx` | The same list as a spreadsheet you can filter by need, group, level or "families can contact". Opens as a Google Sheet on Drive. |
| `_build/agencies.yaml` | **The master list.** Both files are built from it. |
| `_build/build.py` | The build script. |
| `_build/changelog.md` | What changed at each update. |

## Setting up after cloning

The Python environment isn't in the repository. Create it once, from this folder:

```powershell
python -m venv _build\.venv
_build\.venv\Scripts\python.exe -m pip install python-docx openpyxl pyyaml
```

The `update-agencies` instructions for Claude are in `.claude/skills/update-agencies/SKILL.md`.

## To update

Ask Claude to **"update the agencies list"** (the `update-agencies` skill). It re-checks every entry
on the official websites, updates the master list, rebuilds both files and tells you what changed.

To rebuild by hand after editing the master list (run from this folder):

```powershell
_build\.venv\Scripts\python.exe _build\build.py
```

Don't edit the Word document or the spreadsheet directly: they are rebuilt from the master list.

## Still to fill in by the school

- The names on the front page (DSL, deputy DSLs, SENCo, mental health lead).
- Whether the school holds foodbank vouchers and has a Young Minds Matter team.
