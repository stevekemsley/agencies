"""Build the outside agencies guide (Word) and list (Excel) from agencies.yaml.

    _build\\.venv\\Scripts\\python.exe _build\\build.py          check and build
    _build\\.venv\\Scripts\\python.exe _build\\build.py --check  check only

Output goes in the folder above _build.
"""
from __future__ import annotations

import datetime as dt
import re
import sys
from pathlib import Path

import yaml
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

HERE = Path(__file__).resolve().parent
OUT = HERE.parent
DATA = HERE / "agencies.yaml"
DOCX = OUT / "Outside agencies - Gloucestershire.docx"
XLSX = OUT / "Outside agencies - Gloucestershire.xlsx"

STATUSES = {"checked", "search", "conflict"}
REFER = {"school": "School", "family": "Family", "child": "Child", "gp": "GP", "professional": "Other professionals"}
STATUS_TEXT = {
    "checked": "Checked on the official page",
    "search": "From search results - not read on the page",
    "conflict": "Sources disagree - check before use",
}
COLOURS = {  # hex without #
    "navy": "1F3864", "red": "C00000", "amber": "BF8F00", "green": "38761D",
    "red_bg": "F8D7D7", "amber_bg": "FFF2CC", "green_bg": "E2F0D9",
    "head_bg": "DCE6F2", "label_bg": "F2F2F2",
}
STATUS_BG = {"checked": "E2F0D9", "search": "F2F2F2", "conflict": "FFF2CC"}
LEVEL_NAMES = {1: "Universal", 2: "Additional", 3: "Intensive", 4: "Specialist"}


# ------------------------------------------------------------------ data
def load() -> dict:
    with DATA.open(encoding="utf-8") as f:
        return yaml.safe_load(f)


def check(data: dict) -> list[str]:
    problems: list[str] = []
    groups = {g["id"] for g in data["groups"]}
    ids: set[str] = set()
    for a in data["agencies"]:
        where = a.get("id", "?")
        for key in ("id", "name", "group", "level", "what", "ages", "refer", "lead", "how", "status", "checked", "source"):
            if key not in a:
                problems.append(f"{where}: missing {key}")
        if a.get("id") in ids:
            problems.append(f"{where}: duplicate id")
        ids.add(a.get("id"))
        if a.get("group") not in groups:
            problems.append(f"{where}: unknown group {a.get('group')}")
        if a.get("status") not in STATUSES:
            problems.append(f"{where}: status must be one of {sorted(STATUSES)}")
        if a.get("level") not in LEVEL_NAMES:
            problems.append(f"{where}: level must be 1-4")
        for r in a.get("refer", []):
            if r not in REFER:
                problems.append(f"{where}: unknown refer value {r}")
        if a.get("status") == "conflict" and not a.get("note"):
            problems.append(f"{where}: a conflict needs a note saying what differs")
        # personal email addresses (firstname.lastname@) should not be in a shared guide
        for text in [a.get("email", "")] + [a.get("note", "")]:
            for m in re.findall(r"\b[a-z]+\.[a-z]+@[\w.]+", str(text), flags=re.I):
                problems.append(f"{where}: looks like a personal email address ({m}); use a team address")
        if not isinstance(a.get("checked"), dt.date):
            problems.append(f"{where}: checked must be a date (YYYY-MM-DD)")
    for section in ("triage", "needs"):
        for item in data.get(section, []):
            for ref in item.get("agencies", []):
                if ref not in ids:
                    problems.append(f"{section}: unknown agency id {ref}")
    return problems


def by_id(data: dict) -> dict:
    return {a["id"]: a for a in data["agencies"]}


def phones_text(a: dict, sep: str = "\n") -> str:
    return sep.join(f"{p['label']}: {p['number']}" for p in a.get("phones", []))


def refer_text(a: dict) -> str:
    return ", ".join(REFER[r] for r in a.get("refer", [])) or "No referral - see How"


def nice_date(d: dt.date) -> str:
    return f"{d.day} {d:%B %Y}"


# ------------------------------------------------------------------ docx helpers
def shade(cell, hex_fill: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_fill)
    tc_pr.append(shd)


def set_cell_margins(table, cm: float = 0.15) -> None:
    tbl_pr = table._tbl.tblPr
    mar = OxmlElement("w:tblCellMar")
    for side in ("top", "bottom", "left", "right"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:w"), str(int(cm * 567)))
        el.set(qn("w:type"), "dxa")
        mar.append(el)
    tbl_pr.append(mar)


def keep_rows_together(table) -> None:
    for row in table.rows:
        tr_pr = row._tr.get_or_add_trPr()
        cant = OxmlElement("w:cantSplit")
        tr_pr.append(cant)
        for cell in row.cells:
            for p in cell.paragraphs:
                p.paragraph_format.keep_with_next = True


def add_bookmark(paragraph, name: str, bm_id: int) -> None:
    start = OxmlElement("w:bookmarkStart")
    start.set(qn("w:id"), str(bm_id))
    start.set(qn("w:name"), name)
    end = OxmlElement("w:bookmarkEnd")
    end.set(qn("w:id"), str(bm_id))
    paragraph._p.insert(0, start)
    paragraph._p.append(end)


def add_link(paragraph, text: str, *, url: str | None = None, anchor: str | None = None,
             bold: bool = False, size: float | None = None) -> None:
    link = OxmlElement("w:hyperlink")
    if url:
        r_id = paragraph.part.relate_to(url, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink", is_external=True)
        link.set(qn("r:id"), r_id)
    else:
        link.set(qn("w:anchor"), anchor)
    run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "1155CC")
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    r_pr.append(color)
    r_pr.append(u)
    if bold:
        r_pr.append(OxmlElement("w:b"))
    if size:
        sz = OxmlElement("w:sz")
        sz.set(qn("w:val"), str(int(size * 2)))
        r_pr.append(sz)
    run.append(r_pr)
    t = OxmlElement("w:t")
    t.text = text
    t.set(qn("xml:space"), "preserve")
    run.append(t)
    link.append(run)
    paragraph._p.append(link)


def short_url(url: str) -> str:
    u = re.sub(r"^https?://(www\.)?", "", url).rstrip("/")
    return u if len(u) <= 60 else u.split("/")[0] + "/..."


def para(doc_or_cell, text: str = "", *, bold: bool = False, size: float | None = None,
         colour: str | None = None, italic: bool = False, after: float | None = None):
    p = doc_or_cell.add_paragraph()
    if text:
        r = p.add_run(text)
        r.bold = bold
        r.italic = italic
        if size:
            r.font.size = Pt(size)
        if colour:
            r.font.color.rgb = RGBColor.from_string(colour)
    if after is not None:
        p.paragraph_format.space_after = Pt(after)
    return p


def cell_text(cell, text: str, *, bold: bool = False, size: float = 10, colour: str | None = None) -> None:
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(0)
    lines = str(text).split("\n")
    for i, line in enumerate(lines):
        r = p.add_run(line)
        r.bold = bold
        r.font.size = Pt(size)
        if colour:
            r.font.color.rgb = RGBColor.from_string(colour)
        if i < len(lines) - 1:
            r.add_break()


# ------------------------------------------------------------------ docx
def build_docx(data: dict) -> None:
    meta = data["meta"]
    agencies = by_id(data)
    groups = data["groups"]
    checked_on = meta["last_full_check"]

    doc = Document()
    sec = doc.sections[0]
    sec.orientation = WD_ORIENT.PORTRAIT
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    for side in ("left_margin", "right_margin"):
        setattr(sec, side, Cm(1.8))
    sec.top_margin = sec.bottom_margin = Cm(1.6)

    styles = doc.styles
    styles["Normal"].font.name = "Arial"
    styles["Normal"].font.size = Pt(10.5)
    styles["Normal"].element.rPr.rFonts.set(qn("w:eastAsia"), "Arial")
    for name, size in (("Title", 24), ("Heading 1", 16), ("Heading 2", 12.5)):
        st = styles[name]
        st.font.name = "Arial"
        st.font.size = Pt(size)
        st.font.color.rgb = RGBColor.from_string(COLOURS["navy"])
    styles["Heading 1"].paragraph_format.space_before = Pt(6)
    styles["Heading 2"].paragraph_format.space_before = Pt(10)
    styles["Heading 2"].paragraph_format.keep_with_next = True

    footer = sec.footer.paragraphs[0]
    footer.text = f"{meta['title']} - details last checked {nice_date(checked_on)}. Check the website before relying on a number."
    footer.runs[0].font.size = Pt(8)
    footer.runs[0].font.color.rgb = RGBColor.from_string("666666")

    bm = iter(range(1, 10_000))

    # ---- front page
    doc.add_paragraph(meta["title"], style="Title")
    para(doc, f"{meta['school']}  |  Details last checked {nice_date(checked_on)}", size=10, colour="666666", after=8)
    para(doc, "How to use this guide", bold=True, size=12, colour=COLOURS["navy"], after=2)
    for line in (
        "Worried about a child? Start with page 2. Safeguarding always goes to a DSL first.",
        "Looking for a service? Use \"What's the need?\" or jump to a section below. On Google Docs, the outline on the left also lists every section.",
        "Each service has the same boxes: what it does, ages, who can contact it, who in school usually does, and how.",
        "Numbers change. Each entry says when it was checked and how sure we are - see \"About this guide\" at the end.",
    ):
        doc.add_paragraph(line, style="List Bullet")

    para(doc, "Our school contacts", bold=True, size=12, colour=COLOURS["navy"], after=2)
    t = doc.add_table(rows=4, cols=2)
    t.style = "Table Grid"
    for i, (label, value) in enumerate((
        ("Designated Safeguarding Lead (DSL)", ""),
        ("Deputy DSLs", ""),
        ("SENCo", ""),
        ("Mental health lead / designated teacher", ""),
    )):
        cell_text(t.rows[i].cells[0], label, bold=True)
        shade(t.rows[i].cells[0], COLOURS["label_bg"])
        t.rows[i].cells[1].width = Cm(10)
    set_cell_margins(t)

    para(doc, "Contents", bold=True, size=12, colour=COLOURS["navy"], after=2)
    contents = [("start-here", "Worried about a child? Start here"), ("needs", "What's the need?")]
    contents += [(f"group-{g['id']}", g["name"]) for g in groups]
    contents += [("families", "For families: services you can contact yourself"), ("about", "About this guide")]
    for anchor, text in contents:
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(1)
        add_link(p, text, anchor=anchor)

    # ---- start here
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
    h = doc.add_heading("Worried about a child? Start here", level=1)
    add_bookmark(h, "start-here", next(bm))
    para(doc, "Work down the steps. Stop at the first one that fits.", italic=True, after=6)
    for step_no, step in enumerate(data["triage"], 1):
        t = doc.add_table(rows=2, cols=1)
        t.style = "Table Grid"
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        set_cell_margins(t, 0.2)
        c0, c1 = t.rows[0].cells[0], t.rows[1].cells[0]
        shade(c0, COLOURS[step["colour"]])
        cell_text(c0, f"{step_no}.  {step['question']}", bold=True, size=11, colour="FFFFFF")
        shade(c1, COLOURS[step["colour"] + "_bg"])
        cell_text(c1, step["action"].strip(), size=10.5)
        lines = []
        for ref in step["agencies"]:
            a = agencies[ref]
            num = a["phones"][0]["number"] if a.get("phones") else ""
            lines.append((a["name"], num, ref))
        for name, num, ref in lines:
            p = c1.add_paragraph()
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run("→ ")
            r.font.size = Pt(10)
            add_link(p, name, anchor=f"a-{ref}", size=10)
            if num:
                rr = p.add_run(f"   {num}")
                rr.bold = True
                rr.font.size = Pt(10)
        keep_rows_together(t)
        para(doc, "", after=2)

    para(doc, "Out of hours: Emergency Duty Team (professionals) 01452 614194. Front Door: 01452 426565 (Mon-Fri 9am-5pm).",
         bold=True, size=10, after=0)

    # ---- needs
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
    h = doc.add_heading("What's the need?", level=1)
    add_bookmark(h, "needs", next(bm))
    para(doc, "Find the need, talk to the person in the middle column, then use the services on the right (click a name to jump to it).",
         italic=True, after=6)
    t = doc.add_table(rows=1, cols=3)
    t.style = "Table Grid"
    set_cell_margins(t)
    for i, head in enumerate(("Need", "Talk to first", "Services")):
        cell_text(t.rows[0].cells[i], head, bold=True, colour="FFFFFF")
        shade(t.rows[0].cells[i], COLOURS["navy"])
    for n in data["needs"]:
        row = t.add_row().cells
        cell_text(row[0], n["need"], bold=True)
        cell_text(row[1], n["first"])
        p = row[2].paragraphs[0]
        p.paragraph_format.space_after = Pt(0)
        for i, ref in enumerate(n["agencies"]):
            if i:
                p.add_run(" · ").font.size = Pt(10)
            add_link(p, short_name(agencies[ref]["name"]), anchor=f"a-{ref}", size=10)
    widths = (Cm(5.2), Cm(4), Cm(8.2))
    for row in t.rows:
        for i, w in enumerate(widths):
            row.cells[i].width = w
    keep_rows_together(t)

    # ---- groups
    for g in groups:
        doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
        h = doc.add_heading(g["name"], level=1)
        add_bookmark(h, f"group-{g['id']}", next(bm))
        para(doc, g["blurb"], italic=True, after=4)
        for a in [a for a in data["agencies"] if a["group"] == g["id"]]:
            agency_card(doc, a, next(bm))

    # ---- families
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
    h = doc.add_heading("For families: services you can contact yourself", level=1)
    add_bookmark(h, "families", next(bm))
    para(doc, "This page can be printed or copied for parents and carers. If you are worried a child is in danger, call 999.",
         italic=True, after=6)
    for g in groups:
        fam = [a for a in data["agencies"] if a["group"] == g["id"] and a.get("family") and a["id"] not in ("operation-encompass",)]
        if not fam:
            continue
        doc.add_heading(g["name"], level=2)
        for a in fam:
            p = doc.add_paragraph(style="List Bullet")
            p.paragraph_format.space_after = Pt(2)
            r = p.add_run(short_name(a["name"]))
            r.bold = True
            p.add_run(f" - {first_sentence(a['what'])}")
            bits = [x["number"] for x in a.get("phones", [])[:1]]
            if bits:
                p.add_run(f"  {bits[0]}").bold = True
            if a.get("web"):
                p.add_run("  ")
                add_link(p, short_url(a["web"]), url=a["web"])

    # ---- about
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
    h = doc.add_heading("About this guide", level=1)
    add_bookmark(h, "about", next(bm))
    doc.add_heading("Levels of need", level=2)
    para(doc, "Each service shows the Gloucestershire level of need it usually works at. Check the county's current Levels of Intervention guide for the detail.", after=4)
    for lvl, text in meta["levels"].items():
        p = doc.add_paragraph(style="List Bullet")
        p.add_run(f"Level {lvl}: ").bold = True
        p.add_run(text)
    p = doc.add_paragraph()
    add_link(p, "Gloucestershire Safeguarding Children Partnership - professional resources", url=meta["levels_guide"])
    doc.add_heading("How sure are we?", level=2)
    for key in ("checked", "search", "conflict"):
        p = doc.add_paragraph(style="List Bullet")
        p.add_run(f"{STATUS_TEXT[key]}. ").bold = True
        p.add_run({
            "checked": "The details were read on the organisation's own website on the date shown.",
            "search": "Several sources agree, but the organisation's own page was not read (for example, the NHS trust's site would not open). Check before relying on it.",
            "conflict": "Different sources give different details. The note says what differs. Check before relying on it.",
        }[key])
    counts = {k: sum(1 for a in data["agencies"] if a["status"] == k) for k in STATUSES}
    para(doc, f"This edition: {len(data['agencies'])} services - {counts['checked']} checked, {counts['search']} from search, {counts['conflict']} with conflicting details.", after=4)
    doc.add_heading("Keeping it up to date", level=2)
    para(doc, "This document is built from a master list. Do not edit it by hand - changes will be lost at the next update. "
              "Send corrections to the person who keeps the list. Claude can re-check every entry on request (\"update the agencies list\").", after=4)
    para(doc, meta["area_note"], italic=True)

    doc.save(DOCX)


def short_name(name: str) -> str:
    return re.sub(r"\s*\(.*?\)\s*$", "", name)


def first_sentence(text: str) -> str:
    s = text.strip().split(". ")[0]
    return s if s.endswith(".") else s + "."


def agency_card(doc, a: dict, bm_id: int) -> None:
    h = doc.add_heading(a["name"], level=2)
    add_bookmark(h, f"a-{a['id']}", bm_id)
    rows = [
        ("What they do", a["what"]),
        ("Ages", a["ages"]),
        ("Who can contact them", refer_text(a)),
        ("Who in school", a["lead"]),
        ("How", a["how"].strip()),
    ]
    if a.get("phones"):
        rows.append(("Phone", phones_text(a)))
    if a.get("hours"):
        rows.append(("Hours", a["hours"]))
    if a.get("email"):
        rows.append(("Email", ("link", a["email"], "mailto:" + a["email"])))
    if a.get("address"):
        rows.append(("Address", a["address"]))
    if a.get("web"):
        rows.append(("Website", ("link", short_url(a["web"]), a["web"])))
    rows.append(("Level of need", f"{a['level']} - {LEVEL_NAMES[a['level']]}"))
    if a.get("note"):
        rows.append(("Note", a["note"]))
    rows.append(("Checked", f"{nice_date(a['checked'])} - {STATUS_TEXT[a['status']]}"))

    t = doc.add_table(rows=len(rows), cols=2)
    t.style = "Table Grid"
    set_cell_margins(t)
    for i, (label, value) in enumerate(rows):
        lc, vc = t.rows[i].cells
        lc.width, vc.width = Cm(3.6), Cm(13.8)
        shade(lc, COLOURS["label_bg"])
        cell_text(lc, label, bold=True, size=9.5)
        if isinstance(value, tuple):
            p = vc.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            add_link(p, value[1], url=value[2], size=10)
        else:
            cell_text(vc, value, size=10, bold=(label == "Phone"))
        if label == "Checked":
            shade(vc, STATUS_BG[a["status"]])
    keep_rows_together(t)
    para(doc, "", after=0)


# ------------------------------------------------------------------ xlsx
def build_xlsx(data: dict) -> None:
    groups = {g["id"]: g["name"] for g in data["groups"]}
    agencies = by_id(data)
    wb = Workbook()
    head_font = Font(bold=True, color="FFFFFF")
    head_fill = PatternFill("solid", fgColor=COLOURS["navy"])
    wrap = Alignment(wrap_text=True, vertical="top")

    def header(ws, cols):
        for i, (name, width) in enumerate(cols, 1):
            c = ws.cell(row=1, column=i, value=name)
            c.font, c.fill, c.alignment = head_font, head_fill, Alignment(wrap_text=True, vertical="center")
            ws.column_dimensions[get_column_letter(i)].width = width
        ws.freeze_panes = "B2"
        ws.row_dimensions[1].height = 30

    # Agencies
    ws = wb.active
    ws.title = "Agencies"
    cols = [("Service", 34), ("Group", 22), ("Level", 13), ("What they do", 50), ("Ages", 16),
            ("Who can contact", 22), ("Who in school", 20), ("How", 50), ("Phone", 30), ("Hours", 20),
            ("Email", 30), ("Website", 34), ("Families can contact", 11), ("How sure", 22), ("Checked", 12),
            ("Note", 40), ("Source", 34)]
    header(ws, cols)
    for r, a in enumerate(data["agencies"], 2):
        values = [a["name"], groups[a["group"]], f"{a['level']} {LEVEL_NAMES[a['level']]}", a["what"], a["ages"],
                  refer_text(a), a["lead"], a["how"].strip(), phones_text(a), a.get("hours", ""), a.get("email", ""),
                  a.get("web", ""), "Yes" if a.get("family") else "No", STATUS_TEXT[a["status"]], a["checked"],
                  a.get("note", ""), a["source"]]
        for c, v in enumerate(values, 1):
            cell = ws.cell(row=r, column=c, value=v)
            cell.alignment = wrap
        ws.cell(row=r, column=1).font = Font(bold=True)
        ws.cell(row=r, column=15).number_format = "d mmm yyyy"
        for col, url in ((11, "mailto:" + a["email"] if a.get("email") else None), (12, a.get("web")), (17, a["source"])):
            if url:
                ws.cell(row=r, column=col).hyperlink = url
                ws.cell(row=r, column=col).font = Font(color="1155CC", underline="single")
        ws.cell(row=r, column=14).fill = PatternFill("solid", fgColor=STATUS_BG[a["status"]])
    ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{len(data['agencies']) + 1}"

    # Find by need
    ws2 = wb.create_sheet("Find by need")
    header(ws2, [("Need", 40), ("Talk to first", 28), ("Services", 70), ("First phone numbers", 50)])
    for r, n in enumerate(data["needs"], 2):
        names = "\n".join(agencies[x]["name"] for x in n["agencies"])
        nums = "\n".join(f"{short_name(agencies[x]['name'])}: {agencies[x]['phones'][0]['number']}"
                         for x in n["agencies"] if agencies[x].get("phones"))
        for c, v in enumerate((n["need"], n["first"], names, nums), 1):
            ws2.cell(row=r, column=c, value=v).alignment = wrap
        ws2.cell(row=r, column=1).font = Font(bold=True)
    ws2.auto_filter.ref = f"A1:D{len(data['needs']) + 1}"

    # Start here
    ws3 = wb.create_sheet("Start here")
    header(ws3, [("Step", 6), ("Question", 50), ("What to do", 70), ("Services", 50)])
    for r, s in enumerate(data["triage"], 2):
        names = "\n".join(f"{agencies[x]['name']}" + (f" - {agencies[x]['phones'][0]['number']}" if agencies[x].get("phones") else "")
                          for x in s["agencies"])
        for c, v in enumerate((r - 1, s["question"], s["action"].strip(), names), 1):
            ws3.cell(row=r, column=c, value=v).alignment = wrap
        ws3.cell(row=r, column=2).fill = PatternFill("solid", fgColor=COLOURS[s["colour"] + "_bg"])
        ws3.cell(row=r, column=2).font = Font(bold=True)
    wb.move_sheet("Start here", offset=-2)

    # Key
    ws4 = wb.create_sheet("Key")
    ws4.column_dimensions["A"].width, ws4.column_dimensions["B"].width = 30, 90
    rows = [("Title", data["meta"]["title"]), ("Details last checked", nice_date(data["meta"]["last_full_check"])),
            ("", ""), ("Levels of need", "")]
    rows += [(f"Level {k}", v) for k, v in data["meta"]["levels"].items()]
    rows += [("", ""), ("How sure", "")] + [(STATUS_TEXT[k], "") for k in ("checked", "search", "conflict")]
    rows += [("", ""), ("Do not edit", "This sheet is built from the master list. Changes made here are lost at the next update.")]
    for r, (a, b) in enumerate(rows, 1):
        ws4.cell(row=r, column=1, value=a).font = Font(bold=True)
        ws4.cell(row=r, column=2, value=b).alignment = wrap
        for k in STATUSES:
            if a == STATUS_TEXT[k]:
                ws4.cell(row=r, column=1).fill = PatternFill("solid", fgColor=STATUS_BG[k])

    wb.save(XLSX)


# ------------------------------------------------------------------ main
def main() -> int:
    data = load()
    problems = check(data)
    if problems:
        print("Problems in agencies.yaml:")
        for p in problems:
            print("  -", p)
        return 1
    counts = {k: sum(1 for a in data["agencies"] if a["status"] == k) for k in sorted(STATUSES)}
    print(f"{len(data['agencies'])} agencies OK  {counts}")
    if "--check" in sys.argv:
        return 0
    build_docx(data)
    build_xlsx(data)
    print("Built:", DOCX.name, "and", XLSX.name)
    return 0


if __name__ == "__main__":
    sys.exit(main())
