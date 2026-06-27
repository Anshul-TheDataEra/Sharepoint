"""
Generates SOLUTION_GUIDE.docx styled like the DataEra Action Items doc:
- Numbered blue section headings with an underline rule
- Arrow (->) bullet steps
- Shaded "Purpose:" callout boxes
"""
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

BLUE = RGBColor(0x2E, 0x74, 0xB5)
DARK = RGBColor(0x33, 0x33, 0x33)
GREY = RGBColor(0x66, 0x66, 0x66)
SHADE = "DCE6F1"  # light blue callout background

doc = Document()

# Base font
style = doc.styles["Normal"]
style.font.name = "Calibri"
style.font.size = Pt(11)


def add_bottom_border(paragraph):
    p = paragraph._p
    pPr = p.get_or_add_pPr()
    pbdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "6")
    bottom.set(qn("w:space"), "2")
    bottom.set(qn("w:color"), "2E74B5")
    pbdr.append(bottom)
    pPr.append(pbdr)


def heading(text):
    p = doc.add_paragraph()
    p.space_before = Pt(14)
    run = p.add_run(text)
    run.bold = True
    run.font.size = Pt(15)
    run.font.color.rgb = BLUE
    run.font.name = "Calibri"
    add_bottom_border(p)
    return p


def subheading(text):
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.bold = True
    run.font.size = Pt(12)
    run.font.color.rgb = DARK
    return p


def arrow(text):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.3)
    p.paragraph_format.space_after = Pt(2)
    run = p.add_run("→  " + text)
    run.font.size = Pt(11)
    return p


def bullet(text):
    p = doc.add_paragraph(style="List Bullet")
    p.add_run(text)
    return p


def body(text, color=DARK, italic=False):
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.font.color.rgb = color
    run.italic = italic
    run.font.size = Pt(11)
    return p


def shade_paragraph(paragraph, hexcolor):
    pPr = paragraph._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:fill"), hexcolor)
    pPr.append(shd)
    # left accent border
    pbdr = OxmlElement("w:pBdr")
    left = OxmlElement("w:left")
    left.set(qn("w:val"), "single")
    left.set(qn("w:sz"), "18")
    left.set(qn("w:space"), "6")
    left.set(qn("w:color"), "2E74B5")
    pbdr.append(left)
    pPr.append(pbdr)


def purpose(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(10)
    r1 = p.add_run("Purpose: ")
    r1.bold = True
    r1.font.color.rgb = BLUE
    r2 = p.add_run(text)
    r2.italic = True
    r2.font.color.rgb = DARK
    shade_paragraph(p, SHADE)
    return p


def table(headers, rows):
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = "Light Grid Accent 1"
    hdr = t.rows[0].cells
    for i, h in enumerate(headers):
        hdr[i].text = ""
        run = hdr[i].paragraphs[0].add_run(h)
        run.bold = True
    for row in rows:
        cells = t.add_row().cells
        for i, val in enumerate(row):
            cells[i].text = str(val)
    doc.add_paragraph()
    return t


# ============ TITLE ============
title = doc.add_paragraph()
title.alignment = WD_ALIGN_PARAGRAPH.LEFT
tr = title.add_run("SharePoint Version Archival")
tr.bold = True
tr.font.size = Pt(24)
tr.font.color.rgb = BLUE

sub = doc.add_paragraph()
sr = sub.add_run("Solution Guide  |  DataEra Consulting Pvt Ltd")
sr.font.size = Pt(12)
sr.font.color.rgb = GREY
add_bottom_border(sub)

meta = doc.add_paragraph()
meta.add_run("Prepared by: Anshul Joshi    Date: 28 May 2026    "
             "Status: Deployed & Tested").font.color.rgb = GREY

# ============ 1. OVERVIEW ============
heading("1. What This Solves")
body("SharePoint keeps every version of every file. Over time a single 10 MB "
     "file edited 10 times consumes about 10x the storage. SharePoint storage "
     "is expensive (~$0.20/GB/month); Azure archive storage is ~10x cheaper.")
body("This solution automatically moves older file versions out of SharePoint "
     "into cheaper Azure storage — while keeping them fully viewable and "
     "restorable by users.", color=DARK)
purpose("Save up to ~80% of SharePoint storage per archived file, with zero "
        "data loss and a seamless user experience.")

# ============ 2. THE THREE DELIVERABLES ============
heading("2. The Three Deliverables")
table(
    ["Requirement", "Delivered", "Where"],
    [
        ["1. Save SharePoint space",
         "Old versions copied to Azure AND deleted from SharePoint",
         "Azure Function"],
        ["2. UI to view archived versions",
         "'View Archived Versions' button + version panel",
         "SharePoint button"],
        ["3. Restore function",
         "One-click restore of any archived version",
         "Version panel"],
        ["Bonus: Preview archived Excel inline",
         "Office Online preview without restoring",
         "Version panel"],
    ],
)

# ============ 3. HOW IT WORKS ============
heading("3. How It Works")
arrow("User selects a file and clicks 'View Archived Versions' in SharePoint.")
arrow("The button opens a panel that calls the Azure Function (backend).")
arrow("The backend keeps the newest 2 versions in SharePoint.")
arrow("Older versions are copied to Azure storage (ADLS) and deleted from "
      "SharePoint — this is what saves space.")
arrow("Users can View or Restore any archived version anytime.")
purpose("The frontend never touches storage directly — all secure access "
        "is handled by the backend. Nothing is ever permanently lost.")

# ============ 4. ARCHITECTURE ============
heading("4. Architecture & Components")
table(
    ["Component", "Technology", "Purpose"],
    [
        ["Frontend button", "SharePoint Framework (SPFx)",
         "'View Archived Versions' button + version panel UI"],
        ["Backend", "Azure Function (Python)",
         "Archive / list / restore / preview logic"],
        ["Archive storage", "Azure Data Lake (ADLS)",
         "Stores archived file versions cheaply"],
        ["Authentication", "Entra ID App Registration",
         "Lets the backend access SharePoint securely"],
    ],
)

# ============ 5. USER GUIDE ============
heading("5. How a User Uses It")
arrow("Go to the SharePoint document library.")
arrow("Select a file (single click).")
arrow("Click 'View Archived Versions' in the toolbar.")
arrow("A panel opens showing all versions: Live (green) and Archived (blue).")
arrow("Select an archived version, then click View (preview) or Restore.")

# ============ 6. CURRENT DEPLOYMENT ============
heading("6. Current Deployment")
table(
    ["Item", "Value"],
    [
        ["SharePoint site",
         "dataeraconsultingpvtltd640.sharepoint.com/sites/DataEraConsultingPvtLtd"],
        ["Document library", "Shared Documents"],
        ["Function App", "spversionarchival (Azure, Canada Central)"],
        ["Frontend version", "1.0.2.0 (tenant-wide, Enabled)"],
        ["Archive policy", "Keep latest 2 versions, archive the rest"],
    ],
)

# ============ 7. TEST RESULTS ============
heading("7. Test Results")
table(
    ["Test", "Result"],
    [
        ["Authentication to SharePoint", "Pass"],
        ["List versions (Live + Archived)", "Pass"],
        ["Archive old versions + delete from SharePoint", "Pass"],
        ["Restore archived version", "Pass"],
        ["Preview archived Excel inline", "Pass"],
        ["'View Archived Versions' button appears & opens panel", "Pass"],
    ],
)

# ============ 8. NEXT STEPS ============
heading("8. Notes & Next Steps for Production")
bullet("ADLS storage currently uses a shared account — provision a "
       "dedicated one in the DataEra subscription for production.")
bullet("Client secret expires 27 May 2028 — must be rotated before then.")
bullet("Archival is currently triggered manually — add a nightly schedule "
       "for production.")
bullet("Scope is tenant-wide — can be limited to specific sites if needed.")
bullet("Consider switching backend auth to Managed Identity (no secret to "
       "rotate) for production hardening.")

doc.save(r"C:\Users\anshu\Downloads\New folder (5)\SOLUTION_GUIDE.docx")
print("Saved SOLUTION_GUIDE.docx")
