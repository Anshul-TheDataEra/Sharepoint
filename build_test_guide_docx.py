"""
Generates TEST_GUIDE.docx - a simple, manager-friendly "how to test" guide,
styled like the DataEra Action Items doc (blue numbered headings, arrow steps,
shaded callout boxes). No technical jargon.
"""
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

BLUE = RGBColor(0x2E, 0x74, 0xB5)
DARK = RGBColor(0x33, 0x33, 0x33)
GREY = RGBColor(0x66, 0x66, 0x66)
SHADE = "DCE6F1"

doc = Document()
style = doc.styles["Normal"]
style.font.name = "Calibri"
style.font.size = Pt(11)


def add_bottom_border(paragraph):
    pPr = paragraph._p.get_or_add_pPr()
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
    p.paragraph_format.space_before = Pt(14)
    run = p.add_run(text)
    run.bold = True
    run.font.size = Pt(15)
    run.font.color.rgb = BLUE
    add_bottom_border(p)
    return p


def body(text, color=DARK, italic=False):
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.font.color.rgb = color
    run.italic = italic
    run.font.size = Pt(11)
    return p


def arrow(text):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.3)
    p.paragraph_format.space_after = Pt(3)
    p.add_run("→  " + text).font.size = Pt(11)
    return p


def shade_paragraph(paragraph, hexcolor):
    pPr = paragraph._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:fill"), hexcolor)
    pPr.append(shd)
    pbdr = OxmlElement("w:pBdr")
    left = OxmlElement("w:left")
    left.set(qn("w:val"), "single")
    left.set(qn("w:sz"), "18")
    left.set(qn("w:space"), "6")
    left.set(qn("w:color"), "2E74B5")
    pbdr.append(left)
    pPr.append(pbdr)


def callout(label, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(10)
    r1 = p.add_run(label + " ")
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
        hdr[i].paragraphs[0].add_run(h).bold = True
    for row in rows:
        cells = t.add_row().cells
        for i, val in enumerate(row):
            cells[i].text = str(val)
    doc.add_paragraph()
    return t


# ===== TITLE =====
title = doc.add_paragraph()
tr = title.add_run("SharePoint Version Archival")
tr.bold = True
tr.font.size = Pt(24)
tr.font.color.rgb = BLUE

sub = doc.add_paragraph()
sr = sub.add_run("How to Test  |  DataEra Consulting Pvt Ltd")
sr.font.size = Pt(12)
sr.font.color.rgb = GREY
add_bottom_border(sub)

# ===== WHAT IT DOES =====
heading("What This Tool Does")
body("When you edit a file many times, SharePoint saves every version, which "
     "eats up storage. This tool moves the old versions to cheaper cloud "
     "storage and removes them from SharePoint to save space. You can still "
     "see and bring back any old version whenever you want.")
callout("Example:", "A file with 10 versions keeps the latest 2 in SharePoint, "
        "and the older 8 move to the cloud.")

# ===== BEFORE YOU START =====
heading("Before You Start")
body("Open this site and go to the Documents library:")
link = doc.add_paragraph()
lr = link.add_run("https://dataeraconsultingpvtltd640.sharepoint.com/sites/"
                  "DataEraConsultingPvtLtd")
lr.font.color.rgb = BLUE
lr.underline = True
body("Pick any Excel file and edit and save it 3 or 4 times. This creates a "
     "few versions so you have something to test with.")

# ===== TEST 1 =====
heading("Test 1 — Open the Version Panel")
arrow("Click once on a file to select it.")
arrow("In the toolbar at the top, click \"View Archived Versions\".")
arrow("A panel opens showing all the versions of that file.")
callout("You'll see:", "Green = the version is still in SharePoint. "
        "Blue = the version has been archived to the cloud.")

# ===== TEST 2 =====
heading("Test 2 — Archive the Old Versions  (saves space)")
arrow("In the panel, click \"Archive old versions\" at the bottom left.")
arrow("A message asks you to confirm. Click Archive.")
arrow("The tool keeps the latest 2 versions and moves the older ones to the "
      "cloud. Those older versions turn blue (Archived).")
callout("To confirm space was saved:", "Close the panel, hover over the file, "
        "click the three dots, and open Version history. The old versions are "
        "no longer in SharePoint.")

# ===== TEST 3 =====
heading("Test 3 — Look at an Archived Version")
arrow("In the panel, click on a blue (Archived) version.")
arrow("Click View.")
arrow("The old version opens so you can read it, even though it is no longer "
      "stored in SharePoint.")

# ===== TEST 4 =====
heading("Test 4 — Bring Back an Old Version")
arrow("In the panel, click on a blue (Archived) version.")
arrow("Click Restore.")
arrow("The tool brings that version back into SharePoint as the newest "
      "version. Nothing is ever lost.")

# ===== SUMMARY =====
heading("In Short")
body("You select a file, open the panel, and can archive old versions to save "
     "space, view them anytime, or restore them. Everything happens inside "
     "SharePoint with simple buttons, so no technical steps are needed.")

table(
    ["Test", "What it proves"],
    [
        ["Test 1", "The tool is installed and shows file versions"],
        ["Test 2", "Space is actually saved (the main goal)"],
        ["Test 3", "Archived files stay viewable"],
        ["Test 4", "Nothing is lost — anything can be brought back"],
    ],
)

doc.save(r"C:\Users\anshu\Downloads\New folder (5)\TEST_GUIDE.docx")
print("Saved TEST_GUIDE.docx")
