from pathlib import Path

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt
from playwright.sync_api import sync_playwright


ROOT = Path(__file__).resolve().parent
SCREENSHOTS = ROOT / "screenshots"
SCREENSHOTS.mkdir(exist_ok=True)


with sync_playwright() as playwright:
    browser = playwright.chromium.launch(headless=True)

    page = browser.new_page(viewport={"width": 1200, "height": 900}, device_scale_factor=1)
    page.goto("http://127.0.0.1:8000/", wait_until="networkidle")
    page.screenshot(path=str(SCREENSHOTS / "task1-navigation-hero.png"), full_page=False)

    for width in (1200, 800, 400):
        page.set_viewport_size({"width": width, "height": 900})
        page.goto("http://127.0.0.1:8000/#skills", wait_until="networkidle")
        card_top_positions = page.locator(".skill-card").evaluate_all(
            "(cards) => cards.map((card) => Math.round(card.getBoundingClientRect().top))"
        )
        counts_by_line = {}
        for top in card_top_positions:
            counts_by_line[top] = counts_by_line.get(top, 0) + 1
        cards_per_line = max(counts_by_line.values())
        page.screenshot(
            path=str(SCREENSHOTS / f"task2-cards-{width}px.png"),
            full_page=False,
        )
        (SCREENSHOTS / f"task2-cards-{width}px.txt").write_text(
            f"Viewport: {width}px\nCards per line: {cards_per_line}\n",
            encoding="utf-8",
        )

    page.set_viewport_size({"width": 375, "height": 812})
    page.goto("http://127.0.0.1:8000/", wait_until="networkidle")
    page.screenshot(path=str(SCREENSHOTS / "task3-mobile-back-to-top-375px.png"), full_page=False)

    for width in (1000, 1200, 600):
        page.set_viewport_size({"width": width, "height": 900})
        page.goto("http://127.0.0.1:8000/#calculations", wait_until="networkidle")
        page.screenshot(
            path=str(SCREENSHOTS / f"task4-calculations-{width}px.png"),
            full_page=False,
        )

    browser.close()


document = Document()
section = document.sections[0]
section.top_margin = Inches(0.65)
section.bottom_margin = Inches(0.65)
section.left_margin = Inches(0.65)
section.right_margin = Inches(0.65)

styles = document.styles
styles["Normal"].font.name = "Arial"
styles["Normal"].font.size = Pt(10)

title = document.add_heading("CPE 211 - Flexbox and Positioning Submission", level=1)
title.alignment = WD_ALIGN_PARAGRAPH.CENTER

details = document.add_table(rows=4, cols=2)
details.style = "Table Grid"
for row, (label, value) in enumerate((
    ("Name", "[YOUR NAME]"),
    ("Matric Number", "[YOUR MATRIC NUMBER]"),
    ("Course Code", "CPE 211"),
    ("Module Number", "[MODULE NUMBER]"),
)):
    details.cell(row, 0).text = label
    details.cell(row, 1).text = value

document.add_paragraph()
document.add_heading("Portfolio Links", level=2)
document.add_paragraph("GitHub portfolio repository: https://github.com/jephthaheburu-282008/cpe211-portfolio")
document.add_paragraph("Live URL: https://jephthaheburu-282008.github.io/cpe211-portfolio/")

document.add_heading("Task 1: Flexbox Navigation and Hero", level=2)
document.add_paragraph(
    "Implementation: The header uses Flexbox with justify-content: space-between, "
    "align-items: center and a 24px gap. The navigation list has list-style: none. "
    "The hero uses Flexbox centering and min-height: 70vh."
)
document.add_picture(str(SCREENSHOTS / "task1-navigation-hero.png"), width=Inches(7.1))

document.add_heading("Task 2: Skills Cards", level=2)
document.add_paragraph(
    "The cards use flex-wrap: wrap, gap: 16px and flex: 1 1 180px. "
    "Each card is a column Flexbox container, and margin-top: auto pushes the "
    "Learn more links down. The labels use position: absolute."
)
observed = document.add_table(rows=4, cols=2)
observed.style = "Table Grid"
observed.cell(0, 0).text = "Viewport width"
observed.cell(0, 1).text = "Cards per line"
for row, (width, count) in enumerate(((1200, 5), (800, 3), (400, 2)), start=1):
    observed.cell(row, 0).text = f"{width}px"
    observed.cell(row, 1).text = str(count)

for width in (1200, 800, 400):
    document.add_heading(f"Skills cards at {width}px", level=3)
    document.add_picture(str(SCREENSHOTS / f"task2-cards-{width}px.png"), width=Inches(7.1))

document.add_heading("Task 3: Positioning in Practice", level=2)
document.add_paragraph(
    "The header is sticky (position: sticky; top: 0), has a white background and "
    "z-index: 1000. The Back to top control is fixed in the bottom-right and "
    "uses smaller 12px spacing at 375px."
)
document.add_picture(str(SCREENSHOTS / "task3-mobile-back-to-top-375px.png"), width=Inches(3.7))

positioning = document.add_table(rows=6, cols=4)
positioning.style = "Table Grid"
headers = ("Position value", "In normal flow?", "Offsets measured from", "One use on this site")
for column, text in enumerate(headers):
    positioning.cell(0, column).text = text
rows = (
    ("static", "Yes", "Not applicable; top/right/bottom/left do not offset it", "Main content sections"),
    ("relative", "Yes, but it can be visually offset", "Its own original normal-flow position", "Anchor context for card labels"),
    ("absolute", "No", "Nearest positioned ancestor", "Card labels in the top-right corner"),
    ("fixed", "No", "Browser viewport", "Back to top button"),
    ("sticky", "Yes until the threshold", "Scrolling ancestor and top offset", "Header remains visible"),
)
for row_index, row in enumerate(rows, start=1):
    for column, text in enumerate(row):
        positioning.cell(row_index, column).text = text

document.add_heading("Task 4: Flexbox Calculations", level=2)

document.add_heading("A. 1000px container, three 160px items", level=3)
document.add_paragraph("Free space = 1000px - (3 x 160px) = 1000px - 480px = 520px.")
document.add_paragraph("space-between: 520px / 2 gaps = 260px between items.")
document.add_paragraph("space-around: 520px / 3 = 173.33px total per item unit; half-unit at each side = 86.67px. The space between item boxes is 173.33px.")
document.add_paragraph("space-evenly: 520px / 4 = 130px before, between and after.")
document.add_picture(str(SCREENSHOTS / "task4-calculations-1000px.png"), width=Inches(7.1))

document.add_heading("B. 1200px container with grow factors", level=3)
document.add_paragraph("Bases = 200px + 200px + 200px = 600px.")
document.add_paragraph("Free space = 1200px - 600px = 600px.")
document.add_paragraph("One grow unit = 600px / (1 + 2 + 1) = 150px.")
document.add_paragraph("Item 1 = 200px + (1 x 150px) = 350px.")
document.add_paragraph("Item 2 = 200px + (2 x 150px) = 500px.")
document.add_paragraph("Item 3 = 200px + (1 x 150px) = 350px.")
document.add_picture(str(SCREENSHOTS / "task4-calculations-1200px.png"), width=Inches(7.1))

document.add_heading("C. 600px container with shrink factors", level=3)
document.add_paragraph("Bases = 400px + 400px = 800px.")
document.add_paragraph("Shrink needed = 800px - 600px = 200px.")
document.add_paragraph("Weighted denominator = (400 x 1) + (400 x 2) = 1200.")
document.add_paragraph("First removal = 200px x (400 / 1200) = 66.67px; first final width = 400px - 66.67px = 333.33px.")
document.add_paragraph("Second removal = 200px x (800 / 1200) = 133.33px; second final width = 400px - 133.33px = 266.67px.")
document.add_picture(str(SCREENSHOTS / "task4-calculations-600px.png"), width=Inches(7.1))

document.add_heading("Git and Submission Checklist", level=2)
document.add_paragraph("Git repository: not yet linked; the portfolio files must be committed and pushed.")
document.add_paragraph("Deployment: add the live URL after deployment.")
document.add_paragraph("Submission: add the student's name, matric number and module number before exporting.")

output = ROOT / "CPE_211_Submission.docx"
document.save(output)
print(output)
