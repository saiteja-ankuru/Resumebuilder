"""Build a sample .docx template with Jinja2 placeholders for end-to-end testing."""
from docx import Document
from docx.shared import Pt
from pathlib import Path

doc = Document()

# Header
title = doc.add_paragraph()
title.alignment = 1  # center
run = title.add_run("Jane Doe")
run.bold = True
run.font.size = Pt(18)

contact = doc.add_paragraph("Senior Engineer | jane@example.com | +1 555-0100")
contact.alignment = 1

doc.add_paragraph()

# Summary
h = doc.add_paragraph()
h.add_run("Professional Summary").bold = True
doc.add_paragraph("{%p for b in SUMMARY %}")
doc.add_paragraph("{{ b }}", style="List Bullet")
doc.add_paragraph("{%p endfor %}")

# Experience block 1
h2 = doc.add_paragraph()
h2.add_run("ACME Corp | Senior Engineer | 2022 - Present").bold = True
r = doc.add_paragraph()
r.add_run("Responsibilities:").bold = True
doc.add_paragraph("{%p for b in ACME_BULLETS %}")
doc.add_paragraph("{{ b }}", style="List Bullet")
doc.add_paragraph("{%p endfor %}")
e = doc.add_paragraph()
e.add_run("Environment: ").bold = True
e.add_run("{{ ACME_ENV }}")

# Experience block 2
h3 = doc.add_paragraph()
h3.add_run("Globex Inc | Engineer | 2019 - 2022").bold = True
r2 = doc.add_paragraph()
r2.add_run("Responsibilities:").bold = True
doc.add_paragraph("{%p for b in GLOBEX_BULLETS %}")
doc.add_paragraph("{{ b }}", style="List Bullet")
doc.add_paragraph("{%p endfor %}")
e2 = doc.add_paragraph()
e2.add_run("Environment: ").bold = True
e2.add_run("{{ GLOBEX_ENV }}")

out = Path(__file__).parent / "sample_template.docx"
doc.save(out)
print(f"Saved: {out}")
