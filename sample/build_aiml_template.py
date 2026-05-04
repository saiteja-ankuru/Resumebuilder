"""
Build a realistic AI/ML resume template — multiple companies, full structure.
This is the kind of template a real user would upload, with `{%p ... %}` for-loops
and `{{ KEY }}` placeholders for environments.

Pair this with the JSON output from converting an actual resume.
"""
from docx import Document
from docx.shared import Pt
from pathlib import Path

doc = Document()

# Default font
style = doc.styles["Normal"]
style.font.name = "Calibri"
style.font.size = Pt(11)

# Header
title = doc.add_paragraph()
title.alignment = 1
run = title.add_run("Sai Teja Ankuru")
run.bold = True
run.font.size = Pt(18)

subtitle = doc.add_paragraph()
subtitle.alignment = 1
sr = subtitle.add_run("Lead AI/ML Engineer")
sr.bold = True
sr.font.size = Pt(13)

contact = doc.add_paragraph()
contact.alignment = 1
contact.add_run("saiteja.ankuru1@gmail.com | 571-489-7670")

doc.add_paragraph()

# Professional Summary
hp = doc.add_paragraph()
hp.add_run("PROFESSIONAL SUMMARY").bold = True
doc.add_paragraph("{%p for b in SUMMARY %}")
doc.add_paragraph("{{ b }}", style="List Bullet")
doc.add_paragraph("{%p endfor %}")

doc.add_paragraph()

# Experience header
exp = doc.add_paragraph()
exp.add_run("PROFESSIONAL EXPERIENCE").bold = True

# --- BCBS ---
h1 = doc.add_paragraph()
h1.add_run("BCBS, Richardson, TX | Feb 2024 – Present").bold = True
r1 = doc.add_paragraph()
r1.add_run("Lead AI/ML Engineer (Healthcare & Generative AI)").bold = True
doc.add_paragraph().add_run("Responsibilities:").bold = True
doc.add_paragraph("{%p for b in BCBS_BULLETS %}")
doc.add_paragraph("{{ b }}", style="List Bullet")
doc.add_paragraph("{%p endfor %}")
e1 = doc.add_paragraph()
e1.add_run("Environment: ").bold = True
e1.add_run("{{ BCBS_ENV }}")

doc.add_paragraph()

# --- Best Buy ---
h2 = doc.add_paragraph()
h2.add_run("Best Buy, Richfield, MN | Jul 2022 – Jan 2024").bold = True
r2 = doc.add_paragraph()
r2.add_run("Senior AI/ML Engineer").bold = True
doc.add_paragraph().add_run("Responsibilities:").bold = True
doc.add_paragraph("{%p for b in BEST_BUY_BULLETS %}")
doc.add_paragraph("{{ b }}", style="List Bullet")
doc.add_paragraph("{%p endfor %}")
e2 = doc.add_paragraph()
e2.add_run("Environment: ").bold = True
e2.add_run("{{ BEST_BUY_ENV }}")

doc.add_paragraph()

# --- Nationwide ---
h3 = doc.add_paragraph()
h3.add_run("Nationwide Mutual Insurance, Columbus, OH | Sep 2021 – Apr 2022").bold = True
r3 = doc.add_paragraph()
r3.add_run("AI/ML Engineer").bold = True
doc.add_paragraph().add_run("Responsibilities:").bold = True
doc.add_paragraph("{%p for b in NATIONWIDE_MUTUAL_INSURANCE_BULLETS %}")
doc.add_paragraph("{{ b }}", style="List Bullet")
doc.add_paragraph("{%p endfor %}")
e3 = doc.add_paragraph()
e3.add_run("Environment: ").bold = True
e3.add_run("{{ NATIONWIDE_MUTUAL_INSURANCE_ENV }}")

doc.add_paragraph()

# --- Wavelabs ---
h4 = doc.add_paragraph()
h4.add_run("Wavelabs Technologies, Hyderabad, India | Apr 2017 – Oct 2019").bold = True
r4 = doc.add_paragraph()
r4.add_run("Data Scientist").bold = True
doc.add_paragraph().add_run("Responsibilities:").bold = True
doc.add_paragraph("{%p for b in WAVELABS_TECHNOLOGIES_BULLETS %}")
doc.add_paragraph("{{ b }}", style="List Bullet")
doc.add_paragraph("{%p endfor %}")
e4 = doc.add_paragraph()
e4.add_run("Environment: ").bold = True
e4.add_run("{{ WAVELABS_TECHNOLOGIES_ENV }}")

doc.add_paragraph()

# --- ADP ---
h5 = doc.add_paragraph()
h5.add_run("ADP, Hyderabad, India | Jan 2014 – Mar 2017").bold = True
r5 = doc.add_paragraph()
r5.add_run("Data Scientist I").bold = True
doc.add_paragraph().add_run("Responsibilities:").bold = True
doc.add_paragraph("{%p for b in ADP_BULLETS %}")
doc.add_paragraph("{{ b }}", style="List Bullet")
doc.add_paragraph("{%p endfor %}")
e5 = doc.add_paragraph()
e5.add_run("Environment: ").bold = True
e5.add_run("{{ ADP_ENV }}")

out = Path(__file__).parent / "aiml_resume_template.docx"
doc.save(out)
print(f"Saved: {out}")
