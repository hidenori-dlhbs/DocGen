"""Creates sample_data.xlsx and sample_template.docx so you can try the app."""
import pandas as pd
from docx import Document
from docx.shared import Pt

pd.DataFrame({
    "Name": ["Asha Devi", "Rahul Sharma", "Mina Das"],
    "Roll No": [101, 102, 103],
    "Course": ["B.Sc Physics", "B.A. English", "B.Com"],
    "Date": pd.to_datetime(["2026-01-10", "2026-01-11", "2026-01-12"]),
    "Marks": [88.5, 76, 91.25],
}).to_excel("sample_data.xlsx", index=False)

d = Document()
sec = d.sections[0]
sec.header.paragraphs[0].text = "Government College - Certificate No. {{Roll No}}"
d.add_heading("CERTIFICATE", 0)
p = d.add_paragraph("This is to certify that ")
r = p.add_run("{{Name}}"); r.bold = True
p.add_run(" (Roll No. ")
p.add_run("{{Roll No}}")
p.add_run(") has completed the course ")
p.add_run("<<Course>>").italic = True
p.add_run(" on {{Date}}.")
t = d.add_table(rows=1, cols=2); t.style = "Table Grid"
t.cell(0, 0).text = "Marks obtained"; t.cell(0, 1).text = "{{Marks}}"
d.add_paragraph("\nPrincipal")
d.save("sample_template.docx")
print("sample files created")
