from flask import Flask, render_template, request, send_file
from docx import Document
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from docx.oxml.ns import qn
import tempfile
import uuid
import os

app = Flask(__name__)

@app.route('/')
def home():
    return render_template("index.html")

@app.route('/generate', methods=['POST'])
def generate_resume():

    # Get form inputs
    name = request.form['name']
    role=request.form['role']
    phone = request.form['number']
    email = request.form['email']
    school = request.form['school']
    skills = request.form['skills']
    exp = request.form['Experiences']

    # Create DOCX
    doc = Document()

    # Title
    title = doc.add_heading(name, level=0)
    title.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    # Role 
    doc.add_paragraph(f"{role}")
    # Contact info
    doc.add_heading("Contact Section",level=1)
    doc.add_paragraph(f"Phone Number {phone}")
    doc.add_paragraph(f"Email {email}")
    doc.add_paragraph(f"School/College: {school}")

    # Profile summary
    doc.add_heading("Profile Section", level=1)
    summary = (
        f"Hello World! This is {name}."
        f"I am an Tech-enthusiastic learner with strong skills in "
        f"{skills}. Known for dedication, passion for technology, "
        f"and ability to adapt quickly."
        f"Also coding and developing is not a option, rather obviously a choice for me"

    )
    doc.add_paragraph(summary)

    # Skills section
    doc.add_heading("Skills Section", level=1)
    skill_list = skills.split(",")
    for s in skill_list:
        doc.add_paragraph(s.strip(), style='List Bullet')

    # Experience section
    doc.add_heading("Experience Section ", level=1)
    exp_list = exp.split("\n")
    for e in exp_list:
        if e.strip():
            doc.add_paragraph(e.strip(), style='List Bullet')

    # Developer footer
    doc.add_paragraph("\nGenerated using Online  Resume Builder © 2025")
    doc.add_paragraph("\nDeveloped by SRIJAN KUNDU")
    # Use system TEMP directory (safe)
    temp_dir = tempfile.gettempdir()

    # Save DOCX
    filename_docx = f"resume_{uuid.uuid4().hex}.docx"
    filepath_docx = os.path.join(temp_dir, filename_docx)
    doc.save(filepath_docx)
    return send_file(filepath_docx, as_attachment=True, download_name="Resume.docx")


if __name__ == "__main__":
    app.run(debug=True)
