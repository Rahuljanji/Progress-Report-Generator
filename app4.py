import streamlit as st
st.set_page_config(page_title="Innomatics Progress Card", layout="wide")

import streamlit_authenticator as stauth
from docx import Document
from docx.shared import Inches, RGBColor, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from io import BytesIO
from datetime import datetime

# =====================================================
# LOGIN CONFIGURATION (USING SECRETS)
# =====================================================

names = st.secrets["auth"]["names"]
usernames = st.secrets["auth"]["usernames"]
passwords = st.secrets["auth"]["passwords"]   # Already hashed

credentials = {
    "usernames": {
        usernames[i]: {
            "name": names[i],
            "password": passwords[i]
        } for i in range(len(usernames))
    }
}

authenticator = stauth.Authenticate(
    credentials,
    "progress_report_cookie",
    "abcdef",
    cookie_expiry_days=1
)

authenticator.login(location="main")

authentication_status = st.session_state.get("authentication_status")
name = st.session_state.get("name")
username = st.session_state.get("username")

# =====================================================
# AFTER LOGIN
# =====================================================

if authentication_status:

    authenticator.logout("Logout", "sidebar")
    st.success(f"Welcome {name}")
    st.title("📊 INNOMATICS RESEARCH LABS - STUDENT PROGRESS CARD")

    # ==========================
    # STUDENT DETAILS
    # ==========================
    st.markdown("## 👨‍🎓 Student Information")

    col1, col2 = st.columns(2)

    with col1:
        student_name = st.text_input("Student Name")
        email = st.text_input("Email ID")
        enrollment = st.text_input("Enrollment ID")

    with col2:
        batch = st.text_input("Batch Number")
        mentor = st.text_input("Mentor Name")
        ongoing = st.text_input("Ongoing Module")
        overall_remark = st.text_area("Overall Performance Remark")

    # ==========================
    # MODULE INPUT FUNCTION
    # ==========================
    def module_input(title):
        st.markdown(f"### 🔴 {title}")
        c1, c2 = st.columns(2)

        with c1:
            attendance = st.text_input(f"{title} - Attendance (%)")
            daily = st.text_input(f"{title} - Daily Tasks")
            quizzes = st.text_input(f"{title} - Quizzes")

        with c2:
            assignments = st.text_input(f"{title} - Assignments")
            project = st.text_input(f"{title} - Project")
            certificate = st.text_input(f"{title} - Certificate")

        return attendance, daily, quizzes, assignments, project, certificate

    st.markdown("## 📘 Module Details")

    py = module_input("Python Module")
    eda = module_input("EDA Module")
    stats = module_input("Statistics Module")
    sql = module_input("SQL Module")
    powerbi = module_input("Power BI Module")
    ml = module_input("Machine Learning Module")

    st.markdown("### 🔴 Job Fitment Assessment")
    job_nov = st.text_input("November Score")
    job_jan = st.text_input("January Score")

    # =====================================================
    # GENERATE REPORT
    # =====================================================
    if st.button("Generate Official 2-Page Progress Card"):

        doc = Document()

        section = doc.sections[0]
        section.top_margin = Inches(0.6)
        section.bottom_margin = Inches(0.6)
        section.left_margin = Inches(0.7)
        section.right_margin = Inches(0.7)

        # HEADER
        inst = doc.add_paragraph()
        inst.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = inst.add_run("INNOMATICS RESEARCH LABS\n")
        r.bold = True
        r.font.size = Pt(18)
        r.font.color.rgb = RGBColor(200, 0, 0)

        title = doc.add_paragraph("STUDENT PROGRESS CARD")
        title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        title.runs[0].bold = True
        title.runs[0].font.size = Pt(13)

        doc.add_paragraph(f"Date: {datetime.today().strftime('%d-%m-%Y')}")
        doc.add_paragraph("")

        # STUDENT INFO TABLE
        info_table = doc.add_table(rows=3, cols=2)
        info_table.style = "Table Grid"

        info_data = [
            ("Student Name", student_name),
            ("Email", email),
            ("Enrollment ID", enrollment),
            ("Batch Number", batch),
            ("Mentor Name", mentor),
            ("Ongoing Module", ongoing)
        ]

        i = 0
        for row in info_table.rows:
            for cell in row.cells:
                if i < len(info_data):
                    label, value = info_data[i]
                    p = cell.paragraphs[0]
                    r1 = p.add_run(f"{label}: ")
                    r1.bold = True
                    p.add_run(value)
                    i += 1

        doc.add_paragraph("")

        # Attendance Color Logic
        def attendance_color(value):
            try:
                percent = int(value.replace("%", "").strip())
                return RGBColor(255, 0, 0) if percent < 60 else RGBColor(0, 128, 0)
            except:
                return RGBColor(0, 0, 0)

        def add_module(title, data):
            heading = doc.add_paragraph()
            run = heading.add_run(title)
            run.bold = True
            run.font.size = Pt(12)
            run.font.color.rgb = RGBColor(200, 0, 0)

            table = doc.add_table(rows=6, cols=2)
            table.style = "Table Grid"

            labels = [
                "Attendance",
                "Daily Tasks",
                "Quizzes",
                "Assignments",
                "Project",
                "Certificate"
            ]

            for i, label in enumerate(labels):
                p1 = table.rows[i].cells[0].paragraphs[0]
                r1 = p1.add_run(label)
                r1.bold = True

                p2 = table.rows[i].cells[1].paragraphs[0]
                r2 = p2.add_run(data[i])

                if label == "Attendance":
                    r2.font.color.rgb = attendance_color(data[i])

            doc.add_paragraph("")

        # PAGE 1
        add_module("Module 1 : Python Programming", py)
        add_module("Module 2 : Data Analysis Using Python", eda)
        add_module("Module 3 : Advanced Statistics", stats)

        doc.add_page_break()

        # PAGE 2
        add_module("Module 4 : Data Base (SQL)", sql)
        add_module("Module 5 : Reporting Tool (POWER BI)", powerbi)
        add_module("Module 6 : Machine Learning", ml)

        # Job Fitment
        heading = doc.add_paragraph()
        r = heading.add_run("Job Fitment Assessment")
        r.bold = True
        r.font.color.rgb = RGBColor(200, 0, 0)

        job_table = doc.add_table(rows=2, cols=2)
        job_table.style = "Table Grid"

        job_table.rows[0].cells[0].paragraphs[0].add_run("November").bold = True
        job_table.rows[0].cells[1].paragraphs[0].add_run(job_nov)

        job_table.rows[1].cells[0].paragraphs[0].add_run("January").bold = True
        job_table.rows[1].cells[1].paragraphs[0].add_run(job_jan)

        doc.add_paragraph("")

        remark = doc.add_paragraph()
        rr = remark.add_run("Overall Performance Remark")
        rr.bold = True
        rr.font.color.rgb = RGBColor(200, 0, 0)

        doc.add_paragraph(overall_remark)

        doc.add_paragraph("\n")

        sign = doc.add_paragraph("______________________________")
        sign.alignment = WD_ALIGN_PARAGRAPH.RIGHT

        manager = doc.add_paragraph("Manager Signature")
        manager.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        manager.runs[0].bold = True

        buffer = BytesIO()
        doc.save(buffer)
        buffer.seek(0)

        st.success("2-Page Official Progress Card Generated!")

        st.download_button(
            label="📥 Download Progress Card",
            data=buffer,
            file_name=f"{student_name}_Progress_Card.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        )

elif authentication_status is False:
    st.error("Username/password incorrect")

elif authentication_status is None:
    st.warning("Please enter your login credentials")
