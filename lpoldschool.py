import streamlit as st
import google.generativeai as genai
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from io import BytesIO

# --- 1. CONFIGURATION ---
st.set_page_config(page_title="English Lesson Planner", layout="wide")
st.title("🎓 SMART LESSON PLANNER (ENGLISH EDITION)")

# --- MAIN PAGE CONFIGURATION & USER API KEY BAR (AT THE VERY TOP) ---
user_api_key = st.text_input(
    "🔑 ENTER YOUR GEMINI API KEY:", 
    type="password", 
    help="Get your API key from Google AI Studio using your Gmail account."
)

# Helper function to dynamically check and load models based on the user's key
def get_working_model(api_key):
    try:
        genai.configure(api_key=api_key)
        for m in genai.list_models():
            if 'generateContent' in m.supported_generation_methods:
                return m.name
    except Exception as e:
        st.error(f"INVALID API KEY OR CONNECTION ERROR: {str(e)}")
        return None
    return "models/gemini-1.5-flash"  # Default fallback


# Process model assignment if the key is provided
selected_model_name = None
if user_api_key:
    selected_model_name = get_working_model(user_api_key)
    if selected_model_name:
        st.info(f"SYSTEM CONNECTED. ACTIVE MODEL: {selected_model_name.upper()}")
else:
    st.warning("⚠️ PLEASE ENTER YOUR PERSONAL GEMINI API KEY ABOVE TO START.")


# --- 2. AI GENERATION ENGINE (ENGLISH LANGUAGE SPECIFIC) ---
def generate_eng_plan(topic, syllabus, extra_context, api_key, model_name):
    genai.configure(api_key=api_key)
    model = genai.GenerativeModel(model_name)
    
    prompt = f"""
    Topic: {topic}. Syllabus Code / Content Standard: {syllabus}. Additional Context: {extra_context}.
    Generate a professional lesson plan completely in English.
    
    CRITICAL TEXT FORMATTING RULES:
    1. DO NOT use double asterisks (**) anywhere in the output.
    2. Ensure every single section title (starting with SECTION:) is written in full CAPITAL LETTERS.
    3. DO NOT use bullet points or dashes. Use a numbering system (1, 2, 3...) for all itemized lists.
    
    Structure the output with these exact markers for document cell partitioning:
    
    SECTION: TOPIC AND SYLLABUS CODE
    {topic.upper()} ({syllabus.upper()})
    
    SECTION: LESSON OBJECTIVES
    [4 points using numbers 1 to 4]
    
    SECTION: LESSON OUTCOMES
    [4 points using numbers 1 to 4]
    
    SECTION: SUCCESS CRITERIA
    [4 points using numbers 1 to 4]
    
    SECTION: PREREQUISITE
    [1 point using number 1]
    
    SECTION: KEYWORDS
    [6 items using numbers 1 to 6]
    
    SECTION: HIGH ORDER THINKING SKILLS (HOTS) QUESTIONS
    [4 different high order questions using numbers 1 to 4]
    
    SECTION: DIFFERENTIATED LEARNING STRATEGY (GREEN GROUP - HIGH ACHIEVERS)
    1. High Achiever Student Differentiated Activity: [Activity details]
    
    SECTION: DIFFERENTIATED LEARNING STRATEGY (YELLOW GROUP - MEDIUM ACHIEVERS)
    1. Medium Achiever Student Differentiated Activity: [Activity details]
    
    SECTION: DIFFERENTIATED LEARNING STRATEGY (RED GROUP - LOW ACHIEVERS)
    1. Low Achiever Student Differentiated Activity: [Activity details]
    
    SECTION: ASSESSMENT FOR HIGH ACHIEVER STUDENTS
    [1 specific task/assessment entry using number 1]
    
    SECTION: ASSESSMENT FOR MEDIUM ACHIEVER STUDENTS
    [1 specific task/assessment entry using number 1]
    
    SECTION: ASSESSMENT FOR LOW ACHIEVER STUDENTS
    [1 specific task/assessment entry using number 1]
    
    SECTION: BLENDED LEARNING ACTIVITY ONE (15 MINUTES)
    [Technology/digital integration activity description, teacher preparation, and student tasks using numbers 1, 2, 3...]
    
    SECTION: BLENDED LEARNING ACTIVITY TWO (15 MINUTES)
    [Technology/digital integration activity description, teacher preparation, and student tasks using numbers 1, 2, 3...]
    
    SECTION: PLENARY
    [Lesson closure/summary activity details using numbers 1, 2...]
    
    SECTION: HOMEWORK TASK
    [Follow-up extension task for students using number 1]
    """
    try:
        response = model.generate_content(prompt)
        return response.text.replace("**", "")
    except Exception as e:
        return f"SYSTEM ERROR: {str(e)}"


# --- 3. WORD DOCUMENT EXPORT ENGINE (PORTRAIT, CUSTOM MARGINS & TOP PAGE NUMBERS) ---
def add_page_number(run):
    """Helper function to inject dynamic page numbering XML into Word header"""
    fldChar1 = OxmlElement('w:fldChar')
    fldChar1.set(qn('w:fldCharType'), 'begin')
    instrText = OxmlElement('w:instrText')
    instrText.set(qn('xml:space'), 'preserve')
    instrText.text = "PAGE"
    fldChar2 = OxmlElement('w:fldChar')
    fldChar2.set(qn('w:fldCharType'), 'separate')
    fldChar3 = OxmlElement('w:fldChar')
    fldChar3.set(qn('w:fldCharType'), 'end')
    
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)

def create_word_export(topic, syllabus, text):
    doc = Document()
    
    # 3a. Page Setup (Portrait, Width: 8.5", Height: 11.5", Margins: 0.4")
    section_geo = doc.sections[0]
    section_geo.page_width = Inches(8.5)
    section_geo.page_height = Inches(11.5)
    section_geo.top_margin = Inches(0.4)
    section_geo.bottom_margin = Inches(0.4)
    section_geo.left_margin = Inches(0.4)
    section_geo.right_margin = Inches(0.4)
    
    # 3b. Dynamic Page Numbering at TOP and MIDDLE alignment
    header = section_geo.header
    header_p = header.paragraphs[0]
    header_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    header_run = header_p.add_run()
    header_run.font.name = 'Arial'
    header_run.font.size = Pt(10)
    add_page_number(header_run)

    # 3c. Global Typography Styles Override (Arial, 14pt, 1.0 Line Spacing)
    style = doc.styles['Normal']
    font = style.font
    font.name = 'Arial'
    font.size = Pt(14)  # 14 points font size enforced
    
    p_format = style.paragraph_format
    p_format.line_spacing = 1.0  # 1 paragraph / single spacing enforced
    p_format.space_after = Pt(12)

    # Document Title Block
    title_p = doc.add_paragraph()
    run_title = title_p.add_run(f'LESSON PLAN: {topic.upper()}')
    run_title.bold = True
    run_title.font.size = Pt(16)

    # 3d. Administrative Header Table (English Labels)
    admin_table = doc.add_table(rows=3, cols=4)
    admin_table.style = 'Table Grid'
    labels = [
        ["DATE:", "DAY:"], 
        ["VENUE / LAB NO:", "WEEK NO:"], 
        ["NO. OF STUDENTS:", "DURATION (MINS):"]
    ]
    for r in range(3):
        admin_table.cell(r, 0).paragraphs[0].add_run(labels[r][0]).bold = True
        admin_table.cell(r, 2).paragraphs[0].add_run(labels[r][1]).bold = True
    doc.add_paragraph()

    # 3e. Content Parsing & Table Boxing
    sections = text.split('SECTION:')
    for section in sections:
        if not section.strip(): 
            continue
            
        lines = section.strip().split('\n')
        title = lines[0].strip().upper().replace("**", "")  # Enforce FULL CAPITAL LETTERS
        body_content = "\n".join(lines[1:])

        p_sec = doc.add_paragraph()
        p_sec.add_run(title).bold = True

        table = doc.add_table(rows=1, cols=1)
        table.style = 'Table Grid'
        cell_p = table.cell(0, 0).paragraphs[0]
        cell_p.paragraph_format.line_spacing = 1.0
        
        cleaned_body = body_content.strip().replace("**", "")
        cell_p.add_run(cleaned_body if cleaned_body else "No content generated.")
        doc.add_paragraph()

    # 3f. Principal / HOD Verification Block at the end
    doc.add_page_break()
    p_hod = doc.add_paragraph()
    p_hod.add_run("PRINCIPAL / HOD APPROVAL & REMARKS").bold = True
    
    hod_table = doc.add_table(rows=3, cols=2)
    hod_table.style = 'Table Grid'
    hod_table.cell(0, 0).paragraphs[0].add_run("REMARK:").bold = True
    hod_table.cell(0, 1).paragraphs[0].add_run("SIGNATURE & DEPARTMENT STAMP:").bold = True
    hod_table.rows[1].height = Pt(50)  # Spacing allowance for signatures
    hod_table.cell(2, 0).paragraphs[0].add_run("DATE CHECKED:").bold = True
    hod_table.cell(2, 1).paragraphs[0].add_run("NAME:").bold = True

    # Adjust inner spacing across cell tables formatting parameters safely
    for row in admin_table.rows:
        for cell in row.cells: cell.paragraphs[0].paragraph_format.line_spacing = 1.0
    for row in hod_table.rows:
        for cell in row.cells: cell.paragraphs[0].paragraph_format.line_spacing = 1.0

    bio = BytesIO()
    doc.save(bio)
    bio.seek(0)
    return bio


# --- 4. MAIN USER INTERFACE ---
st.write("---")
u_topic = st.text_input("LESSON TOPIC / TITLE:")
u_syllabus = st.text_input("SYLLABUS CODE / CONTENT STANDARD:")
u_extra = st.text_area("SPECIFIC CONTEXT / TEACHING AIDS (OPTIONAL):")

if st.button("🚀 GENERATE LESSON PLAN", type="primary"):
    if not user_api_key:
        st.error("❌ CONFIGURATION ERROR! PLEASE INPUT YOUR GOOGLE GEMINI API KEY AT THE TOP OF THE PAGE FIRST.")
    elif not u_topic or not u_syllabus:
        st.error("❌ PLEASE PROVIDE BOTH A LESSON TOPIC AND A SYLLABUS CODE.")
    else:
        with st.spinner("AI is crafting your English Lesson Plan..."):
            result = generate_eng_plan(u_topic, u_syllabus, u_extra, user_api_key, selected_model_name)
            st.session_state['eng_lp_out'] = result

if 'eng_lp_out' in st.session_state:
    st.divider()
    st.subheader("👁️ AI PREVIEW")
    st.text_area("PREVIEW GENERATED LESSON PLAN CONTENT", st.session_state['eng_lp_out'], height=350)
    
    doc_file = create_word_export(u_topic, u_syllabus, st.session_state['eng_lp_out'])
    st.download_button(
        label="📥 DOWNLOAD OFFICIAL WORD VERSION (.DOCX)", 
        data=doc_file, 
        file_name=f"LP_ENG_{u_topic.upper().replace(' ', '_')}.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    )

# --- FOOTER SECTION ---
st.markdown("---") 
st.markdown(
    """
    <div style='text-align: center; color: grey; font-size: 0.8em;'>
        <p><b>Smart English Lesson Plan AI-Generator v1.0</b></p>
        <p>Developed & Conceptualized by: <b>[Hajah Nurul Haziqah @ Hjh Hartini Hj Nordin]</b></p>
        <p>© 2026 BSc(Honors) in Computer Science, University of Strathclyde</p>
    </div>
    """,
    unsafe_allow_html=True
)
