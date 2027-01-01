import os
import io
import re
import time
import streamlit as st
import pymupdf as fitz
from PIL import Image, ImageOps
from dotenv import load_dotenv
from google import genai
from google.genai import types
from docx import Document
from docx.shared import Pt, Inches

load_dotenv()
API_KEY = os.getenv("GEMINI_API_KEY")

st.set_page_config(
    page_title="MedClaim Desk | Clinical Query & Justification Portal",
    page_icon="🏥",
    layout="wide",
    initial_sidebar_state="expanded",
)

CUSTOM_CSS = """
<style>
    /* Hide only Deploy button, menu, and footer while keeping sidebar toggle visible */
    #MainMenu {visibility: hidden;}
    footer {visibility: hidden;}
    .stDeployButton, [data-testid="stDeployButton"] {display: none !important;}
    [data-testid="stDecoration"] {display: none !important;}
    header[data-testid="stHeader"] {
        background: transparent !important;
    }

    /* App background & typography */
    .stApp {
        background-color: #F4F7FA;
        font-family: 'Segoe UI', -apple-system, BlinkMacSystemFont, Roboto, sans-serif;
    }

    /* Sidebar styling */
    [data-testid="stSidebar"] {
        background-color: #FFFFFF;
        border-right: 1px solid #E2E8F0;
    }

    /* Completely disable text focus & blinking cursor inside Selectbox dropdown */
    div[data-baseweb="select"] input {
        pointer-events: none !important;
        caret-color: transparent !important;
        user-select: none !important;
        opacity: 0 !important;
        width: 0px !important;
    }
    div[data-baseweb="select"] > div {
        cursor: pointer !important;
        border-radius: 8px !important;
        border-color: #CBD5E1 !important;
        background-color: #F8FAFC !important;
    }

    /* Top Header Banner */
    .hospital-banner {
        background: linear-gradient(135deg, #0F4C81 0%, #0F766E 100%);
        padding: 1.4rem 1.8rem;
        border-radius: 12px;
        color: #FFFFFF;
        margin-bottom: 1.5rem;
        box-shadow: 0 4px 14px rgba(15, 76, 129, 0.12);
    }
    .hospital-banner h1 {
        margin: 0;
        font-size: 1.65rem;
        font-weight: 700;
        letter-spacing: -0.01em;
        color: #FFFFFF;
    }
    .hospital-banner p {
        margin: 0.35rem 0 0 0;
        font-size: 0.95rem;
        color: #E0F2FE;
    }

    /* Step badges & section cards */
    .step-title {
        font-size: 1.05rem;
        font-weight: 600;
        color: #0F172A;
        margin-bottom: 0.5rem;
        display: flex;
        align-items: center;
        gap: 8px;
    }
    .step-badge {
        background-color: #0F766E;
        color: white;
        font-size: 0.78rem;
        font-weight: 700;
        padding: 2px 8px;
        border-radius: 999px;
    }

    /* Primary Button Styling */
    div.stButton > button[kind="primary"] {
        background: linear-gradient(135deg, #0F766E 0%, #0D9488 100%);
        color: white;
        border: none;
        border-radius: 8px;
        padding: 0.65rem 1.4rem;
        font-weight: 600;
        font-size: 0.95rem;
        width: 100%;
        box-shadow: 0 2px 6px rgba(15, 118, 110, 0.25);
        transition: all 0.2s ease;
    }
    div.stButton > button[kind="primary"]:hover {
        background: linear-gradient(135deg, #115E59 0%, #0F766E 100%);
        box-shadow: 0 4px 10px rgba(15, 118, 110, 0.35);
    }

    /* Download Button Styling */
    div.stDownloadButton > button {
        background-color: #0F4C81;
        color: white;
        border: none;
        border-radius: 8px;
        padding: 0.6rem 1.2rem;
        font-weight: 600;
        width: 100%;
    }
    div.stDownloadButton > button:hover {
        background-color: #0C3B66;
        color: white;
    }

    /* Empty state placeholder box */
    .empty-draft-box {
        border: 1.5px dashed #CBD5E1;
        border-radius: 10px;
        padding: 3rem 1.5rem;
        text-align: center;
        color: #64748B;
        background-color: #F8FAFC;
        margin-top: 0.5rem;
    }
</style>
"""

st.markdown(CUSTOM_CSS, unsafe_allow_html=True)

with st.sidebar:
    st.markdown("### 🏥 MedClaim Desk")
    st.caption("Clinical TPA & Scheme Desk")
    st.divider()

    if API_KEY:
        st.success("● System Online & Ready")
    else:
        st.error("● System Key Missing in .env")
        API_KEY = st.text_input("Enter System Key", type="password")

    scheme = st.selectbox(
        "Payer / Scheme Category",
        [
            "Private TPA / Health Insurance",
            "ECHS (Ex-Servicemen Contributory Health Scheme)",
            "Ayushman Bharat (PM-JAY)",
        ],
    )
    top_margin_inches = st.number_input(
        "Letterhead Top Margin (inches)",
        min_value=0.5,
        max_value=3.0,
        value=1.5,
        step=0.1,
        help="Leaves blank space at the top for pre-printed hospital letterhead.",
    )
    st.divider()
    st.caption("Compliance Note: Ensure patient identifiers are masked before upload per hospital data policy.")

st.markdown(
    """
    <div class="hospital-banner">
        <h1>Clinical Claim Justification & Query Portal</h1>
        <p>Automated, evidence-grounded medical query responses for ECHS, Ayushman Bharat (PM-JAY), and TPA desks</p>
    </div>
    """,
    unsafe_allow_html=True,
)

def clean_plain_text(text):
    text = re.sub(r"<br\s*/?>", "\n", text, flags=re.IGNORECASE)
    text = re.sub(r"^\s*(Body|Paragraphs)\s*:\s*", "", text, flags=re.MULTILINE | re.IGNORECASE)
    text = re.sub(r"^\s*#{1,6}\s*", "", text, flags=re.MULTILINE)
    text = re.sub(r"^\s*[-*_]{3,}\s*$", "", text, flags=re.MULTILINE)
    text = re.sub(r"^\s*[\*\-•]\s+", "", text, flags=re.MULTILINE)
    text = text.replace("**", "").replace("__", "").replace(chr(96), "")
    text = re.sub(r"(?<!\w)\*(?!\s)|(?<!\s)\*(?!\w)", "", text)
    lines = [line.rstrip() for line in text.splitlines()]
    cleaned = "\n".join(lines)
    cleaned = re.sub(r"\n{3,}", "\n\n", cleaned)
    return cleaned.strip()


def compress_image_to_jpeg(img, max_side=1200):
    img = ImageOps.exif_transpose(img)
    if img.mode != "RGB":
        img = img.convert("RGB")
    w, h = img.size
    if max(w, h) > max_side:
        scale = max_side / float(max(w, h))
        img = img.resize((int(w * scale), int(h * scale)), Image.Resampling.LANCZOS)
    buf = io.BytesIO()
    img.save(buf, format="JPEG", quality=65, optimize=True)
    return buf.getvalue()

def process_files_fast(uploaded_files, status_box, max_scanned_pages=24):
    contents = []
    scanned_count = 0
    text_count = 0

    priority_keywords = ("discharge", "summary", "ct", "mri", "usg", "radio", "ot", "surg", "vent", "history", "abg")
    sorted_files = sorted(
        uploaded_files,
        key=lambda f: 0 if any(k in f.name.lower() for k in priority_keywords) else 1
    )
    per_file_cap = max(4, max_scanned_pages // max(1, len(sorted_files)))

    for file in sorted_files:
        fname = file.name.lower()
        file_bytes = file.read()
        file_scans = 0

        if fname.endswith(".pdf"):
            doc = fitz.open(stream=file_bytes, filetype="pdf")
            contents.append("\n--- PDF DOCUMENT: " + file.name + " (Pages: " + str(len(doc)) + ") ---\n")
            for page_num, page in enumerate(doc):
                text = page.get_text().strip()
                if len(text) > 50:
                    text_count += 1
                    contents.append("[" + file.name + " - Page " + str(page_num + 1) + " Text]\n" + text + "\n")
                else:
                    if scanned_count >= max_scanned_pages or file_scans >= per_file_cap:
                        continue
                    scanned_count += 1
                    file_scans += 1
                    pix = page.get_pixmap(dpi=95)
                    img = Image.open(io.BytesIO(pix.tobytes("png")))
                    jpeg_bytes = compress_image_to_jpeg(img, max_side=1150)
                    contents.append("[" + file.name + " - Page " + str(page_num + 1) + " Scanned Page]")
                    contents.append(types.Part.from_bytes(data=jpeg_bytes, mime_type="image/jpeg"))
        else:
            if scanned_count < max_scanned_pages:
                scanned_count += 1
                img = Image.open(io.BytesIO(file_bytes))
                jpeg_bytes = compress_image_to_jpeg(img, max_side=1150)
                contents.append("\n--- IMAGE DOCUMENT: " + file.name + " ---")
                contents.append(types.Part.from_bytes(data=jpeg_bytes, mime_type="image/jpeg"))

    status_box.write("Prepared " + str(text_count) + " text pages and " + str(scanned_count) + " scanned images...")
    return contents


def generate_with_fallback(client, contents_list, system_prompt, status_box):
    models_to_try = ["gemini-2.5-flash", "gemini-3.5-flash-lite", "gemini-3.8-flash"]
    errors = []

    for model_name in models_to_try:
        try:
            status_box.write("Drafting clinical justification...")
            response = client.models.generate_content(
                model=model_name,
                contents=contents_list,
                config=types.GenerateContentConfig(
                    system_instruction=system_prompt,
                    temperature=0.1,
                ),
            )
            return clean_plain_text(response.text)
        except Exception as e:
            errors.append(model_name + ": " + str(e))
            time.sleep(1)
            continue
    raise Exception(" | ".join(errors))
def create_word_doc(response_text, top_margin):
    doc = Document()

    for section in doc.sections:
        section.top_margin = Inches(top_margin)
        section.bottom_margin = Inches(0.7)
        section.left_margin = Inches(0.8)
        section.right_margin = Inches(0.8)

    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Calibri"
    normal_style.font.size = Pt(11)
    normal_style.paragraph_format.space_before = Pt(0)
    normal_style.paragraph_format.space_after = Pt(4)
    normal_style.paragraph_format.line_spacing = 1.15

    cleaned = clean_plain_text(response_text)
    for line in cleaned.split("\n"):
        if line.strip() == "":
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(2)
        else:
            doc.add_paragraph(line.strip())

    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer

col1, col2 = st.columns([1.05, 1], gap="large")

with col1:
    with st.container(border=True):
        st.markdown('<div class="step-title"><span class="step-badge">1</span> Upload Patient Clinical Records</div>', unsafe_allow_html=True)
        uploaded_files = st.file_uploader(
            "History Sheet, Treatment Charts, Lab & Radiology Reports (PDF, JPG, PNG, WEBP)",
            type=["pdf", "jpg", "jpeg", "png", "webp"],
            accept_multiple_files=True,
        )

    with st.container(border=True):
        st.markdown('<div class="step-title"><span class="step-badge">2</span> Payer / TPA Query Details</div>', unsafe_allow_html=True)
        query_text = st.text_area(
            "Paste the exact query or justification request raised by ECHS / NHA / TPA:",
            height=155,
            placeholder="Example: Please justify ICU admission and package clubbing with supporting clinical notes...",
        )
        generate_btn = st.button("Generate Justification Letter", type="primary")

with col2:
    with st.container(border=True):
        st.markdown('<div class="step-title"><span class="step-badge">3</span> Letterhead-Ready Draft Response</div>', unsafe_allow_html=True)

        if generate_btn:
            if not API_KEY:
                st.error("Please add GEMINI_API_KEY to your .env file.")
            elif not uploaded_files or not query_text:
                st.warning("Please upload at least one clinical document and enter the query.")
            else:
                status_box = st.status("Processing clinical records...", expanded=True)
                try:
                    status_box.write("Reading PDFs, images, and scanned charts...")
                    contents_list = process_files_fast(uploaded_files, status_box)
                    contents_list.append("\nPAYER QUERY TO ANSWER:\n" + query_text)

                    system_prompt = (
                        "You are writing a brief, plain-text clinical letter signed by the treating doctor for " + scheme + ".\n"
                        "It will be printed on pre-printed hospital letterhead and stamped manually.\n\n"
                        "INDIAN HOSPITAL CLAIM & BILLING TERMINOLOGY (CRITICAL):\n"
                        "- 'Clubbing' or 'Package Clubbing' ALWAYS means billing/combining multiple treatment packages, specialties, or procedures in a single admission—NEVER physical finger clubbing.\n"
                        "- 'CAG stills' / 'Angio stills' means Coronary Angiography fluoroscopy still images/CD/report documentation.\n"
                        "- 'Unlisted' / 'Non-package' means procedures or implants outside standard CGHS/ECHS/PM-JAY package rates.\n"
                        "- 'Referral' / 'Emergency certificate' means justification for admission without prior ECHS polyclinic referral due to life-threatening emergency.\n"
                        "- 'LOS' / 'Extended stay' means justification for length of stay beyond standard package days.\n\n"
                        "STRICT LENGTH AND FORMATTING RULES:\n"
                        "1. Maximum 180 to 250 words total so the entire letter fits easily on one single page.\n"
                        "2. Plain text only. Never use #, *, **, _, bullet symbols, horizontal lines, HTML tags like <br>, or labels like 'Body:'.\n"
                        "3. Do NOT print any hospital name, address, accreditation, phone number, email, website, signature line underscores, or stamp/seal placeholder text.\n"
                        "4. Write in short, natural sentences like a busy consultant doctor dictating a certificate.\n\n"
                        "EXACT STRUCTURE:\n"
                        "Date: (date from record)\n"
                        "To, (payer/TPA department name from record)\n"
                        "Subject: (one short line matching the query)\n"
                        "Patient: (Name, Age/Sex, UHID, IPD No., Policy/Card No. on one or two compact lines)\n\n"
                        "Paragraphs: Answer ONLY the exact questions asked in the query, in 1 or 2 crisp paragraphs (or short numbered lines 1., 2., 3. only if multiple items were asked).\n"
                        "- For package clubbing queries, justify why each distinct clinical condition/specialty required independent management during the same admission based strictly on the file.\n"
                        "- Do NOT dump CBC, LFT, KFT, electrolytes, serology, inpatient drug lists, or unrelated past OPD visit logs unless the query specifically asks for them.\n\n"
                        "Closing:\n"
                        "Regards,\n"
                        "(Primary Treating Consultant / Operating Surgeon name, qualification, and registration number from Discharge Summary or Pre-Auth—never the Casualty/Duty MBBS doctor—with no hospital name and no seal/stamp text.)\n\n"
                        "ACCURACY RULE:\n"
                        "Use only facts directly present in the attached documents. If a requested detail is missing from the documents, state briefly in one line at the end: Note to doctor: [missing item] not found in uploaded file."
                    )

                    client = genai.Client(api_key=API_KEY)
                    draft_text = generate_with_fallback(
                        client, contents_list, system_prompt, status_box
                    )

                    st.session_state["draft_letter"] = draft_text
                    status_box.update(
                        label="Justification Letter Ready",
                        state="complete",
                        expanded=False,
                    )
                except Exception as e:
                    status_box.update(label="Unable to generate letter", state="error")
                    st.error("Processing error: " + str(e))

        if "draft_letter" in st.session_state:
            edited_letter = st.text_area(
                "Review & Edit Before Printing (Doctor Verification Required):",
                value=st.session_state["draft_letter"],
                height=390,
            )

            docx_file = create_word_doc(edited_letter, top_margin_inches)
            st.download_button(
                label="Download Letterhead Document (.docx)",
                data=docx_file,
                file_name="Claim_Justification_Response.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            )
        else:
            st.markdown(
                """
                <div class="empty-draft-box">
                    <div style="font-size: 2rem; margin-bottom: 0.5rem;">📄</div>
                    <div style="font-weight: 600; color: #334155; margin-bottom: 0.25rem;">No Draft Generated Yet</div>
                    <div style="font-size: 0.88rem;">Upload patient records on the left and enter the payer query to generate a single-page clinical justification letter.</div>
                </div>
                """,
                unsafe_allow_html=True,
            )
