# app.py
import streamlit as st
import os
import io
import re
import json
import time
import html
from dotenv import load_dotenv
from jsonschema import validate, ValidationError
from docx import Document
from docx.enum.text import WD_COLOR_INDEX
from docx.shared import RGBColor

# --- Gemini SDK for form-filling chat ---
from google import genai

# ============================
# === ENVIRONMENT VARIABLES ===
# ============================
load_dotenv()

# ============================
# === PATH CONFIGURATION ======
# ============================
# Get the absolute path of the directory containing this script
BASE_DIR = os.path.dirname(os.path.abspath(__file__))

def get_template_path(filename):
    """Returns the absolute path to a template file."""
    return os.path.join(BASE_DIR, filename)

# ============================
# === STREAMLIT PAGE CONFIG ===
# ============================
st.set_page_config(
    page_title="Legal Aid AI | Document Assistant",
    page_icon="⚖️",
    layout="wide",
    initial_sidebar_state="collapsed"
)

# Custom CSS for a professional, premium aesthetic
st.markdown(
    """
<style>
/* Dark Gradient Background */
.stApp {
    background: linear-gradient(135deg, #0a0e27 0%, #1a1f3a 25%, #2d1b4e 50%, #1a1f3a 75%, #0a0e27 100%);
    background-attachment: fixed;
}

/* Custom scrollbar */
::-webkit-scrollbar {
    width: 10px;
    height: 10px;
}

::-webkit-scrollbar-track {
    background: rgba(255, 255, 255, 0.05);
    border-radius: 10px;
}

::-webkit-scrollbar-thumb {
    background: linear-gradient(180deg, #667eea 0%, #764ba2 100%);
    border-radius: 10px;
}

/* Title styling */
.main-title {
    font-size: 42px;
    font-weight: 800;
    background: linear-gradient(135deg, #667eea 0%, #764ba2 50%, #f093fb 100%);
    -webkit-background-clip: text;
    -webkit-text-fill-color: transparent;
    text-align: center;
    margin-bottom: 10px;
    text-shadow: 0 0 30px rgba(102, 126, 234, 0.5);
}

.subtitle {
    color: #b8c5d6;
    text-align: center;
    font-size: 16px;
    margin-bottom: 30px;
    font-weight: 300;
}

/* Sections & Boxes */
.preview-box {
    background: rgba(255, 255, 255, 0.03);
    color: #e8eef7;
    padding: 24px;
    border-radius: 16px;
    border: 1px solid rgba(255, 255, 255, 0.1);
    backdrop-filter: blur(10px);
    font-family: inherit;
    line-height: 1.8;
    overflow: auto;
}

.chat-container {
    background: rgba(255, 255, 255, 0.03);
    border-radius: 16px;
    border: 1px solid rgba(255, 255, 255, 0.1);
    height: 600px;
    display: flex;
    flex-direction: column;
    overflow: hidden;
}

.chat-messages {
    flex: 1;
    overflow-y: auto;
    padding: 20px;
}

.msg {
    padding: 12px 16px;
    margin: 8px 0;
    border-radius: 12px;
}

.user .msg {
    background: rgba(102, 126, 234, 0.15);
    border-left: 3px solid #667eea;
}

.assistant .msg {
    background: rgba(255, 255, 255, 0.05);
    border-left: 3px solid rgba(255, 255, 255, 0.2);
}

.validation-success {
    background: rgba(17, 153, 142, 0.2);
    border-left: 4px solid #11998e;
    padding: 16px;
    border-radius: 12px;
    color: #6ee7b7;
}

.tips-box {
    background: rgba(102, 126, 234, 0.08);
    border-radius: 12px;
    padding: 16px;
}
</style>
""",
    unsafe_allow_html=True,
)

st.markdown('<div class="main-title">⚖️ Legal Aid AI</div>', unsafe_allow_html=True)
st.markdown('<div class="subtitle">Intelligent Document Automation & Legal Assistance</div>', unsafe_allow_html=True)

# ============================
# === RTI CONFIG (Structured) ==
# ============================
RTI_SCHEMA = {
    "type": "object",
    "properties": {
        "FormType": {"type": "string"},
        "Applicant": {
            "type": "object",
            "properties": {
                "Name": {"type": "string"}, "Address": {"type": "string"},
                "Email": {"type": "string"}, "TelNo": {"type": "string"},
                "Residence": {"type": "string"}
            },
            "required": ["Name", "Address", "Email", "TelNo", "Residence"]
        },
        "PIO": {
            "type": "object",
            "properties": {
                "AddressLine1": {"type": "string"}, "AddressLine2": {"type": "string"},
                "Department": {"type": "string"}
            },
            "required": ["AddressLine1", "AddressLine2", "Department"]
        },
        "Information": {
            "type": "object",
            "properties": {
                "Details": {"type": "string"}, "Period": {"type": "string"},
                "Others": {"type": "string"}
            },
            "required": ["Details", "Period", "Others"]
        },
        "Fee": {
            "type": "object",
            "properties": {
                "ReceiptNo": {"type": "string"}, "ReceiptDate": {"type": "string"}
            },
            "required": ["ReceiptNo", "ReceiptDate"]
        },
        "Application": {
            "type": "object",
            "properties": {
                "Place": {"type": "string"}, "Date": {"type": "string"}
            },
            "required": ["Place", "Date"]
        }
    },
    "required": ["FormType", "Applicant", "PIO", "Information", "Fee", "Application"]
}

RTI_SYSTEM_PROMPT = """
You are an assistant that helps users fill an RTI application (Form-1) by asking questions in natural language.
Collect all required fields, clarify ambiguity, and only issue the final JSON when the form is complete.
Required Fields: Applicant (Name, Address, Email, TelNo, Residence), PIO Details (Address, Department), Information Requested (Details, Period), and Fee Receipt details.
Output ONLY a single JSON object when finished.
"""

def build_mapping_rti(data):
    return {
        "{{Name}}": data["Applicant"]["Name"],
        "{{Address}}": data["Applicant"]["Address"],
        "{{Email}}": data["Applicant"]["Email"],
        "{{TelNo}}": data["Applicant"]["TelNo"],
        "{{Residence}}": data["Applicant"]["Residence"],
        "{{Address 1}}": data["PIO"]["AddressLine1"],
        "{{Address 2}}": data["PIO"]["AddressLine2"],
        "{{Department}}": data["PIO"]["Department"],
        "{{Information}}": data["Information"]["Details"],
        "{{Period}}": data["Information"]["Period"],
        "{{Others}}": data["Information"]["Others"],
        "{{receiptNo}}": data["Fee"]["ReceiptNo"],
        "{{receiptDate}}": data["Fee"]["ReceiptDate"],
        "{{place}}": data["Application"]["Place"],
        "{{date}}": data["Application"]["Date"],
    }

# ============================
# === CORE UTILITIES =========
# ============================

def extract_placeholders_from_docx(doc: Document):
    ph = set()
    def scan_text(t):
        if not t: return
        for m in re.finditer(r"\{\{(.*?)\}\}", t):
            key = m.group(1).strip()
            if key: ph.add(key)
    for p in doc.paragraphs: scan_text(p.text)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells: scan_text(cell.text)
    return sorted(ph)

def build_flat_schema_from_keys(keys):
    return {"type": "object", "properties": {k: {"type": "string"} for k in keys}, "required": keys}

def build_system_prompt_from_keys(form_name, keys):
    keys_list = ", ".join([f"{{{{{k}}}}}" for k in keys])
    return f"Assistant for {form_name}. Ask for: {keys_list}. Output ONLY flat JSON when done."

def build_mapping_flat(data):
    return {f"{{{{{k}}}}}": str(v) for k, v in data.items()}

def replace_placeholders_in_doc(doc, mapping):
    for p in doc.paragraphs:
        for k, v in mapping.items():
            if k in p.text:
                p.text = p.text.replace(k, v)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for k, v in mapping.items():
                    if k in cell.text:
                        cell.text = cell.text.replace(k, v)
    return doc

def extract_text_lines_for_preview(doc):
    lines = [p.text for p in doc.paragraphs]
    for table in doc.tables:
        for row in table.rows:
            lines.append(" | ".join(cell.text for cell in row.cells))
    return lines

def build_html_preview_from_doc_texts(texts, current_replacements):
    html_lines = []
    for t in texts:
        line = html.escape(t)
        for ph, repl in current_replacements.items():
            line = line.replace(html.escape(ph), f'<span style="background:#fff176; color:#000; padding:0 2px;">{html.escape(repl)}</span>')
        line = re.sub(r'(\{\{.*?\}\})', r'<span style="color:#9e9e9e; font-style:italic;">\1</span>', line)
        html_lines.append(line)
    return "<br>".join(html_lines)

def extract_json_from_text(text):
    try:
        match = re.search(r'\{.*\}', text, re.S)
        if match: return json.loads(match.group())
    except: pass
    return None

def get_client():
    api_key = os.getenv("GEMINI_API_KEY")
    if not api_key:
        st.error("Missing GEMINI_API_KEY in .env")
        st.stop()
    return genai.Client(api_key=api_key)

def chat_send_and_receive(form_key, system_prompt, user_text):
    client = st.session_state.get("genai_client") or get_client()
    st.session_state["genai_client"] = client
    
    chats = st.session_state.setdefault("chats", {})
    if form_key not in chats:
        chat = client.chats.create(model="gemini-2.0-flash")
        chat.send_message(system_prompt)
        chats[form_key] = chat
    
    chat = chats[form_key]
    key_msgs = f"messages_{form_key}"
    st.session_state.setdefault(key_msgs, []).append({"role": "user", "text": user_text})
    
    try:
        response = chat.send_message(user_text)
        reply = response.text
    except Exception as e:
        reply = f"Error: {e}"
        
    st.session_state[key_msgs].append({"role": "assistant", "text": reply})
    return reply

# ============================
# === MAIN UI APP ============
# ============================

def main():
    tab1, = st.tabs(["📝 Automated Document Filling"])
    
    with tab1:
        st.markdown("### 📄 Multi-Form Chat → DOCX Generator")
        
        # Form Registry with Dynamic Paths
        FORMS = {
            "RTI Form-1": {
                "key": "rti",
                "template": "RTI_Template.docx",
                "mode": "structured",
                "schema": RTI_SCHEMA,
                "system_prompt": RTI_SYSTEM_PROMPT,
                "build_mapping": build_mapping_rti,
            },
            "Consumer Complaint": {
                "key": "consumer",
                "template": "Consumer Complaint.docx",
                "mode": "autokeys",
            },
            "Rental Agreement": {
                "key": "rental",
                "template": "Rental Agreement.docx",
                "mode": "autokeys",
            },
        }

        form_name = st.selectbox("Choose a form template", list(FORMS.keys()))
        cfg = FORMS[form_name]
        template_path = get_template_path(cfg["template"])

        if not os.path.exists(template_path):
            st.error(f"Template not found: {cfg['template']}. Please ensure it is in the same folder.")
            st.stop()

        doc_template = Document(template_path)
        
        if cfg["mode"] == "autokeys":
            keys = extract_placeholders_from_docx(doc_template)
            cfg["schema"] = build_flat_schema_from_keys(keys)
            cfg["system_prompt"] = build_system_prompt_from_keys(form_name, keys)
            cfg["build_mapping"] = build_mapping_flat

        # Session state initialization
        form_key = cfg["key"]
        key_msgs = f"messages_{form_key}"
        key_final = f"final_json_{form_key}"

        col1, col2 = st.columns([1, 2])

        with col1:
            st.markdown("💬 **Assistant**")
            st.session_state.setdefault(key_msgs, [])
            
            # Chat Display
            chat_container = st.container(height=500)
            with chat_container:
                for m in st.session_state[key_msgs]:
                    role = m["role"]
                    text = m["text"]
                    if role == "user":
                        st.markdown(f'<div class="user"><div class="msg">👤 {html.escape(text)}</div></div>', unsafe_allow_html=True)
                    else:
                        st.markdown(f'<div class="assistant"><div class="msg">🤖 {html.escape(text)}</div></div>', unsafe_allow_html=True)

            user_input = st.chat_input(f"Answer here for {form_name}")
            if user_input:
                reply = chat_send_and_receive(form_key, cfg["system_prompt"], user_input)
                parsed = extract_json_from_text(reply)
                if parsed:
                    try:
                        validate(instance=parsed, schema=cfg["schema"])
                        st.session_state[key_final] = parsed
                    except ValidationError as ve:
                        st.session_state[key_msgs].append({"role": "assistant", "text": f"Error validating data: {ve.message}"})
                st.rerun()

        with col2:
            st.markdown("📋 **Live Preview**")
            preview_area = st.empty()
            
            # Show Preview
            preview_texts = extract_text_lines_for_preview(doc_template)
            current_repls = st.session_state.get(key_final, {})
            if cfg["mode"] == "structured" and current_repls:
                current_repls = cfg["build_mapping"](current_repls)
            elif cfg["mode"] == "autokeys" and current_repls:
                current_repls = {f"{{{{{k}}}}}": v for k, v in current_repls.items()}
            
            preview_html = build_html_preview_from_doc_texts(preview_texts, current_repls)
            preview_area.markdown(f'<div class="preview-box">{preview_html}</div>', unsafe_allow_html=True)

            if key_final in st.session_state:
                st.markdown('<div class="validation-success">✅ Data verified! Ready to generate.</div>', unsafe_allow_html=True)
                if st.button("🚀 Download Document", key=f"btn_{form_key}"):
                    mapping = cfg["build_mapping"](st.session_state[key_final])
                    doc_out = Document(template_path)
                    replace_placeholders_in_doc(doc_out, mapping)
                    bio = io.BytesIO()
                    doc_out.save(bio)
                    st.download_button(
                        "Click here to Save", 
                        bio.getvalue(), 
                        f"{form_key}_filled.docx",
                        "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                    )

if __name__ == "__main__":
    main()
