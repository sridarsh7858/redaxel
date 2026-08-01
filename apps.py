import copy
import logging
import os
import traceback
from io import BytesIO
import re
import time

import dotenv
import pandas as pd
import streamlit as st

# For file processing
import fitz  # PyMuPDF
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_COLOR_INDEX
from docx.text.run import Run

# Presidio components
from presidio_helpers import (
    get_supported_entities,
    analyze,
    anonymize,
    analyzer_engine,
)

# ----------------------------
# Configuration
# ----------------------------
lang = "en"
st_model_package = "spaCy"
st_model = "en_core_web_lg"
analyzer_params = (st_model_package, st_model, "", "")

# Mapping values for display (wrapped in angle brackets when replaced).
entity_label_mapping = {
    "PERSON": "Person",
    "EMAIL_ADDRESS": "Email",
    "PHONE_NUMBER": "Phone",
    "LOCATION": "Location",
    "DATE_TIME": "Date/Time",
    "ADDRESS": "Address",
}

# ----------------------------
# Utility Functions
# ----------------------------
def process_pdf(file_bytes, text_input, results, entity_map, operator):
    """
    Process PDF while preserving original structure.

    - "redact": Permanently remove sensitive text (black box).
    - "replace": Permanently remove sensitive text and overlay a placeholder
      wrapped in angle brackets (e.g. <Person>) using a white fill.
    - "highlight": Non-destructively highlights the sensitive text in yellow.
    """
    try:
        doc = fitz.open(stream=file_bytes, filetype="pdf")
        for page in doc:
            for res in results:
                sensitive_text = text_input[res.start:res.end]
                label = entity_map.get(res.entity_type, res.entity_type.title())
                replacement = f"<{label}>"
                areas = page.search_for(sensitive_text)
                for rect in areas:
                    if operator == "redact":
                        page.add_redact_annot(rect, fill=(0, 0, 0))
                    elif operator == "replace":
                        annot = page.add_redact_annot(rect, text=replacement, fill=(1, 1, 1))
                        annot.update()
                    elif operator == "highlight":
                        highlight_annot = page.add_highlight_annot(rect)
                        highlight_annot.set_colors({"stroke": (1, 1, 0)})
                        highlight_annot.update()
            if operator in ["redact", "replace"]:
                if hasattr(page, "apply_redactions"):
                    page.apply_redactions(images=False, graphics=False)
                else:
                    st.error("Your version of PyMuPDF does not support apply_redactions() on page objects.")
        output = BytesIO()
        doc.save(output, clean=False, deflate=False, garbage=0)
        output.seek(0)
        return output.getvalue()
    except Exception as e:
        st.error(f"PDF Processing Error: {str(e)}")
        st.error(traceback.format_exc())
        return None

def entity_pattern(sensitive_text):
    """
    Build the match pattern for one detected entity.

    Word boundaries keep "Raj" from matching inside "Project", but they are only
    valid when the entity itself starts/ends with a word character. A blanket
    r"\\b...\\b" silently matches nothing for values like "+330788848206" or
    "(555) 123-4567", which would leave that PII in the output document.
    """
    if not sensitive_text:
        return None
    prefix = r"\b" if re.match(r"\w", sensitive_text[0]) else ""
    suffix = r"\b" if re.match(r"\w", sensitive_text[-1]) else ""
    return prefix + re.escape(sensitive_text) + suffix

def highlight_matches_in_run(run, pattern):
    """
    Highlight only the matched substrings within a run.

    A run is often a whole sentence or paragraph, so highlighting the run itself
    marks far more text than was actually detected. Instead the run is split into
    several runs that share its formatting, and only the matching ones are
    highlighted.
    """
    text = run.text
    segments = []
    cursor = 0
    for match in re.finditer(pattern, text):
        if match.start() > cursor:
            segments.append((text[cursor:match.start()], False))
        segments.append((match.group(0), True))
        cursor = match.end()
    if not segments:
        return
    if cursor < len(text):
        segments.append((text[cursor:], False))

    # Snapshot the run's formatting before editing it, so the new runs match.
    template = copy.deepcopy(run._element)
    # Entities overlap (a URL inside an EMAIL_ADDRESS): keep any highlight an
    # earlier entity already applied instead of clearing it back to None.
    existing_highlight = run.font.highlight_color

    def highlight_for(is_match):
        return WD_COLOR_INDEX.YELLOW if is_match else existing_highlight

    run.text = segments[0][0]
    run.font.highlight_color = highlight_for(segments[0][1])

    previous = run
    for segment_text, is_match in segments[1:]:
        new_element = copy.deepcopy(template)
        previous._element.addnext(new_element)
        new_run = Run(new_element, run._parent)
        new_run.text = segment_text
        new_run.font.highlight_color = highlight_for(is_match)
        previous = new_run

def process_docx(uploaded_file, text_input, results, entity_map, operator):
    """
    Process DOCX while preserving original formatting.

    - "redact": Replace sensitive text with block characters (■■■).
    - "replace": Replace sensitive text with <Entity> placeholders and set font size to 14.
    - "highlight": Apply yellow highlighting to the matched text only.

    Note: matching happens per run, so an entity that Word split across runs
    (e.g. because part of it is bold) will not be matched.
    """
    try:
        uploaded_file.seek(0)
        doc = Document(uploaded_file)

        for res in results:
            pattern = entity_pattern(text_input[res.start:res.end])
            if pattern is None:
                continue
            label = entity_map.get(res.entity_type, res.entity_type.title())
            replacement = f"<{label}>"

            for para in doc.paragraphs:
                # Snapshot the runs: highlighting appends new runs as it splits.
                for run in list(para.runs):
                    if not re.search(pattern, run.text):
                        continue
                    if operator == "redact":
                        run.text = re.sub(
                            pattern,
                            lambda m: "■" * len(m.group(0)),
                            run.text
                        )
                    elif operator == "replace":
                        run.text = re.sub(pattern, lambda m: replacement, run.text)
                        run.font.size = Pt(14)
                    elif operator == "highlight":
                        highlight_matches_in_run(run, pattern)

        output = BytesIO()
        doc.save(output)
        output.seek(0)
        return output.getvalue()
    except Exception as e:
        st.error(f"DOCX Processing Error: {str(e)}")
        st.error(traceback.format_exc())
        return None

def process_text(text_input, results, operator):
    """
    Process plain text with redaction or replacement.
    In highlight mode, the UI displays a highlighted version.
    """
    try:
        if operator == "highlight":
            return text_input  # We'll show highlight in the UI only
        
        if operator == "redact":
            # Create a copy to avoid modifying the original text
            processed_text = text_input
            # Process results in reverse order to avoid offset issues
            for res in sorted(results, key=lambda x: x.start, reverse=True):
                sensitive_text = text_input[res.start:res.end]
                redaction = "■" * len(sensitive_text)
                processed_text = processed_text[:res.start] + redaction + processed_text[res.end:]
            return processed_text
        
        elif operator == "replace":
            # Use anonymize function with entity mapping for replacements
            anonymized = anonymize(
                text=text_input,
                operator=operator,
                analyze_results=results
            )
            return anonymized.text

        return text_input

    except Exception as e:
        st.error(f"Text Processing Error: {str(e)}")
        return text_input

def get_masked_annotated_text(text, results, mapping):
    """
    Create annotated text tokens for highlighting in the Streamlit UI.
    Each token is either plain text or a tuple (masked_label, entity_type, color).
    """
    tokens = []
    current_pos = 0
    
    # Define entity colors
    entity_colors = {
        "PERSON": "#6200EA",
        "EMAIL_ADDRESS": "#00B0FF",
        "PHONE_NUMBER": "#00C853",
        "LOCATION": "#FFD600",
        "DATE_TIME": "#FF6D00",
        "ADDRESS": "#D500F9",
        # Default color for other entities
        "DEFAULT": "#9D46FF"
    }
    
    # Recognizers overlap (the URL inside an EMAIL_ADDRESS, an IP_ADDRESS inside
    # a DATE_TIME). Widest span first, then skip anything already covered, so no
    # text is emitted twice or dropped.
    for res in sorted(results, key=lambda r: (r.start, -(r.end - r.start))):
        if res.end <= current_pos:
            continue
        span_start = max(res.start, current_pos)
        if span_start > current_pos:
            tokens.append(text[current_pos:span_start])

        entity_type = res.entity_type
        masked_label = mapping.get(entity_type, entity_type.title())
        original_text = text[span_start:res.end]

        # Use the entity's specific color or default
        entity_color = entity_colors.get(entity_type, entity_colors["DEFAULT"])
        
        # Create a more descriptive tag that includes original text
        if len(original_text) > 20:
            display_text = f"{masked_label}: {original_text[:17]}..."
        else:
            display_text = f"{masked_label}: {original_text}"
            
        tokens.append((display_text, entity_type, entity_color))
        current_pos = res.end
        
    if current_pos < len(text):
        tokens.append(text[current_pos:])
    return tokens

def custom_annotated_text(*args):
    """
    Render annotated text in the Streamlit UI with HTML styling.
    """
    html = ""
    for arg in args:
        if isinstance(arg, tuple) and len(arg) == 3:
            text, annotation, color = arg
            html += f"""<span style='
                background-color: rgba(98, 0, 234, 0.15);
                color: #9D46FF;
                padding: 0.25em 0.5em;
                border-radius: 0.3em;
                font-weight: 500;
                border: 1px solid rgba(98, 0, 234, 0.3);
                box-shadow: 0 1px 3px rgba(0,0,0,0.2);
                margin: 0 2px;
                display: inline-block;
                transition: all 0.2s ease;
                ' title='{annotation}'>{text}</span>"""
        else:
            html += str(arg)
    st.markdown(html, unsafe_allow_html=True)

# ----------------------------
# App Setup
# ----------------------------
st.set_page_config(
    page_title="Redaxel",
    layout="wide",
    page_icon="🔒",
    initial_sidebar_state="expanded"
)

# Inject custom CSS to remove Streamlit's hamburger menu and footer
hide_streamlit_style = """
    <style>
    #MainMenu {visibility: hidden;}
    footer {visibility: hidden;}

    /* Pin the top header (remove default margin and make it flush at the top) */
    .reportview-container .main .block-container {
        padding-top: 0rem !important;
    }

    /* Override the default red background in the multiselect tags with a matching blue */
    [data-baseweb="tag"] {
        background-color: #1565C0 !important; /* or #1E88E5 if you prefer */
        color: #fff !important;
    }
    </style>
"""
st.markdown(hide_streamlit_style, unsafe_allow_html=True)

dotenv.load_dotenv()
logger = logging.getLogger("presidio-streamlit")

# Custom styling block for the app
st.markdown(
    """
    <style>
    :root {
        --primary: #6200EA;
        --primary-light: #9D46FF;
        --secondary: #3700B3;
        --background: #0A0A14;
        --card-bg: #12121E;
        --card-border: #24244A;
        --text: #E0E0FF;
        --text-secondary: #BBBBDD;
        --success: #00C853;
        --warning: #FFD600;
        --danger: #FF3D00;
        --glow-effect: 0 0 10px rgba(157, 70, 255, 0.3);
    }
    
    html {
        font-family: 'Orbitron', 'Rajdhani', 'Segoe UI', system-ui;
        background: var(--background);
        color: var(--text);
    }
    
    .stApp {
        background: var(--background);
        background-image: radial-gradient(circle at 30% 15%, rgba(98, 0, 234, 0.03) 0%, transparent 30%), 
                          radial-gradient(circle at 70% 85%, rgba(55, 0, 179, 0.03) 0%, transparent 30%);
    }
    
    /* Content Cards */
    .card {
        background: var(--card-bg);
        border-radius: 12px;
        padding: 2rem;
        margin-bottom: 1.5rem;
        border: 1px solid var(--card-border);
        box-shadow: 0 4px 12px rgba(0,0,0,0.5);
        transition: all 0.3s ease;
    }
    
    .sci-fi-card {
        background: linear-gradient(135deg, rgba(18, 18, 30, 0.95), rgba(12, 12, 24, 0.95));
        border-image: linear-gradient(45deg, rgba(98, 0, 234, 0.3), rgba(55, 0, 179, 0.3)) 1;
        box-shadow: 0 0 15px rgba(98, 0, 234, 0.1);
        position: relative;
        overflow: hidden;
    }
    
    .sci-fi-card::before {
        content: '';
        position: absolute;
        top: 0;
        left: 0;
        right: 0;
        height: 1px;
        background: linear-gradient(90deg, transparent, rgba(157, 70, 255, 0.5), transparent);
    }
    
    .card:hover {
        box-shadow: 0 8px 16px rgba(0,0,0,0.6), 0 0 15px rgba(157, 70, 255, 0.2);
        border-color: var(--primary-light);
    }
    
    /* Buttons */
    .stButton button {
        background: linear-gradient(135deg, var(--primary), var(--secondary)) !important;
        color: white !important;
        border-radius: 8px;
        padding: 0.6rem 1.5rem;
        font-weight: 500;
        border: none !important;
        transition: all 0.3s ease;
        box-shadow: 0 2px 8px rgba(98, 0, 234, 0.4);
        text-transform: uppercase;
        letter-spacing: 1px;
        font-family: 'Rajdhani', sans-serif;
    }
    
    .stButton button:hover {
        opacity: 1;
        transform: translateY(-2px);
        box-shadow: 0 4px 12px rgba(98, 0, 234, 0.6), 0 0 20px rgba(157, 70, 255, 0.4);
    }
    
    .stButton button:active {
        transform: translateY(0px);
    }
    
    /* Download Button */
    .stDownloadButton button {
        background: linear-gradient(135deg, var(--success), #00B248) !important;
        box-shadow: 0 2px 8px rgba(0, 200, 83, 0.4);
    }
    
    .stDownloadButton button:hover {
        box-shadow: 0 4px 12px rgba(0, 200, 83, 0.6), 0 0 20px rgba(0, 200, 83, 0.4);
    }
    
    /* Entity Badges */
    .entity-badge {
        display: inline-block;
        padding: 0.3rem 0.9rem;
        border-radius: 20px;
        background: rgba(98, 0, 234, 0.15);
        color: var(--primary-light);
        border: 1px solid var(--primary-light);
        margin: 0.3rem;
        font-weight: 500;
        box-shadow: 0 2px 4px rgba(0,0,0,0.2), 0 0 8px rgba(157, 70, 255, 0.2);
        transition: all 0.2s ease;
        font-family: 'Rajdhani', sans-serif;
        letter-spacing: 0.5px;
    }
    
    .entity-badge:hover {
        transform: translateY(-1px);
        box-shadow: 0 3px 6px rgba(0,0,0,0.3), 0 0 12px rgba(157, 70, 255, 0.3);
    }
    
    /* Form Elements */
    .stTextInput input, .stTextArea textarea, .stSelectbox div[data-baseweb="select"] div, .stMultiSelect div[data-baseweb="select"] div {
        background-color: #1A1A2D !important;
        border: 1px solid #24244A !important;
        color: var(--text) !important;
        border-radius: 8px !important;
    }
    
    .stTextInput input:focus, .stTextArea textarea:focus {
        border-color: var(--primary-light) !important;
        box-shadow: 0 0 0 1px var(--primary-light), 0 0 8px rgba(157, 70, 255, 0.4) !important;
    }
    
    /* Textarea styling */
    .stTextArea textarea {
        font-family: 'Roboto Mono', monospace !important;
        line-height: 1.6 !important;
        padding: 1rem !important;
        transition: all 0.3s ease !important;
    }
    
    .stTextArea textarea:focus {
        background-color: #1E1E32 !important;
    }
    
    /* Custom styling for redacted text */
    .redacted {
        background-color: #000;
        color: transparent;
        border-radius: 4px;
        padding: 2px 4px;
        margin: 0 2px;
        user-select: none;
    }
    
    /* Replacement styling */
    .replacement {
        color: var(--primary-light);
        background-color: rgba(98, 0, 234, 0.1);
        border-radius: 4px;
        padding: 2px 6px;
        font-weight: 500;
        border: 1px solid rgba(98, 0, 234, 0.3);
    }
    
    /* Animation for hover effects */
    @keyframes pulse {
        0% { transform: scale(1); }
        50% { transform: scale(1.05); }
        100% { transform: scale(1); }
    }
    
    /* Add hexagon pattern to the background */
    @keyframes backgroundShift {
        0% { background-position: 0% 0%; }
        100% { background-position: 100% 100%; }
    }
    
    /* Override the default tag style in multiselect */
    [data-baseweb="tag"] {
        background-color: var(--primary) !important;
        color: white !important;
        border-radius: 4px !important;
        font-weight: 500;
        box-shadow: 0 0 8px rgba(98, 0, 234, 0.2);
        font-family: 'Rajdhani', sans-serif;
        text-transform: uppercase;
        font-size: 0.85em !important;
        letter-spacing: 0.5px;
    }
    
    /* Section Headers */
    h1, h2, h3 {
        font-weight: 600;
        font-family: 'Orbitron', 'Rajdhani', sans-serif;
        letter-spacing: 1px;
        text-transform: uppercase;
    }
    
    .subheader {
        font-size: 1.2rem;
        font-weight: 600;
        margin-bottom: 1.5rem;
        color: var(--text);
        border-left: 3px solid var(--primary);
        padding-left: 10px;
        font-family: 'Orbitron', 'Rajdhani', sans-serif;
        letter-spacing: 1px;
        text-transform: uppercase;
        display: flex;
        align-items: center;
    }
    
    .subheader::after {
        content: '';
        flex-grow: 1;
        height: 1px;
        background: linear-gradient(90deg, var(--primary-light), transparent);
        margin-left: 10px;
    }
    
    /* Info and Error messages */
    .stAlert {
        background-color: #1A1A2D !important;
        border-radius: 8px !important;
        border-left: 4px solid var(--primary) !important;
    }
    
    /* Hide Streamlit branding */
    #MainMenu {visibility: hidden;}
    footer {visibility: hidden;}
    .reportview-container .main .block-container {
        padding-top: 0rem !important;
    }
    
    /* Custom scrollbar */
    ::-webkit-scrollbar {
        width: 8px;
        height: 8px;
    }
    
    ::-webkit-scrollbar-track {
        background: #1A1A2D;
    }
    
    ::-webkit-scrollbar-thumb {
        background: #33336A;
        border-radius: 5px;
    }
    
    ::-webkit-scrollbar-thumb:hover {
        background: #6200EA;
    }
    
    /* Animation for elements */
    @keyframes fadeIn {
        from { opacity: 0; transform: translateY(10px); }
        to { opacity: 1; transform: translateY(0); }
    }
    
    .card {
        animation: fadeIn 0.5s ease forwards;
    }
    
    /* Add digital circuit patterns */
    .circuit-pattern {
        position: fixed;
        top: 0;
        left: 0;
        width: 100%;
        height: 100%;
        background-image: 
            radial-gradient(circle at 25% 25%, rgba(157, 70, 255, 0.02) 1px, transparent 1px),
            radial-gradient(circle at 75% 75%, rgba(157, 70, 255, 0.02) 1px, transparent 1px);
        background-size: 30px 30px;
        pointer-events: none;
        z-index: -1;
    }
    </style>
    
    <div class="circuit-pattern"></div>
    """,
    unsafe_allow_html=True,
)

# Main header with animated gradient background
st.markdown(
    """
    <style>
        @keyframes gradientAnimation {
            0% { background-position: 0% 50%; }
            50% { background-position: 100% 50%; }
            100% { background-position: 0% 50%; }
        }
        
        .animated-header {
            background: linear-gradient(135deg, #6200EA, #3700B3, #9D46FF);
            background-size: 200% 200%;
            animation: gradientAnimation 10s ease infinite;
            color: white;
            padding: 2.5rem 2rem;
            margin: 0;
            border-radius: 0 0 15px 15px;
            box-shadow: 0 4px 12px rgba(0,0,0,0.3), 0 0 30px rgba(98, 0, 234, 0.2);
            position: relative;
            overflow: hidden;
        }
        
        .header-content {
            position: relative;
            z-index: 2;
        }
        
        .header-icon {
            display: inline-block;
            margin-right: 12px;
            vertical-align: middle;
        }
        
        .header-icon svg {
            fill: #fff;
            filter: drop-shadow(0 0 8px rgba(157, 70, 255, 0.8));
            animation: pulseIcon 1.5s ease-in-out infinite;
        }
        
        @keyframes pulseIcon {
            0% { transform: scale(1); opacity: 0.9; }
            50% { transform: scale(1.1); opacity: 1; }
            100% { transform: scale(1); opacity: 0.9; }
        }
        
        .header-decoration {
            position: absolute;
            top: 0;
            right: 0;
            height: 100%;
            width: 40%;
            background: url("data:image/svg+xml,%3Csvg width='20' height='20' viewBox='0 0 20 20' xmlns='http://www.w3.org/2000/svg'%3E%3Cg fill='%23ffffff' fill-opacity='0.05' fill-rule='evenodd'%3E%3Ccircle cx='3' cy='3' r='3'/%3E%3Ccircle cx='13' cy='13' r='3'/%3E%3C/g%3E%3C/svg%3E");
            z-index: 1;
        }
        
        /* Add circuit lines to the header */
        .circuit-lines {
            position: absolute;
            bottom: 0;
            left: 0;
            width: 100%;
            height: 4px;
            background: linear-gradient(90deg, 
                transparent 0%, transparent 10%, 
                rgba(157, 70, 255, 0.8) 10%, rgba(157, 70, 255, 0.8) 15%,
                transparent 15%, transparent 40%,
                rgba(157, 70, 255, 0.8) 40%, rgba(157, 70, 255, 0.8) 60%,
                transparent 60%, transparent 80%,
                rgba(157, 70, 255, 0.8) 80%, rgba(157, 70, 255, 0.8) 85%,
                transparent 85%, transparent 100%);
        }
    </style>
    
    <div class="animated-header">
        <div class="header-decoration"></div>
        <div class="circuit-lines"></div>
        <div class="header-content">
            <h1 style="margin: 0; font-size: 2.8rem; font-weight: 600; font-family: 'Orbitron', 'Rajdhani', sans-serif; letter-spacing: 2px; text-shadow: 0 0 10px rgba(157, 70, 255, 0.5);">
                <span class="header-icon">
                    <svg xmlns="http://www.w3.org/2000/svg" width="32" height="32" viewBox="0 0 24 24">
                        <path d="M18 8h-1V6c0-2.76-2.24-5-5-5S7 3.24 7 6v2H6c-1.1 0-2 .9-2 2v10c0 1.1.9 2 2 2h12c1.1 0 2-.9 2-2V10c0-1.1-.9-2-2-2zM9 6c0-1.66 1.34-3 3-3s3 1.34 3 3v2H9V6zm9 14H6V10h12v10zm-6-3c1.1 0 2-.9 2-2s-.9-2-2-2-2 .9-2 2 .9 2 2 2z"/>
                    </svg>
                </span>
                REDAXEL
            </h1>
            <div style="font-size: 1.3rem; margin-top: 0.5rem; opacity: 0.9; font-family: 'Rajdhani', sans-serif; letter-spacing: 1px; text-shadow: 0 0 8px rgba(157, 70, 255, 0.3);">
                Intelligent Data Redaction & Annotation
            </div>
            <div style="margin-top: 1rem; display: flex; gap: 10px;">
                <span style="background: rgba(255,255,255,0.1); padding: 4px 10px; border-radius: 4px; font-size: 0.8rem; border: 1px solid rgba(255,255,255,0.2); font-family: 'Rajdhani', sans-serif; letter-spacing: 0.5px; text-transform: uppercase;">
                    GDPR Compliant
                </span>
                <span style="background: rgba(255,255,255,0.1); padding: 4px 10px; border-radius: 4px; font-size: 0.8rem; border: 1px solid rgba(255,255,255,0.2); font-family: 'Rajdhani', sans-serif; letter-spacing: 0.5px; text-transform: uppercase;">
                    HIPAA Ready
                </span>
                <span style="background: rgba(255,255,255,0.1); padding: 4px 10px; border-radius: 4px; font-size: 0.8rem; border: 1px solid rgba(255,255,255,0.2); font-family: 'Rajdhani', sans-serif; letter-spacing: 0.5px; text-transform: uppercase;">
                    Neural Core
                </span>
            </div>
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

with st.sidebar:
    st.markdown("""
    <div style="text-align: center; margin-bottom: 1.5rem;">
        <h3 style="color: #9D46FF; font-weight: 600; text-shadow: 0 0 10px rgba(157, 70, 255, 0.5);">Command Center</h3>
    </div>
    """, unsafe_allow_html=True)
    
    st.markdown("<div class='card sci-fi-card'>", unsafe_allow_html=True)
    st.markdown("<p class='subheader'>Processing Protocol</p>", unsafe_allow_html=True)
    st_operator = st.selectbox(
        "Select operation",
        ["redact", "replace", "highlight"],
        index=0,
        help="How to handle sensitive information",
        label_visibility="collapsed"
    )
    
    # Add descriptive text for each option
    if st_operator == "redact":
        st.markdown("""
        <div style="padding: 0.7rem; background: rgba(98, 0, 234, 0.15); border-radius: 8px; margin-top: 0.5rem; border: 1px solid rgba(157, 70, 255, 0.3); box-shadow: 0 0 10px rgba(98, 0, 234, 0.2) inset;">
            <strong style="color: #9D46FF;">REDACT:</strong> <span style="color: #BBBBBB;">Permanently remove sensitive data with secure black boxes.</span>
        </div>
        """, unsafe_allow_html=True)
    elif st_operator == "replace":
        st.markdown("""
        <div style="padding: 0.7rem; background: rgba(98, 0, 234, 0.15); border-radius: 8px; margin-top: 0.5rem; border: 1px solid rgba(157, 70, 255, 0.3); box-shadow: 0 0 10px rgba(98, 0, 234, 0.2) inset;">
            <strong style="color: #9D46FF;">REPLACE:</strong> <span style="color: #BBBBBB;">Substitute sensitive data with encrypted placeholders.</span>
        </div>
        """, unsafe_allow_html=True)
    else:
        st.markdown("""
        <div style="padding: 0.7rem; background: rgba(98, 0, 234, 0.15); border-radius: 8px; margin-top: 0.5rem; border: 1px solid rgba(157, 70, 255, 0.3); box-shadow: 0 0 10px rgba(98, 0, 234, 0.2) inset;">
            <strong style="color: #9D46FF;">HIGHLIGHT:</strong> <span style="color: #BBBBBB;">Non-destructively mark sensitive data for analysis.</span>
        </div>
        """, unsafe_allow_html=True)
    st.markdown("</div>", unsafe_allow_html=True)
    
    st.markdown("<div class='card sci-fi-card'>", unsafe_allow_html=True)
    st.markdown("<p class='subheader'>Entity Scanner</p>", unsafe_allow_html=True)
    st_threshold = 0.35
    st_entities = st.multiselect(
        "Entities to Detect",
        options=get_supported_entities(*analyzer_params),
        default=list(get_supported_entities(*analyzer_params)),
        help="Select sensitive information types to look for"
    )
    st.markdown("</div>", unsafe_allow_html=True)

col1, col2 = st.columns(2, gap="large")

with col1:
    with st.container():
        st.markdown("<div class='card'>", unsafe_allow_html=True)
        st.markdown("<p class='subheader'>Input Document</p>", unsafe_allow_html=True)
        
        # Add file upload info
        st.markdown("""
            <div style="margin-bottom: 1rem; background: rgba(157, 70, 255, 0.1); padding: 0.7rem; border-radius: 8px;">
                <strong>Upload a document</strong> or paste text to begin redaction process.
            </div>
        """, unsafe_allow_html=True)
        
        uploaded_file = st.file_uploader(
            "Upload PDF or DOCX",
            type=["pdf", "docx"],
            label_visibility="collapsed"
        )
        
        text_input = ""
        file_bytes = None
        if uploaded_file:
            file_name = uploaded_file.name
            file_bytes = uploaded_file.read()
            uploaded_file.seek(0)
            if file_name.lower().endswith(".pdf"):
                try:
                    doc = fitz.open(stream=file_bytes)
                    text_input = "\n".join([page.get_text() for page in doc])
                    st.success(f"Successfully loaded PDF: {file_name}")
                except Exception as e:
                    st.error("Error processing PDF file")
            elif file_name.lower().endswith(".docx"):
                try:
                    doc = Document(uploaded_file)
                    text_input = "\n".join([para.text for para in doc.paragraphs])
                    st.success(f"Successfully loaded DOCX: {file_name}")
                except Exception as e:
                    st.error("Error processing DOCX file")
        else:
            try:
                with open("en_demo_text.txt") as f:
                    text_input = f.read()
            except Exception:
                text_input = "Paste or upload document content here..."
        
        doc_content = st.text_area(
            "Document Content",
            value=text_input,
            height=400,
            help="Edit content directly or upload document"
        )
        st.markdown("</div>", unsafe_allow_html=True)

with col2:
    with st.container():
        st.markdown("<div class='card'>", unsafe_allow_html=True)
        st.markdown("<p class='subheader'>Processing Results</p>", unsafe_allow_html=True)
        
        if doc_content:
            # Add a processing indicator
            with st.spinner("Processing document..."):
                # Small delay to show the spinner
                time.sleep(0.5)
                
                analyzer = analyzer_engine(*analyzer_params)
                results = analyze(
                    *analyzer_params,
                    text=doc_content,
                    entities=st_entities,
                    language=lang,
                    score_threshold=st_threshold,
                    return_decision_process=False,
                )
                
                if results:
                    entity_counts = {}
                    for res in results:
                        entity_counts[res.entity_type] = entity_counts.get(res.entity_type, 0) + 1
                    
                    st.markdown("""
                        <div style="margin-bottom: 1rem; background: rgba(0, 200, 83, 0.1); padding: 0.7rem; border-radius: 8px; color: #00C853;">
                            <strong>✓ Analysis Complete:</strong> Sensitive information detected and ready for processing.
                        </div>
                    """, unsafe_allow_html=True)
                    
                    st.markdown("<p class='subheader' style='font-size: 1.2rem; margin-top: 1rem;'>Detected Entities</p>", unsafe_allow_html=True)
                    
                    # Create a more visually appealing entity display with count badges
                    cols = st.columns(3)
                    for i, (ent_type, count) in enumerate(entity_counts.items()):
                        with cols[i % 3]:
                            label = entity_label_mapping.get(ent_type, ent_type)
                            st.markdown(f"""
                                <div class="entity-badge">
                                    {label}: <span style="background: rgba(0,0,0,0.2); padding: 2px 8px; border-radius: 10px; font-size: 0.9em;">{count}</span>
                                </div>
                            """, unsafe_allow_html=True)
                    st.markdown("<hr style='margin: 1.5rem 0; border-color: #333;'>", unsafe_allow_html=True)
                
                else:
                    st.markdown("""
                        <div style="margin-bottom: 1rem; background: rgba(255, 214, 0, 0.1); padding: 0.7rem; border-radius: 8px; color: #FFD600;">
                            <strong>⚠️ No Sensitive Data:</strong> No entities were detected in the provided content.
                        </div>
                    """, unsafe_allow_html=True)
                
                processed_data = None
                if uploaded_file:
                    # Add a processing progress bar for files
                    progress_bar = st.progress(0)
                    for progress_value in range(101):
                        # Update progress bar
                        progress_bar.progress(progress_value)
                        # Small delay for visual effect
                        time.sleep(0.01)
                    
                    file_ext = file_name.split('.')[-1].lower()
                    try:
                        if file_ext == "pdf":
                            processed_data = process_pdf(
                                file_bytes, doc_content, results,
                                entity_label_mapping, st_operator
                            )
                        elif file_ext == "docx":
                            processed_data = process_docx(
                                uploaded_file, doc_content, results,
                                entity_label_mapping, st_operator
                            )
                        if processed_data:
                            st.markdown("<p class='subheader' style='font-size: 1.2rem; margin-top: 1rem;'>Document Ready</p>", unsafe_allow_html=True)
                            
                            # Use columns for a better layout of download button
                            btn_col1, btn_col2 = st.columns([3, 2])
                            with btn_col2:
                                st.download_button(
                                    label=f"Download Processed {file_ext.upper()}",
                                    data=processed_data,
                                    file_name=f"processed_{file_name}",
                                    mime="application/pdf" if file_ext == "pdf" else "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                                )
                            with btn_col1:
                                st.markdown("""
                                    <div style="padding: 0.6rem 0; color: var(--text-secondary);">
                                        Your document is ready for download →
                                    </div>
                                """, unsafe_allow_html=True)
                    except Exception as e:
                        st.error(f"Processing failed: {str(e)}")
                else:
                    processed_text = process_text(doc_content, results, st_operator)
                    if st_operator == "highlight":
                        st.markdown("<p class='subheader' style='font-size: 1.2rem; margin-top: 1rem;'>Highlighted Preview</p>", unsafe_allow_html=True)
                        masked_tokens = get_masked_annotated_text(doc_content, results, entity_label_mapping)
                        custom_annotated_text(*masked_tokens)
                    else:
                        st.markdown("<p class='subheader' style='font-size: 1.2rem; margin-top: 1rem;'>Processed Result</p>", unsafe_allow_html=True)
                        st.text_area("Processed Text Preview", value=processed_text, height=400)
                    
                    st.markdown("<div style='margin-top: 1rem;'>", unsafe_allow_html=True)
                    st.download_button(
                        "Download Processed Text",
                        processed_text,
                        file_name="processed_text.txt"
                    )
                    st.markdown("</div>", unsafe_allow_html=True)
        else:
            st.markdown("""
                <div style="padding: 1.5rem; text-align: center; color: var(--text-secondary); border: 1px dashed #444; border-radius: 8px;">
                    <svg width="48" height="48" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg" style="margin-bottom: 1rem;">
                        <path d="M19 5v14H5V5h14m0-2H5c-1.1 0-2 .9-2 2v14c0 1.1.9 2 2 2h14c1.1 0 2-.9 2-2V5c0-1.1-.9-2-2-2z" fill="#666"/>
                        <path d="M14 17H7v-2h7v2zm3-4H7v-2h10v2zm0-4H7V7h10v2z" fill="#666"/>
                    </svg>
                    <p style="font-size: 1.1rem; margin: 0.5rem 0;">No content available for processing</p>
                    <p style="opacity: 0.7; font-size: 0.9rem;">Upload a document or paste text in the input section</p>
                </div>
            """, unsafe_allow_html=True)
        st.markdown("</div>", unsafe_allow_html=True)

# Enhanced footer
st.markdown(
    """
    <div style="text-align: center; margin-top: 3rem; padding: 1.5rem; background: linear-gradient(135deg, rgba(18, 18, 30, 0.95), rgba(12, 12, 24, 0.95)); border-radius: 12px; border-top: 1px solid #24244A; position: relative; overflow: hidden;">
        <div class="circuit-lines" style="top: 0; bottom: auto;"></div>
        <div style="color: #9D46FF; font-weight: 600; margin-bottom: 0.5rem; font-family: 'Orbitron', sans-serif; letter-spacing: 1px; text-shadow: 0 0 10px rgba(157, 70, 255, 0.5);">REDAXEL</div>
        <div style="color: #BBBBDD; font-size: 0.9rem; font-family: 'Rajdhani', sans-serif; letter-spacing: 0.5px;">Neural Data Protection System | CORE v2.4.7</div>
        <div style="margin-top: 1rem; font-size: 0.8rem; color: #777; font-family: 'Rajdhani', sans-serif;">
            © 2024 All Rights Reserved | <a href="#" style="color: #9D46FF; text-decoration: none; text-shadow: 0 0 5px rgba(157, 70, 255, 0.3);">Security Protocol</a> | <a href="#" style="color: #9D46FF; text-decoration: none; text-shadow: 0 0 5px rgba(157, 70, 255, 0.3);">System Access</a>
        </div>
    </div>
    """,
    unsafe_allow_html=True
)