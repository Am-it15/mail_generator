import json
import streamlit as st
import streamlit.components.v1 as components
from core import DEFAULTS, build_docx, render_html

st.set_page_config(page_title="Notice / Mail Generator", layout="wide")
S = st.session_state
for k, v in DEFAULTS.items():
    S.setdefault(k, v)

st.title("Email-style notice generator")
st.caption("Every field is yours to fill. Use it to format real communications, not to create messages that were never sent.")

left, right = st.columns([1, 1.25], gap="large")
with left:
    with st.expander("Header", expanded=True):
        st.text_input("Top-right line (name <email>)", key="header_right")
        st.text_input("Subject", key="subject")
        st.text_input("Message count label", key="msg_label")
    with st.expander("Sender / recipient", expanded=True):
        c1, c2 = st.columns(2)
        c1.text_input("Sender name", key="fwd_name"); c2.text_input("Sender email", key="fwd_email")
        st.text_input("Date / time shown on right", key="time_text")
        st.text_input("To", key="to_line")
    with st.expander("Forwarded / original message block"):
        st.checkbox("Include forwarded block", key="show_fwd")
        st.text_input("From", key="f_from"); st.text_input("Date", key="f_date")
        st.text_input("Subject ", key="f_subject"); st.text_area("To ", key="f_to", height=70)
        st.text_area("Cc", key="f_cc", height=70)
    with st.expander("Body", expanded=True):
        st.text_area("Body (**bold**, '1. ' numbered, '- ' bullets)", key="body", height=320)
    with st.expander("Signature & footer"):
        st.text_area("Signature (one line per row)", key="signature", height=110)
        st.text_input("Footer text (optional)", key="footer_text")
    with st.expander("Style"):
        st.selectbox("Font", ["Arial", "Calibri", "Times New Roman", "Cambria"], key="font")
        st.slider("Font size", 9.0, 13.0, step=0.5, key="size")

data = {k: S[k] for k in DEFAULTS}
with right:
    b1, b2, _ = st.columns([1, 1, 2])
    b1.download_button("⬇ Download .docx", build_docx(data), "notice.docx",
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document", type="primary")
    b2.download_button("Save draft (.json)", json.dumps(data, indent=2), "draft.json", "application/json")
    components.html(render_html(data), height=1000, scrolling=True)
    up = st.file_uploader("Load draft (.json)", type="json")
    if up:
        S.update(json.load(up)); st.rerun()
