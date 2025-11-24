import streamlit as st
from pdf2docx import Converter
from io import BytesIO
import tempfile
import os

st.set_page_config(page_title="PDF → Word Converter", layout="wide")
st.title("📄 → 📝 PDF to Word Converter (layout-friendly)")

st.markdown(
    """
Upload a **text-based PDF** and download a **.docx** file.  
**Note:** Scanned PDFs require OCR (see note below).
"""
)

uploaded = st.file_uploader("Upload PDF file", type=["pdf"])
if not uploaded:
    st.info("Upload a PDF to start conversion.")
    st.stop()

# Optional: user-provided filename
default_name = uploaded.name.rsplit(".", 1)[0]
output_name = st.text_input("Output DOCX filename (without extension):", value=default_name)

# Warning about scanned PDFs
st.warning("Best results for digitally generated PDFs (not scanned images). Scanned PDFs often need OCR.")

if st.button("Convert to DOCX"):
    with st.spinner("Converting PDF → DOCX (this can take a few seconds)..."):
        try:
            # Save uploaded PDF to a temporary file (pdf2docx works with file paths)
            with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as tmp_pdf:
                tmp_pdf.write(uploaded.read())
                tmp_pdf_path = tmp_pdf.name

            # Prepare temp path for output docx
            tmp_docx_fd, tmp_docx_path = None, None
            try:
                tmp_docx_fd, tmp_docx_path = tempfile.mkstemp(suffix=".docx")
                os.close(tmp_docx_fd)  # we only need the path

                # Convert using pdf2docx
                cv = Converter(tmp_pdf_path)
                # You can pass start and end page or layout option; default converts all pages
                cv.convert(tmp_docx_path, start=0, end=None)  # convert all pages
                cv.close()

                # Read generated docx into memory
                with open(tmp_docx_path, "rb") as f:
                    docx_bytes = f.read()

                st.success("Conversion complete — download below.")
                st.download_button(
                    "📥 Download DOCX",
                    data=docx_bytes,
                    file_name=f"{output_name}.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                )

            finally:
                # cleanup temp files
                try:
                    if tmp_docx_path and os.path.exists(tmp_docx_path):
                        os.remove(tmp_docx_path)
                except Exception:
                    pass

        except Exception as e:
            st.error(f"Conversion failed: {e}")
        finally:
            # ensure temporary pdf removed
            try:
                if tmp_pdf_path and os.path.exists(tmp_pdf_path):
                    os.remove(tmp_pdf_path)
            except Exception:
                pass
