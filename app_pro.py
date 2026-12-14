from __future__ import annotations

import io
import re
import tempfile
import zipfile
from pathlib import Path
from typing import Any

import fitz  # PyMuPDF
import pytesseract
import streamlit as st
from PIL import Image, ImageOps, ImageEnhance, ImageFilter
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt, RGBColor
from pdf2docx import Converter


APP_NAME = "PDF → Word Pro"
MAX_FILES = 20
MAX_FILE_MB = 40
MAX_TOTAL_MB = 150


# ----------------------------- Page configuration -----------------------------
st.set_page_config(
    page_title=APP_NAME,
    page_icon="📄",
    layout="wide",
    initial_sidebar_state="expanded",
)


# ---------------------------------- Styling -----------------------------------
st.markdown(
    """
    <style>
    @import url('https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;600;700;800&family=Manrope:wght@500;600;700;800&display=swap');

    :root {
        --ink: #172033;
        --muted: #68748a;
        --blue: #4263eb;
        --blue-dark: #2948c7;
        --line: #e8ecf4;
        --surface: #ffffff;
        --soft: #f5f7fc;
    }
    html, body, [class*="css"] {
        font-family: 'DM Sans', sans-serif;
    }
    .stApp {
        background:
          radial-gradient(circle at 85% 2%, rgba(87, 119, 255, .10), transparent 25rem),
          linear-gradient(180deg, #f8faff 0%, #f5f7fc 42%, #f8faff 100%);
        color: var(--ink);
    }
    .block-container {
        max-width: 1180px;
        padding-top: 2rem;
        padding-bottom: 4rem;
    }
    [data-testid="stSidebar"] {
        background: #10182b;
        border-right: 1px solid rgba(255,255,255,.07);
    }
    [data-testid="stSidebar"] * { color: #eef2ff !important; }
    [data-testid="stSidebar"] .stMarkdown p { color: #aeb9d1 !important; }
    .brand-mark {
        display: inline-flex; align-items: center; justify-content: center;
        width: 42px; height: 42px; border-radius: 14px;
        background: linear-gradient(135deg, #6c83ff, #4263eb);
        color: white; font-size: 22px; box-shadow: 0 8px 22px rgba(66,99,235,.30);
    }
    .hero {
        padding: 1.8rem 2rem;
        border: 1px solid rgba(222,228,241,.95);
        border-radius: 24px;
        background: linear-gradient(120deg, rgba(255,255,255,.98), rgba(246,248,255,.94));
        box-shadow: 0 16px 45px rgba(35,52,94,.06);
        margin-bottom: 1.4rem;
    }
    .eyebrow {
        color: #4263eb; text-transform: uppercase; letter-spacing: .13em;
        font-size: .72rem; font-weight: 800; margin-bottom: .65rem;
    }
    .hero h1 {
        font-family: 'Manrope', sans-serif; font-size: clamp(2rem, 4vw, 3.25rem);
        letter-spacing: -.055em; line-height: 1.08; color: #172033;
        margin: 0 0 .8rem 0; font-weight: 800;
    }
    .hero p { color: #68748a; font-size: 1.02rem; max-width: 690px; margin: 0; line-height: 1.65; }
    .pill {
        display: inline-flex; align-items: center; gap: .45rem;
        border: 1px solid #dfe6ff; background: #f0f3ff; color: #3553d4;
        padding: .42rem .72rem; border-radius: 999px; font-size: .78rem; font-weight: 700;
        margin: .25rem .25rem 0 0;
    }
    .section-title {
        font-family: 'Manrope', sans-serif; font-size: 1.18rem; font-weight: 800;
        color: #172033; letter-spacing: -.025em; margin: .3rem 0 .2rem;
    }
    .muted { color: #748097; font-size: .9rem; }
    .panel {
        background: rgba(255,255,255,.92); border: 1px solid #e6eaf2;
        border-radius: 20px; padding: 1.2rem 1.3rem;
        box-shadow: 0 10px 28px rgba(35,52,94,.045);
    }
    .step {
        display:flex; align-items:center; gap:.7rem; margin:.6rem 0;
        color:#e7ecfa; font-size:.9rem;
    }
    .step-number {
        width:25px;height:25px;border-radius:9px;display:inline-flex;
        align-items:center;justify-content:center;background:#26375f;color:#aebeff;
        font-size:.75rem;font-weight:800;flex-shrink:0;
    }
    div[data-testid="stFileUploader"] {
        background: #fff; border: 1.5px dashed #b9c7f5; border-radius: 18px;
        padding: .55rem;
    }
    div[data-testid="stFileUploader"]:hover { border-color:#4263eb; }
    .stButton > button, .stDownloadButton > button {
        border-radius: 12px; min-height: 2.85rem; font-weight: 700;
        border: 0; transition: all .18s ease;
    }
    .stButton > button[kind="primary"] {
        background: linear-gradient(135deg, #5876f5, #3657df);
        box-shadow: 0 8px 18px rgba(66,99,235,.22);
    }
    .stButton > button[kind="primary"]:hover {
        background: linear-gradient(135deg, #4969ed, #2948c7);
        transform: translateY(-1px);
    }
    .stDownloadButton > button {
        background: #eaf0ff; color: #2948c7; border: 1px solid #d8e2ff;
    }
    .stDownloadButton > button:hover { background:#dfe8ff; color:#203fae; }
    div[data-testid="stMetric"] {
        background: #fff; border: 1px solid #e8ecf4; padding: 1rem;
        border-radius: 16px;
    }
    .footer {
        text-align:center; color:#9aa4b6; font-size:.78rem;
        padding-top:2rem; margin-top:2rem; border-top:1px solid #e8ecf4;
    }
    </style>
    """,
    unsafe_allow_html=True,
)


# --------------------------------- Utilities ----------------------------------
def safe_stem(filename: str) -> str:
    stem = Path(filename).stem
    stem = re.sub(r"[^A-Za-z0-9._-]+", "_", stem).strip("._-")
    return (stem or "document")[:90]


def validate_uploads(files: list[Any]) -> list[str]:
    errors = []
    if not files:
        return ["Ajoute au moins un fichier PDF."]
    if len(files) > MAX_FILES:
        errors.append(f"Maximum autorisé : {MAX_FILES} PDF par traitement.")
    total = sum(len(f.getvalue()) for f in files)
    if total > MAX_TOTAL_MB * 1024 * 1024:
        errors.append(f"La taille totale dépasse {MAX_TOTAL_MB} Mo.")
    for f in files:
        data = f.getvalue()
        if len(data) > MAX_FILE_MB * 1024 * 1024:
            errors.append(f"{f.name} dépasse la limite de {MAX_FILE_MB} Mo.")
        if not data.startswith(b"%PDF"):
            errors.append(f"{f.name} ne semble pas être un PDF valide.")
    return errors


def inspect_pdf(pdf_bytes: bytes) -> dict[str, Any]:
    """Estimate whether a PDF is mostly scanned, using text and image signals."""
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    page_count = len(doc)
    text_lengths = []
    image_pages = 0
    for page in doc:
        text = page.get_text("text").strip()
        text_lengths.append(len(text))
        if page.get_images(full=True):
            image_pages += 1
    doc.close()

    avg_chars = sum(text_lengths) / max(page_count, 1)
    low_text_pages = sum(1 for n in text_lengths if n < 35)
    low_text_ratio = low_text_pages / max(page_count, 1)
    image_ratio = image_pages / max(page_count, 1)
    scanned = (avg_chars < 45 and (image_ratio >= 0.35 or low_text_ratio >= 0.60)) or (
        avg_chars < 18
    )
    return {
        "pages": page_count,
        "avg_chars": round(avg_chars),
        "image_ratio": image_ratio,
        "scanned": scanned,
    }


def configure_tesseract() -> None:
    """Use PATH on Linux; allow an optional Windows executable override."""
    custom_path = st.session_state.get("tesseract_path", "").strip()
    if custom_path:
        pytesseract.pytesseract.tesseract_cmd = custom_path


def make_docx_from_ocr(pdf_bytes: bytes, language: str, include_page_breaks: bool) -> bytes:
    """Create an editable DOCX from scanned pages with higher-resolution OCR.

    300 DPI + grayscale/contrast preprocessing + PSM 6 are more reliable
    for clean, document-like scans than the original 144 DPI / PSM 3 setup.
    OCR cannot perfectly recreate the original page design; this output is
    optimized for editable text rather than pixel-perfect layout.
    """
    configure_tesseract()
    pdf = fitz.open(stream=pdf_bytes, filetype="pdf")
    document = Document()

    section = document.sections[0]
    section.top_margin = Inches(0.65)
    section.bottom_margin = Inches(0.65)
    section.left_margin = Inches(0.75)
    section.right_margin = Inches(0.75)

    styles = document.styles
    styles["Normal"].font.name = "Arial"
    styles["Normal"].font.size = Pt(10.5)
    styles["Normal"].font.color.rgb = RGBColor(35, 43, 59)

    for index, page in enumerate(pdf):
        if index > 0 and include_page_breaks:
            document.add_page_break()

        # 300 DPI instead of 144 DPI: more pixels for small print and accents.
        pix = page.get_pixmap(matrix=fitz.Matrix(300 / 72, 300 / 72), alpha=False)
        image = Image.open(io.BytesIO(pix.tobytes("png"))).convert("L")
        image = ImageOps.autocontrast(image, cutoff=1)
        image = ImageEnhance.Contrast(image).enhance(1.15)
        # Mild denoising; avoid aggressive thresholding that can erase thin glyphs.
        image = image.filter(ImageFilter.MedianFilter(size=3))

        # PSM 6 assumes a uniform text block and reduces chaotic reading order
        # on ordinary scanned documents. Preserve line breaks as paragraphs.
        config = "--oem 1 --psm 6 -c preserve_interword_spaces=1"
        text = pytesseract.image_to_string(image, lang=language, config=config)

        if text.strip():
            for block in re.split(r"\n\s*\n", text.strip()):
                cleaned = "\n".join(line.rstrip() for line in block.splitlines()).strip()
                if cleaned:
                    paragraph = document.add_paragraph(cleaned)
                    paragraph.paragraph_format.space_after = Pt(5)
                    paragraph.paragraph_format.line_spacing = 1.05
        else:
            paragraph = document.add_paragraph("[Aucun texte reconnu sur cette page.]")
            paragraph.runs[0].italic = True

    pdf.close()
    output = io.BytesIO()
    document.save(output)
    return output.getvalue()


def convert_digital_pdf(pdf_bytes: bytes) -> bytes:
    with tempfile.TemporaryDirectory(prefix="pdfword_") as tmp:
        input_path = Path(tmp) / "input.pdf"
        output_path = Path(tmp) / "output.docx"
        input_path.write_bytes(pdf_bytes)
        converter = Converter(str(input_path))
        try:
            converter.convert(str(output_path), start=0, end=None)
        finally:
            converter.close()
        if not output_path.exists() or output_path.stat().st_size == 0:
            raise RuntimeError("La conversion n'a produit aucun fichier Word.")
        return output_path.read_bytes()


def convert_one(
    uploaded_file: Any,
    mode: str,
    language: str,
    include_page_breaks: bool,
) -> tuple[bytes, dict[str, Any], str]:
    pdf_bytes = uploaded_file.getvalue()
    info = inspect_pdf(pdf_bytes)

    use_ocr = mode == "Forcer l'OCR" or (mode == "Détection automatique" and info["scanned"])
    if use_ocr:
        docx_bytes = make_docx_from_ocr(pdf_bytes, language, include_page_breaks)
        method = "OCR"
    else:
        docx_bytes = convert_digital_pdf(pdf_bytes)
        method = "Conversion PDF numérique"
    return docx_bytes, info, method


def make_zip(results: list[tuple[str, bytes]]) -> bytes:
    buffer = io.BytesIO()
    used_names: set[str] = set()
    with zipfile.ZipFile(buffer, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        for filename, data in results:
            candidate = filename
            counter = 2
            while candidate.lower() in used_names:
                candidate = f"{Path(filename).stem}_{counter}.docx"
                counter += 1
            used_names.add(candidate.lower())
            archive.writestr(candidate, data)
    return buffer.getvalue()


# ----------------------------------- Sidebar ----------------------------------
with st.sidebar:
    st.markdown(
        """
        <div style="display:flex;align-items:center;gap:12px;margin:.4rem 0 1.7rem">
          <div class="brand-mark">↗</div>
          <div>
            <div style="font-family:Manrope;font-weight:800;font-size:1.05rem;color:#fff">PDF → Word</div>
            <div style="font-size:.72rem;color:#9eacc9">CONVERSION STUDIO</div>
          </div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    st.markdown("### Comment ça marche")
    for number, label in [
        ("1", "Importe ton ou tes PDF"),
        ("2", "Choisis le mode de conversion"),
        ("3", "Lance le traitement"),
        ("4", "Télécharge ton fichier Word"),
    ]:
        st.markdown(
            f'<div class="step"><span class="step-number">{number}</span>{label}</div>',
            unsafe_allow_html=True,
        )
    st.markdown("---")
    st.markdown("### Limites de la version gratuite")
    st.markdown(
        f"""
        <div style="font-size:.84rem;line-height:1.8">
        • {MAX_FILE_MB} Mo maximum par PDF<br>
        • {MAX_TOTAL_MB} Mo au total<br>
        • {MAX_FILES} fichiers par lot<br>
        • Traitement sans GPU
        </div>
        """,
        unsafe_allow_html=True,
    )
    st.markdown("---")
    st.markdown("### Confidentialité")
    st.markdown(
        "Les fichiers sont traités temporairement pendant la session. "
        "Évite néanmoins d'envoyer des documents extrêmement sensibles sur un hébergement public."
    )
    with st.expander("Configuration avancée"):
        st.text_input(
            "Chemin Tesseract (optionnel)",
            key="tesseract_path",
            placeholder="Laisser vide sur Streamlit Cloud",
            help="À renseigner uniquement si Tesseract n'est pas accessible dans le PATH.",
        )


# -------------------------------- Main content --------------------------------
st.markdown(
    """
    <div class="hero">
      <div class="eyebrow">Simple · Rapide · Gratuit</div>
      <h1>Ton PDF devient<br>un document Word.</h1>
      <p>
        Convertis tes documents PDF en fichiers Word modifiables.
        Les PDF classiques passent par un moteur de reconstruction de mise en page ;
        les documents scannés peuvent être lus grâce à l'OCR.
      </p>
      <div style="margin-top:1rem">
        <span class="pill">✦ Conversion par lots</span>
        <span class="pill">◎ OCR français & anglais</span>
        <span class="pill">⌁ Sans compte utilisateur</span>
      </div>
    </div>
    """,
    unsafe_allow_html=True,
)

left, right = st.columns([1.45, 0.75], gap="large")

with left:
    st.markdown('<div class="section-title">1. Importer les fichiers</div>', unsafe_allow_html=True)
    st.markdown('<div class="muted">Glisse tes PDF ici ou sélectionne-les depuis ton appareil.</div>', unsafe_allow_html=True)
    uploads = st.file_uploader(
        "Sélectionner un ou plusieurs PDF",
        type=["pdf"],
        accept_multiple_files=True,
        help=f"Jusqu'à {MAX_FILES} fichiers, {MAX_FILE_MB} Mo chacun.",
        label_visibility="collapsed",
    )

    if uploads:
        total_mb = sum(len(f.getvalue()) for f in uploads) / (1024 * 1024)
        c1, c2, c3 = st.columns(3)
        c1.metric("Fichiers", len(uploads))
        c2.metric("Taille totale", f"{total_mb:.1f} Mo")
        c3.metric("Format de sortie", "DOCX" if len(uploads) == 1 else "ZIP")
        with st.container(border=True):
            for file in uploads:
                st.markdown(f"📄 **{file.name}** · {len(file.getvalue()) / (1024*1024):.2f} Mo")

with right:
    st.markdown('<div class="section-title">2. Réglages</div>', unsafe_allow_html=True)
    st.markdown('<div class="muted">Adapte le traitement à ton document.</div>', unsafe_allow_html=True)
    mode = st.radio(
        "Mode de conversion",
        ["Détection automatique", "PDF classique", "Forcer l'OCR"],
        index=0,
        help=(
            "Automatique : estime si le PDF est scanné. "
            "PDF classique : utilise pdf2docx. "
            "Forcer l'OCR : reconnaît le texte page par page."
        ),
    )
    language_choice = st.selectbox("Langue de reconnaissance OCR", ["Français", "Anglais", "Français + anglais"])
    language_map = {
        "Français": "fra",
        "Anglais": "eng",
        "Français + anglais": "fra+eng",
    }
    include_page_breaks = st.checkbox("Conserver un saut de page entre les pages OCR", value=True)
    st.caption("Le réglage de langue concerne uniquement les documents traités par OCR.")

st.markdown("")
run_col, info_col = st.columns([1, 1.5], vertical_alignment="center")
with run_col:
    start = st.button("✦  Convertir en Word", type="primary", use_container_width=True, disabled=not bool(uploads))
with info_col:
    st.markdown(
        '<div class="muted">La conversion peut prendre quelques instants selon le nombre de pages et la qualité des scans.</div>',
        unsafe_allow_html=True,
    )

if start:
    errors = validate_uploads(uploads)
    if errors:
        for error in errors:
            st.error(error)
    else:
        results: list[tuple[str, bytes]] = []
        summaries = []
        progress = st.progress(0, text="Préparation de la conversion…")
        status = st.empty()
        for index, uploaded in enumerate(uploads):
            status.info(f"Traitement de **{uploaded.name}** ({index + 1}/{len(uploads)})…")
            try:
                docx_bytes, info, method = convert_one(
                    uploaded,
                    mode,
                    language_map[language_choice],
                    include_page_breaks,
                )
                output_name = f"{safe_stem(uploaded.name)}.docx"
                results.append((output_name, docx_bytes))
                summaries.append(
                    {
                        "name": uploaded.name,
                        "pages": info["pages"],
                        "method": method,
                        "size": len(docx_bytes),
                        "status": "OK",
                    }
                )
            except pytesseract.TesseractNotFoundError:
                st.error(
                    "Tesseract est introuvable. Vérifie le fichier packages.txt et le redéploiement sur Streamlit Cloud."
                )
                break
            except Exception as exc:
                st.error(f"Échec pour {uploaded.name} : {exc}")
                summaries.append(
                    {"name": uploaded.name, "pages": "—", "method": "Échec", "size": 0, "status": "Erreur"}
                )
            progress.progress((index + 1) / len(uploads), text=f"{index + 1}/{len(uploads)} fichier(s) traité(s)")

        status.empty()
        successful = [item for item in summaries if item["status"] == "OK"]
        if successful:
            st.success(f"{len(successful)} fichier(s) converti(s) avec succès.")
            st.markdown('<div class="section-title">3. Télécharger les résultats</div>', unsafe_allow_html=True)
            if len(results) == 1 and len(uploads) == 1 and len(successful) == 1:
                name, data = results[0]
                st.download_button(
                    "⬇  Télécharger le document Word",
                    data=data,
                    file_name=name,
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    type="primary",
                    use_container_width=True,
                )
            else:
                zip_bytes = make_zip(results)
                st.download_button(
                    "⬇  Télécharger tous les fichiers (.zip)",
                    data=zip_bytes,
                    file_name="documents_convertis.zip",
                    mime="application/zip",
                    type="primary",
                    use_container_width=True,
                )

            with st.container(border=True):
                st.markdown("**Récapitulatif**")
                for item in summaries:
                    icon = "✅" if item["status"] == "OK" else "⚠️"
                    size_text = f"{item['size'] / 1024:.0f} Ko" if item["size"] else "—"
                    st.markdown(
                        f"{icon} **{item['name']}** · {item['pages']} page(s) · "
                        f"{item['method']} · {size_text}"
                    )
        elif summaries:
            st.warning("Aucun fichier n'a pu être converti. Vérifie les erreurs affichées ci-dessus.")

st.markdown(
    """
    <div class="footer">
      PDF → Word Pro · Outils open source · Aucun abonnement · Aucun service de conversion externe
    </div>
    """,
    unsafe_allow_html=True,
)
