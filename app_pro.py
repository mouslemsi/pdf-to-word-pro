from __future__ import annotations

import io
import re
import zipfile
import tempfile
from pathlib import Path

import fitz
import pytesseract
import streamlit as st
from PIL import Image, ImageOps, ImageEnhance, ImageFilter
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt, RGBColor
from pdf2docx import Converter

APP_NAME = "PDF → Word Pro"
MAX_FILES = 20
MAX_FILE_MB = 40
MAX_TOTAL_MB = 150

st.set_page_config(page_title=APP_NAME, page_icon="📄", layout="wide")

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;600;700;800&family=Manrope:wght@600;700;800&display=swap');
.stApp {background:linear-gradient(180deg,#f8faff,#f4f6fc);color:#172033}
.block-container{max-width:1180px;padding-top:2rem;padding-bottom:4rem}
[data-testid="stSidebar"]{background:#10182b}
[data-testid="stSidebar"] *{color:#eef2ff}
.hero{padding:1.8rem 2rem;border:1px solid #e3e8f3;border-radius:24px;background:white;box-shadow:0 12px 35px #23345e0d;margin-bottom:1.4rem}
.eyebrow{color:#4263eb;text-transform:uppercase;letter-spacing:.13em;font-size:.72rem;font-weight:800}
.hero h1{font-family:Manrope,sans-serif;font-size:clamp(2rem,4vw,3.2rem);line-height:1.08;letter-spacing:-.05em;color:#172033;margin:.6rem 0}
.hero p{color:#68748a;max-width:760px;line-height:1.65}
.pill{display:inline-block;background:#f0f3ff;color:#3553d4;border:1px solid #dfe6ff;border-radius:30px;padding:.4rem .7rem;margin:.2rem;font-size:.78rem;font-weight:700}
div[data-testid="stFileUploader"]{background:white;border:1.5px dashed #b9c7f5;border-radius:16px;padding:.5rem}
.stButton>button,.stDownloadButton>button{border-radius:12px;min-height:2.8rem;font-weight:700}
</style>
""", unsafe_allow_html=True)

def safe_stem(filename: str) -> str:
    stem = re.sub(r"[^A-Za-z0-9._-]+", "_", Path(filename).stem).strip("._-")
    return (stem or "document")[:90]

def validate_uploads(files):
    errors = []
    if not files:
        return ["Ajoute au moins un PDF."]
    if len(files) > MAX_FILES:
        errors.append(f"Maximum : {MAX_FILES} PDF par lot.")
    total = sum(len(f.getvalue()) for f in files)
    if total > MAX_TOTAL_MB * 1024 * 1024:
        errors.append(f"La taille totale dépasse {MAX_TOTAL_MB} Mo.")
    for f in files:
        data = f.getvalue()
        if len(data) > MAX_FILE_MB * 1024 * 1024:
            errors.append(f"{f.name} dépasse {MAX_FILE_MB} Mo.")
        if not data.startswith(b"%PDF"):
            errors.append(f"{f.name} n'est pas un PDF valide.")
    return errors

def inspect_pdf(pdf_bytes: bytes):
    pdf = fitz.open(stream=pdf_bytes, filetype="pdf")
    lengths = [len(p.get_text("text").strip()) for p in pdf]
    image_pages = sum(bool(p.get_images(full=True)) for p in pdf)
    count = len(pdf)
    avg = sum(lengths) / max(count, 1)
    low_ratio = sum(n < 35 for n in lengths) / max(count, 1)
    img_ratio = image_pages / max(count, 1)
    pdf.close()
    scanned = avg < 45 and (img_ratio >= .35 or low_ratio >= .6) or avg < 18
    return {"pages": count, "avg_chars": round(avg), "scanned": scanned}

def image_page_docx(pdf_bytes: bytes, dpi: int = 220) -> bytes:
    """DOCX visuellement fidèle : chaque page PDF devient une image pleine page."""
    pdf = fitz.open(stream=pdf_bytes, filetype="pdf")
    doc = Document()
    normal = doc.styles["Normal"]
    normal.font.name = "Arial"
    normal.font.size = Pt(1)
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(0)
    normal.paragraph_format.line_spacing = 1

    for index, page in enumerate(pdf):
        if index:
            section = doc.add_section(WD_SECTION.NEW_PAGE)
        else:
            section = doc.sections[0]

        width_in = page.rect.width / 72
        height_in = page.rect.height / 72
        section.page_width = Inches(width_in)
        section.page_height = Inches(height_in)
        section.top_margin = Inches(0)
        section.bottom_margin = Inches(0)
        section.left_margin = Inches(0)
        section.right_margin = Inches(0)
        section.header_distance = Inches(0)
        section.footer_distance = Inches(0)

        scale = dpi / 72
        pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False, colorspace=fitz.csRGB)
        image_stream = io.BytesIO(pix.tobytes("png"))
        paragraph = doc.add_paragraph()
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        paragraph.paragraph_format.space_before = Pt(0)
        paragraph.paragraph_format.space_after = Pt(0)
        paragraph.paragraph_format.left_indent = Inches(0)
        paragraph.paragraph_format.right_indent = Inches(0)
        paragraph.paragraph_format.line_spacing = 1
        run = paragraph.add_run()
        run.add_picture(image_stream, width=Inches(width_in), height=Inches(height_in))

    pdf.close()
    output = io.BytesIO()
    doc.save(output)
    return output.getvalue()

def ocr_text_for_page(page, language: str, dpi: int = 300):
    pix = page.get_pixmap(matrix=fitz.Matrix(dpi / 72, dpi / 72), alpha=False)
    image = Image.open(io.BytesIO(pix.tobytes("png"))).convert("L")
    image = ImageOps.autocontrast(image, cutoff=1)
    image = ImageEnhance.Contrast(image).enhance(1.12)
    image = image.filter(ImageFilter.MedianFilter(size=3))
    return pytesseract.image_to_string(image, lang=language, config="--oem 1 --psm 6")


def editable_ocr_docx(pdf_bytes: bytes, language: str):
    """Pour chaque page scannée : référence visuelle fidèle, puis transcription Word éditable."""
    from docx.enum.text import WD_BREAK
    from docx.shared import Inches, Pt

    pdf = fitz.open(stream=pdf_bytes, filetype="pdf")
    doc = Document()
    normal = doc.styles["Normal"]
    normal.font.name = "Arial"
    normal.font.size = Pt(10)
    normal.paragraph_format.space_after = Pt(4)

    for page_index, page in enumerate(pdf):
        page_w, page_h = page.rect.width / 72, page.rect.height / 72

        # Page de référence : le document d'origine est conservé sans altération.
        if page_index:
            doc.add_page_break()
        sec = doc.sections[-1]
        sec.page_width, sec.page_height = Inches(page_w), Inches(page_h)
        sec.top_margin = sec.bottom_margin = Inches(0)
        sec.left_margin = sec.right_margin = Inches(0)
        sec.header_distance = sec.footer_distance = Inches(0)
        pix = page.get_pixmap(matrix=fitz.Matrix(220 / 72, 220 / 72), alpha=False)
        visual = io.BytesIO(pix.tobytes("png"))
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1
        p.add_run().add_picture(visual, width=Inches(page_w), height=Inches(page_h))

        # Page suivante : texte OCR réellement modifiable dans Word.
        doc.add_page_break()
        sec2 = doc.sections[-1]
        sec2.page_width, sec2.page_height = Inches(page_w), Inches(page_h)
        sec2.top_margin = Inches(.55)
        sec2.bottom_margin = Inches(.55)
        sec2.left_margin = Inches(.65)
        sec2.right_margin = Inches(.65)
        title = doc.add_paragraph()
        title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        title.paragraph_format.space_after = Pt(12)
        rr = title.add_run(f"TRANSCRIPTION ÉDITABLE — PAGE {page_index + 1}")
        rr.bold = True
        rr.font.size = Pt(11)
        rr.font.color.rgb = RGBColor(66, 99, 235)

        pix_ocr = page.get_pixmap(matrix=fitz.Matrix(300 / 72, 300 / 72), alpha=False)
        image = Image.open(io.BytesIO(pix_ocr.tobytes("png"))).convert("L")
        image = ImageOps.autocontrast(image, cutoff=1)
        image = ImageEnhance.Contrast(image).enhance(1.12)
        image = image.filter(ImageFilter.MedianFilter(size=3))
        data = pytesseract.image_to_data(image, lang=language,
            config="--oem 1 --psm 3", output_type=pytesseract.Output.DICT)
        lines = {}
        for i, raw in enumerate(data["text"]):
            word = raw.strip()
            try:
                conf = float(data["conf"][i])
            except (TypeError, ValueError):
                conf = -1
            if not word or conf < 20:
                continue
            key = (data["block_num"][i], data["par_num"][i], data["line_num"][i])
            x = data["left"][i]
            entry = lines.setdefault(key, {"words": [], "top": data["top"][i], "height": data["height"][i]})
            entry["words"].append((x, word))
            entry["top"] = min(entry["top"], data["top"][i])
            entry["height"] = max(entry["height"], data["height"][i])
        ordered = sorted(lines.values(), key=lambda item: item["top"])
        for line in ordered:
            text = " ".join(w for _, w in sorted(line["words"], key=lambda item: item[0])).strip()
            if not text:
                continue
            para = doc.add_paragraph()
            para.paragraph_format.space_after = Pt(3)
            para.paragraph_format.keep_together = True
            run = para.add_run(text)
            run.font.name = "Arial"
            run.font.size = Pt(max(8, min(14, line["height"] * 72 / 300 * .85)))

    pdf.close()
    out = io.BytesIO()
    doc.save(out)
    return out.getvalue()

def digital_docx(pdf_bytes: bytes):
    with tempfile.TemporaryDirectory() as tmp:
        src = Path(tmp) / "source.pdf"
        dst = Path(tmp) / "converted.docx"
        src.write_bytes(pdf_bytes)
        cv = Converter(str(src))
        try:
            cv.convert(str(dst), start=0, end=None)
        finally:
            cv.close()
        if not dst.exists() or not dst.stat().st_size:
            raise RuntimeError("La conversion PDF numérique n'a produit aucun DOCX.")
        return dst.read_bytes()

def hybrid_docx(pdf_bytes: bytes, language: str, dpi: int = 220):
    """Pages visuelles conservées, puis transcription OCR éditable après chaque page."""
    pdf = fitz.open(stream=pdf_bytes, filetype="pdf")
    doc = Document()
    for i, page in enumerate(pdf):
        if i:
            doc.add_section(WD_SECTION.NEW_PAGE)
        sec = doc.sections[-1]
        w, h = page.rect.width / 72, page.rect.height / 72
        sec.page_width, sec.page_height = Inches(w), Inches(h)
        sec.top_margin = Inches(.25)
        sec.bottom_margin = Inches(.25)
        sec.left_margin = Inches(.35)
        sec.right_margin = Inches(.35)
        pix = page.get_pixmap(matrix=fitz.Matrix(dpi / 72, dpi / 72), alpha=False)
        doc.add_picture(io.BytesIO(pix.tobytes("png")), width=Inches(w - .7))
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(f"Transcription OCR — page {i+1}")
        r.bold = True
        r.font.color.rgb = RGBColor(66, 99, 235)
        text = ocr_text_for_page(page, language)
        doc.add_paragraph(text.strip() or "[Aucun texte reconnu]")
    pdf.close()
    out = io.BytesIO()
    doc.save(out)
    return out.getvalue()

def make_zip(results):
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        used = set()
        for name, data in results:
            candidate, n = name, 2
            while candidate.lower() in used:
                candidate = f"{Path(name).stem}_{n}.docx"
                n += 1
            used.add(candidate.lower())
            z.writestr(candidate, data)
    return buf.getvalue()

with st.sidebar:
    st.markdown("## 📄 PDF → Word Pro")
    st.caption("CONVERSION STUDIO · VERSION 2")
    st.markdown("### Comment ça marche")
    st.markdown("1. Importe tes PDF\\n2. Choisis le mode\\n3. Lance la conversion\\n4. Télécharge le Word")
    st.divider()
    st.markdown("### Limites gratuites")
    st.markdown(f"• {MAX_FILE_MB} Mo par PDF\\n• {MAX_TOTAL_MB} Mo au total\\n• {MAX_FILES} fichiers par lot\\n• Sans GPU")

st.markdown("""
<div class="hero">
<div class="eyebrow">Simple · Rapide · Gratuit</div>
<h1>Ton PDF devient<br>un document Word.</h1>
<p>Choisis entre une copie fidèle, une transcription modifiable accompagnée de la page originale, ou une version hybride.</p>
<span class="pill">✦ Conversion par lots</span><span class="pill">◎ OCR français & anglais</span><span class="pill">⌁ Sans compte</span>
</div>
""", unsafe_allow_html=True)

left, right = st.columns([1.35, .85], gap="large")
with left:
    st.subheader("1. Importer les fichiers")
    uploads = st.file_uploader("Sélectionner un ou plusieurs PDF", type=["pdf"], accept_multiple_files=True)
    if uploads:
        a, b, c = st.columns(3)
        a.metric("Fichiers", len(uploads))
        b.metric("Taille totale", f"{sum(len(f.getvalue()) for f in uploads)/1048576:.1f} Mo")
        c.metric("Sortie", "DOCX" if len(uploads) == 1 else "ZIP")
with right:
    st.subheader("2. Choisir le mode")
    mode = st.radio("Mode de conversion", [
        "Word fidèle à l'original",
        "Word éditable (référence + OCR)",
        "Word hybride (visuel + OCR)",
        "PDF numérique (reconstruction)",
    ], index=0)
    language_label = st.selectbox("Langue OCR", ["Français", "Anglais", "Français + anglais"])
    lang = {"Français": "fra", "Anglais": "eng", "Français + anglais": "fra+eng"}[language_label]
    dpi = st.select_slider("Qualité du mode fidèle", options=[150, 200, 220, 250, 300], value=220,
                           help="300 DPI donne un rendu plus détaillé mais produit des fichiers plus lourds.")
    st.caption("Le mode éditable fournit la page originale puis sa transcription modifiable. La langue OCR concerne les modes éditable et hybride.")

st.info("💡 Pour une attestation, un formulaire, un document tamponné ou signé, commence par « Word fidèle à l'original ».")
start = st.button("✦ Convertir en Word", type="primary", use_container_width=True, disabled=not bool(uploads))

if start:
    errors = validate_uploads(uploads)
    if errors:
        for e in errors:
            st.error(e)
    else:
        results, summaries = [], []
        progress = st.progress(0)
        for idx, uploaded in enumerate(uploads):
            try:
                raw = uploaded.getvalue()
                info = inspect_pdf(raw)
                if mode == "Word fidèle à l'original":
                    data = image_page_docx(raw, dpi=dpi)
                    method = f"Fidèle · pages en images · {dpi} DPI"
                elif mode == "Word éditable (référence + OCR)":
                    data = editable_ocr_docx(raw, lang)
                    method = "Page originale + transcription OCR éditable"
                elif mode == "Word hybride (visuel + OCR)":
                    data = hybrid_docx(raw, lang, dpi=dpi)
                    method = "Pages visuelles + transcription OCR"
                else:
                    if info["scanned"]:
                        st.warning(f"{uploaded.name} semble être un scan : le mode PDF numérique peut donner un résultat limité.")
                    data = digital_docx(raw)
                    method = "Reconstruction PDF numérique"
                results.append((safe_stem(uploaded.name) + ".docx", data))
                summaries.append((uploaded.name, info["pages"], method, len(data), "OK"))
            except pytesseract.TesseractNotFoundError:
                st.error("Tesseract est introuvable. Vérifie packages.txt sur GitHub.")
                break
            except Exception as exc:
                summaries.append((uploaded.name, "—", f"Erreur : {exc}", 0, "Erreur"))
            progress.progress((idx + 1) / len(uploads))
        ok = [x for x in summaries if x[4] == "OK"]
        if ok:
            st.success(f"{len(ok)} fichier(s) converti(s).")
            for name, pages, method, size, status in summaries:
                st.write(f"{'✅' if status == 'OK' else '⚠️'} **{name}** · {pages} page(s) · {method} · {size/1024:.0f} Ko")
            if len(results) == 1:
                name, data = results[0]
                st.download_button("⬇ Télécharger le document Word", data, file_name=name,
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    type="primary", use_container_width=True)
            else:
                st.download_button("⬇ Télécharger tous les Word (.zip)", make_zip(results),
                    file_name="documents_convertis.zip", mime="application/zip",
                    type="primary", use_container_width=True)
        else:
            st.error("Aucun fichier n'a pu être converti. Consulte les erreurs ci-dessus.")

st.markdown("---")
st.caption("PDF → Word Pro · Traitement temporaire · Outils open source · Sans GPU")
