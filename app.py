import os
import tempfile
import streamlit as st
from pypdf import PdfReader
from docx import Document
from docx.shared import Inches
import pypdfium2 as pdfium

st.set_page_config(page_title="Para Don Luis - Armador de Informes", page_icon="📄", layout="centered")
st.title("📄 Herramienta Web para Don Luis")
st.subheader("Unir e insertar informes en el medio y descargar como Word (.docx)")
st.divider()

cantidad = int(st.number_input("1. ¿Cuántos documentos quieres ingresar?", min_value=2, max_value=20, value=3, step=1))
st.divider()

st.subheader("2. Sube los documentos en orden")
archivos_subidos = []
todos_cargados = True

for i in range(1, cantidad + 1):
    etiqueta = "Documento 1 — Informe principal que se va a dividir (PDF o Word)" if i == 1 else f"Documento {i} — Documento a insertar en orden (PDF o Word)"
    archivo = st.file_uploader(etiqueta, type=["pdf", "docx"], key=f"doc_luis_{i}")
    if archivo is None:
        todos_cargados = False
    archivos_subidos.append(archivo)

def agregar_docx(doc_destino, ruta_origen, start_idx=0, end_idx=None):
    src = Document(ruta_origen)
    total_p = len(src.paragraphs)
    if end_idx is None:
        end_idx = total_p
    for p in src.paragraphs[start_idx:end_idx]:
        if p.text.strip():
            doc_destino.add_paragraph(p.text)
    if start_idx == 0 and end_idx == total_p:
        for tabla in src.tables:
            filas, cols = len(tabla.rows), len(tabla.columns)
            if filas > 0 and cols > 0:
                nueva_t = doc_destino.add_table(rows=filas, cols=cols)
                nueva_t.style = "Table Grid"
                for r_idx, fila in enumerate(tabla.rows):
                    for c_idx, celda in enumerate(fila.cells):
                        nueva_t.cell(r_idx, c_idx).text = celda.text.strip()

def agregar_pdf_fiel(doc_destino, ruta_pdf, tmp_dir, prefix, start_page=0, end_page=None):
    pdf_doc = pdfium.PdfDocument(ruta_pdf)
    total_p = len(pdf_doc)
    if end_page is None:
        end_page = total_p
    for idx in range(start_page, end_page):
        bitmap = pdf_doc[idx].render(scale=2.0)
        img_path = os.path.join(tmp_dir, f"{prefix}_p{idx + 1}.png")
        bitmap.to_pil().save(img_path, format="PNG")
        run = doc_destino.add_paragraph().add_run()
        run.add_picture(img_path, width=Inches(6.2))
        if idx < end_page - 1:
            doc_destino.add_page_break()

st.divider()
st.subheader("3. Elige dónde dividir y genera el Word")

if todos_cargados:
    with tempfile.TemporaryDirectory() as tmp_dir:
        rutas = []
        for idx, f in enumerate(archivos_subidos, start=1):
            ruta_temp = os.path.join(tmp_dir, f"{idx}_{f.name}")
            with open(ruta_temp, "wb") as out:
                out.write(f.getbuffer())
            rutas.append(ruta_temp)

        base_path = rutas[0]
        ext_base = os.path.splitext(base_path)[1].lower()
        if ext_base == ".pdf":
            total_unidades = len(PdfReader(base_path).pages)
            texto_corte = f"El Documento 1 tiene {total_unidades} páginas. ¿Después de qué página quieres insertar los otros?"
        else:
            total_unidades = max(1, len(Document(base_path).paragraphs))
            texto_corte = f"El Documento 1 (Word) tiene {total_unidades} párrafos. ¿Después de qué párrafo insertar?"

        punto_corte = int(st.number_input(texto_corte, min_value=0, max_value=total_unidades, value=min(12, total_unidades), step=1))

        if st.button("Generar Informe Final en Word (.docx)", type="primary"):
            doc_final = Document()
            if ext_base == ".pdf":
                if punto_corte > 0:
                    agregar_pdf_fiel(doc_final, base_path, tmp_dir, "base_pre", 0, punto_corte)
                    doc_final.add_page_break()
            else:
                agregar_docx(doc_final, base_path, 0, punto_corte)
                if punto_corte > 0:
                    doc_final.add_page_break()

            for idx, ruta_ins in enumerate(rutas[1:], start=2):
                ext_ins = os.path.splitext(ruta_ins)[1].lower()
                if ext_ins == ".pdf":
                    agregar_pdf_fiel(doc_final, ruta_ins, tmp_dir, f"ins_{idx}")
                else:
                    agregar_docx(doc_final, ruta_ins)
                doc_final.add_page_break()

            if ext_base == ".pdf":
                if punto_corte < total_unidades:
                    agregar_pdf_fiel(doc_final, base_path, tmp_dir, "base_post", punto_corte, total_unidades)
            else:
                if punto_corte < total_unidades:
                    agregar_docx(doc_final, base_path, punto_corte, total_unidades)

            nombre_salida = "Informe_Final_Don_Luis.docx"
            ruta_salida = os.path.join(tmp_dir, nombre_salida)
            doc_final.save(ruta_salida)

            with open(ruta_salida, "rb") as f_out:
                st.success("¡Listo! Ya puedes descargar el Word.")
                st.download_button("Descargar Informe_Final_Don_Luis.docx", data=f_out.read(), file_name=nombre_salida)