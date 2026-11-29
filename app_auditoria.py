import io
import os
import streamlit as st
from pypdf import PdfReader
from docx import Document
import openpyxl
from google import genai
from google.genai import types

# ==========================================
# CONFIGURACIÓN DE LA PÁGINA (SIEMPRE PRIMERO)
# ==========================================
st.set_page_config(
    page_title="Suite Inteligente de Auditoría",
    page_icon="📋",
    layout="wide"
)

def get_secret(name: str, default: str = "") -> str:
    try:
        return st.secrets.get(name, os.environ.get(name, default))
    except Exception:
        return os.environ.get(name, default)

# ==========================================
# BLOQUEO CON CONTRASEÑA PARA LA NUBE
# ==========================================
app_password = get_secret("APP_PASSWORD", "")
if app_password:
    if "authenticated" not in st.session_state:
        st.session_state.authenticated = False
    if not st.session_state.authenticated:
        st.title("🔒 Acceso al Sistema de Auditoría")
        pwd = st.text_input("Ingresa tu contraseña de acceso:", type="password")
        if st.button("Entrar", type="primary"):
            if pwd == app_password:
                st.session_state.authenticated = True
                st.rerun()
            else:
                st.error("Contraseña incorrecta.")
        st.stop()

# ==========================================
# INICIALIZAR VARIABLES DE ESTADO
# ==========================================
defaults = {
    "extracted_docs": {},
    "combined_text": "",
    "audit_source_text": "",
    "summary_source_text": "",
    "audit_program": "",
    "summary_result": "",
    "draft_input_text": "",
    "last_report_file": "",
    "corrected_report": "",
    "correction_notes": "",
    "chat_history": [],
    "custom_prompt_draft": ""
}
for key, val in defaults.items():
    if key not in st.session_state:
        st.session_state[key] = val


# ==========================================
# FUNCIONES AUXILIARES
# ==========================================
def get_genai_client(api_key: str):
    if not api_key:
        return None
    return genai.Client(api_key=api_key)


def extract_text_from_txt(file_bytes: bytes) -> str:
    try:
        return file_bytes.decode("utf-8")
    except UnicodeDecodeError:
        return file_bytes.decode("latin-1", errors="ignore")


def extract_text_from_docx(file_bytes: bytes) -> str:
    doc = Document(io.BytesIO(file_bytes))
    parts = []
    for p in doc.paragraphs:
        if p.text.strip():
            parts.append(p.text)
    for table in doc.tables:
        for row in table.rows:
            row_text = [cell.text.strip().replace("\n", " ") for cell in row.cells]
            parts.append(" | ".join(row_text))
    return "\n".join(parts)


def extract_text_from_xlsx(file_bytes: bytes) -> str:
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    parts = []
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        parts.append(f"--- Hoja: {sheet_name} ---")
        for row in ws.iter_rows(values_only=True):
            if any(cell is not None for cell in row):
                row_str = " | ".join(str(c) if c is not None else "" for c in row)
                parts.append(row_str)
    return "\n".join(parts)


def extract_text_from_pdf_local(file_bytes: bytes) -> str:
    reader = PdfReader(io.BytesIO(file_bytes))
    pages_text = []
    for idx, page in enumerate(reader.pages, start=1):
        txt = page.extract_text() or ""
        if txt.strip():
            pages_text.append(f"--- Página {idx} ---\n{txt}")
    return "\n".join(pages_text)


def extract_text_with_ai_ocr(client, model_id: str, file_bytes: bytes, mime_type: str) -> str:
    prompt = (
        "Extrae TODO el texto visible de este documento de forma fiel, literal y ordenada. "
        "Si hay tablas, represéntalas en formato legible (Markdown o separado por '|'). "
        "No resumas ni omitas información. Si alguna parte es ilegible, indícalo entre corchetes."
    )
    response = client.models.generate_content(
        model=model_id,
        contents=[
            types.Part.from_bytes(data=file_bytes, mime_type=mime_type),
            prompt
        ]
    )
    return response.text or ""


def create_word_bytes(title: str, content: str) -> bytes:
    doc = Document()
    doc.add_heading(title, level=0)

    for line in content.splitlines():
        stripped = line.strip()
        if not stripped:
            doc.add_paragraph("")
        elif stripped.startswith("### "):
            doc.add_heading(stripped[4:], level=3)
        elif stripped.startswith("## "):
            doc.add_heading(stripped[3:], level=2)
        elif stripped.startswith("# "):
            doc.add_heading(stripped[2:], level=1)
        elif stripped.startswith("- ") or stripped.startswith("* "):
            doc.add_paragraph(stripped[2:], style="List Bullet")
        else:
            doc.add_paragraph(stripped)

    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()


# ==========================================
# BARRA LATERAL (CONFIGURACIÓN)
# ==========================================
with st.sidebar:
    st.header("⚙️ Configuración")

    stored_key = get_secret("GEMINI_API_KEY", "")
    if stored_key:
        st.success("🔑 API Key cargada de forma segura.")
        manual_key = st.text_input("Cambiar API Key (opcional)", type="password")
        api_key = manual_key.strip() if manual_key.strip() else stored_key
    else:
        api_key = st.text_input(
            "API Key de Google Gemini",
            type="password",
            help="Obtén una clave en Google AI Studio (aistudio.google.com)."
        )

    model_id = st.selectbox(
        "Modelo de IA",
        options=["gemini-3.8-flash", "gemini-4-hydrogen", "gemini-4-neon"],
        index=0,
        help="Flash/Hydrogen son rápidos; Neon ofrece mayor profundidad analítica."
    )

    st.divider()
    st.subheader("Parámetros de Auditoría")
    audit_type = st.selectbox(
        "Tipo de Auditoría",
        [
            "Auditoría Financiera",
            "Auditoría de Cumplimiento / Legal",
            "Auditoría Operacional",
            "Auditoría Interna / Control Interno",
            "Auditoría de Sistemas / TI",
            "Auditoría Gubernamental"
        ]
    )
    standards = st.text_input(
        "Marco Normativo Aplicable",
        value="NIA, COSO, NIIF y políticas internas vigentes"
    )

    if st.session_state.extracted_docs:
        st.divider()
        st.success(f"📂 {len(st.session_state.extracted_docs)} documento(s) en memoria.")

client = get_genai_client(api_key)

# ==========================================
# TÍTULO Y PESTAÑAS
# ==========================================
st.title("📋 Suite Inteligente de Auditoría")
st.caption("Extracción digital, programas de auditoría, resúmenes, corrección/mejora de redacción y asistente libre.")

tab1, tab2, tab3, tab4, tab5 = st.tabs([
    "1️⃣ Documentos y Texto",
    "2️⃣ Objetivos y Requerimientos",
    "3️⃣ Resumidor",
    "4️⃣ Redacción y Autocorrector",
    "5️⃣ Asistente Libre"
])

# ==========================================
# PESTAÑA 1: CARGA Y EXTRACCIÓN DIGITAL
# ==========================================
with tab1:
    st.subheader("Carga de Documentos y Extracción de Texto Digital")
    st.write("Sube documentos (PDF, Word, Excel, TXT o imágenes/escaneos) para extraer su texto y usarlo en las demás pestañas.")

    col_up1, col_up2 = st.columns([3, 1])
    with col_up1:
        uploaded_files = st.file_uploader(
            "Selecciona uno o más archivos",
            type=["pdf", "docx", "xlsx", "txt", "png", "jpg", "jpeg"],
            accept_multiple_files=True
        )
    with col_up2:
        force_ai_ocr = st.checkbox(
            "Forzar OCR con IA en PDFs",
            value=False,
            help="Actívalo si el PDF tiene tablas complejas o páginas escaneadas."
        )

    if uploaded_files and st.button("🔍 Extraer Texto Digital", type="primary"):
        st.session_state.extracted_docs = {}
        progress = st.progress(0)

        for i, file in enumerate(uploaded_files):
            file_bytes = file.read()
            ext = file.name.split(".")[-1].lower()
            extracted = ""

            try:
                if ext == "txt":
                    extracted = extract_text_from_txt(file_bytes)
                elif ext == "docx":
                    extracted = extract_text_from_docx(file_bytes)
                elif ext == "xlsx":
                    extracted = extract_text_from_xlsx(file_bytes)
                elif ext == "pdf":
                    local_txt = "" if force_ai_ocr else extract_text_from_pdf_local(file_bytes)
                    if len(local_txt.strip()) < 50:
                        if not client:
                            extracted = "[AVISO: PDF escaneado. Ingresa tu API Key para aplicar OCR automático.]"
                        else:
                            with st.spinner(f"Aplicando OCR inteligente a {file.name}..."):
                                extracted = extract_text_with_ai_ocr(client, model_id, file_bytes, "application/pdf")
                    else:
                        extracted = local_txt
                elif ext in ["png", "jpg", "jpeg"]:
                    if not client:
                        extracted = "[AVISO: Ingresa tu API Key para extraer texto de imágenes mediante OCR.]"
                    else:
                        mime = "image/png" if ext == "png" else "image/jpeg"
                        with st.spinner(f"Extrayendo texto de {file.name}..."):
                            extracted = extract_text_with_ai_ocr(client, model_id, file_bytes, mime)

                st.session_state.extracted_docs[file.name] = extracted
            except Exception as e:
                st.error(f"Error al procesar {file.name}: {e}")

            progress.progress((i + 1) / len(uploaded_files))

        combined = [
            f"================ DOCUMENTO: {fname} ================\n{txt}\n"
            for fname, txt in st.session_state.extracted_docs.items()
        ]
        full_text = "\n".join(combined)
        st.session_state.combined_text = full_text
        st.session_state.audit_source_text = full_text
        st.session_state.summary_source_text = full_text
        st.success("✅ Extracción digital completada y disponible en todas las pestañas.")

    if st.session_state.extracted_docs:
        st.divider()
        st.subheader("Texto Digital Extraído")
        for fname, txt in st.session_state.extracted_docs.items():
            with st.expander(f"📄 {fname} ({len(txt)} caracteres)", expanded=False):
                st.text_area(f"Contenido de {fname}", value=txt, height=240, key=f"view_{fname}")

        st.download_button(
            label="⬇️ Descargar todo el texto extraído (.txt)",
            data=st.session_state.combined_text.encode("utf-8"),
            file_name="texto_digital_extraido.txt",
            mime="text/plain"
        )

# ==========================================
# PESTAÑA 2: PROGRAMA DE AUDITORÍA AUTOMÁTICO
# ==========================================
with tab2:
    st.subheader("Generación Automática de Objetivos y Requerimientos")

    extra_context = st.text_area(
        "Contexto adicional u observaciones del auditor (opcional):",
        placeholder="Ej. Se auditará el departamento de compras del periodo 2025, enfocándonos en licitaciones y pagos a proveedores.",
        height=90
    )

    source_text = st.text_area(
        "Base documental (se llena automáticamente desde la Pestaña 1 o puedes pegar texto aquí):",
        height=180,
        key="audit_source_text"
    )

    if st.button("🚀 Generar Programa de Auditoría", type="primary"):
        if not client:
            st.error("⚠️ Ingresa tu API Key de Google Gemini en la barra lateral.")
        elif not source_text.strip() and not extra_context.strip():
            st.warning("⚠️ Sube documentos en la Pestaña 1 o escribe contexto para generar el programa.")
        else:
            with st.spinner("Analizando documentos y estructurando programa de auditoría..."):
                prompt_audit = f"""
Eres un Auditor Senior experto en {audit_type} y en las normas: {standards}.
Con base en la siguiente documentación extraída y el contexto adicional, elabora un PROGRAMA DE AUDITORÍA profesional, claro y accionable en español.

CONTEXTO ADICIONAL DEL AUDITOR:
{extra_context if extra_context.strip() else "No especificado."}

DOCUMENTACIÓN ANALIZADA:
{source_text[:120000]}

Estructura obligatoria en Markdown:
# Programa de Auditoría

## 1. Alcance y Entendimiento Preliminar
## 2. Objetivo General
## 3. Objetivos Específicos
(Lista numerada de 4 a 7 objetivos concretos en verbo infinitivo).
## 4. Requerimientos de Información y Documentación (PBC)
(Tabla o lista detallada con: N° de Requerimiento, Evidencia/Documento solicitado, Objetivo específico al que responde, Área responsable y Prioridad).
## 5. Riesgos Preliminares y Puntos de Atención
"""
                try:
                    response = client.models.generate_content(model=model_id, contents=prompt_audit)
                    st.session_state.audit_program = response.text or ""
                except Exception as e:
                    st.error(f"Error al generar el programa: {e}")

    if st.session_state.audit_program:
        st.divider()
        st.markdown(st.session_state.audit_program)
        col_d1, col_d2 = st.columns(2)
        with col_d1:
            st.download_button(
                "⬇️ Descargar Programa en Word (.docx)",
                data=create_word_bytes("Programa de Auditoría", st.session_state.audit_program),
                file_name="programa_de_auditoria.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            )
        with col_d2:
            st.download_button(
                "⬇️ Descargar Programa en Texto (.md)",
                data=st.session_state.audit_program.encode("utf-8"),
                file_name="programa_de_auditoria.md",
                mime="text/markdown"
            )

# ==========================================
# PESTAÑA 3: RESUMIDOR INTELIGENTE
# ==========================================
with tab3:
    st.subheader("Resumidor Inteligente de Documentos y Textos")
    st.write("Resume automáticamente los documentos cargados en la Pestaña 1 o cualquier texto largo que pegues aquí.")

    col_s1, col_s2 = st.columns(2)
    with col_s1:
        summary_type = st.selectbox(
            "Tipo de resumen",
            [
                "Resumen Ejecutivo (gerencial, claro y directo)",
                "Puntos Clave y Viñetas",
                "Extracción de Datos Críticos (cifras, fechas, plazos, nombres y obligaciones)",
                "Resumen Estructurado Documento por Documento"
            ]
        )
    with col_s2:
        summary_length = st.selectbox(
            "Nivel de extensión",
            ["Corto (muy breve)", "Medio (equilibrado)", "Detallado y completo"]
        )

    summary_focus = st.text_input(
        "Enfoque específico (opcional):",
        placeholder="Ej. Enfócate únicamente en cláusulas de multa, montos contratados y fechas de vencimiento."
    )

    summary_input = st.text_area(
        "Texto o documentos a resumir:",
        height=200,
        key="summary_source_text"
    )

    if st.button("📝 Generar Resumen", type="primary"):
        if not client:
            st.error("⚠️ Ingresa tu API Key de Google Gemini en la barra lateral.")
        elif not summary_input.strip():
            st.warning("⚠️ Sube documentos en la Pestaña 1 o pega algún texto para resumir.")
        else:
            with st.spinner("Generando resumen..."):
                prompt_summary = f"""
Eres un analista y auditor experto en síntesis de información.
Realiza un resumen en español del siguiente contenido cumpliendo estas instrucciones:

- Tipo de resumen solicitado: {summary_type}
- Extensión: {summary_length}
- Enfoque especial del usuario: {summary_focus if summary_focus.strip() else "General, abarcando lo más relevante."}
- Regla de fidelidad: No inventes datos, cifras ni fechas que no estén en el texto.

TEXTO A RESUMIR:
{summary_input[:120000]}
"""
                try:
                    resp = client.models.generate_content(model=model_id, contents=prompt_summary)
                    st.session_state.summary_result = resp.text or ""
                except Exception as e:
                    st.error(f"Error al resumir: {e}")

    if st.session_state.summary_result:
        st.divider()
        st.markdown("#### 📌 Resumen Generado")
        st.markdown(st.session_state.summary_result)
        col_sd1, col_sd2 = st.columns(2)
        with col_sd1:
            st.download_button(
                "⬇️ Descargar Resumen en Word (.docx)",
                data=create_word_bytes("Resumen Ejecutivo", st.session_state.summary_result),
                file_name="resumen_documentos.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            )
        with col_sd2:
            st.download_button(
                "⬇️ Descargar Resumen en Texto (.txt)",
                data=st.session_state.summary_result.encode("utf-8"),
                file_name="resumen_documentos.txt",
                mime="text/plain"
            )

# ==========================================
# PESTAÑA 4: AUTOCORRECTOR Y MEJORA DE REDACCIÓN
# ==========================================
with tab4:
    st.subheader("Autocorrector y Mejorador de Redacción")
    st.write("Corrige la ortografía de tu informe final o mejora la redacción de cualquier párrafo, hallazgo, correo u oficio.")

    report_file = st.file_uploader(
        "Opcional: sube un borrador (.docx o .txt)",
        type=["docx", "txt"],
        key="report_uploader"
    )

    if report_file is not None and st.session_state.last_report_file != report_file.name:
        r_bytes = report_file.read()
        if report_file.name.endswith(".docx"):
            st.session_state.draft_input_text = extract_text_from_docx(r_bytes)
        else:
            st.session_state.draft_input_text = extract_text_from_txt(r_bytes)
        st.session_state.last_report_file = report_file.name

    draft_text = st.text_area(
        "Pega o edita aquí el texto o Informe Final que deseas corregir o mejorar:",
        height=240,
        key="draft_input_text",
        placeholder="Ejemplo: En la auditoria realisada al area de caja chica se miro que faltavan varios recibos y el encargado dijo que los avia perdido..."
    )

    col_w1, col_w2 = st.columns(2)
    with col_w1:
        writing_mode = st.selectbox(
            "¿Qué deseas hacer con el texto?",
            [
                "Solo autocorrección (ortografía, tildes, puntuación y gramática sin cambiar tu estilo)",
                "Mejorar redacción — Estilo Técnico de Informe Final de Auditoría",
                "Mejorar redacción — Estructura de Hallazgo (Condición, Criterio, Causa y Efecto)",
                "Mejorar redacción — Correo, Oficio o Memorando Formal",
                "Mejorar redacción — Ejecutivo, Claro y Conciso (eliminar muletillas y redundancias)"
            ]
        )
    with col_w2:
        writing_extra = st.text_input(
            "Indicación adicional de estilo (opcional):",
            placeholder="Ej. Hazlo más diplomático / Redáctalo en tercera persona / Sé más directo."
        )

    if st.button("✨ Corregir y Mejorar Redacción", type="primary"):
        if not client:
            st.error("⚠️ Ingresa tu API Key de Google Gemini en la barra lateral.")
        elif not draft_text.strip():
            st.warning("⚠️ Por favor ingresa o sube un texto para corregir o mejorar.")
        else:
            with st.spinner("Corrigiendo ortografía y optimizando la redacción..."):
                prompt_proofread = f"""
Eres un editor lingüístico experto y Auditor Senior especializado en redacción profesional en español.
Procesa el siguiente texto aplicando exactamente esta instrucción:
- Modo seleccionado: "{writing_mode}"
- Indicación adicional del usuario: "{writing_extra if writing_extra.strip() else 'Ninguna'}"

REGLA CRÍTICA: No inventes cifras, fechas, nombres ni hechos que no estén en el texto original (si aplicas estructura de hallazgo y falta algún elemento como el Criterio o Causa, indícalo entre corchetes como [Por definir/completar] sin inventarlo).

Devuelve tu respuesta EXACTAMENTE con estas dos secciones separadas por la línea "===DETALLE_DE_CORRECCIONES===":

[Primera parte: ÚNICAMENTE el texto final corregido/mejorado, listo para copiar o exportar a Word]

===DETALLE_DE_CORRECCIONES===

[Segunda parte: Lista en viñetas explicando los errores corregidos (ortografía, puntuación, concordancia) y las mejoras de redacción aplicadas]

TEXTO ORIGINAL:
{draft_text}
"""
                try:
                    response = client.models.generate_content(model=model_id, contents=prompt_proofread)
                    full_resp = response.text or ""
                    if "===DETALLE_DE_CORRECCIONES===" in full_resp:
                        corrected, notes = full_resp.split("===DETALLE_DE_CORRECCIONES===", 1)
                        st.session_state.corrected_report = corrected.strip()
                        st.session_state.correction_notes = notes.strip()
                    else:
                        st.session_state.corrected_report = full_resp.strip()
                        st.session_state.correction_notes = "Revisión y mejora completada."
                except Exception as e:
                    st.error(f"Error durante la corrección: {e}")

    if st.session_state.corrected_report:
        st.divider()
        col_r1, col_r2 = st.columns([3, 2])
        with col_r1:
            st.markdown("#### ✅ Texto Corregido / Mejorado")
            edited_final = st.text_area(
                "Puedes editar este resultado antes de descargarlo:",
                value=st.session_state.corrected_report,
                height=320
            )
            st.download_button(
                "⬇️ Descargar en Word (.docx)",
                data=create_word_bytes("Documento Corregido y Mejorado", edited_final),
                file_name="documento_mejorado.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            )
        with col_r2:
            st.markdown("#### 📝 Detalle de Correcciones y Mejoras")
            st.info(st.session_state.correction_notes)

# ==========================================
# PESTAÑA 5: ASISTENTE LIBRE (CUALQUIER TAREA)
# ==========================================
with tab5:
    st.subheader("Asistente Libre de Auditoría")
    st.write("Pídeme **cualquier cosa que necesites**: redactar oficios, crear matrices de riesgo, formular preguntas de entrevista, analizar cláusulas, traducir documentos, explicar normativas o realizar cálculos/tablas.")

    col_opt1, col_opt2 = st.columns([2, 1])
    with col_opt1:
        use_docs_in_chat = st.checkbox(
            "Usar los documentos cargados en la Pestaña 1 como contexto",
            value=bool(st.session_state.combined_text),
            help="Permite que el asistente lea y responda usando tus archivos subidos."
        )
    with col_opt2:
        if st.button("🗑️ Limpiar conversación"):
            st.session_state.chat_history = []
            st.rerun()

    st.caption("Ideas rápidas (haz clic para cargar la instrucción):")
    q_cols = st.columns(4)
    quick_prompts = [
        ("📄 Oficio de solicitud", "Redacta un oficio formal dirigido al área auditada solicitando la información y documentación necesaria para iniciar la auditoría."),
        ("❓ Cuestionario de control", "Elabora un cuestionario de 10 preguntas clave de control interno para entrevistar al responsable del área."),
        ("⚠️ Matriz de riesgos", "Crea una matriz en formato tabla con los principales riesgos, controles esperados y pruebas de auditoría a realizar."),
        ("📑 Acta de apertura", "Redacta un modelo de acta/minuta para la reunión de apertura de auditoría con los puntos clave a tratar.")
    ]
    for idx, (label, p_text) in enumerate(quick_prompts):
        if q_cols[idx].button(label, use_container_width=True):
            st.session_state.custom_prompt_draft = p_text

    for msg in st.session_state.chat_history:
        with st.chat_message(msg["role"]):
            st.markdown(msg["content"])

    with st.form("assistant_free_form", clear_on_submit=True):
        user_instruction = st.text_area(
            "Escribe aquí cualquier instrucción o pregunta:",
            value=st.session_state.custom_prompt_draft,
            height=110,
            placeholder="Ej. Toma el contrato que subí y dime qué riesgos legales ves, luego redacta un párrafo de observación para mi informe..."
        )
        submitted = st.form_submit_button("Enviar instrucción 🚀", type="primary")

    if submitted:
        st.session_state.custom_prompt_draft = ""
        if not client:
            st.error("⚠️ Ingresa tu API Key de Google Gemini en la barra lateral.")
        elif not user_instruction.strip():
            st.warning("⚠️ Escribe una instrucción antes de enviar.")
        else:
            st.session_state.chat_history.append({"role": "user", "content": user_instruction})

            history_text = "\n".join(
                f"{'USUARIO' if m['role'] == 'user' else 'ASISTENTE'}: {m['content']}"
                for m in st.session_state.chat_history[-8:]
            )

            doc_context = ""
            if use_docs_in_chat and st.session_state.combined_text.strip():
                doc_context = f"\nDOCUMENTOS CARGADOS POR EL USUARIO:\n{st.session_state.combined_text[:100000]}\n"

            full_prompt = f"""
Eres un Asistente Inteligente multifunción experto en {audit_type}, normativa ({standards}), análisis documental y redacción profesional en español.
Cumple exactamente con lo que el usuario te pida, de forma clara, estructurada y útil.
{doc_context}
HISTORIAL RECIENTE DE CONVERSACIÓN:
{history_text}

Responde ahora a la última instrucción del USUARIO:
"""
            with st.spinner("Procesando tu solicitud..."):
                try:
                    resp = client.models.generate_content(model=model_id, contents=full_prompt)
                    answer = resp.text or "No se recibió respuesta."
                    st.session_state.chat_history.append({"role": "assistant", "content": answer})
                    st.rerun()
                except Exception as e:
                    st.error(f"Error al procesar la instrucción: {e}")

    if st.session_state.chat_history:
        last_assistant_msgs = [m["content"] for m in st.session_state.chat_history if m["role"] == "assistant"]
        if last_assistant_msgs:
            st.divider()
            col_exp1, col_exp2 = st.columns(2)
            with col_exp1:
                st.download_button(
                    "⬇️ Descargar última respuesta en Word (.docx)",
                    data=create_word_bytes("Resultado del Asistente de Auditoría", last_assistant_msgs[-1]),
                    file_name="respuesta_asistente.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                )
            with col_exp2:
                full_chat_txt = "\n\n".join(
                    f"[{m['role'].upper()}]\n{m['content']}" for m in st.session_state.chat_history
                )
                st.download_button(
                    "⬇️ Descargar toda la conversación (.docx)",
                    data=create_word_bytes("Historial de Asistente de Auditoría", full_chat_txt),
                    file_name="conversacion_auditoria.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                )