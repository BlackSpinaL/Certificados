import io
import re
import unicodedata
import zipfile
from io import BytesIO

import pandas as pd
import streamlit as st
from docxtpl import DocxTemplate

st.set_page_config(
    page_title="Gerador de Certificados em Lote",
    page_icon="🎓",
    layout="wide",
)

# Palavras comuns em cabeçalhos de planilhas que devem ser ignoradas
HEADER_WORDS = {
    "nome", "nomes", "name", "names",
    "aluno", "alunos", "student", "students",
    "estudante", "estudantes",
    "participante", "participantes",
}


# ---------------------------------------------------------------------------
# Funções auxiliares
# ---------------------------------------------------------------------------
def sanitize_filename(name: str) -> str:
    """Remove acentos e caracteres inválidos para usar como nome de arquivo."""
    name = unicodedata.normalize("NFKD", name).encode("ASCII", "ignore").decode("ASCII")
    name = re.sub(r"[^\w\s-]", "", name).strip()
    name = re.sub(r"[-\s]+", "_", name)
    return (name[:100] or "certificado")


def read_names_from_file(uploaded_file) -> list[str]:
    """Lê a primeira coluna de um .xlsx ou .csv e retorna a lista de nomes."""
    fname = uploaded_file.name.lower()

    if fname.endswith((".xlsx", ".xls")):
        df = pd.read_excel(uploaded_file, dtype=str, header=None, usecols=[0])
    elif fname.endswith(".csv"):
        raw = uploaded_file.read()
        df = None
        for enc in ("utf-8", "utf-8-sig", "latin-1", "cp1252"):
            try:
                df = pd.read_csv(
                    io.BytesIO(raw), dtype=str, header=None, usecols=[0], encoding=enc
                )
                break
            except UnicodeDecodeError:
                continue
        if df is None:
            raise ValueError("Não foi possível decodificar o arquivo CSV.")
    else:
        raise ValueError("Formato não suportado. Envie um arquivo .xlsx ou .csv.")

    names = []
    for value in df.iloc[:, 0].tolist():
        if pd.isna(value):
            continue
        s = str(value).strip()
        if s and s.lower() not in HEADER_WORDS:
            names.append(s)
    return names


def generate_certificates(template_bytes: bytes, names: list[str], progress_bar=None, status_text=None) -> dict:
    """Gera um .docx por nome. Retorna {nome_arquivo: bytes}."""
    files: dict[str, bytes] = {}
    total = len(names)

    for i, name in enumerate(names):
        doc = DocxTemplate(BytesIO(template_bytes))
        doc.render({"NOME": name})

        buf = BytesIO()
        doc.save(buf)

        base = sanitize_filename(name)
        filename = f"certificado_{base}.docx"
        if filename in files:  # evita nomes duplicados
            filename = f"certificado_{base}_{i + 1}.docx"
        files[filename] = buf.getvalue()

        if progress_bar is not None:
            progress_bar.progress((i + 1) / total)
        if status_text is not None:
            status_text.text(f"Gerando {i + 1}/{total}: {name}")

    return files


def create_zip(files: dict) -> bytes:
    """Empacota todos os arquivos em um único .zip em memória."""
    zip_buf = BytesIO()
    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for fname, content in files.items():
            zf.writestr(fname, content)
    zip_buf.seek(0)
    return zip_buf.getvalue()


# ---------------------------------------------------------------------------
# Interface
# ---------------------------------------------------------------------------
st.title("🎓 Gerador de Certificados em Lote")
st.caption(
    "Faça upload do modelo `.docx` contendo a tag `{{NOME}}` e informe a lista de alunos. "
    "Cada aluno receberá um arquivo `.docx` individual, preservando a formatação original."
)

col1, col2 = st.columns(2)

# --- Coluna 1: modelo ------------------------------------------------------
template_bytes = None
with col1:
    st.subheader("1. Modelo do certificado")
    template_file = st.file_uploader("Envie o arquivo .docx", type=["docx"])

    if template_file is not None:
        template_bytes = template_file.getvalue()
        st.success(f"Modelo carregado: **{template_file.name}**")

        # Checagem best-effort da tag {{NOME}}
        try:
            _vars = DocxTemplate(BytesIO(template_bytes)).get_undeclared_template_variables()
            if "NOME" not in _vars:
                st.warning(
                    "O modelo não parece conter a tag `{{NOME}}`. "
                    "Verifique se ela está escrita exatamente assim no documento."
                )
        except Exception:
            pass  # se a checagem falhar, ignora — não bloqueia a geração

# --- Coluna 2: nomes -------------------------------------------------------
names: list[str] = []
with col2:
    st.subheader("2. Lista de nomes")
    modo = st.radio(
        "Como deseja inserir os nomes?",
        ["Colar na caixa de texto", "Upload de arquivo (.xlsx/.csv)"],
        horizontal=True,
    )

    if modo == "Colar na caixa de texto":
        text = st.text_area(
            "Um nome por linha",
            height=220,
            placeholder="João da Silva\nMaria Souza\nAna Pereira\n...",
        )
        names = [n.strip() for n in text.splitlines() if n.strip()]
    else:
        names_file = st.file_uploader("Envie .xlsx ou .csv", type=["xlsx", "csv", "xls"])
        if names_file is not None:
            try:
                names = read_names_from_file(names_file)
            except Exception as e:
                st.error(f"Erro ao ler o arquivo: {e}")

if names:
    st.info(f"**{len(names)}** nome(s) carregado(s).")

# --- Geração ---------------------------------------------------------------
st.divider()

pode_gerar = bool(template_bytes) and bool(names)
if st.button(
    "🚀 Gerar certificados",
    type="primary",
    use_container_width=True,
    disabled=not pode_gerar,
):
    with st.spinner("Gerando certificados..."):
        progress = st.progress(0.0)
        status = st.empty()

        try:
            files = generate_certificates(template_bytes, names, progress, status)
            progress.progress(1.0)
            status.text("✔️ Concluído!")
            st.session_state["cert_files"] = files
        except Exception as e:
            st.error(f"Erro durante a geração: {e}")

# --- Download --------------------------------------------------------------
if st.session_state.get("cert_files"):
    files = st.session_state["cert_files"]
    st.success(f"**{len(files)}** certificado(s) pronto(s) para download.")

    zip_bytes = create_zip(files)
    st.download_button(
        "📦 Baixar todos os certificados (.zip)",
        data=zip_bytes,
        file_name="certificados.zip",
        mime="application/zip",
        use_container_width=True,
    )

    with st.expander("Ver arquivos gerados"):
        for fname in files.keys():
            st.write(f"• {fname}")