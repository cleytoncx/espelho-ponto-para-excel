import io
import re
import time

import pandas as pd
import pdfplumber
import streamlit as st
import xlsxwriter


# =====================================================
# FUNÇÕES (mesmas regras do script original)
# =====================================================
def limpar(txt):
    if txt:
        return re.sub(r"\s+", " ", txt.replace("\n", " ")).strip()
    return ""


def extrair_observacao_real(linha):
    # remove data inicial
    texto = re.sub(r"^\d{2}/\d{2}/\d{4}", "", linha)

    # remove dias da semana
    dias = ["Segunda", "Terça", "Terca", "Quarta", "Quinta",
            "Sexta", "Sábado", "Sabado", "Domingo"]
    for d in dias:
        texto = re.sub(rf"^\s*{d}\s+", "", texto, flags=re.IGNORECASE)

    # remove horários, preservando os negativos do Ausente
    texto = re.sub(r"(?<!-)\d{2}:\d{2}", "", texto)

    # remove marcações O I P somente isoladas
    texto = re.sub(r"(?<=\s)[OIP](?=\s)", "", texto)

    return re.sub(r"\s+", " ", texto).strip()


def montar_registro(linha, funcionario, matricula, departamento, funcao):
    partes = linha.split()
    data = partes[0]
    dia = partes[1] if len(partes) > 1 else ""

    horas = re.findall(r"\d{2}:\d{2}", linha)
    tipos = re.findall(r"\b[OIP]\b", linha)

    # até 6 batidas
    h_marc = [""] * 6
    t_marc = [""] * 6
    for i in range(min(len(tipos), 6)):
        if i < len(horas):
            h_marc[i] = horas[i]
            t_marc[i] = tipos[i]

    sobra = horas[min(len(tipos), 8):]
    obs = extrair_observacao_real(linha)

    hr_val = he = absent = jornada = ad_not = ""

    # último normalmente é jornada
    if sobra:
        jornada = sobra[-1]

    if len(sobra) == 5:
        hr_val, he, absent, ad_not = sobra[:4]
    elif len(sobra) == 4:
        hr_val, he, absent = sobra[:3]
    elif len(sobra) == 3:
        hr_val, he = sobra[:2]
    elif len(sobra) == 2:
        hr_val = sobra[0]

    m_ausente = re.search(r"Ausente.*?(-?\d{1,2}:\d{2})", obs, flags=re.IGNORECASE)
    if m_ausente:
        hr_val = m_ausente.group(1)
        absent = hr_val.replace("-", "")

    return {
        "Matricula": matricula,
        "Funcionario": funcionario,
        "Departamento": departamento,
        "Funcao": funcao,
        "Data": data,
        "Dia": dia,
        "Entrada1": h_marc[0], "Tipo1": t_marc[0],
        "Saida1": h_marc[1], "Tipo2": t_marc[1],
        "Entrada2": h_marc[2], "Tipo3": t_marc[2],
        "Saida2": h_marc[3], "Tipo4": t_marc[3],
        "Entrada3": h_marc[4], "Tipo5": t_marc[4],
        "Saida3": h_marc[5], "Tipo6": t_marc[5],
        "Hr.Val": hr_val,
        "H.E": he,
        "Absent": absent,
        "Jornada": jornada,
        "Ad.Not": ad_not,
        "Observacao": obs,
    }


def processar_pdf(arquivo, progresso):
    dados = []
    funcionario = matricula = departamento = funcao = ""
    capturar = False

    with pdfplumber.open(arquivo) as pdf:
        total = len(pdf.pages)
        inicio = time.time()

        for numero, pagina in enumerate(pdf.pages, start=1):
            texto = pagina.extract_text()
            pagina.close()  # libera a memória da página já lida
            resta = (time.time() - inicio) / numero * (total - numero)
            progresso.progress(
                numero / total,
                text=f"Página {numero} de {total} - faltam cerca de "
                     f"{int(resta // 60)} min {int(resta % 60)} s")

            if not texto:
                continue

            ignorar = False

            for linha in texto.split("\n"):
                if "Marcações desconsideradas" in linha:
                    ignorar = True
                if ignorar:
                    continue

                # novo funcionário
                if "Matrícula:" in linha and "Nome:" in linha:
                    capturar = True
                    m = re.search(r"Nome:\s*(.*?)\s*Chapa:", linha)
                    if m:
                        funcionario = limpar(m.group(1))
                    m = re.search(r"Matrícula:\s*\S+\s*-\s*(\S+)", linha)
                    if m:
                        matricula = limpar(m.group(1))

                if "Departamento:" in linha:
                    m = re.search(r"Departamento:\s*\S+\s*-\s*(.*?)(?:\s*Legenda|$)", linha)
                    if m:
                        departamento = limpar(m.group(1))

                if "Função:" in linha:
                    m = re.search(r"Função:\s*\S+\s*-\s*(.*?)(?:\s*C\.C\.:|\s*CPF:|$)", linha)
                    if m:
                        funcao = limpar(m.group(1))

                if "Banco de Horas" in linha:
                    capturar = False

                if capturar and re.match(r"\d{2}/\d{2}/\d{4}", linha):
                    dados.append(montar_registro(
                        linha, funcionario, matricula, departamento, funcao))

    return pd.DataFrame(dados)


def gerar_excel(df):
    buffer = io.BytesIO()
    # grava linha a linha, sem montar a planilha inteira na memória
    livro = xlsxwriter.Workbook(buffer, {"constant_memory": True})
    aba = livro.add_worksheet("Sheet1")
    negrito = livro.add_format({"bold": True})
    aba.write_row(0, 0, df.columns, negrito)
    for i, linha in enumerate(df.itertuples(index=False, name=None), start=1):
        aba.write_row(i, 0, linha)
    aba.freeze_panes(1, 0)
    aba.autofilter(0, 0, len(df), len(df.columns) - 1)
    aba.set_column(0, len(df.columns) - 1, 14)
    livro.close()
    return buffer.getvalue()


# =====================================================
# TELA
# =====================================================
st.set_page_config(page_title="Espelho de Ponto → Excel", page_icon="🕒", layout="wide")
st.title("Espelho de Ponto → Excel")
st.write("Envie o PDF do espelho de ponto e baixe a planilha.")

arquivo = st.file_uploader("PDF do espelho de ponto", type="pdf")

if arquivo is None:
    st.session_state.pop("resultado", None)
elif st.button("Processar", type="primary"):
    st.session_state.pop("resultado", None)
    barra = st.progress(0.0, text="Abrindo o PDF...")
    try:
        df = processar_pdf(arquivo, barra)
        if df.empty:
            st.warning("Nenhum registro encontrado. Confira se o PDF tem texto "
                       "selecionável e segue o layout do espelho de ponto.")
        else:
            st.session_state["resultado"] = (arquivo.file_id, df, gerar_excel(df))
    except Exception as erro:
        st.error(f"Não foi possível processar o PDF: {erro!r}")
    finally:
        barra.empty()

resultado = st.session_state.get("resultado")
if arquivo is not None and resultado and resultado[0] == arquivo.file_id:
    _, df, excel = resultado
    st.success(f"{len(df)} registros de {df['Matricula'].nunique()} funcionário(s).")
    st.download_button(
        "Baixar Excel",
        data=excel,
        file_name="TOTVS_MASTER_8.1.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    st.caption("Prévia das primeiras 200 linhas")
    st.dataframe(df.head(200), hide_index=True)
