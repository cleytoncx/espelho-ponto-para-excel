import pdfplumber
import pandas as pd
import re

# =====================================================
# CONFIGURAÇÃO
# =====================================================
arquivo_pdf = "espelho_ponto.pdf"
arquivo_saida = "TOTVS_MASTER_8.1.xlsx"

# =====================================================
# FUNÇÕES
# =====================================================
def limpar(txt):
    if txt:
        return re.sub(r"\s+", " ", txt.replace("\n", " ")).strip()
    return ""

def extrair_observacao_real(linha):
    texto = linha

    # remove data inicial
    texto = re.sub(r"^\d{2}/\d{2}/\d{4}", "", texto)

    # remove dias da semana
    dias = [
        "Segunda","Terça","Terca","Quarta",
        "Quinta","Sexta","Sábado","Sabado","Domingo"
    ]

    for d in dias:
        texto = re.sub(rf"^\s*{d}\s+", "", texto, flags=re.IGNORECASE)

    # remove horários normais
    # preserva horários negativos do Ausente
    texto = re.sub(r"(?<!-)\d{2}:\d{2}", "", texto)

    # remove marcações O I P somente isoladas
    texto = re.sub(r"(?<=\s)[OIP](?=\s)", "", texto)

    # remove espaços duplicados
    texto = re.sub(r"\s+", " ", texto).strip()

    return texto

# =====================================================
# LISTA FINAL
# =====================================================
dados = []

# =====================================================
# ABRIR PDF
# =====================================================
with pdfplumber.open(arquivo_pdf) as pdf:

    funcionario = ""
    matricula = ""
    departamento = ""
    funcao = ""
    capturar = False

    for pagina in pdf.pages:

        texto = pagina.extract_text()

        if not texto:
            continue

        linhas = texto.split("\n")

        ignorar = False

        for linha in linhas:

            # ==========================================
            # IGNORAR MARCAÇÕES DESCONSIDERADAS
            # ==========================================
            if "Marcações desconsideradas" in linha:
                ignorar = True
                continue

            if ignorar:
                continue

            # ==========================================
            # NOVO FUNCIONÁRIO
            # ==========================================
            if "Matrícula:" in linha and "Nome:" in linha:

                capturar = True

                m_nome = re.search(r"Nome:\s*(.*?)\s*Chapa:", linha)
                if m_nome:
                    funcionario = limpar(m_nome.group(1))

                m_mat = re.search(r"Matrícula:\s*\S+\s*-\s*(\S+)", linha)
                if m_mat:
                    matricula = limpar(m_mat.group(1))

            # ==========================================
            # DEPARTAMENTO (APENAS O NOME)
            # ==========================================
            if "Departamento:" in linha:
                m_dep = re.search(r"Departamento:\s*\S+\s*-\s*(.*?)(?:\s*Legenda|$)", linha)
                if m_dep:
                    departamento = limpar(m_dep.group(1))

            # ==========================================
            # FUNÇÃO (APENAS O NOME)
            # ==========================================
            if "Função:" in linha:
                m_func = re.search(r"Função:\s*\S+\s*-\s*(.*?)(?:\s*C\.C\.:|\s*CPF:|$)", linha)
                if m_func:
                    funcao = limpar(m_func.group(1))

            # ==========================================
            # PARAR NO BANCO DE HORAS
            # ==========================================
            if "Banco de Horas" in linha:
                capturar = False

            # ==========================================
            # LINHAS COM DATA
            # ==========================================
            if capturar and re.match(r"\d{2}/\d{2}/\d{4}", linha):

                partes = linha.split()

                data = partes[0]
                dia = partes[1]

                # horários
                horas = re.findall(r"\d{2}:\d{2}", linha)

                # tipos O I P
                tipos = re.findall(r"\b[OIP]\b", linha)

                # ======================================
                # MARCAÇÕES SEPARADAS (ATÉ 6 BATIDAS)
                # ======================================
                qtd_marc = min(len(tipos), 6)

                # Cria uma lista fixa de 6 posições vazias para horários e tipos
                h_marc = [""] * 6
                t_marc = [""] * 6

                for i in range(qtd_marc):
                    if i < len(horas):
                        h_marc[i] = horas[i]
                        t_marc[i] = tipos[i]

                # ======================================
                # CAMPOS FINAIS
                # ======================================
                # Mantém o cálculo da sobra baseado no total real de marcações na linha (até 8)
                sobra = horas[min(len(tipos), 8):]

                obs = extrair_observacao_real(linha)

                hr_val = ""
                he = ""
                absent = ""
                jornada = ""
                ad_not = ""

                # último normalmente é jornada
                if len(sobra) >= 1:
                    jornada = sobra[-1]

                if len(sobra) == 5:
                    hr_val = sobra[0]
                    he = sobra[1]
                    absent = sobra[2]
                    ad_not = sobra[3]

                elif len(sobra) == 4:
                    hr_val = sobra[0]
                    he = sobra[1]
                    absent = sobra[2]

                elif len(sobra) == 3:
                    hr_val = sobra[0]
                    he = sobra[1]

                elif len(sobra) == 2:
                    hr_val = sobra[0]

                # ======================================
                # AUSENTE
                # ======================================
                m_ausente = re.search(
                    r"Ausente.*?(-?\d{1,2}:\d{2})",
                    obs,
                    flags=re.IGNORECASE
                )

                if m_ausente:
                    valor = m_ausente.group(1)
                    hr_val = valor
                    absent = valor.replace("-", "")

                # ======================================
                # REGISTRO FINAL
                # ======================================
                reg = {
                    "Matricula": matricula,
                    "Funcionario": funcionario,
                    "Departamento": departamento,
                    "Funcao": funcao,
                    "Data": data,
                    "Dia": dia,
                    "Entrada1": h_marc[0],
                    "Tipo1": t_marc[0],
                    "Saida1": h_marc[1],
                    "Tipo2": t_marc[1],
                    "Entrada2": h_marc[2],
                    "Tipo3": t_marc[2],
                    "Saida2": h_marc[3],
                    "Tipo4": t_marc[3],
                    "Entrada3": h_marc[4],
                    "Tipo5": t_marc[4],
                    "Saida3": h_marc[5],
                    "Tipo6": t_marc[5],
                    "Hr.Val": hr_val,
                    "H.E": he,
                    "Absent": absent,
                    "Jornada": jornada,
                    "Ad.Not": ad_not,
                    "Observacao": obs
                }

                dados.append(reg)

# =====================================================
# EXPORTAR
# =====================================================
df = pd.DataFrame(dados)

df.to_excel(arquivo_saida, index=False)

print("Arquivo criado com sucesso!")
print(arquivo_saida)
