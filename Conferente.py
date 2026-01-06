import pdfplumber
import pandas as pd
import re
import os

# Caminho principal
pasta_principal = r"C:\Users\Reunião\Desktop\Conferente PDFs"

# Subpastas e arquivos
pasta_pdfs = os.path.join(pasta_principal, "pasta_pdfs")   # onde estão os PDFs
arquivo_base = os.path.join(pasta_principal, "Base.xlsx")  # arquivo de base
saida_relatorio = os.path.join(pasta_principal, "Relatorio Conferencia.xlsx")

# -------------------------
# 1. Carregar base
# -------------------------
base_df = pd.read_excel(arquivo_base)

# Converter código produto da base para inteiro (últimos 6 dígitos)
base_df["Código Produto"] = (
    pd.to_numeric(base_df["Código Produto"], errors="coerce")
    .fillna(0)
    .astype(int)
)
base_df["Código Produto"] = base_df["Código Produto"] % 1000000  # garante últimos 6 dígitos

dados_pdfs = []

# -------------------------
# 2. Ler todos os PDFs
# -------------------------
for arquivo in os.listdir(pasta_pdfs):
    if arquivo.endswith(".pdf"):
        caminho_pdf = os.path.join(pasta_pdfs, arquivo)
        with pdfplumber.open(caminho_pdf) as pdf:
            # Buscar NF-e no texto (número depois de "N°" ou "Nº")
            texto = ""
            for pagina in pdf.pages:
                texto += (pagina.extract_text() or "") + "\n"
            nf_match = re.search(r"N[°º]\s*([\d\.]+)", texto)
            nf = nf_match.group(1) if nf_match else "NFE_NAO_ENCONTRADA"

            # Extrair tabela com códigos e quantidades
            for pagina in pdf.pages:
                try:
                    tabela = pagina.extract_table()
                    if tabela:
                        for linha in tabela:
                            if linha and linha[0] and len(linha) > 6:
                                codigo_raw = linha[0].replace("\n", "").replace(" ", "").strip()

                                # Extrair apenas números do código
                                codigo_match = re.findall(r"\d+", codigo_raw)
                                if codigo_match:
                                    codigo = int(codigo_match[-1][-6:])  # últimos 6 dígitos como número

                                    # Quantidade está na coluna "QUANT" (índice 6)
                                    qtd_raw = str(linha[6]).strip()
                                    qtd_match = re.search(r"\d+", qtd_raw)
                                    qtd = int(qtd_match.group(0)) if qtd_match else 0

                                    dados_pdfs.append([codigo, qtd, nf, arquivo])
                except:
                    continue

# Criar DataFrame dos PDFs
df_pdfs = pd.DataFrame(dados_pdfs, columns=["Código Produto", "Quantidade PDF", "NF-e", "Arquivo"])

# Marcar quanto já foi alocado
df_pdfs["usado"] = 0

# -------------------------
# 3. Alocação respeitando limite da base
# -------------------------
resultados = []

for idx, base_row in base_df.iterrows():
    codigo = base_row["Código Produto"]
    limite = base_row["Quantidade"]

    # Selecionar PDFs disponíveis para esse código
    pdf_rows = df_pdfs[df_pdfs["Código Produto"] == codigo]

    alocado = 0
    nfs_usadas = set()

    for i, pdf_row in pdf_rows.iterrows():
        disponivel = pdf_row["Quantidade PDF"] - pdf_row["usado"]
        if disponivel <= 0:
            continue

        falta = limite - alocado
        usar = min(falta, disponivel)

        if usar > 0:
            alocado += usar
            df_pdfs.at[i, "usado"] += usar
            nfs_usadas.add(pdf_row["NF-e"])

        if alocado == limite:
            break

    # Determinar status
    status = "OK" if alocado == limite else "FALTANDO"

    resultados.append([
        codigo,
        limite,
        alocado,
        " - ".join(sorted(nfs_usadas)) if nfs_usadas else "NF_NAO_ENCONTRADA",
        status
    ])

# -------------------------
# 4. Relatório final
# -------------------------
relatorio_final = pd.DataFrame(resultados, columns=[
    "Código Produto",
    "Quantidade Base",
    "Quantidade PDF",
    "NF-e",
    "STATUS"
])

# Exportar relatório
relatorio_final.to_excel(saida_relatorio, index=False)

print("✅ Relatório gerado em:", saida_relatorio)
