import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog
import os
import unicodedata
import re
from openpyxl.utils import get_column_letter
from openpyxl.styles import numbers

# ===== Funções auxiliares =====
def remover_acentos(txt):
    return ''.join(
        c for c in unicodedata.normalize('NFD', txt)
        if unicodedata.category(c) != 'Mn'
    )

def selecionar_arquivos():
    arquivos = filedialog.askopenfilenames(
        title="Selecione os arquivos Excel (2 arquivos por turma)",
        filetypes=[("Arquivos Excel", "*.xlsx *.xls")]
    )
    if not arquivos:
        messagebox.showerror("Erro", "Você deve selecionar pelo menos 2 arquivos.")
        return None
    return list(arquivos)

def encontrar_coluna_por_palavras(chaves, colunas):
    for i, col in enumerate(colunas):
        if all(palavra in col for palavra in chaves):
            return i
    return None

def detectar_header_e_carregar(caminho, nome_aba="Gabarito do aluno", max_header=20):
    for header_row in range(max_header):
        try:
            df = pd.read_excel(caminho, sheet_name=nome_aba, header=header_row)
        except Exception:
            continue
        colunas_originais = df.columns.astype(str).tolist()
        colunas = [remover_acentos(c.strip().upper().replace(" ", "")) for c in colunas_originais]

        idx_nome = encontrar_coluna_por_palavras(["NOME"], colunas)
        idx_porcentagem = encontrar_coluna_por_palavras(["PORCENTAGEM", "ACERTO"], colunas)

        if idx_nome is not None and idx_porcentagem is not None:
            df = df.iloc[:, [idx_nome, idx_porcentagem]]
            df.columns = ["NOME", "PORCENTAGEM DE ACERTO"]
            df = df.dropna(subset=["NOME"])
            df = df.drop_duplicates(subset=["NOME"])
            return df
    raise ValueError(f"Não foi possível encontrar as colunas 'NOME' e 'Porcentagem de Acerto' na aba '{nome_aba}' do arquivo:\n{caminho}")

def calcular_pontos(media):
    if pd.isna(media):
        return 0
    if media >= 1.0:
        return 500
    elif media >= 0.9:
        return 400
    elif media >= 0.8:
        return 300
    elif media >= 0.7:
        return 200
    elif media >= 0.6:
        return 100
    else:
        return 0

def extrair_turma_do_nome(nome):
    """Tenta extrair turma do nome do aluno (ex: 'Maria 9A')"""
    nome_limpo = remover_acentos(str(nome)).upper()
    match = re.search(r'\b\d{1,2}[A-Z]\b', nome_limpo)
    if match:
        return match.group(0)
    return "SEM_TURMA"

def identificar_disciplina(caminho):
    """Tenta identificar a disciplina pelo nome do arquivo"""
    nome = remover_acentos(os.path.basename(caminho)).lower()
    if any(palavra in nome for palavra in ["mat", "matematica", "math"]):
        return "MAT"
    elif any(palavra in nome for palavra in ["por", "portugues", "lingua"]):
        return "PORT"
    else:
        return "DESCONHECIDA"

# ===== Função principal =====
def processar():
    botao.config(state=tk.DISABLED)
    try:
        arquivos = selecionar_arquivos()
        if not arquivos:
            return

        qtd_turmas = simpledialog.askinteger("Turmas", "Quantas turmas deseja processar? (cada turma tem 2 arquivos)")
        if not qtd_turmas or qtd_turmas * 2 != len(arquivos):
            messagebox.showerror("Erro", "A quantidade de arquivos selecionados não corresponde a 2 arquivos por turma.")
            return

        nome_aba = "Gabarito do aluno"
        lista_todas_turmas = []

        for i in range(qtd_turmas):
            arq1, arq2 = arquivos[i*2], arquivos[i*2+1]

            df1 = detectar_header_e_carregar(arq1, nome_aba)
            df2 = detectar_header_e_carregar(arq2, nome_aba)

            disc1 = identificar_disciplina(arq1)
            disc2 = identificar_disciplina(arq2)

            # Renomeia as colunas conforme a disciplina detectada
            df1.rename(columns={"PORCENTAGEM DE ACERTO": f"PORCENTAGEM {disc1}"}, inplace=True)
            df2.rename(columns={"PORCENTAGEM DE ACERTO": f"PORCENTAGEM {disc2}"}, inplace=True)

            df1 = df1.drop_duplicates(subset=["NOME"])
            df2 = df2.drop_duplicates(subset=["NOME"])

            df_merged = pd.merge(df1, df2, on="NOME", how='outer')

            # --- Normalizar e limpar coluna NOME (versão segura) ---
            if "NOME" in df_merged.columns:
                df_merged["NOME"] = df_merged["NOME"].astype(str).fillna("").str.strip()
                df_merged = df_merged[~df_merged["NOME"].str.startswith("------", na=False)]
                df_merged = df_merged[
                    df_merged["NOME"].apply(lambda x: bool(re.search(r"[A-Za-zÀ-ÿ]", x)))
                ]
                df_merged = df_merged.drop_duplicates(subset=["NOME"]).reset_index(drop=True)
            else:
                raise ValueError("Coluna 'NOME' não encontrada após o merge.")

            for col in df_merged.columns:
                if "PORCENTAGEM" in col:
                    df_merged[col] = pd.to_numeric(df_merged[col], errors='coerce')

            def definir_status(row):
                p_cols = [c for c in df_merged.columns if "PORCENTAGEM" in c]
                feitos = [not pd.isna(row[c]) for c in p_cols]
                if all(not f for f in feitos):
                    return "Não fez nenhuma prova"
                elif any(f for f in feitos) and not all(f for f in feitos):
                    return "Fez apenas uma prova"
                else:
                    return "Fez as duas provas"

            df_merged["STATUS"] = df_merged.apply(definir_status, axis=1)
            df_merged["MÉDIA DE ACERTO (%)"] = df_merged[
                [c for c in df_merged.columns if "PORCENTAGEM" in c]
            ].mean(axis=1)

            df_merged["PONTOS"] = df_merged.apply(
                lambda row: calcular_pontos(row["MÉDIA DE ACERTO (%)"]) if row["STATUS"] != "Não fez nenhuma prova" else 0,
                axis=1
            )

            df_merged["TURMA"] = df_merged["NOME"].apply(extrair_turma_do_nome)

            colunas_ordenadas = ["NOME", "TURMA"] + \
                [c for c in df_merged.columns if "PORCENTAGEM" in c] + \
                ["MÉDIA DE ACERTO (%)", "PONTOS", "STATUS"]
            df_merged = df_merged[colunas_ordenadas]

            turma_nome = df_merged["TURMA"].unique()
            if len(turma_nome) == 1:
                titulo_turma = turma_nome[0]
            else:
                titulo_turma = f"TURMA{i+1}"

            separador = pd.DataFrame([["------ " + titulo_turma + " ------"] + [""] * (len(colunas_ordenadas) - 1)],
                                     columns=colunas_ordenadas)
            lista_todas_turmas.append(separador)
            lista_todas_turmas.append(df_merged)
            lista_todas_turmas.append(pd.DataFrame([[""] * len(colunas_ordenadas)], columns=colunas_ordenadas))

        df_final = pd.concat(lista_todas_turmas, ignore_index=True)

        caminho_base = os.path.dirname(arquivos[0])
        caminho_saida = os.path.join(caminho_base, "resultado_todas_turmas.xlsx")

        with pd.ExcelWriter(caminho_saida, engine="openpyxl") as writer:
            df_final.to_excel(writer, sheet_name="TODAS_TURMAS", index=False)

            ws = writer.sheets["TODAS_TURMAS"]
            for i, col in enumerate(df_final.columns, 1):
                col_letter = get_column_letter(i)
                ws.column_dimensions[col_letter].width = 42

                if "PORCENTAGEM" in col or "MÉDIA" in col:
                    for cell in ws[col_letter]:
                        if isinstance(cell.value, (int, float)):
                            cell.number_format = "0.00%"

        messagebox.showinfo("Sucesso", f"Arquivo único gerado com {qtd_turmas} turmas em uma aba:\n{caminho_saida}")

    except Exception as e:
        messagebox.showerror("Erro", f"Ocorreu um erro inesperado:\n{e}")
    finally:
        botao.config(state=tk.NORMAL)

# ===== Interface Tkinter =====
janela = tk.Tk()
janela.title("Média de Porcentagem de Acerto e Pontuação")
janela.geometry("600x250")

label = tk.Label(janela, text="Selecione quantos arquivos quiser (2 por turma) e gere o Excel final")
label.pack(pady=20)

botao = tk.Button(janela, text="Selecionar Arquivos e Processar", command=processar)
botao.pack(pady=10)

janela.mainloop()
