from datetime import datetime
import openpyxl
import pandas as pd
from openpyxl.utils import get_column_letter
from openpyxl.styles import PatternFill, Border, Side, Alignment, Font
import threading
import tkinter as tk
from tkinter import ttk
import time

def remover_colunas_vazias(df):
    return df.dropna(axis=1, how='all').loc[:, (df != '').any(axis=0)]


def formatar_planilha(worksheet, tab_color):
    header_fill = PatternFill(start_color="D3D3D3", end_color="D3D3D3", fill_type="solid")
    for row in worksheet.iter_rows():
        for cell in row:
            cell.alignment = Alignment(horizontal='center', vertical='center')  # Centralizando
            cell.border = Border(
                left=Side(style='thin'),
                right=Side(style='thin'),
                top=Side(style='thin'),
                bottom=Side(style='thin')
            )
            if cell.row == 1:
                cell.fill = header_fill
                cell.font = Font(bold=True)

    for column in worksheet.columns:
        max_length = 0
        column_letter = get_column_letter(column[0].column)
        for cell in column:
            try:
                if len(str(cell.value)) > max_length:
                    max_length = len(cell.value)
            except:
                pass
        adjusted_width = (max_length + 2)
        worksheet.column_dimensions[column_letter].width = adjusted_width

    worksheet.sheet_properties.tabColor = tab_color

def mostrar_erro(mensagem):
    erro_window = tk.Toplevel(root)
    erro_window.title("Erro")
    erro_window.geometry("400x200")
    erro_window.config(bg="#e74c3c")

    label = tk.Label(erro_window, text="Ocorreu um erro durante o processo:", font=("Helvetica", 14), bg="#e74c3c",
                     fg="white")
    label.pack(pady=10)

    erro_label = tk.Label(erro_window, text=mensagem, font=("Helvetica", 12), bg="#e74c3c", fg="white", wraplength=350)
    erro_label.pack(pady=10)

    fechar_button = tk.Button(erro_window, text="Fechar", command=erro_window.destroy, font=("Helvetica", 12),
                              bg="#c0392b", fg="white")
    fechar_button.pack(pady=10)


def gerar_arquivo():
    try:
        iniciar_button.config(text="Gerando...", state="disabled")
        progress_bar["value"] = 0
        root.update_idletasks()

        etapas = [
            "Carregando Inventário de Endereços...",
            "Carregando Descrição Restante de Contagem (Parte 1)...",
            "Carregando Descrição Restante de Contagem (Parte 2)...",
            "Concatenando as Partes Restantes...",
            "Carregando Fila de Trabalho por Item...",
            "Processando Primeira Parte...",
            "Processando Segunda Parte...",
            "Processando Terceira Parte...",
            "Criando Tabela Dinamica...",
            "Aplicando Filtros...",
            "Removendo Colunas Vazias...",
            "Formatando Planilhas...",
            "Salvando Arquivo Excel..."
        ]

        total_steps = 100
        step_percent = total_steps // len(etapas)

        def update_progress(step, text):
            progress = step_percent * step
            progress_bar["value"] = progress
            status_label.config(text=f"{text} ({progress}%)")
            root.update_idletasks()
            time.sleep(0.1)

        update_progress(1, etapas[0])
        inv_end = pd.read_excel(
            r"\\fs010J\grpctlest$\00° Indicadores setor Controle de Estoque 2023\16° INVENTÁRIO DO SICRONISMO\Alimentação\Inventário_Endereços.xlsx")
        list_end = ["Endereço", "Item", "Descrição", "Qtde"]
        inv_end = inv_end[list_end]

        update_progress(2, etapas[1])
        d_restante1 = pd.read_excel(
            r"\\fs010J\grpctlest$\00° Indicadores setor Controle de Estoque 2023\16° INVENTÁRIO DO SICRONISMO\Alimentação\Descrição_Restante_de_Contagem_por_Item1.xlsx",
            header=None)
        d_restante1.columns = d_restante1.iloc[1]
        d_restante1 = d_restante1.drop([0, 1])

        update_progress(3, etapas[2])
        d_restante2 = pd.read_excel(
            r"\\fs010J\grpctlest$\00° Indicadores setor Controle de Estoque 2023\16° INVENTÁRIO DO SICRONISMO\Alimentação\Descrição_Restante_de_Contagem_por_Item2.xlsx",
            header=None)
        d_restante2.columns = d_restante2.iloc[1]
        d_restante2 = d_restante2.drop([0, 1])

        update_progress(4, etapas[3])
        d_restante = pd.concat([d_restante1, d_restante2], axis=0, ignore_index=True)
        list_contagem = ["Código"]
        d_restante = d_restante[list_contagem]

        update_progress(5, etapas[4])
        fila_prioridade = pd.read_excel(
            r"\\fs010J\grpctlest$\00° Indicadores setor Controle de Estoque 2023\16° INVENTÁRIO DO SICRONISMO\Alimentação\Fila_de_Trabalho_por_Item.xlsx")
        list_prioridade = ["Item", "Prioridade"]
        fila_prioridade = fila_prioridade[list_prioridade]

        fila_prioridade["Item"] = fila_prioridade["Item"].astype(int)
        d_restante["Código"] = d_restante["Código"].astype(int)

        update_progress(6, etapas[5])
        primeira_parte = pd.merge(d_restante, fila_prioridade, left_on="Código", right_on="Item", how="left")
        primeira_parte = primeira_parte[primeira_parte["Prioridade"].isnull()]

        inv_end["Item"] = inv_end["Item"].astype(str)
        primeira_parte["Código"] = primeira_parte["Código"].astype(str)

        update_progress(7, etapas[6])
        segunda_parte = pd.merge(inv_end, primeira_parte, left_on="Item", right_on="Código", how="right")
        segunda_parte["MODS"] = segunda_parte["Endereço"].str[0]
        segunda_parte["Item"] = segunda_parte["Item_x"]

        list_segunda = ["Item", "MODS", "Endereço", "Descrição", "Qtde"]
        segunda_parte = segunda_parte[list_segunda]
        segunda_parte = segunda_parte[segunda_parte["MODS"] != "W"]

        update_progress(8, etapas[7])
        retirar = pd.read_excel(r"\\fs010J\grpctlest$\00° Indicadores setor Controle de Estoque 2023\16° INVENTÁRIO DO SICRONISMO\Config\Retirar.xlsx")
        terceiro_parte = pd.merge(segunda_parte, retirar, left_on="Endereço", right_on="Endereço_retirar", how="left")
        terceiro_parte = terceiro_parte[terceiro_parte["Endereço_retirar"].isnull()]

        update_progress(9, etapas[8])
        quarta_parte = terceiro_parte.pivot_table(index='Item', columns='MODS', values='Endereço',
                                                  aggfunc='count').reset_index()

        terceiro_parte = terceiro_parte.drop(columns=['Endereço_retirar'])

        quarta_parte['Total'] = quarta_parte.drop(columns=['Item']).sum(axis=1)

        for col in quarta_parte.columns:
            if col not in ['Item', 'Total']:
                quarta_parte[col] = quarta_parte[col].apply(lambda x: col if pd.notna(x) else '')

        quarta_parte['Modulos'] = quarta_parte.drop(columns=['Item', 'Total']).apply(
            lambda row: ''.join(filter(None, row)),
            axis=1
        )
        
        end_s = pd.read_excel(r"\\fs010J\grpctlest$\00° Indicadores setor Controle de Estoque 2023\16° INVENTÁRIO DO SICRONISMO\Alimentação\Endereços_de_Separação.xlsx")
        end_s["Endereço"] = end_s["End."]
        list_end_s = ["Item", "Endereço"]
        end_s = end_s[list_end_s]

        end_s["Item"] = end_s["Item"].astype(str)
        quarta_parte["Item"] = quarta_parte["Item"].astype(str)
        
        terceiro_parte_first = end_s.drop_duplicates(subset=['Item'], keep='first')

        quarta_parte = pd.merge(quarta_parte, terceiro_parte_first[['Item', 'Endereço']], on='Item', how='left')

        update_progress(10, etapas[9])
        di3_filter = quarta_parte[quarta_parte['Modulos'].str.fullmatch(r'[EIJLK]+', na=False)]
        SVF = quarta_parte[quarta_parte['Modulos'].str.fullmatch(r'[SVF]+', na=False)]
        endereco_vazio = quarta_parte[quarta_parte['Endereço'].isna() | (quarta_parte['Endereço'] == '')]
        endereco_especifico = quarta_parte[quarta_parte['Endereço'].str.startswith(('A023', 'A024', 'B024'), na=False)]
        laje52 = quarta_parte[quarta_parte['Endereço'].str.startswith(('B046', 'B047', 'B048', 'B049'), na=False)]
        modulo_sem = quarta_parte[~quarta_parte['Modulos'].str.contains(r'[EIJLK]', na=False)]
        end1 = quarta_parte[quarta_parte['Total'] == 1]
        end2 = quarta_parte[quarta_parte['Total'] == 2]

        update_progress(11, etapas[10])
        di3_filter = remover_colunas_vazias(di3_filter)
        SVF = remover_colunas_vazias(SVF)
        endereco_vazio = remover_colunas_vazias(endereco_vazio)
        endereco_especifico = remover_colunas_vazias(endereco_especifico)
        laje52 = remover_colunas_vazias(laje52)
        modulo_sem = remover_colunas_vazias(modulo_sem)
        end1 = remover_colunas_vazias(end1)
        end2 = remover_colunas_vazias(end2)

        data_atual = datetime.now()
        data_hoje = data_atual.date()

        update_progress(12, etapas[11])
        arquivo_base = rf"\\fs010J\grpctlest$\00° Indicadores setor Controle de Estoque 2023\16° INVENTÁRIO DO SICRONISMO\Sicronismo\MODULOS {data_hoje}.xlsx"
        with pd.ExcelWriter(arquivo_base, engine="openpyxl") as writer:
            terceiro_parte.to_excel(writer, sheet_name="Princial", index=False)
            quarta_parte.to_excel(writer, sheet_name="Modulos", index=False)
            di3_filter.to_excel(writer, sheet_name="DI3", index=False)
            laje52.to_excel(writer, sheet_name="LAJE52", index=False)
            endereco_especifico.to_excel(writer, sheet_name="A023-24", index=False)
            modulo_sem.to_excel(writer, sheet_name="3ND+Central", index=False)
            end1.to_excel(writer, sheet_name="1-END", index=False)
            end2.to_excel(writer, sheet_name="2-END", index=False)
            endereco_vazio.to_excel(writer, sheet_name="S-AP", index=False)
            SVF.to_excel(writer, sheet_name="S-V-F", index=False)

            workbook = writer.book
            planilhas_cores = {
                "Princial": "d3d3d3",
                "Modulos": "d3d3d3",
                "DI3": "d3d3d3",
                "LAJE52": "d3d3d3",
                "A023-24": "d3d3d3",
                "3ND+Central": "d3d3d3",
                "1-END": "d3d3d3",
                "2-END": "d3d3d3",
                "S-AP": "d3d3d3",
                "S-V-F": "d3d3d3"
            }

            for sheet_name, color in planilhas_cores.items():
                worksheet = workbook[sheet_name]
                formatar_planilha(worksheet, color)

        progress_bar["value"] = 100
        status_label.config(text="Concluído (100%)")
        iniciar_button.config(text="Fechar", state="normal", command=root.destroy)
        root.update_idletasks()

        workbook.save(arquivo_base)

    except Exception as e:
        mostrar_erro(str(e))
        iniciar_button.config(text="Tentar Novamente", state="normal")


def iniciar_processamento():
    threading.Thread(target=gerar_arquivo).start()


root = tk.Tk()
root.title("Geração de Arquivo")
root.geometry("450x250")
root.config(bg="#2c3e50")
root.resizable(False, False)


title_label = tk.Label(root, text="Processo de Geração de Arquivo", font=("Helvetica", 16, "bold"), fg="white",
                       bg="#2c3e50")
title_label.pack(pady=10)

progress_bar = ttk.Progressbar(root, orient="horizontal", length=400, mode="determinate")
progress_bar.pack(pady=20)

status_label = tk.Label(root, text="Clique em 'Iniciar' para gerar o arquivo.", font=("Helvetica", 12), fg="white",
                        bg="#2c3e50")
status_label.pack(pady=10)

iniciar_button = tk.Button(root, text="Iniciar", font=("Helvetica", 12), bg="#2980b9", fg="white",
                           command=iniciar_processamento)
iniciar_button.pack(pady=20)

root.mainloop()
