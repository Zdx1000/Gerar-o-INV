import pandas as pd
import os

def remover_colunas_vazias(df):
    '''Remover valores fora dos filtrados'''
    return df.dropna(axis=1, how='all').loc[:, (df != '').any(axis=0)]

def formatar_planilha(worksheet, tab_color: str = "d3d3d3"):
    '''Formatação dos sheets do projeto export excel'''
    from openpyxl.styles import PatternFill, Border, Side, Alignment, Font
    from openpyxl.utils import get_column_letter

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

class ImportarXlsx():
    def __init__(self, Diretorios: str = None) -> None:
        '''Importação de arquivos xlsx'''
        self.Diretorios = Diretorios


    def importar_excel(self, Inicial_name: str, Colunas: list = None,
                    Pular_linha: int = 0, Mult_xlsx: bool = False) -> pd.DataFrame | None:
        '''Função para importar todos xlsx Descrição_Restante_de_Contagem_por_Item.xlsx'''
        list_Restante_de_Contagem = []
        for arquivos in os.listdir(self.Diretorios):
            if arquivos.startswith(Inicial_name) and (arquivos.endswith(".xlsx")):
                excel_compilado = os.path.join(self.Diretorios, arquivos)
                dataFrame = pd.read_excel(excel_compilado, header=Pular_linha, usecols=Colunas)
                
                list_Restante_de_Contagem.append(dataFrame)
        if list_Restante_de_Contagem:
            if Mult_xlsx:
                dataFrame = pd.concat(list_Restante_de_Contagem, ignore_index=True)
            return dataFrame

        dataFrame = pd.DataFrame()
        return dataFrame
    
    
class ExportarXlsx():
    def __init__(self, Export: str = None) -> None:
        '''Exportação de arquivos xlsx com openpyxl'''
        self.Export = Export

    def exportar_arquivo(self, dataFrames: dict) -> None:
        '''Exportar no modulo Dict com openpy'''
        from datetime import datetime
        data_hoje = datetime.now()

        with pd.ExcelWriter(rf'{self.Export}\Modulos {data_hoje.date()}.xlsx',
                            engine="openpyxl") as writer:
            for nome_planilha, df in dataFrames.items():
                df.to_excel(writer, sheet_name=nome_planilha, index=False)

            workbook = writer.book
            for sheet_name, _ in dataFrames.items():
                worksheet = workbook[sheet_name]
                formatar_planilha(worksheet)

class ModificXlsx():
    def __init__(self):
        pass

    def modificar_arquivos(self) -> pd.DataFrame:
        fila_prioridade["Item"] = fila_prioridade["Item"].astype(int)
        d_restante["Código"] = d_restante["Código"].astype(int)


        primeira_parte = pd.merge(d_restante, fila_prioridade, left_on="Código", right_on="Item", how="left")
        primeira_parte = primeira_parte[primeira_parte["Prioridade"].isnull()]

        inv_end["Item"] = inv_end["Item"].astype(str)
        primeira_parte["Código"] = primeira_parte["Código"].astype(str)


        segunda_parte = pd.merge(inv_end, primeira_parte, left_on="Item", right_on="Código", how="right")
        segunda_parte["MODS"] = segunda_parte["Endereço"].str[0]
        segunda_parte["Item"] = segunda_parte["Item_x"]

        list_segunda = ["Item", "MODS", "Endereço", "Descrição", "Qtde"]
        segunda_parte = segunda_parte[list_segunda]
        segunda_parte = segunda_parte[segunda_parte["MODS"] != "W"]


        retirar = pd.DataFrame()
        terceiro_parte = pd.merge(segunda_parte, retirar, left_on="Endereço", right_on="Endereço_retirar", how="left")
        terceiro_parte = terceiro_parte[terceiro_parte["Endereço_retirar"].isnull()]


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


        di3_filter = quarta_parte[quarta_parte['Modulos'].str.fullmatch(r'[EIJLK]+', na=False)]
        SVF = quarta_parte[quarta_parte['Modulos'].str.fullmatch(r'[SVF]+', na=False)]
        endereco_vazio = quarta_parte[quarta_parte['Endereço'].isna() | (quarta_parte['Endereço'] == '')]
        endereco_especifico = quarta_parte[quarta_parte['Endereço'].str.startswith(('A023', 'A024', 'B024'), na=False)]
        laje52 = quarta_parte[quarta_parte['Endereço'].str.startswith(('B046', 'B047', 'B048', 'B049'), na=False)]
        modulo_sem = quarta_parte[~quarta_parte['Modulos'].str.contains(r'[EIJLK]', na=False)]
        end1 = quarta_parte[quarta_parte['Total'] == 1]
        end2 = quarta_parte[quarta_parte['Total'] == 2]


        di3_filter = remover_colunas_vazias(di3_filter)
        SVF = remover_colunas_vazias(SVF)
        endereco_vazio = remover_colunas_vazias(endereco_vazio)
        endereco_especifico = remover_colunas_vazias(endereco_especifico)
        laje52 = remover_colunas_vazias(laje52)
        modulo_sem = remover_colunas_vazias(modulo_sem)
        end1 = remover_colunas_vazias(end1)
        end2 = remover_colunas_vazias(end2)

        return terceiro_parte, quarta_parte, di3_filter, SVF, endereco_vazio, endereco_especifico, laje52, modulo_sem, end1, end2