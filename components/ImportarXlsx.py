import pandas as pd
import os

def remover_colunas_vazias(df):
    '''Remover valores fora dos filtrados'''
    return df.dropna(axis=1, how='all').loc[:, (df != '').any(axis=0)]

def converter_valor_xlsx(coluna):
    '''Converter valores de string para int ou float, tratando pontos e vírgulas'''
    if isinstance(coluna, str):
        coluna = coluna.replace(".", "").replace(",", ".")
        try:
            return int(coluna)
        except ValueError:
            try:
                return float(coluna)
            except ValueError:
                return None
    return coluna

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

    def exportar_arquivo(self, dataFrames: dict) -> str:
        '''Exportar no modulo Dict com openpy'''
        from datetime import datetime
        data_hoje = datetime.now()
        os.makedirs(self.Export, exist_ok=True)
        arquivo_exportado = os.path.join(self.Export, f"Modulos {data_hoje.date()}.xlsx")

        with pd.ExcelWriter(arquivo_exportado, engine="openpyxl") as writer:
            for nome_planilha, df in dataFrames.items():
                df.to_excel(writer, sheet_name=nome_planilha, index=False)

            workbook = writer.book
            for sheet_name, _ in dataFrames.items():
                worksheet = workbook[sheet_name]
                formatar_planilha(worksheet)

        return arquivo_exportado

class ModificXlsx():
    def __init__(self, restante_de_contagem: pd.DataFrame, inventario: pd.DataFrame, fila_contagens: pd.DataFrame,
                 enderecos_separacao: pd.DataFrame, config: pd.DataFrame) -> None:
        self.restante_de_contagem = restante_de_contagem
        self.inventario = inventario
        self.fila_contagens = fila_contagens
        self.enderecos_separacao = enderecos_separacao
        self.config = config

    def modificar_arquivos(self) -> pd.DataFrame:
        '''Modificação dos arquivos importados para o formato necessário para o projeto'''
        self.restante_de_contagem.rename(columns={"Código": "Item"}, inplace=True)

        self.restante_de_contagem["Item"] = self.restante_de_contagem["Item"].apply(converter_valor_xlsx)
        self.fila_contagens["Item"] = self.fila_contagens["Item"].apply(converter_valor_xlsx)
        self.inventario["Item"] = self.inventario["Item"].apply(converter_valor_xlsx)
        self.enderecos_separacao["Item"] = self.enderecos_separacao["Item"].apply(converter_valor_xlsx)


        primeira_parte = pd.merge(self.restante_de_contagem, self.fila_contagens, left_on="Item", right_on="Item", how="left")
        primeira_parte = primeira_parte[primeira_parte["Prioridade"].isnull()]


        segunda_parte = pd.merge(self.inventario, primeira_parte, left_on="Item", right_on="Item", how="right")
        segunda_parte["MODS"] = segunda_parte["Endereço"].str[0]

        segunda_parte = segunda_parte[["Item", "MODS", "Endereço", "Descrição", "Qtde"]]
        segunda_parte = segunda_parte[segunda_parte["MODS"] != "W"]


        terceiro_parte = pd.merge(segunda_parte, self.config, left_on="Endereço", right_on="Endereço_retirar", how="left")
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

        self.enderecos_separacao.rename(columns={"End.": "Endereço"}, inplace=True)

        terceiro_parte_first = self.enderecos_separacao.drop_duplicates(subset=['Item'], keep='first')

        quarta_parte = pd.merge(quarta_parte, terceiro_parte_first[['Item', 'Endereço']], on='Item', how='left').sort_values(by="Endereço", ascending=True)

        di3_filter = quarta_parte[quarta_parte['Modulos'].str.fullmatch(r'[EIJLK]+', na=False)]
        SVF = quarta_parte[quarta_parte['Modulos'].str.fullmatch(r'[SVF]+', na=False)]
        endereco_vazio = quarta_parte[quarta_parte['Endereço'].isna() | (quarta_parte['Endereço'] == '')]
        endereco_especifico = quarta_parte[quarta_parte['Endereço'].str.startswith(('A023', 'A024', 'B024'), na=False)]
        laje52 = quarta_parte[quarta_parte['Endereço'].str.startswith(('B046', 'B047', 'B048', 'B049'), na=False)]
        modulo_sem = quarta_parte[~quarta_parte['Modulos'].str.contains(r'[EIJLK]', na=False)]
        end1 = quarta_parte[quarta_parte['Total'] == 1]
        end2 = quarta_parte[quarta_parte['Total'] == 2]

        # Realizar procv dos endereços da Principal para os outros dataframes
        endereco_vazio = pd.merge(endereco_vazio, terceiro_parte[['Item', 'Endereço']], on='Item', how='left')
        SVF = pd.merge(SVF, terceiro_parte[['Item', 'Endereço']], on='Item', how='left')

        di3_filter = remover_colunas_vazias(di3_filter)
        SVF = remover_colunas_vazias(SVF)
        endereco_vazio = remover_colunas_vazias(endereco_vazio)
        endereco_especifico = remover_colunas_vazias(endereco_especifico)
        laje52 = remover_colunas_vazias(laje52)
        modulo_sem = remover_colunas_vazias(modulo_sem)
        end1 = remover_colunas_vazias(end1)
        end2 = remover_colunas_vazias(end2)

        return terceiro_parte, quarta_parte, di3_filter, SVF, endereco_vazio, endereco_especifico, laje52, modulo_sem, end1, end2
