import pandas as pd
import os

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
