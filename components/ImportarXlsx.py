import pandas as pd
import os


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


# ExportarXlsx(Export="Sincronismo").exportar_arquivo(config={"":""})