import pandas as pd
from verificadorTime import TimerExecution
from config import DIRETORIO
import os


class ImportarXlsx():
    def __init__(self, Diretorios: str = DIRETORIO) -> None:
        self.Diretorios = Diretorios

    '''Função para importar todos xlsx Unitizadores.xlsx'''

    def importar_unitizadores(self):
        return None
    
    '''Função para importa sincronismo.xlsx'''
    def importar_sincronismo(self):
        return None
    
    '''Função para importar as configurações dos endereços'''
    def importar_config_enderecos(self):
        print('teste')
    


calcular = TimerExecution(ImportarXlsx().importar_config_enderecos)
calcular()
