from components.ImportarXlsx import ImportarXlsx
from components.config import DIRETORIO, NOMES_PLANILHAS
from components.verificadorTime import TimerExecution

@TimerExecution
def chamar_funcao():
    restante_de_contagem = ImportarXlsx(Diretorios=DIRETORIO
                                        ).importar_excel(Inicial_name="Descri",
                                                        Colunas=["Código"],
                                                        Pular_linha=1,
                                                        Mult_xlsx=True)
    
    inventario = ImportarXlsx(Diretorios=DIRETORIO
                                        ).importar_excel(Inicial_name="Invent",
                                                        Colunas=["Endereço", "Item", "Descrição", "Qtde"],
                                                        Pular_linha=0,
                                                        Mult_xlsx=False)

    fila_contagens = ImportarXlsx(Diretorios=DIRETORIO
                                        ).importar_excel(Inicial_name="Fila_",
                                                        Colunas=["Item", "Prioridade"],
                                                        Pular_linha=0,
                                                        Mult_xlsx=False)
    
    config = ImportarXlsx(Diretorios=DIRETORIO
                                        ).importar_excel(Inicial_name="Retirar",
                                                        Colunas=["Endereço_retirar"],
                                                        Pular_linha=0,
                                                        Mult_xlsx=False)
    
    enderecos_separacao = ImportarXlsx(Diretorios=DIRETORIO
                                        ).importar_excel(Inicial_name="Endere",
                                                        Colunas=["Item", "End."],
                                                        Pular_linha=0,
                                                        Mult_xlsx=False)

    for dic in NOMES_PLANILHAS:
        print(dic)

chamar_funcao()