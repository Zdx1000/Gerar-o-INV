from components.ImportarXlsx import ImportarXlsx
from components.config import DIRETORIO
from components.verificadorTime import TimerExecution

@TimerExecution
def chamar_funcao():
    restante_de_contagem = ImportarXlsx(Diretorios=DIRETORIO
                                        ).importar_Excel(Inicial_name="Descri",
                                                        Colunas=["Código"],
                                                        Pular_linha=1,
                                                        Mult_xlsx=True)
    
    inventario = ImportarXlsx(Diretorios=DIRETORIO
                                        ).importar_Excel(Inicial_name="Invent",
                                                        Colunas=["Endereço", "Item", "Descrição", "Qtde"],
                                                        Pular_linha=0,
                                                        Mult_xlsx=False)

    fila_contagens = ImportarXlsx(Diretorios=DIRETORIO
                                        ).importar_Excel(Inicial_name="Fila_",
                                                        Colunas=["Item", "Prioridade"],
                                                        Pular_linha=0,
                                                        Mult_xlsx=False)
    
    config = ImportarXlsx(Diretorios=DIRETORIO
                                        ).importar_Excel(Inicial_name="Retirar",
                                                        Colunas=["Endereço_retirar"],
                                                        Pular_linha=0,
                                                        Mult_xlsx=False)
    
    enderecos_separacao = ImportarXlsx(Diretorios=DIRETORIO
                                        ).importar_Excel(Inicial_name="Endere",
                                                        Colunas=["Item", "End."],
                                                        Pular_linha=0,
                                                        Mult_xlsx=False)

    for x in [restante_de_contagem, fila_contagens, inventario, 
              config, enderecos_separacao]:
        print(f"\n\n {x.__class__}",x.head(n=2), "\n\n")

chamar_funcao()