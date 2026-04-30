from components.ImportarXlsx import ImportarXlsx, ExportarXlsx, ModificXlsx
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
    
    config = ImportarXlsx(Diretorios="Config"
                                        ).importar_excel(Inicial_name="Config",
                                                        Colunas=["Endereço_retirar"],
                                                        Pular_linha=0,
                                                        Mult_xlsx=False)
    
    enderecos_separacao = ImportarXlsx(Diretorios=DIRETORIO
                                        ).importar_excel(Inicial_name="Endere",
                                                        Colunas=["Item", "End."],
                                                        Pular_linha=0,
                                                        Mult_xlsx=False)
    
    terceiro_parte, quarta_parte, di3_filter, SVF, endereco_vazio, endereco_especifico, laje52, modulo_sem, end1, end2 = ModificXlsx(
        restante_de_contagem=restante_de_contagem,
                 inventario=inventario,
                 fila_contagens=fila_contagens,
                 enderecos_separacao=enderecos_separacao,
                 config=config
                 ).modificar_arquivos()



    planilha_final = {
        NOMES_PLANILHAS[0]: terceiro_parte,
        NOMES_PLANILHAS[1]: quarta_parte,
        NOMES_PLANILHAS[2]: di3_filter,
        NOMES_PLANILHAS[3]: laje52,
        NOMES_PLANILHAS[4]: endereco_especifico,
        NOMES_PLANILHAS[5]: modulo_sem,
        NOMES_PLANILHAS[6]: end1,
        NOMES_PLANILHAS[7]: end2,
        NOMES_PLANILHAS[8]: endereco_vazio,
        NOMES_PLANILHAS[9]: SVF
    }

    caminho_exportado = ExportarXlsx(Export="Sincronismo").exportar_arquivo(dataFrames=planilha_final)
    return caminho_exportado

if __name__ == "__main__":
    chamar_funcao()
