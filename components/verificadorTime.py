from time import time

'''TimerFuncions'''

def TimerExecution(timer, nome_func: str = None):
    '''Função para calcular tempo de operação de funções'''
    def funcao_executador():
        '''Executor do timeFunc'''
        incial_min = time() # Horario de incio
        timer()
        final_min = time() # Horario de fim
        nome = nome_func if nome_func else getattr(timer, "__name__", "função_desconhecida")
        
        print(f"Duração da função {nome} -> {final_min - incial_min:.02f} Segundos! ") # Deixar em casa Decimal
    return funcao_executador