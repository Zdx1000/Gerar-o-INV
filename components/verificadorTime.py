from time import time

'''TimerFuncions'''

def TimerExecution(timer):
    '''Função para calcular tempo de operação de funções'''
    def funcao_executador():
        '''Executor do timeFunc'''
        incial_min = time() # Horario de incio
        timer()
        final_min = time() # Horario de fim
        print(f"Duração - {final_min - incial_min:.02f} Segundos!") # Deixar em casa Decimal
    return funcao_executador