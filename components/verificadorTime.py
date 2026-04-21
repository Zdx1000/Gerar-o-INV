from time import time

def TimerExecution(timer):
    '''Função para calcular tempo de operação de funções'''
    def funcao_executador():
        '''Executor do timeFunc'''
        incial_min = time() # Horario de incio
        timer()
        final_min = time() # Horario de fim
        print(f"Duração - {incial_min - final_min} Segundos!")
    return funcao_executador