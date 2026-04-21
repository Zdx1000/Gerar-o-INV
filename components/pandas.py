import pandas as pd
from verificadorTime import TimerExecution
from config import DIRETORIO
import os


for x in os.listdir(DIRETORIO):
    print(x)