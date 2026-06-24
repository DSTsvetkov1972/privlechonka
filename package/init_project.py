import os, sys
sys.path.append(os.getcwd())

from colorama import Fore, init, Style
from package.logo import logo_colored
from package.sqlite import db_creator

init()
print(Style.BRIGHT)
print(logo_colored)

if not os.path.exists('Исходник'):
    os.mkdir('Исходник')
    print(Fore.GREEN+'Создана папка "Исходник"'+Fore.RESET)

    
if not os.path.exists('Подготовленные_СЗ'):
    os.mkdir('Подготовленные_СЗ')
    print(Fore.GREEN+'Создана папка "Подготовленные_СЗ"'+Fore.RESET)
    

if not os.path.exists('Архив'):
    os.mkdir('Архив')
    print(Fore.GREEN+'Создана папка "Архив"'+Fore.RESET)


if not os.path.exists('Решения_ЭС'):
    os.mkdir('Решения_ЭС')
    print(Fore.GREEN+'Создана папка "Решения_ЭС"'+Fore.RESET)    


if not os.path.exists(os.path.join(os.getcwd(), 'app.db')):
    print(Fore.GREEN + 'Создана база данных приложения...' + Fore.RESET)
    
db_creator()
