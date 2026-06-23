import package.init_project
from colorama import Fore
import os, sys
sys.path.append(os.getcwd())

from package.source_analizator import check_source_folder, source_file_analizator
from package.fns import excel_formater
from package.sqlite import get_orders_decisions, add_orders_decisions, add_decisions_file_names, show_decision, add_decisions_rates, get_decisions_files


while True:

    #try:
    if True:
        n = 60
        print(Fore.BLUE + '-'*n + Fore.RESET)

        print(Fore.WHITE + '0' + Fore.BLUE + ' - анализировать ведомость подтверждения факта сдачи' + Fore.RESET)
        print(Fore.WHITE + '1' + Fore.BLUE + ' - подготовить СЗ на актирование' + Fore.RESET)
        print(Fore.WHITE + '2' + Fore.BLUE + ' - подтвердить отправку СЗ на актирование' + Fore.RESET)

        print(Fore.BLUE + '-'*n + Fore.RESET)

        print(Fore.WHITE + '3' + Fore.BLUE + ' - посмотреть как сопоставлены в БД заказы и решения ЭС' + Fore.RESET)
        print(Fore.WHITE + '4' + Fore.BLUE + ' - посмотреть как сопоставлены в БД решения ЭС и файлы' + Fore.RESET)        
        print(Fore.WHITE + '5' + Fore.BLUE + ' - посмотреть как сопоставлены в БД решения ЭС и ставки сдачи' + Fore.RESET)
        
        print(Fore.BLUE + '-'*n + Fore.RESET)        
                
        print(Fore.WHITE + '6' + Fore.BLUE + ' - посмотреть файл с решением ЭС' + Fore.RESET)        
        
        print(Fore.BLUE + '-'*n + Fore.RESET)        
        
        print(Fore.WHITE + '7' + Fore.BLUE + ' - загрузить в БД сопоставление заказов и решений ЭС' + Fore.RESET)
        print(Fore.WHITE + '8' + Fore.BLUE + ' - загрузить в БД сопоставление решений ЭС и файлов' + Fore.RESET)        
        print(Fore.WHITE + '9' + Fore.BLUE + ' - загрузить в БД сопоставление решений ЭС и ставок сдачи' + Fore.RESET)    
        
        print(Fore.BLUE + '-'*n + Fore.RESET)  

        print(Fore.MAGENTA + "Ваш выбор: " + Fore.RESET, end='')
        
        choise = input()

        if choise == '0':
            print(Fore.YELLOW + 'Анализируем ведомость подтверждения факта сдачи...' + Fore.RESET)
            
            check_source_folder_res = check_source_folder()
            if check_source_folder_res[0]:
                source_file_name = check_source_folder_res[1]
                print(Fore.GREEN+f'В папке Исходник находится единственный файл "{source_file_name}" и он с расширением .xlsx'+Fore.RESET)
            else:
                os.startfile(os.path.join(os.getcwd(), 'Исходник'))
                print(Fore.RED+f'{check_source_folder_res[1]}\n'+Fore.RESET)
                continue
            
            if os.path.exists('~$1_Заказы с решениями ЭС.xlsx'):
                os.startfile(os.path.join(os.getcwd(), '1_Заказы с решениями ЭС.xlsx'))    
                print(Fore.RED+'Файл "1_Заказы с решениями ЭС.xlsx" должен быть закрыт\n'+Fore.RESET)
                continue

            if os.path.exists('~$2_Решения ЭС с файлами.xlsx'):
                os.startfile('2_Решения ЭС с файлами.xlsx')
                print(Fore.RED + 'Файл "2_Решения ЭС с файлами.xlsx" должен быть закрыт\n' + Fore.RESET)
                continue

            if os.path.exists('~$3_Решения ЭС с депо и ставками.xlsx'):
                os.startfile('3_Решения ЭС с депо и ставками.xlsx')
                print(Fore.RED + 'Файл "3_Решения ЭС с депо и ставками.xlsx" должен быть закрыт\n' + Fore.RESET)
                continue

            if os.path.exists('~$4_Возвращённые контейнеры.xlsx'):
                os.startfile('4_Возвращённые контейнеры.xlsx')
                print(Fore.RED + 'Файл "4_Возвращённые контейнеры.xlsx" должен быть закрыт\n' + Fore.RESET)
                continue
            
           
            source_file_analizator_res = source_file_analizator(source_file_name)
            if source_file_analizator_res[0]:
                os.startfile('1_Заказы с решениями ЭС.xlsx')
                os.startfile('2_Решения ЭС с файлами.xlsx')
                os.startfile('3_Решения ЭС с депо и ставками.xlsx')
                os.startfile('4_Возвращённые контейнеры.xlsx')
            else:
                print(Fore.RED+f'{source_file_analizator_res[1]}\n'+Fore.RESET)

            continue
            open_file_safe(os.path.join(os.getcwd(), 'Для накладных.xlsx')) 
            # os.startfile('Для накладных.xlsx')
            continue            


        elif choise == '1':
            pass
            
        elif choise == '2':
            pass
            
        elif choise == '3':
            print(Fore.YELLOW + 'Смотрим как сопоставлены заказы и решения ЭС...' + Fore.RESET)
            
            if os.path.exists('~$1_Заказы с решениями ЭС.xlsx'):
                os.startfile(os.path.join(os.getcwd(), '1_Заказы с решениями ЭС.xlsx'))    
                print(Fore.RED+'Файл "1_Заказы с решениями ЭС.xlsx" должен быть закрыт\n'+Fore.RESET)
                continue
            
            orders_decisions_res = get_orders_decisions()

            if orders_decisions_res[0]:
                print(Fore.GREEN + f'Открываем "{orders_decisions_res[1]}"' + Fore.RESET)
            else:
                print(Fore.RED + orders_decisions_res[1] + Fore.RESET)
            continue


            
        elif choise == '4':
            print(Fore.YELLOW + 'Смотрим как сопопставлены решения ЭС и файлы...' + Fore.RESET)

            if os.path.exists('~$2_Решения ЭС с файлами.xlsx'):
                os.startfile(os.path.join(os.getcwd(), '2_Решения ЭС с файлами.xlsx'))    
                print(Fore.RED+'Файл "2_Решения ЭС с файлами.xlsx" должен быть закрыт\n'+Fore.RESET)
                continue
            
            get_decisions_files_res = get_decisions_files()

            if get_decisions_files_res[0]:
                print(Fore.GREEN + f'Открываем "{get_decisions_files_res[1]}"' + Fore.RESET)
            else:
                print(Fore.RED + get_decisions_files_res[1] + Fore.RESET)
            continue

            
        elif choise == '5':
            print(Fore.YELLOW + 'Смотрим как сопставлены решения ЭС и ставки сдачи...' + Fore.RESET)
            open_file_safe(os.path.join(os.getcwd(), 'Номенклатура.xlsx'))             
            # os.startfile('Номенклатура.xlsx')

        elif choise == '6':
            print(Fore.YELLOW + 'Смотрим решение ЭС...' + Fore.RESET)
            show_decision_res = show_decision()

            if show_decision_res[0]:
                print(Fore.GREEN + f'Открываем "{show_decision_res[1]}"' + Fore.RESET)
            else:
                print(Fore.RED + show_decision_res[1] + Fore.RESET)
            continue

        elif choise == '7':
            print(Fore.YELLOW + 'Загружаем в БД сопоставление решений ЭС и файлов...' + Fore.RESET)
            add_orders_decisions_res = add_orders_decisions()
            
            if add_orders_decisions_res[0]:
                print(Fore.GREEN + add_orders_decisions_res[1] + Fore.RESET)
            else:
                print(Fore.RED + add_orders_decisions_res[1] + Fore.RESET)
            continue

        elif choise == '8':
            print(Fore.YELLOW + 'Загружаем в БД сопоставление решений ЭС и файлов...' + Fore.RESET)
            add_decisions_file_names_res = add_decisions_file_names()

            if add_decisions_file_names_res[0]:
                print(Fore.GREEN + add_decisions_file_names_res[1] + Fore.RESET)
            else:
                print(Fore.RED + add_decisions_file_names_res[1] + Fore.RESET)
            continue
        
        elif choise == '9':
            print(Fore.YELLOW + 'Загружаем в БД сопоставление решений ЭС и ставок сдачи...' + Fore.RESET)
            add_decisions_rates_res = add_decisions_rates()

            if add_decisions_rates_res[0]:
                print(Fore.GREEN + add_decisions_rates_res[1] + Fore.RESET)
            else:
                print(Fore.RED + add_decisions_rates_res[1] + Fore.RESET)
            continue                                         
        

    #except Exception as e:
    #    print(Fore.RED, str(e), Fore.RESET)
