import package.init_project
import os, sys
sys.path.append(os.getcwd())

from colorama import Fore

from package.source_analizator import check_source_folder, source_file_analizator
from package.sqlite import get_orders_decisions, add_orders_decisions, add_decisions_file_names, show_decision, add_decisions_rates, get_decisions_files
from package.sqlite import get_decisions_depos_with_rates, add_internal_memo_to_archiv

from package.prepared_maker import internal_memo
from package.fns import show_menu

while True:

    #try:
    if True:
        choise = show_menu()
              
        if choise == '0':
            print(Fore.YELLOW + 'Анализируем ведомость подтверждения факта сдачи...' + Fore.RESET)
            
            check_source_folder_res = check_source_folder()
            if check_source_folder_res[0]:
                source_file_name = check_source_folder_res[1]
                print(Fore.BLACK + f'В папке Исходник находится единственный файл "{source_file_name}" и он с расширением .xlsx' + Fore.RESET)
            else:
                os.startfile(os.path.join(os.getcwd(), 'Исходник'))
                print(Fore.RED+f'{check_source_folder_res[1]}\n'+Fore.RESET)
                continue
            
            continue_flag = False
            if os.path.exists('~$1_Заказы с решениями ЭС.xlsx'):
                os.startfile(os.path.join(os.getcwd(), '1_Заказы с решениями ЭС.xlsx'))    
                print(Fore.RED+'Файл "1_Заказы с решениями ЭС.xlsx" должен быть закрыт'+Fore.RESET)
                continue_flag = True

            if os.path.exists('~$2_Решения ЭС с файлами.xlsx'):
                os.startfile('2_Решения ЭС с файлами.xlsx')
                print(Fore.RED + 'Файл "2_Решения ЭС с файлами.xlsx" должен быть закрыт' + Fore.RESET)
                continue_flag = True

            if os.path.exists('~$3_Решения ЭС с депо и ставками.xlsx'):
                os.startfile('3_Решения ЭС с депо и ставками.xlsx')
                print(Fore.RED + 'Файл "3_Решения ЭС с депо и ставками.xlsx" должен быть закрыт' + Fore.RESET)
                continue_flag = True

            if os.path.exists('~$4_Возвращённые контейнеры.xlsx'):
                os.startfile('4_Возвращённые контейнеры.xlsx')
                print(Fore.RED + 'Файл "4_Возвращённые контейнеры.xlsx" должен быть закрыт' + Fore.RESET)
                continue_flag = True

            if continue_flag:
                continue
            
           
            source_file_analizator_res = source_file_analizator(source_file_name)
            if source_file_analizator_res[0]:
                for file in ['1_Заказы с решениями ЭС.xlsx', '2_Решения ЭС с файлами.xlsx', '3_Решения ЭС с депо и ставками.xlsx', '4_Возвращённые контейнеры.xlsx']:
                    os.startfile(file)
                    print(Fore.GREEN + f"Открыли на рабочем столе {file}" + Fore.RESET)
            else:
                print(Fore.RED+f'{source_file_analizator_res[1]}\n'+Fore.RESET)

            continue
    


        elif choise == '1':
            print(Fore.YELLOW + 'Подготавливаем СЗ на актирование...' + Fore.RESET)
            
            internal_memo_res = internal_memo()

            if internal_memo_res[0]:
                print(Fore.GREEN + f'Создана служебная записка на актирование "{internal_memo_res[1]}"' + Fore.RESET)
                os.startfile(os.path.join('Подготовленные_СЗ', internal_memo_res[1]))
            else:
                print(Fore.RED + internal_memo_res[1] + Fore.RESET)
            continue            

            
        elif choise == '2':
            add_internal_memo_to_archiv_res = add_internal_memo_to_archiv()
            if add_internal_memo_to_archiv_res[0]:
                print(Fore.GREEN + f'Служебная записка на актирование "{add_internal_memo_to_archiv_res[1]}" добавлена в архив' + Fore.RESET)
            else:
                print(Fore.RED + add_internal_memo_to_archiv_res[1] + Fore.RESET)
            continue            



            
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
                os.startfile(os.path.join(os.getcwd(), '2_Решения ЭС с файлами.xlsx')) 
                print(Fore.GREEN + f'Выгрузили решения ЭС с сопоставленными файлами в "Решения ЭС с файлами.xlsx"\n"' +
                      f'Решения ЭС с файлами.xlsx" открыт на рабочем столе' + Fore.RESET)
            else:
                print(Fore.RED + get_decisions_files_res[1] + Fore.RESET)
            continue

            
        elif choise == '5':
            print(Fore.YELLOW + 'Смотрим как сопоставлены решения ЭС и ставки сдачи...' + Fore.RESET)

            if os.path.exists('~$3_Решения ЭС с депо и ставками.xlsx'):
                os.startfile('3_Решения ЭС с депо и ставками.xlsx')
                print(Fore.RED + 'Файл "3_Решения ЭС с депо и ставками.xlsx" должен быть закрыт' + Fore.RESET)

            get_decisions_depos_with_rates_res = get_decisions_depos_with_rates()
        
            if get_decisions_depos_with_rates_res[0]:
                os.startfile(os.path.join(os.getcwd(), '3_Решения ЭС с депо и ставками.xlsx'))                 
                print(Fore.GREEN + f'Выгрузили решения ЭС с сопоставленными депо и ставками в "3_Решения ЭС с депо и ставками.xlsx"\n' +
                      f'"3_Решения ЭС с депо и ставками.xlsx" открыт на рабочем столе' + Fore.RESET)
            else:
                print(Fore.RED + get_decisions_depos_with_rates_res[1] + Fore.RESET)
            continue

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
                os.startfile('2_Решения ЭС с файлами.xlsx')
                print(Fore.YELLOW + 'Открыли на рабочем столе "2_Решения ЭС с файлами.xlsx"'+ Fore.RESET)    
            continue
        
        elif choise == '9':
            print(Fore.YELLOW + 'Загружаем в БД сопоставление решений ЭС и ставок сдачи...' + Fore.RESET)
            add_decisions_rates_res = add_decisions_rates()

            if add_decisions_rates_res[0]:
                print(Fore.GREEN + add_decisions_rates_res[1] + Fore.RESET)
            else:
                print(Fore.RED + add_decisions_rates_res[1] + Fore.RESET)
                os.startfile('3_Решения ЭС с депо и ставками.xlsx')
                print(Fore.YELLOW + 'Открыли на рабочем столе "3_Решения ЭС с депо и ставками.xlsx"'+ Fore.RESET)                  
            continue                                         
        

    #except Exception as e:
    #    print(Fore.RED, str(e), Fore.RESET)
