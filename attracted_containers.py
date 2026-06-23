import package.init_project
from colorama import Fore
import os, sys
sys.path.append(os.getcwd())

from package.source_analizator import check_source_folder, source_file_analizator
from package.fns import excel_formater
from package.sqlite import get_orders_decisions, add_orders_decisions, add_decisions_file_names, show_decision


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
            
            if os.path.exists('~$Заказы с решениями ЭС.xlsx'):
                os.startfile(os.path.join(os.getcwd(), 'Заказы с решениями ЭС.xlsx'))    
                print(Fore.RED+'Файл "Заказы с решениями ЭС.xlsx" должен быть закрыт\n'+Fore.RESET)
                continue

            if os.path.exists('~$Решениям ЭС с файлами.xlsx'):
                os.startfile('РРешениям ЭС с файлами.xlsx')
                print(Fore.RED+'Файл "Решениям ЭС с файлами.xlsx" должен быть закрыт\n'+Fore.RESET)
                continue

            if os.path.exists('~$Депо с несопоставленными ставками сдачи.xlsx'):
                os.startfile('Депо с несопоставленными ставками сдачи.xlsx')
                print(Fore.RED+'Файл "Депо с несопоставленными ставками сдачи.xlsx" должен быть закрыт\n'+Fore.RESET)
                continue
            
           
            source_file_analizator_res = source_file_analizator(source_file_name)
            if source_file_analizator_res[0]:
                os.startfile('Заказы с решениями ЭС.xlsx')
                os.startfile('Решения ЭС с файлами.xlsx')
            else:
                print(Fore.RED+f'{source_file_analizator_res[1]}\n'+Fore.RESET)

            continue
            open_file_safe(os.path.join(os.getcwd(), 'Для накладных.xlsx')) 
            # os.startfile('Для накладных.xlsx')
            continue            


        elif choise == '1':
            print(Fore.YELLOW + 'Подготавливаем СЗ на актирование...' + Fore.RESET)
            invoices_maker_res = invoices_maker()
            if invoices_maker_res[0]:
                print(Fore.GREEN+f'{invoices_maker_res[1]}\n'+Fore.RESET)
            else:
                print(Fore.RED+f'{invoices_maker_res[1]}\n'+Fore.RESET)
            
        elif choise == '2':
            print(Fore.YELLOW + 'Подтверждаем отправку СЗ на актирование...' + Fore.RESET)

            source_file_names = list(os.walk(os.path.join(os.getcwd(), 'Исходник')))[0][2]

            if len(source_file_names)==1:
                source_file_name = source_file_names[0]

                source_file_path = os.path.join(os.getcwd(), 'Исходник', source_file_name)
                opened_source_file_path = os.path.join(os.getcwd(), 'Исходник', f'~${source_file_name}')

                if os.path.exists(opened_source_file_path):
                    open_file_safe(source_file_path)                     
                    # os.startfile(source_file_path)
                    print(Fore.RED+f'Файл "{source_file_name}" должен быть закрыт\n'+Fore.RESET)
                    continue
            elif len(source_file_names)>1:
                print(Fore.RED+f'Папка "Исходник" содержит несколько файлов: "{source_file_names}"\n'+Fore.RESET)
                continue
            else:
                print(Fore.RED+f'Папка "Исходник" не содержит файлов!\n'+Fore.RESET)
                continue

        
            if not os.path.exists('Для накладных.xlsx'):
                print(Fore.RED+'Файл "Номенклатура.xlsx" не существует\n'+Fore.RESET)
                continue
            if os.path.exists('~$Для накладных.xlsx'):
                open_file_safe(os.path.join(os.getcwd(), 'Для накладных.xlsx')) 
                # os.startfile('Для накладных.xlsx')
                print(Fore.RED+'Файл "Для накладных.xlsx" должен быть закрыт\n'+Fore.RESET)
                continue


            confirm_res = confirm()
            if confirm_res[0]:
                print(Fore.GREEN+f'{confirm_res[1]}\n'+Fore.RESET)
            else:
                print(Fore.RED+f'{confirm_res[1]}\n'+Fore.RESET)
            
        elif choise == '3':
            print(Fore.YELLOW + 'Смотрим как сопоставлены заказы и решения ЭС...' + Fore.RESET)
            
            if os.path.exists('~$Заказы с решениями ЭС.xlsx'):
                os.startfile(os.path.join(os.getcwd(), 'Заказы с решениями ЭС.xlsx'))    
                print(Fore.RED+'Файл "Заказы с решениями ЭС.xlsx" должен быть закрыт\n'+Fore.RESET)
                continue
            
            orders_decisions = get_orders_decisions()
            orders_decisions.to_excel('Заказы с решениями ЭС.xlsx', index=None)
            excel_formater('Заказы с решениями ЭС.xlsx', [20, 60])
            os.startfile(os.path.join(os.getcwd(), 'Заказы с решениями ЭС.xlsx')) 

            
        elif choise == '4':
            print(Fore.YELLOW + 'Смотрим как сопопставлены решения ЭС и файлы...' + Fore.RESET)
            open_file_safe(os.path.join(os.getcwd(), 'Номенклатура.xlsx'))             
            # os.startfile('Номенклатура.xlsx')

            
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

        elif choise == '8':
            print(Fore.YELLOW + 'Загружаем в БД сопоставление решений ЭС и файлов...' + Fore.RESET)
            add_decisions_file_names_res = add_decisions_file_names()

            if add_decisions_file_names_res[0]:
                print(Fore.GREEN + add_decisions_file_names_res[1] + Fore.RESET)
            else:
                print(Fore.RED + add_decisions_file_names_res[1] + Fore.RESET)
            continue
        
        elif choise == '9':
            print(Fore.YELLOW + 'Загружаем в БД сопоставление решений ЭС и ставок...' + Fore.RESET)

            all_goods_df = get_all_goods()

            if all_goods_df[0]:
                df_to_sqlite(all_goods_df[1], 'goods')
            else:
                print(Fore.RED+f'\n{all_goods_df[1]}\n'+Fore.RESET)     
        elif choise == '7':
            print(Fore.YELLOW + 'Загружаем в БД сопоставление решений ЭС и файлов...' + Fore.RESET)

            all_goods_df = get_all_goods()

            if all_goods_df[0]:
                df_to_sqlite(all_goods_df[1], 'goods')
            else:
                print(Fore.RED+f'\n{all_goods_df[1]}\n'+Fore.RESET)                                            
        

    #except Exception as e:
    #    print(Fore.RED, str(e), Fore.RESET)
