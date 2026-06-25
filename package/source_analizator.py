import os,sys
sys.path.append(os.getcwd())

import pandas as pd
import sqlite3

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill

from package.sqlite import get_orders_without_decisions, get_decisions_without_file, get_decisions_depos_without_rates, get_returned_containers
from package.fns import excel_formater


light_pink_fill = PatternFill(start_color='FFB6C1',
                              end_color='FFB6C1',
                              fill_type='solid')


def check_source_folder():
    source_files = list(os.walk('Исходник'))[0][2]
    source_files_qty = len(source_files)

    if source_files_qty!=1:
        return (False, f'В папке Исходник должен быть только один файл. Сейчас там: {source_files_qty}')
    elif source_files[0][-4:] != 'xlsx':
        return (False, 'В папке Исходник должен находится файл с расширением .xlsx')
    else:
        return (True, source_files[0])


def source_file_analizator(source_file_name):
    
    #try:
    if True:
        # Загружаем ведомость в БД
        df = pd.read_excel(os.path.join(os.getcwd(), 'Исходник', source_file_name))
        #df.rename(
            #columns={
                #'Номер контейнера': 'container_number',
                # 'Номер доплатного заказа': 'order_id',
                #'Собственник привлеченного контейнера': 'owner',
                #'Дата сдачи в депо КНР': 'return_date',
                #'Депо сдачи в КНР': 'depo'},
            #inplace=True)

        conn = sqlite3.connect('app.db')

        with sqlite3.connect(os.path.join(os.getcwd(), 'app.db')) as conn:
            cur = conn.cursor()
            cur.execute("DROP TABLE IF EXISTS  returned_containers")
            df.to_sql('returned_containers', con=conn, if_exists='replace', index=False)

        ################################################################################################
        orders_without_decisions = get_orders_without_decisions()
        orders_without_decisions.to_excel('1_Заказы с решениями ЭС.xlsx', index=None)

        wb = load_workbook('1_Заказы с решениями ЭС.xlsx')
        excel_formater(
            '1_Заказы с решениями ЭС.xlsx',
            light_pink_fill,
            [16, 20, 60])

        #################################################################################################
        decisions_without_file = get_decisions_without_file()
        decisions_without_file.to_excel('2_Решения ЭС с файлами.xlsx', index=None)

        excel_formater(
            '2_Решения ЭС с файлами.xlsx',
            light_pink_fill,
            [60, 18, 60])

        ################################################################################################
        decisions_depos_without_rate = get_decisions_depos_without_rates()
        decisions_depos_without_rate.to_excel('3_Решения ЭС с депо и ставками.xlsx', index=None)
        
        excel_formater(
            '3_Решения ЭС с депо и ставками.xlsx',
            light_pink_fill,
            [20, 20, 48, 20])


        ################################################################################################
        returned_containers = get_returned_containers()
        returned_containers.to_excel('4_Возвращённые контейнеры.xlsx', index=None)
        
        excel_formater(
            '4_Возвращённые контейнеры.xlsx',
            light_pink_fill,
            [18, 18, 18, 18, 18, 18, 18, 18, 18, 18, 18, 18, 18, 18, 18])        

        

        return(True, )

        

   
if __name__ == '__main__':
    source_file_name = 'Ведомость подтверждения факта сдачи доплатных контейнеров от 22.05.2026.xlsx'
    print(source_file_analizator(source_file_name))
