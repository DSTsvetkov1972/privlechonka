import pandas as pd
import os,sys
import random
import sqlite3

sys.path.append(os.getcwd())

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill

from package.sqlite import get_orders_without_decisions, get_decisions_without_file, get_decisions_depos_without_rate, get_returned_containers
from package.fns import excel_formater

FONT_COLOR_GREEN = Font(color='2E8B57')
FONT_COLOR_RED = Font(color='FF0000')
LIGHT_BLUE_FILL = PatternFill(start_color='DDEBF7', 
                               end_color='DDEBF7', 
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
        df.rename(
            columns={
                'Номер контейнера': 'container_number',
                'Номер доплатного заказа': 'order_id',
                'Собственник привлеченного контейнера': 'owner',
                'Дата сдачи в депо КНР': 'return_date',
                'Депо сдачи в КНР': 'depo'},
            inplace=True)

        conn = sqlite3.connect('app.db')

        with sqlite3.connect(os.path.join(os.getcwd(), 'app.db')) as conn:
            df.to_sql('returned_containers', con=conn, if_exists='replace', index=False)

        ################################################################################################
        orders_without_decisions = get_orders_without_decisions()
        orders_without_decisions.to_excel('1_Заказы с решениями ЭС.xlsx', index=None)

        wb = load_workbook('1_Заказы с решениями ЭС.xlsx')
        excel_formater('1_Заказы с решениями ЭС.xlsx', [16, 20, 60])

        #################################################################################################
        decisions_without_file = get_decisions_without_file()
        decisions_without_file.to_excel('2_Решения ЭС с файлами.xlsx', index=None)

        wb = load_workbook('2_Решения ЭС с файлами.xlsx')
        excel_formater('2_Решения ЭС с файлами.xlsx', [60, 60])

        ################################################################################################
        decisions_depos_without_rate = get_decisions_depos_without_rate()
        decisions_depos_without_rate.to_excel('3_Решения ЭС с депо и ставками.xlsx', index=None)
        
        wb = load_workbook('3_Решения ЭС с депо и ставками.xlsx')
        excel_formater('3_Решения ЭС с депо и ставками.xlsx', [20, 20, 48, 20])


        ################################################################################################
        returned_containers = get_returned_containers()
        returned_containers.to_excel('4_Возвращённые контейнеры.xlsx', index=None)
        
        wb = load_workbook('4_Возвращённые контейнеры.xlsx')
        excel_formater('4_Возвращённые контейнеры.xlsx', [18, 18, 18, 18, 18, 18, 18, 18, 18, 18, 18, 18])        

        

        return(True, )

        

   
if __name__ == '__main__':
    source_file_name = 'Ведомость подтверждения факта сдачи доплатных контейнеров от 22.05.2026.xlsx'
    print(source_file_analizator(source_file_name))
