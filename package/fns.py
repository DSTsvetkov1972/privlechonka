import pandas as pd
import openpyxl
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, Alignment

import os
import sys

from docxtpl import DocxTemplate

sys.path.append(os.getcwd())

from colorama import Fore
#from processors.config import template_column_names,source_file_path, prepared_file_path, summary_sent_path, sent_dir, decisions_dir, files_dir, tmp_files_dir, decisions_dir


def excel_formater(excel_file_path, header_color, column_widths):
    wb = load_workbook(excel_file_path)
    ws = wb.active

    ws.row_dimensions[1].height = 30
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}1"      

    for n, column_width in enumerate(column_widths, 1):
        ws.column_dimensions[get_column_letter(n)].width = column_width

        header_cell = ws.cell(row=1, column=n)
        header_cell.font = Font(bold=True)
        header_cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

        if header_color:
            header_cell.fill = header_color

  

    wb.save(excel_file_path)


def show_menu():
    n = 60
    print()
    print(Fore.WHITE + '='*27 + ' МЕНЮ ' + '='*27 + Fore.RESET)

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

    return input()