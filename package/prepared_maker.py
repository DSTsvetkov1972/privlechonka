import os,sys, shutil
sys.path.append(os.getcwd())

import pandas as pd

from datetime import datetime
import traceback
from openpyxl.styles import PatternFill

from package.sqlite import get_returned_containers
from package.fns import excel_formater

light_blue_fill = PatternFill(start_color='ADD8E6',
                              end_color='ADD8E6',
                              fill_type='solid')

def internal_memo():
    try:
    #if True:
        internal_memos_path = os.path.join(os.getcwd(), 'Подготовленные_СЗ')
        internal_memo_name = f"{str(datetime.now())[:19].replace(':', '-')}.xlsx"
        internal_memo_path = os.path.join(internal_memos_path, internal_memo_name)


        shutil.rmtree(internal_memos_path)
        os.mkdir(internal_memos_path)
        
        df = get_returned_containers(with_rate=True)

        if df.empty:
            return(False, 'Нечего добавить в СЗ на актирование')
        
        df['internal_memo'] = internal_memo_name
        df['rate'] = pd.to_numeric(df['rate'])
        df['exchange_rate'] = pd.to_numeric(df['exchange_rate'])
        df.to_excel(internal_memo_path, index=None)
        
        excel_formater(
            internal_memo_path,
            light_blue_fill,
            [18, 18, 18, 18, 18, 18, 18, 18, 18, 18, 18, 18, 16, 16, 22]
            )
        
        return (True, internal_memo_name)
    except Exception as e:
        return(False, traceback.format_exc())

if __name__ == '__main__':
    print(internal_memo())



