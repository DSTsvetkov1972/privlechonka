import sqlite3
import os, sys, shutil
import re

sys.path.append(os.getcwd())

from package.fns import excel_formater

from openpyxl import load_workbook
from openpyxl.styles import PatternFill

import pandas as pd
import pyperclip

light_green_fill = PatternFill(start_color='F0FFF0',
                              end_color='F0FFF0',
                              fill_type='solid')

pattern = re.compile(r'^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$')

def db_creator():
    with sqlite3.connect(os.path.join(os.getcwd(), 'app.db')) as conn:
        
        # создаём таблицу где заказу сопоставлется решение ЭС
        sql = """CREATE TABLE IF NOT EXISTS orders_decisions (
    order_id TEXT,
    owner    TEXT,
    decision TEXT,
    UNIQUE (order_id, decision)
);"""
        cur = conn.cursor()
        cur.execute(sql)

        # создаём таблицу где решению ЭС сопоставляется файл с решением ЭС
        sql = """CREATE TABLE IF NOT EXISTS decisions_file_names (
    decision  TEXT UNIQUE,
    exchange_rate TEXT,
    file_name TEXT
);"""
        cur = conn.cursor()
        cur.execute(sql)
        
        # создаём таблицу где решению ЭС и депо сдачи сопоставляется ставка сдачи
        sql = """CREATE TABLE IF NOT EXISTS decisions_depos_rates (
    decision TEXT,
    owner    TEXT,
    depo     TEXT,
    rate     TEXT,
    UNIQUE (decision, owner, depo) 
);"""
        cur = conn.cursor()
        cur.execute(sql)

        # создаём таблицу архива
        sql = """CREATE TABLE IF NOT EXISTS archive (
    `Номер контейнера`                     TEXT,
    `Номер доплатного заказа`              TEXT,
    `Заявка`                               TEXT,
    `Собственник привлеченного контейнера` TEXT,
    `Дата сдачи в депо КНР`                TEXT,
    `Депо сдачи в КНР`                     TEXT,
    `Филиал привлечения`                   TEXT,
    `Договор номер`                        TEXT,
    `Тип размера`                          TEXT,
    `Дата передачи`                        TEXT,
    decision                               TEXT,
    exchange_rate                          TEXT,
    file_name                              TEXT,
    rate                                   TEXT,
    internal_memo                          TEXT,
    UNIQUE (`Номер контейнера`, `Номер доплатного заказа`)
);"""    
        cur = conn.cursor()
        cur.execute(sql)




def df_to_sqlite(df, table_name):
    with sqlite3.connect(os.path.join(os.getcwd(), 'app.db')) as conn:
        df.to_sql(table_name, conn, if_exists='replace', index=False)


def get_orders_without_decisions():

    sql = """SELECT DISTINCT
    rc.`Номер доплатного заказа`,
	rc.`Собственник привлеченного контейнера`,
	od.decision
FROM
	returned_containers AS rc
	LEFT JOIN orders_decisions AS od ON rc.`Номер доплатного заказа`=od.order_id
WHERE
    (rc.`Дата сдачи в депо КНР` IS NULL OR rc.`Дата сдачи в депо КНР`='') AND
	(od.decision IS NULL OR od.decision = '')
ORDER BY
	rc.`Номер доплатного заказа`, rc.`Собственник привлеченного контейнера`
    """

    with sqlite3.connect(os.path.join(os.getcwd(), 'app.db')) as conn:
        df = pd.read_sql(sql, con=conn)

    return df
    

def get_decisions_without_file():

    sql = """SELECT DISTINCT 
	od.decision,
    dfn.exchange_rate,
	dfn.file_name
FROM
	orders_decisions AS od
	LEFT JOIN decisions_file_names AS dfn ON od.decision=dfn.decision
WHERE
	dfn.file_name IS NULL OR dfn.file_name=''
    """

    with sqlite3.connect(os.path.join(os.getcwd(), 'app.db')) as conn:
        df = pd.read_sql(sql, con=conn)

    return df
    

def get_orders_decisions():
    try:
        sql = """SELECT
        order_id,
        owner,
        decision
    FROM
        orders_decisions
    ORDER BY
        order_id, owner, decision
        """

        with sqlite3.connect(os.path.join(os.getcwd(), 'app.db')) as conn:
            df = pd.read_sql(sql, con=conn)

        df.to_excel('1_Заказы с решениями ЭС.xlsx', index=None)
        excel_formater('1_Заказы с решениями ЭС.xlsx', light_green_fill, [16, 20, 60])
        os.startfile(os.path.join(os.getcwd(), '1_Заказы с решениями ЭС.xlsx'))     

        return (True, 'Ok')
    
    except Exception as e:
        return (False, repr(e))
    

def get_decisions_files():
    try:
        sql = """SELECT
        *
    FROM
        decisions_file_names
    ORDER BY
        decision
        """

        with sqlite3.connect(os.path.join(os.getcwd(), 'app.db')) as conn:
            df = pd.read_sql(sql, con=conn)

        df.to_excel('2_Решения ЭС с файлами.xlsx', index=None)
        excel_formater(
            '2_Решения ЭС с файлами.xlsx',
            light_green_fill,
            [60, 60])
        os.startfile(os.path.join(os.getcwd(), '2_Решения ЭС с файлами.xlsx'))     

        return (True, 'Ok')
    
    except Exception as e:
        return (False, repr(e))     


def add_orders_decisions():

    try:

        df = pd.read_excel('1_Заказы с решениями ЭС.xlsx')
        df = df.rename(
            columns={
                'Номер доплатного заказа': 'order_id',
                'Собственник привлеченного контейнера': 'owner'}
                )
        
        df = df[['order_id', 'owner', 'decision']]
        df = df.fillna('')
        df = df[df['decision']!='']


        with sqlite3.connect(os.path.join(os.getcwd(), 'app.db')) as conn:
            cur = conn.cursor()     

            for t in df.itertuples():
                order_id = t.order_id
                owner = t.owner
                decision = t.decision
                sql = f"INSERT OR REPLACE INTO orders_decisions (order_id, owner, decision) VALUES ('{order_id}', '{owner}', '{decision}')"

                cur.execute(sql)
        return (True, 'Ok')  
           
    except Exception as e:
        return (False, repr(e)) 


def add_decisions_file_names():

    #try:
    if True:

        df = pd.read_excel('2_Решения ЭС с файлами.xlsx')
        df = df[['decision', 'exchange_rate', 'file_name']]
        df = df.fillna('')
        df = df[(df['exchange_rate']!='')|(df['file_name']!='')]

        errors = []
        with sqlite3.connect(os.path.join(os.getcwd(), 'app.db')) as conn:
            cur = conn.cursor()     

            for t in df.itertuples():
                decision = t.decision
                exchange_rate = str(t.exchange_rate).replace(',', '.')
                file_name = t.file_name

                if re.fullmatch(pattern, exchange_rate):      
                    sql = (f"INSERT OR REPLACE INTO decisions_file_names (decision, exchange_rate, file_name) "
                           f"VALUES ('{decision}', '{exchange_rate}', '{file_name}')")
                    
                    cur.execute(sql)

                else:
                    errors.append(f"Решение: {decision}, курс: {exchange_rate}, файл: {file_name}")
        if errors:
            return (False, f"Exchange_rate не число для:\n{'\n'.join(errors)}")
        else:    
            return (True, 'Ok')  
           
    #except Exception as e:
    #    return (False, repr(e)) 
    

def add_decisions_rates():
    try:

        df = pd.read_excel('3_Решения ЭС с депо и ставками.xlsx')
        df =df.rename(
            columns={
                'Собственник привлеченного контейнера': 'owner',
                'Депо сдачи в КНР': 'depo'}
                )

        df = df[['owner', 'depo', 'decision', 'rate']]
        df = df.fillna('')
        df = df[df['rate']!='']

        errors = []
        with sqlite3.connect(os.path.join(os.getcwd(), 'app.db')) as conn:
            cur = conn.cursor()     


            for t in df.itertuples():
                owner = t.owner
                depo = t.depo
                decision = t.decision
                rate = str(t.rate).replace(',', '.')

                if re.fullmatch(pattern, rate):         
                    sql = f"INSERT OR REPLACE INTO decisions_depos_rates (owner, depo, decision, rate) VALUES ('{owner}', '{depo}', '{decision}', '{rate}')"
                    cur.execute(sql)
                else:
                    errors.append(f"Собственник: {owner}, депо: '{depo}', решение: {decision}, ставка: {rate}")

        if errors:
            return (False, f"rate не число для:\n{'\n'.join(errors)}")
        else:    
            return (True, 'Ok')  
           
           
    except Exception as e:
        return (False, repr(e)) 


def get_decisions_depos_without_rates():

    sql = """SELECT DISTINCT
    -- rc.`Номер доплатного заказа`,
    rc.`Собственник привлеченного контейнера`,
    rc.`Депо сдачи в КНР`,
    od.decision,
    ddr.rate
FROM
    returned_containers AS rc
    LEFT JOIN orders_decisions AS od ON rc.`Номер доплатного заказа`=od.order_id AND rc.`Собственник привлеченного контейнера`=od.owner
    LEFT JOIN decisions_depos_rates AS ddr ON od.decision=ddr.decision AND rc.`Депо сдачи в КНР`=ddr.depo AND rc.`Собственник привлеченного контейнера`=ddr.owner
WHERE
    rc.`Дата сдачи в депо КНР` IS NOT NULL AND
    od.decision IS NOT NULL AND
    ddr.rate IS NULL OR ddr.rate=''
ORDER BY	
    -- rc.`Номер доплатного заказа`,
    rc.`Собственник привлеченного контейнера`,
    od.decision,
    rc.`Депо сдачи в КНР`"""

    with sqlite3.connect(os.path.join(os.getcwd(), 'app.db')) as conn:
        df = pd.read_sql(sql, con=conn)

    return df


def get_decisions_depos_with_rates():
    try:
        sql = """SELECT
        *
    FROM
        decisions_depos_rates
    ORDER BY	
        decision, depo"""

        with sqlite3.connect(os.path.join(os.getcwd(), 'app.db')) as conn:
            df = pd.read_sql(sql, con=conn)

        df.to_excel('3_Решения ЭС с депо и ставками.xlsx', index=None)
        wb = load_workbook('3_Решения ЭС с депо и ставками.xlsx')
        excel_formater(
            '3_Решения ЭС с депо и ставками.xlsx',
            light_green_fill,
            [20, 20, 48, 20])            

        return (True, 'Ok')
    except Exception as e:
        return (False, repr(e))


def get_returned_containers(with_rate=False):
    
    if with_rate:

        sql = """SELECT
    rc.*,
    od.decision,
    dfn.file_name,
    dfn.exchange_rate,
    ddr.rate,
    a.internal_memo
FROM
    returned_containers AS rc
    LEFT JOIN orders_decisions AS od ON rc.`Номер доплатного заказа`=od.order_id AND rc.`Собственник привлеченного контейнера`=od.owner
    LEFT JOIN decisions_file_names AS dfn ON od.decision = dfn.decision
    LEFT JOIN decisions_depos_rates AS ddr ON od.decision=ddr.decision AND rc.`Депо сдачи в КНР`=ddr.depo AND rc.`Собственник привлеченного контейнера`=ddr.owner
    LEFT JOIN archive AS a ON rc.`Номер контейнера`=a."Номер контейнера" AND rc.`Номер доплатного заказа`=a.`Номер доплатного заказа`
WHERE
    rc.`Дата сдачи в депо КНР` IS NOT NULL AND rc.`Дата сдачи в депо КНР`<>'' AND
    ddr.rate IS NOT NULL AND
    (a.internal_memo IS NULL OR a.internal_memo='')"""
    
    else:        
    
        sql = """SELECT
        rc.*,
    od.decision,
    dfn.file_name,
    dfn.exchange_rate,    
    ddr.rate,
    a.internal_memo        
FROM
    returned_containers AS rc
    LEFT JOIN orders_decisions AS od ON rc.`Номер доплатного заказа`=od.order_id AND rc.`Собственник привлеченного контейнера`=od.owner
    LEFT JOIN decisions_file_names AS dfn ON od.decision = dfn.decision
    LEFT JOIN decisions_depos_rates AS ddr ON od.decision=ddr.decision AND rc.`Депо сдачи в КНР`=ddr.depo AND rc.`Собственник привлеченного контейнера`=ddr.owner
    LEFT JOIN archive AS a ON rc.`Номер контейнера`=a.`Номер контейнера` AND rc.`Номер доплатного заказа`=a.`Номер доплатного заказа`        
--WHERE
--    rc.`Дата сдачи в депо КНР` IS NOT NULL AND rc.`Дата сдачи в депо КНР`<>''"""

    with sqlite3.connect(os.path.join(os.getcwd(), 'app.db')) as conn:
        df = pd.read_sql(sql, con=conn)

    return df


def add_internal_memo_to_archiv():

    try:
        internal_memo_file = list(os.walk('Подготовленные_СЗ'))[0][2][0]
        internal_memo_file_path = os.path.join('Подготовленные_СЗ', internal_memo_file)
        df = pd.read_excel(internal_memo_file_path)
        
        with sqlite3.connect(os.path.join(os.getcwd(), 'app.db')) as conn:
            print(df)
            df.to_sql('archive', con=conn, if_exists='append', index=False)

        shutil.move(
            internal_memo_file_path,
            os.path.join('Архив', internal_memo_file)
            )

        return (True, internal_memo_file)  
           
    except Exception as e:
        return (False, repr(e))


def show_decision():

    try:
    #if True:
        decision = pyperclip.paste()

        sql = f"""SELECT
	file_name
FROM
    decisions_file_names
WHERE decision = '{decision.strip()}'"""

        with sqlite3.connect(os.path.join(os.getcwd(), 'app.db')) as conn:
            cur = conn.cursor()     
            cur.execute(sql)
            res =cur.fetchone()

        file_name = res[0]
        file_path = os.path.join(os.getcwd(), 'Решения_ЭС', file_name)
        os.startfile(file_path)

        return (True, file_name)  
           
    except Exception as e:
        return (False, repr(e)) 


if __name__ =='__main__':
    print(add_decisions_file_names())