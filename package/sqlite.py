import sqlite3
import os
import sys 
sys.path.append(os.getcwd())

from package.fns import excel_formater

import pandas as pd
import pyperclip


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
    file_name TEXT
);"""
        cur = conn.cursor()
        cur.execute(sql)
        
        # создаём таблицу где решению ЭС и депо сдачи сопоставляется ставка сдачи
        sql = """CREATE TABLE IF NOT EXISTS decisions_depos_rates (
    decision TEXT,
    owner    TEXT,
    depo     TEXT,
    rate     REAL,
    UNIQUE (decision, owner, depo) 
);"""
        cur = conn.cursor()
        cur.execute(sql)


def df_to_sqlite(df, table_name):
    with sqlite3.connect(os.path.join(os.getcwd(), 'app.db')) as conn:
        df.to_sql(table_name, conn, if_exists='replace', index=False)


def get_orders_without_decisions():

    sql = """SELECT DISTINCT
    rc.order_id,
	rc.owner,
	od.decision
FROM
	returned_containers AS rc
	LEFT JOIN orders_decisions AS od ON rc.order_id=od.order_id
WHERE
    (rc.return_date IS NULL OR rc.return_date='') AND
	(od.decision IS NULL OR od.decision = '')
ORDER BY
	rc.order_id, rc.owner
    """

    with sqlite3.connect(os.path.join(os.getcwd(), 'app.db')) as conn:
        df = pd.read_sql(sql, con=conn)

    return df
    

def get_decisions_without_file():

    sql = """SELECT DISTINCT 
	od.decision,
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
        excel_formater('1_Заказы с решениями ЭС.xlsx', [16, 20, 60])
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
        excel_formater('2_Решения ЭС с файлами.xlsx', [60, 60])
        os.startfile(os.path.join(os.getcwd(), '2_Решения ЭС с файлами.xlsx'))     

        return (True, 'Ok')
    
    except Exception as e:
        return (False, repr(e))     


def add_orders_decisions():

    try:

        df = pd.read_excel('1_Заказы с решениями ЭС.xlsx')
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

    try:

        df = pd.read_excel('2_Решения ЭС с файлами.xlsx')
        df = df[['decision', 'file_name']]
        df = df.fillna('')
        df = df[df['file_name']!='']

        with sqlite3.connect(os.path.join(os.getcwd(), 'app.db')) as conn:
            cur = conn.cursor()     

            for t in df.itertuples():
                decision = t.decision
                file_name = t.file_name            
                sql = f"INSERT OR REPLACE INTO decisions_file_names (decision, file_name) VALUES ('{decision}', '{file_name}')"

                cur.execute(sql)

        return (True, 'Ok')  
           
    except Exception as e:
        return (False, repr(e)) 
    

def add_decisions_rates():
    try:

        df = pd.read_excel('3_Решения ЭС с депо и ставками.xlsx')
        df = df[['owner', 'depo', 'decision', 'rate']]
        df = df.fillna('')
        df = df[df['rate']!='']

        with sqlite3.connect(os.path.join(os.getcwd(), 'app.db')) as conn:
            cur = conn.cursor()     

            for t in df.itertuples():
                owner = t.owner
                depo = t.depo
                decision = t.decision
                rate = t.rate          
                sql = f"INSERT OR REPLACE INTO decisions_depos_rates (owner, depo, decision, rate) VALUES ('{owner}', '{depo}', '{decision}', '{rate}')"

                cur.execute(sql)

        return (True, 'Ok')  
           
    except Exception as e:
        return (False, repr(e)) 


def get_decisions_depos_without_rate():
    sql = """SELECT DISTINCT
	-- rc.order_id,
	rc.owner,
	rc.depo,
	od.decision,
    ddr.rate
FROM
    returned_containers AS rc
    LEFT JOIN orders_decisions AS od ON rc.order_id=od.order_id AND rc.owner=od.owner
    LEFT JOIN decisions_depos_rates AS ddr ON od.decision=ddr.decision AND rc.depo=ddr.depo AND rc.owner=ddr.owner
WHERE
	rc.return_date IS NOT NULL AND
    od.decision IS NOT NULL AND
    ddr.rate IS NULL OR ddr.rate=''
ORDER BY	
	-- rc.order_id,
	rc.owner,
	od.decision,
	rc.depo"""

    with sqlite3.connect(os.path.join(os.getcwd(), 'app.db')) as conn:
        df = pd.read_sql(sql, con=conn)

    return df


def get_returned_containers():
    sql = """SELECT
	rc.*,
	od.decision,
	dfn.file_name,
	ddr.rate
FROM
    returned_containers AS rc
    LEFT JOIN orders_decisions AS od ON rc.order_id=od.order_id AND rc.owner=od.owner
    LEFT JOIN decisions_file_names AS dfn ON od.decision = dfn.decision
    LEFT JOIN decisions_depos_rates AS ddr ON od.decision=ddr.decision AND rc.depo=ddr.depo AND rc.owner=ddr.owner
WHERE
	rc.return_date IS NOT NULL AND rc.return_date<>''"""

    with sqlite3.connect(os.path.join(os.getcwd(), 'app.db')) as conn:
        df = pd.read_sql(sql, con=conn)

    return df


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
    print(show_decision())