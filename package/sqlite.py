import sqlite3
import os
import pandas as pd
import pyperclip

def db_creator():
    with sqlite3.connect(os.path.join(os.getcwd(), 'app.db')) as conn:
        
        # создаём таблицу где заказу сопоставлется решение ЭС
        sql = """CREATE TABLE IF NOT EXISTS orders_decisions (
    order_id  TEXT UNIQUE,
    decision TEXT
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
        
        # создаём таблицу где решению ЭС сопоставляется файл с решением ЭС
        sql = """CREATE TABLE IF NOT EXISTS decisions_depos_rates (
    decision TEXT,
    depo     TEXT,
    rate     REAL,
    UNIQUE (decision, depo) 
);"""
        cur = conn.cursor()
        cur.execute(sql)

        
        # создаём таблицу где решению ЭС и депо сдачи сопоставляется ставка сдачи
        sql = """CREATE TABLE IF NOT EXISTS decision_depo_rates(
    decision TEXT,        
    depo     TEXT,
    rate     REAL,
    UNIQUE (decision, depo)
);"""
        cur = conn.cursor()
        cur.execute(sql)        


def df_to_sqlite(df, table_name):
    with sqlite3.connect(os.path.join(os.getcwd(), 'app.db')) as conn:
        df.to_sql(table_name, conn, if_exists='replace', index=False)


def get_orders_without_decisions():

    sql = """SELECT DISTINCT
	rc.owner,
	rc.order_id,
	od.decision
FROM
	returned_containers AS rc
	LEFT JOIN orders_decisions AS od ON rc.order_id=od.order_id
WHERE
	od.decision IS NULL OR
	od.decision = ''
ORDER BY
	rc.owner, rc.order_id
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

    sql = """SELECT
	order_id,
	decision
FROM
    orders_decisions
ORDER BY
	order_id, decision
    """

    with sqlite3.connect(os.path.join(os.getcwd(), 'app.db')) as conn:
        df = pd.read_sql(sql, con=conn)

    return df    


def add_orders_decisions():

    df = pd.read_excel('Заказы с решениями ЭС.xlsx')
    df = df[['order_id', 'decision']]
    df = df.fillna('')
    df = df[df['decision']!='']

    with sqlite3.connect(os.path.join(os.getcwd(), 'app.db')) as conn:
        cur = conn.cursor()     

        for t in df.itertuples():
            order_id = t.order_id
            decision = t.decision
            sql = f"INSERT OR REPLACE INTO orders_decisions (order_id, decision) VALUES ('{order_id}', '{decision}')"

            cur.execute(sql)



def add_decisions_file_names():

    try:

        df = pd.read_excel('Решения ЭС с файлами.xlsx')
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