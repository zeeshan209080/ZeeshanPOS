import sqlite3

def connect():
    conn = sqlite3.connect("shop.db")
    cur = conn.cursor()
    
    cur.execute("""CREATE TABLE IF NOT EXISTS users(
        username TEXT PRIMARY KEY,
        password TEXT)""")
    
    cur.execute("""CREATE TABLE IF NOT EXISTS stock(
        name TEXT PRIMARY KEY,
        price REAL,
        qty INTEGER)""")
    
    cur.execute("""CREATE TABLE IF NOT EXISTS bills(
        bill_no TEXT PRIMARY KEY,
        customer TEXT,
        phone TEXT,
        total REAL,
        date TEXT)""")
    
    cur.execute("""CREATE TABLE IF NOT EXISTS bill_items(
        bill_no TEXT,
        item_name TEXT,
        qty INTEGER,
        price REAL,
        total REAL)""")
    
    cur.execute("""CREATE TABLE IF NOT EXISTS returns(
        return_no TEXT PRIMARY KEY,
        original_bill TEXT,
        customer TEXT,
        reason TEXT,
        total REAL,
        date TEXT)""")

    conn.commit()
    return conn, cur