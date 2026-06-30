import sqlite3

conn = sqlite3.connect("shop.db")
cur = conn.cursor()
cur.execute("CREATE TABLE IF NOT EXISTS users(username TEXT PRIMARY KEY, password TEXT)")
cur.execute("INSERT OR REPLACE INTO users VALUES('admin','1234')")
conn.commit()
conn.close()
print("Done! Username: admin | Password: 1234")