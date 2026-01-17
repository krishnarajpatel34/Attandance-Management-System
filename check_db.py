import sqlite3
conn=sqlite3.connect('attendance.db')
cur=conn.cursor()
print('tables:')
for row in cur.execute("SELECT name,type FROM sqlite_master WHERE type='table';"):
    print(row)
print('\nattendance columns:')
for row in cur.execute("PRAGMA table_info('attendance')"):
    print(row)
print('\nsubject columns:')
for row in cur.execute("PRAGMA table_info('subject')"):
    print(row)
conn.close()