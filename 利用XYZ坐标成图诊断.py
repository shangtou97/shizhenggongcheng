import pypyodbc

mdb_path = r"E:\鹰潭项目\测绘出图\Pczx -爱民路20160108.mdb"
conn_str = r'Driver={Microsoft Access Driver (*.mdb, *.accdb)};DBQ=' + mdb_path

conn = pypyodbc.connect(conn_str)
cursor = conn.cursor()

# 1. 列出所有表名
tables = [t[2] for t in cursor.tables().fetchall() if t[3] == 'TABLE']
print("数据库中的表名有:", tables)

# 2. 列出每个表的字段名 (查看前两个表)
for table in tables[:5]: # 查看前5个表
    print(f"\n表 [{table}] 的字段名为:")
    columns = [c[3] for c in cursor.columns(table=table).fetchall()]
    print(columns)

conn.close()