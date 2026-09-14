import pandas as pd
import psycopg2  # 如果是PostgreSQL
# import pymysql  # 如果是MySQL

# ==================== 数据库配置（需要根据实际情况修改） ==================== #
DB_CONFIG = {
    "host": "zd.ecovista.com.cn",  # 数据库IP或域名
    "port": 5432,                  # 端口 (PostgreSQL默认5432，MySQL默认3306)
    "database": "ezhou_db",        # 数据库名 (需要根据实际业务调整)
    "user": "postgres",            # 数据库管理员账号
    "password": "your_password"    # 数据库密码
}

def connect_and_explore():
    try:
        # 1. 建立连接
        conn = psycopg2.connect(**DB_CONFIG)
        print("✅ 成功连接到数据库！")
        
        cursor = conn.cursor()
        
        # 2. 查询所有表名，寻找存管线或管点的表
        cursor.execute("""
            SELECT table_name 
            FROM information_schema.tables 
            WHERE table_schema = 'public';
        """)
        tables = cursor.fetchall()
        print(f"📊 数据库中的表列表: {[t[0] for t in tables]}")
        
        # 3. 针对特定 OID (84002) 进行查询 (假设主键或字段叫 fid 或 oid)
        target_oid = 84002
        print(f"\n🔍 正在数据库中全局搜索 OID / fid = {target_oid} 的记录...")
        
        # 这里你可以根据实际表结构调整查询逻辑
        # 示例：假设管线表叫 line 或 t_line
        query = "SELECT * FROM line WHERE fid = %s OR oid = %s;"
        
        try:
            df = pd.read_sql(query, conn, params=(target_oid, target_oid))
            if not df.empty:
                print(f"✅ 找到数据！共 {len(df)} 行：")
                print(df.to_dict(orient='records'))
                
                # 如果需要直接在数据库中强制删除（绕过权限）
                # confirm = input("是否直接在数据库中删除该条记录？(y/n): ")
                # if confirm.lower() == 'y':
                #     cursor.execute("DELETE FROM line WHERE fid = %s;", (target_oid,))
                #     conn.commit()
                #     print("✅ 数据库记录已强制删除！")
            else:
                print("❌ 在常规表中未找到该 OID，可能表名不同，请检查表结构。")
        except Exception as query_err:
            print(f"⚠️ 查询出错（可能字段名不匹配）: {query_err}")
            conn.rollback()

        cursor.close()
        conn.close()

    except Exception as e:
        print(f"❌ 数据库连接失败: {e}")
        print("💡 提示：请确保你拥有数据库的直连权限（通常需要向运维索要数据库账号，或者确认数据库端口是否对外开放）。")

if __name__ == "__main__":
    connect_and_explore()