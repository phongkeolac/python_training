import psycopg2
import pandas as pd
import os
from datetime import datetime

DB_CONFIG = {
    "host": "localhost",
    "database": "postgres",
    "user": "postgres",
    "password": "datamaha",
    "port": "5432"
}

OUTPUT_DIR = "monthly_order_reports"
if not os.path.exists(OUTPUT_DIR):
    os.makedirs(OUTPUT_DIR)

SQL_QUERY = """
    select
        *
        , date(date_trunc('month', order_created_at)) as order_month
    from toy_store_e_commerce.orders o
"""

def export_data_to_excel_by_month():
    print("🚀 Bắt đầu kết nối và truy vấn dữ liệu...")
    conn = None
    try:
        conn = psycopg2.connect(**DB_CONFIG)

        df = pd.read_sql(SQL_QUERY, conn)
        print(f"✅ Đã truy vấn thành công {len(df)} dòng dữ liệu.")

        df['order_month'] = pd.to_datetime(df['order_month'])

        unique_months = df['order_month'].dt.to_period('M').unique()

        print(f"🗓️ Tìm thấy {len(unique_months)} tháng dữ liệu khác nhau. Bắt đầu xuất file...")

        for month_period in unique_months:
            month_str = month_period.strftime('%Y-%m')
            df_monthly = df[df['order_month'].dt.to_period('M') == month_period]
            file_name = os.path.join(OUTPUT_DIR, f"orders_{month_str}.xlsx")
            df_monthly.to_excel(file_name, index=False, engine='openpyxl')
            print(f"   -> Đã xuất {len(df_monthly)} dòng dữ liệu cho tháng {month_str} vào file: {file_name}")
        
        print("\n🎉 Hoàn thành quá trình xuất file Excel.")
    except psycopg2.Error as e:
        print(f"❌ Lỗi PostgreSQL: {e}")
    except Exception as e:
        print(f"❌ Lỗi chung: {e}")
    finally:
        if conn:
            conn.close()
            print("Đã đóng kết nối PostgreSQL.")

if __name__ == "__main__":
    export_data_to_excel_by_month()