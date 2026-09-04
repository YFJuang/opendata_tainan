import os
import logging
import requests as rq
import pandas as pd
from sqlalchemy import create_engine, text
import pymysql
import openpyxl
import urllib3
from dotenv import load_dotenv

# ==========================================
# 1. 初始化環境變數與日誌系統
# ==========================================

# 載入 .env 檔案（uv run 執行時也會自動確保環境變數就緒）
load_dotenv()

# 設定 Logging 機制（同時輸出到檔案與終端機）
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s [%(levelname)s] %(filename)s(行:%(lineno)d): %(message)s',
    datefmt='%Y-%m-%d %H:%M:%S',
    handlers=[
        logging.FileHandler("scraper.log", encoding="utf-8"),
        logging.StreamHandler()
    ]
)

# 從環境變數讀取配置
DB_HOST = os.environ.get("DB_HOST", "localhost")
DB_USER = os.environ.get("DB_USER", "yf")
DB_PASSWORD = os.environ.get("DB_PASSWORD", "1234")
DB_PORT = int(os.environ.get("DB_PORT", 3306))
DB_NAME = os.environ.get("DB_NAME", "tainan")
DB_CHARSET = os.environ.get("DB_CHARSET", "utf8mb4")

API_URL = os.environ.get("API_URL")
EXCEL_FILENAME = os.environ.get("EXCEL_FILENAME", "tainan_house.xlsx")

# ==========================================
# 2. 功能函式定義
# ==========================================

def fetch_data(api_url, params=None):
    """發送 API 請求取得資料"""
    if not api_url:
        logging.error("API URL 為空，請檢查環境變數設定。")
        return None

    try:
        logging.info(f"正在從 API 擷取資料... URL: {api_url}")
        response = rq.get(api_url, params=params, verify=False)

        if response.ok:
            data = response.json()
            logging.info(f"成功取得資料，共 {len(data.get('data', []))} 筆")
            return data
        else:
            logging.warning(f"API 回應失敗，狀態碼: {response.status_code}")
            return None

    except rq.exceptions.SSLError as ssl_error:
        logging.error(f"SSL 憑選錯誤：{ssl_error}")
        return None
    except Exception as error:
        logging.error(f"擷取資料時發生未知錯誤", exc_info=True)
        return None

def save_to_excel(data, filename):
    """將資料儲存至 Excel"""
    try:
        df = pd.DataFrame(data)
        df.to_excel(filename, index=False, engine="openpyxl")
        logging.info(f"資料已成功寫入 Excel 檔案: {filename}")
    except Exception as e:
        logging.error(f"儲存 Excel 時發生錯誤: {e}", exc_info=True)

def save_to_mysql(data):
    """使用最穩定的原生 DDL 結構寫入 MySQL，100% 避免 Tablespace 死鎖"""
    conn = None
    cursor = None

    try:
        df = pd.DataFrame(data)

        # 1. 建立資料庫
        logging.info(f"連線至 MySQL ({DB_HOST}:{DB_PORT}) 檢查資料庫狀態...")
        conn = pymysql.connect(
            host=DB_HOST,
            user=DB_USER,
            password=DB_PASSWORD,
            port=int(DB_PORT),
            charset=DB_CHARSET
        )
        cursor = conn.cursor()

        # 建立資料庫
        cursor.execute(f"CREATE DATABASE IF NOT EXISTS {DB_NAME} CHARACTER SET {DB_CHARSET} COLLATE utf8mb4_unicode_ci;")
        conn.commit()
        cursor.close()
        conn.close()
        conn, cursor = None, None

        # 2. 使用 SQLAlchemy 進行結構管理與寫入
        db_uri = f"mysql+pymysql://{DB_USER}:{DB_PASSWORD}@{DB_HOST}:{DB_PORT}/{DB_NAME}?charset={DB_CHARSET}"
        engine = create_engine(db_uri)
       
        # 使用原生 SQL 建立或清空資料表，完全不讓 Pandas 涉入 DDL (建表/刪表) 階段
        with engine.begin() as sql_conn:
            sql_conn.execute(text("""
                CREATE TABLE IF NOT EXISTS house (
                    Seq BIGINT,
                    鄉鎮市區別 TEXT,
                    區段數合計 TEXT,
                    一般區段數 TEXT,
                    繁榮街道路線價區段數 TEXT,
                    一般路線價區段數 TEXT,
                    一般區段價最高 TEXT,
                    一般區段價最低 TEXT,
                    最高繁榮街道路線價 TEXT,
                    最低繁榮街道路線價 TEXT,
                    最高一般路線價 TEXT,
                    最低一般路線價 TEXT,
                    最高宗地地價 TEXT
                ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;
            """))
            # 清空舊數據（不傷及表結構與實體檔案）
            sql_conn.execute(text("TRUNCATE TABLE house;"))
       
        logging.info("MySQL 資料表結構已就緒並完成清空。")
       
        # 3. 既然表已經在上面用原生 SQL 穩穩地建好了，這裡 if_exists 直接用 'append'
        logging.info(f"正在將資料寫入 MySQL 資料表 'house'...")
        df.to_sql(
            name='house',
            con=engine,
            if_exists='append',
            index=False,
            chunksize=1000,
            method='multi'
        )
        logging.info("✅ 資料已成功高效寫入 MySQL")

    except Exception as e:
        if conn:
            try:
                conn.rollback()
            except Exception:
                pass
        logging.error(f"❌ MySQL 操作錯誤: {e}", exc_info=True)
    finally:
        if cursor:
            cursor.close()
        if conn:
            conn.close()

def read_from_excel(filename):
    """從 Excel 讀取資料"""
    try:
        df = pd.read_excel(filename, engine="openpyxl")
        logging.info(f"成功讀取 Excel，共 {len(df)} 筆資料")
        return df
    except Exception as e:
        logging.error(f"讀取 Excel 時發生錯誤: {e}")
        return None

def read_from_mysql():
    """從 MySQL 資料庫讀取 house 資料表"""
    try:
        db_uri = f"mysql+pymysql://{DB_USER}:{DB_PASSWORD}@{DB_HOST}:{DB_PORT}/{DB_NAME}?charset={DB_CHARSET}"
        engine = create_engine(db_uri)
        
        logging.info("正在從 MySQL 讀取 'house' 資料表...")
        # 使用 pandas 的 read_sql_table 直接讀取整張表
        df = pd.read_sql_table('house', con=engine)
        
        logging.info(f"✅ 成功從 MySQL 讀取，共 {len(df)} 筆資料")
        return df
    except Exception as e:
        logging.error(f"❌ 從 MySQL 讀取資料時發生錯誤: {e}", exc_info=True)
        return None        

# ==========================================
# 3. 主程式執行流程
# ==========================================

if __name__ == "__main__":
    logging.info("=== 爬蟲排程與資料同步程序開始 ===")
   
    urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

    data = fetch_data(API_URL)

    if data and isinstance(data, dict) and 'data' in data:
        records = data['data']
       
        if records:
            logging.info(f"預備處理 {len(records)} 筆紀錄。")
           
            save_to_excel(records, EXCEL_FILENAME)
            save_to_mysql(records)
           
            
            logging.info("--- 開始執行資料讀取驗證 ---")
            excel_data = read_from_excel(EXCEL_FILENAME)
            mysql_data = read_from_mysql()
           
            if excel_data is not None:
                print(f"\n[Excel 前 2 筆]\n{excel_data.head(2)}")
            if mysql_data is not None:
                print(f"\n[MySQL 前 2 筆]\n{mysql_data.head(2)}")
               
        else:
            logging.warning("API 回傳成功，但 data 欄位內的陣列為空。")
    else:
            logging.error("API 回傳格式不正確或內容為空。")
       
    logging.info("=== 程序執行結束 ===")
        





