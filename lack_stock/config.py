import os
from datetime import datetime

DATA_DIR = r"\\00FILES\TcHapeChinaBu\2025\99.数据看板\数据分析"
STOCKOUT_CSV = f"缺货商品信息{datetime.now().strftime('%Y%m%d')}.csv"
PRICE_XLSX = "价格信息表.xlsx"
PRICE_SHEET_NAME = "Sheet1"
OUTPUT_COLUMNS = ["货号", "商品名称", "可销数", "货号等级"]
FILTER_WAREHOUSES = ["退货仓", "B2C正常仓", "美素佳儿代发仓"]
FILTER_STATUS = ["停用"]
FILTER_NAME_KEYWORDS = ["已停用"]
FILTER_BRANDS = ["Jadore"]
FILTER_SKU_SUFFIX = ["Z99"]
FILTER_SKU_PREFIX = ["K", "R"]
BRAND_COLUMN_INDEX = 31
SKU_COLUMN_INDEX = 0
BATCH_SIZE = 1000
ENCODINGS = ["utf-8", "gbk", "gb2312", "latin1", "cp1252"]

STOCKOUT_PATH = os.path.join(DATA_DIR, STOCKOUT_CSV)
PRICE_PATH = os.path.join(DATA_DIR, PRICE_XLSX)
