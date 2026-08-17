# 使用提醒:
# 1. xbot包提供软件自动化、数据表格、Excel、日志、AI等功能
# 2. package包提供访问当前应用数据的功能，如获取元素、访问全局变量、获取资源文件等功能
# 3. 当此模块作为流程独立运行时执行main函数
# 4. 可视化流程中可以通过"调用模块"的指令使用此模块

try:
    import xbot
    from xbot import print, sleep
    from .import package
    from .package import variables as glv
except:
    pass

import re

import pandas as pd

from .config import (
    BATCH_SIZE,
    BRAND_COLUMN_INDEX,
    ENCODINGS,
    FILTER_BRANDS,
    FILTER_NAME_KEYWORDS,
    FILTER_SKU_PREFIX,
    FILTER_SKU_SUFFIX,
    FILTER_STATUS,
    FILTER_WAREHOUSES,
    OUTPUT_COLUMNS,
    PRICE_PATH,
    PRICE_SHEET_NAME,
    SKU_COLUMN_INDEX,
    STOCKOUT_PATH,
)
from .excel_helper import read_csv_with_encoding, read_excel


def clean_sku_column(df: pd.DataFrame, column: int) -> pd.DataFrame:
    """清洗商品代码列，去除\\t等多余字符"""
    col_name = df.columns[column]
    before_count = len(df)
    # 去除\\t、\\r、\\n等空白字符，并去除首尾空格
    df[col_name] = df[col_name].astype(str).str.replace(r'\s+', '', regex=True)
    after_count = len(df)
    print(
        f"[data_processor] 商品代码清洗: 共 {before_count} 行, 已去除\\t等多余字符"
    )
    return df


def filter_warehouse(df: pd.DataFrame, column: int, warehouses: list) -> pd.DataFrame:
    col_name = df.columns[column]
    pattern = "|".join(warehouses)
    before_count = len(df)
    # pandas-stubs 对 str.contains + 布尔索引的类型推断不完整，加 assert 消除误报
    masked: pd.DataFrame = df[~df[col_name].astype(str).str.contains(pattern, na=False)]
    df = masked
    after_count = len(df)
    print(
        f"[data_processor] 仓库筛选: 筛选前 {before_count} 行, 筛选后 {after_count} 行, 过滤仓库: {warehouses}"
    )
    return df


def filter_status(df: pd.DataFrame, column: int, status_list: list) -> pd.DataFrame:
    col_name = df.columns[column]
    before_count = len(df)
    # pandas-stubs 类型推断不完整
    masked: pd.DataFrame = df[
        ~df[col_name].astype(str).str.contains("|".join(status_list), na=False)
    ]
    df = masked
    after_count = len(df)
    print(
        f"[data_processor] 状态筛选: 筛选前 {before_count} 行, 筛选后 {after_count} 行, 过滤状态: {status_list}"
    )
    return df


def filter_name_keywords(df: pd.DataFrame, column: int, keywords: list) -> pd.DataFrame:
    col_name = df.columns[column]
    before_count = len(df)
    # pandas-stubs 类型推断不完整
    masked: pd.DataFrame = df[
        ~df[col_name].astype(str).str.contains("|".join(keywords), na=False)
    ]
    df = masked
    after_count = len(df)
    print(
        f"[data_processor] 商品名称关键词筛选: 筛选前 {before_count} 行, 筛选后 {after_count} 行, 过滤关键词: {keywords}"
    )
    return df


def filter_brand(df: pd.DataFrame, column: int, brands: list) -> pd.DataFrame:
    col_name = df.columns[column]
    before_count = len(df)
    # pandas-stubs 类型推断不完整
    masked: pd.DataFrame = df[
        ~df[col_name].astype(str).str.contains("|".join(brands), na=False)
    ]
    df = masked
    after_count = len(df)
    print(
        f"[data_processor] 品牌筛选: 筛选前 {before_count} 行, 筛选后 {after_count} 行, 过滤品牌: {brands}"
    )
    return df


def filter_sku_suffix(df: pd.DataFrame, column: int, suffixes: list) -> pd.DataFrame:
    col_name = df.columns[column]
    before_count = len(df)
    # 使用 endswith 检查是否以指定尾缀结尾
    masked: pd.DataFrame = df[~df[col_name].astype(str).str.endswith(tuple(suffixes))]
    df = masked
    after_count = len(df)
    print(
        f"[data_processor] 商品代码尾缀筛选: 筛选前 {before_count} 行, 筛选后 {after_count} 行, 过滤尾缀: {suffixes}"
    )
    return df


def filter_sku_prefix(df: pd.DataFrame, column: int, prefixes: list) -> pd.DataFrame:
    col_name = df.columns[column]
    before_count = len(df)
    # 使用 startswith 检查是否以指定前缀开头
    masked: pd.DataFrame = df[~df[col_name].astype(str).str.startswith(tuple(prefixes))]
    df = masked
    after_count = len(df)
    print(
        f"[data_processor] 商品代码前缀筛选: 筛选前 {before_count} 行, 筛选后 {after_count} 行, 过滤前缀: {prefixes}"
    )
    return df


def split_column(df: pd.DataFrame, column: int, delimiters: list) -> pd.DataFrame:
    col_name = df.columns[column]
    print(f"[data_processor] 分列处理: 列名={col_name}, 分隔符={delimiters}")
    pattern = "|".join(re.escape(d) for d in delimiters)
    df[col_name] = df[col_name].astype(str).str.split(pattern, expand=True)[0]
    print(f"[data_processor] 分列完成")
    return df


def vlookup_match(
    df_main: pd.DataFrame,
    df_ref: pd.DataFrame,
    key_col: str,
    ref_key_col: int,
    ref_value_col: int,
) -> pd.DataFrame:
    ref_key_name = df_ref.columns[ref_key_col]
    ref_value_name = df_ref.columns[ref_value_col]
    print(
        f"[data_processor] VLOOKUP匹配: 主表键={key_col}, 参照表键={ref_key_name}, 参照表值={ref_value_name}"
    )

    # 归一化主表键：转字符串、去除所有空白字符、去除首尾空格
    main_keys = (
        df_main[key_col]
        .astype(str)
        .str.replace(r'\s+', '', regex=True)
        .str.strip()
    )

    # 归一化参照表键
    ref_keys = (
        df_ref[ref_key_name]
        .astype(str)
        .str.replace(r'\s+', '', regex=True)
        .str.strip()
    )

    # 创建映射字典（使用归一化后的键）
    price_dict = dict(zip(ref_keys, df_ref[ref_value_name]))

    # 执行映射：有匹配则显示值，无匹配或参照值为空则为NaN
    df_main["货号等级"] = main_keys.map(price_dict)

    matched_count = df_main["货号等级"].notna().sum()
    unmatched_count = len(df_main) - matched_count
    print(
        f"[data_processor] VLOOKUP匹配完成: 总记录 {len(df_main)} 条, 匹配成功 {matched_count} 条, 未匹配 {unmatched_count} 条"
    )

    # 空值统一转为空字符串，避免后续 astype(str) 产生 "nan" 字面量、上传飞书时显示 NaN
    df_main["货号等级"] = df_main["货号等级"].fillna("")
    return df_main


def clean_abnormal_values(
    df: pd.DataFrame, column: str, old_value: str, new_value: str
) -> pd.DataFrame:
    abnormal_count = (df[column].astype(str) == old_value).sum()
    print(
        f"[data_processor] 清理异常值: 列={column}, 目标值={old_value}, 发现 {abnormal_count} 条异常记录"
    )
    df[column] = df[column].astype(str).replace(old_value, new_value)
    print(f"[data_processor] 异常值清理完成")
    return df


def convert_column_to_number(
    df: pd.DataFrame, column: str, default: float = 0
) -> pd.DataFrame:
    before_count = len(df)

    def safe_convert(val):
        if pd.isna(val):
            return default
        s = str(val).strip()
        if s == "" or s == "nan" or s == "None":
            return default
        try:
            return float(s)
        except (ValueError, TypeError):
            return default

    non_numeric_count = sum(
        1
        for v in df[column]
        if str(v).strip() not in ["", "nan", "None"] and not _is_numeric(v)
    )
    df[column] = df[column].apply(safe_convert)
    print(
        f"[data_processor] 数值转换: 列={column}, 非数字值 {non_numeric_count} 条, 已转为默认值 {default}"
    )
    return df


def _is_numeric(val) -> bool:
    try:
        float(str(val).strip())
        return True
    except (ValueError, TypeError):
        return False


def convert_to_records(df: pd.DataFrame) -> list:
    print(f"[data_processor] 开始转换为字典列表...")
    data_dict = df.to_dict("records")
    filtered_data = []
    for row in data_dict:
        filtered_row = {}
        for key, value in row.items():
            if pd.notna(value) and value != "" and str(value).strip() != " ":
                filtered_row[key] = value
        if filtered_row:
            filtered_data.append(filtered_row)
    print(
        f"[data_processor] 转换完成: 原始 {len(data_dict)} 条, 过滤后 {len(filtered_data)} 条"
    )
    return filtered_data


def batch_data(data: list, batch_size: int) -> list:
    batches = [data[i : i + batch_size] for i in range(0, len(data), batch_size)]
    print(
        f"[data_processor] 分批完成: 共 {len(data)} 条, 每批 {batch_size} 条, 共 {len(batches)} 批"
    )
    return batches


def process_stockout_data() -> dict:
    print("=" * 60)
    print("[data_processor] 开始处理缺货商品数据")
    print("=" * 60)
    try:
        print(f"[data_processor] 数据文件路径: {STOCKOUT_PATH}")
        print(f"[data_processor] 价格表路径: {PRICE_PATH}")
        print(f"[data_processor] 说明: 纯内存处理，不修改原始文件")

        print("[data_processor] 步骤1: 读取缺货商品CSV...")
        df = read_csv_with_encoding(STOCKOUT_PATH, ENCODINGS)
        print(
            f"[data_processor] 原始数据: {len(df)} 行, {len(df.columns)} 列, 列名: {list(df.columns)}"
        )

        print("[data_processor] 步骤1.5: 清洗商品代码列...")
        df = clean_sku_column(df, SKU_COLUMN_INDEX)

        print("[data_processor] 步骤2: 过滤仓库类型...")
        df = filter_warehouse(df, 5, FILTER_WAREHOUSES)

        print("[data_processor] 步骤3: 过滤商品状态...")
        df = filter_status(df, 1, FILTER_STATUS)

        print("[data_processor] 步骤4: 过滤商品名称关键词(排除已停用)...")
        df = filter_name_keywords(df, 1, FILTER_NAME_KEYWORDS)

        print("[data_processor] 步骤5: 过滤品牌(排除Jadore)...")
        df = filter_brand(df, BRAND_COLUMN_INDEX, FILTER_BRANDS)

        print("[data_processor] 步骤6: 过滤商品代码尾缀(排除Z99)...")
        df = filter_sku_suffix(df, SKU_COLUMN_INDEX, FILTER_SKU_SUFFIX)

        print("[data_processor] 步骤7: 过滤商品代码前缀(排除K,R开头)...")
        df = filter_sku_prefix(df, SKU_COLUMN_INDEX, FILTER_SKU_PREFIX)

        print("[data_processor] 步骤8: A列分列处理...")
        df = split_column(df, 0, ["\t", ";", ",", " "])

        print("[data_processor] 步骤9: 选择目标列...")
        df = df.iloc[:, [0, 1, 9]]
        print(f"[data_processor] 选择列后: {len(df)} 行, 列名: {list(df.columns)}")

        print("[data_processor] 步骤10: 重命名列...")
        df.columns = ["货号", "商品名称", "可销数"]
        print(f"[data_processor] 新列名: {list(df.columns)}")

        print("[data_processor] 步骤11: 可销数转换为数值类型...")
        df = convert_column_to_number(df, "可销数", default=0)

        print("[data_processor] 步骤12: 读取价格信息表...")
        price_df = read_excel(PRICE_PATH, PRICE_SHEET_NAME)

        print("[data_processor] 步骤13: VLOOKUP匹配价格等级...")
        df = vlookup_match(df, price_df, "货号", 1, 3)

        print("[data_processor] 步骤14: 清理异常值...")
        df = clean_abnormal_values(df, "货号等级", "-2146826246", "")

        print("[data_processor] 步骤15: 选择输出列...")
        df = df[OUTPUT_COLUMNS]
        print(f"[data_processor] 输出列: {list(df.columns)}")

        print("[data_processor] 步骤16: 转换为字典列表...")
        records = convert_to_records(df)

        print("[data_processor] 步骤17: 分批处理...")
        batches = batch_data(records, BATCH_SIZE)

        print("=" * 60)
        print("[data_processor] 数据处理完成!")
        print(
            f"[data_processor] 最终结果: {len(records)} 行, {len(df.columns)} 列, 共 {len(batches)} 批"
        )
        print("=" * 60)

        return {
            "success": True,
            "data": batches,
            "row_count": len(records),
            "column_count": len(df.columns),
            "batch_count": len(batches),
        }

    except Exception as e:
        print(f"[data_processor] 错误: 数据处理失败 - {str(e)}")
        import traceback

        print(f"[data_processor] 错误详情: {traceback.format_exc()}")
        return {
            "success": False,
            "error": str(e),
            "data": [],
            "row_count": 0,
            "column_count": 0,
        }


def main(args):
    return print(process_stockout_data())


if __name__ == "__main__":
    main(None)
