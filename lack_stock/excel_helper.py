# 使用提醒:
# 1. xbot包提供软件自动化、数据表格、Excel、日志、AI等功能
# 2. package包提供访问当前应用数据的功能，如获取元素、访问全局变量、获取资源文件等功能
# 3. 当此模块作为流程独立运行时执行main函数
# 4. 可视化流程中可以通过"调用模块"的指令使用此模块
# try:
#     import xbot
#     from xbot import print, sleep
#     from .import package
#     from .package import variables as glv
# except:
#     pass

import os
import shutil
from datetime import datetime

import pandas as pd


def read_csv_with_encoding(file_path: str, encodings: list) -> pd.DataFrame:
    print(f"[excel_helper] 开始读取CSV文件: {file_path}")
    for enc in encodings:
        try:
            df = pd.read_csv(file_path, encoding=enc)
            print(
                f"[excel_helper] 使用编码 {enc} 成功读取CSV，共 {len(df)} 行，{len(df.columns)} 列"
            )
            return df
        except UnicodeDecodeError:
            print(f"[excel_helper] 编码 {enc} 解码失败，尝试下一个编码")
            continue
    print(f"[excel_helper] 错误: 无法使用以下编码解码文件: {encodings}")
    raise ValueError(f"无法使用以下编码解码文件: {encodings}")


def read_excel(file_path: str, sheet_name: str = "Sheet1") -> pd.DataFrame:
    print(f"[excel_helper] 开始读取Excel文件: {file_path}, 工作表: {sheet_name}")
    df = pd.read_excel(file_path, sheet_name=sheet_name)
    print(f"[excel_helper] 成功读取Excel，共 {len(df)} 行，{len(df.columns)} 列")
    return df


def write_csv(df: pd.DataFrame, file_path: str, encoding: str = "utf-8") -> None:
    print(f"[excel_helper] 开始写入CSV文件: {file_path}, 编码: {encoding}")
    df.to_csv(file_path, index=False, encoding=encoding)
    print(f"[excel_helper] CSV文件写入完成，共写入 {len(df)} 行")


def backup_file(source_path: str) -> str:
    print(f"[excel_helper] 开始备份文件: {source_path}")
    if not os.path.exists(source_path):
        print(f"[excel_helper] 警告: 源文件不存在，跳过备份: {source_path}")
        return ""
    dir_name = os.path.dirname(source_path)
    file_name = os.path.basename(source_path)
    name, ext = os.path.splitext(file_name)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup_path = os.path.join(dir_name, f"{name}_备份_{timestamp}{ext}")
    shutil.copy2(source_path, backup_path)
    print(f"[excel_helper] 备份完成: {backup_path}")
    return backup_path
