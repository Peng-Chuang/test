import os
import pandas as pd
from tkinter import Tk, messagebox
from tkinter.filedialog import askdirectory, askopenfilename

def split_excel_sheets_to_files():
    """
    让用户选择一个 Excel 文件或文件夹，并将其中的多个 sheet 分离为独立的 Excel 文件。
    """
    # 隐藏主窗口
    Tk().withdraw()

    # 提示用户选择操作模式
    choice = messagebox.askquestion(
        "任务选择",
        "请选择任务：\n- 点击 '是' 来选择单个 Excel 文件。\n- 点击 '否' 来选择一个文件夹（处理所有 Excel 文件）。"
    )

    if choice == "yes":
        # 单个文件模式
        file_path = askopenfilename(
            title="选择一个 Excel 文件",
            filetypes=[("Excel 文件", "*.xlsx *.xls"), ("所有文件", "*.*")]
        )
        if not file_path:
            print("未选择文件，程序已退出。")
            return
        process_single_file(file_path)
    else:
        # 文件夹模式
        folder_path = askdirectory(title="选择包含 Excel 文件的文件夹")
        if not folder_path:
            print("未选择文件夹，程序已退出。")
            return
        process_folder(folder_path)

def process_single_file(file_path):
    """
    处理单个 Excel 文件，将每个 sheet 分离为独立的 Excel 文件。

    :param file_path: Excel 文件路径
    """
    try:
        # 获取文件所在的文件夹路径
        folder_path = os.path.dirname(file_path)

        # 读取 Excel 文件
        excel_file = pd.ExcelFile(file_path)

        # 遍历每个 sheet
        for sheet_name in excel_file.sheet_names:
            # 读取 sheet 数据
            sheet_data = pd.read_excel(file_path, sheet_name=sheet_name)

            # 构造新的文件名
            new_file_name = f"{sheet_name}.xlsx"
            new_file_path = os.path.join(folder_path, new_file_name)

            # 将 sheet 数据保存为独立的 Excel 文件
            sheet_data.to_excel(new_file_path, index=False, engine='openpyxl')
            print(f"已保存：{new_file_path}")

    except Exception as e:
        print(f"处理文件 {file_path} 时出错：{e}")

def process_folder(folder_path):
    """
    处理文件夹中的所有 Excel 文件，将每个文件的每个 sheet 分离为独立的 Excel 文件。

    :param folder_path: 包含 Excel 文件的文件夹路径
    """
    # 检查文件夹是否存在
    if not os.path.exists(folder_path):
        print(f"文件夹路径 {folder_path} 不存在！")
        return

    # 遍历文件夹中的所有文件
    for file_name in os.listdir(folder_path):
        # 确保只处理 Excel 文件（支持 .xlsx 和 .xls）
        if file_name.endswith(('.xlsx', '.xls')):
            file_path = os.path.join(folder_path, file_name)
            try:
                # 读取 Excel 文件
                excel_file = pd.ExcelFile(file_path)

                # 遍历每个 sheet
                for sheet_name in excel_file.sheet_names:
                    # 读取 sheet 数据
                    sheet_data = pd.read_excel(file_path, sheet_name=sheet_name)

                    # 构造新的文件名
                    new_file_name = f"{sheet_name}.xlsx"
                    new_file_path = os.path.join(folder_path, new_file_name)

                    # 将 sheet 数据保存为独立的 Excel 文件
                    sheet_data.to_excel(new_file_path, index=False, engine='openpyxl')
                    print(f"已保存：{new_file_path}")

            except Exception as e:
                print(f"处理文件 {file_name} 时出错：{e}")

# 示例用法
if __name__ == "__main__":
    split_excel_sheets_to_files()