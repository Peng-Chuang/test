import pandas as pd
import os
import re
from tkinter import Tk, filedialog
from tkinter.messagebox import showerror, showinfo


# 文件处理函数
def clean_sheet_name(name):
    """处理Excel工作表名称中的非法字符"""
    cleaned = re.sub(r'[\\/*?:[\]]', '', name)
    if len(cleaned) > 31:
        cleaned = cleaned[:31]
    return cleaned.strip() or "Sheet"


def clean_filename(name):
    """处理文件系统非法字符"""
    return re.sub(r'[\\/*?:"<>|]', '_', name).strip()


# 文件选择功能
def select_excel_file():
    """打开文件选择对话框"""
    root = Tk()
    root.withdraw()
    root.wm_attributes('-topmost', 1)

    file_types = [
        ('Excel 文件', '*.xlsx *.xls'),
        ('所有文件', '*.*')
    ]

    try:
        file_path = filedialog.askopenfilename(
            title='选择要拆分的Excel文件',
            filetypes=file_types
        )
        if not file_path:
            showinfo("提示", "已取消选择文件")
    except Exception as e:
        showerror("错误", f"文件选择失败：{str(e)}")
    finally:
        root.destroy()

    return file_path


# 核心处理逻辑
def split_excel_sheets(file_path):
    # try:
    excel_file = pd.ExcelFile(file_path)
    # except Exception as e:
    #     showerror("错误", f"文件读取失败: {str(e)}\n请确认：\n1. 文件未被其他程序占用\n2. 文件格式正确")
    #     return

    base_dir = os.path.dirname(file_path)
    original_name = os.path.splitext(os.path.basename(file_path))[0]
    output_dir = os.path.join(base_dir, f"{original_name}_拆分结果")

    # 创建专用输出目录
    os.makedirs(output_dir, exist_ok=True)

    success_count = 0
    for sheet_name in excel_file.sheet_names:
        try:
            df = pd.read_excel(excel_file, sheet_name=sheet_name)

            # 生成合法名称
            safe_sheet = clean_sheet_name(sheet_name)
            safe_filename = f"{clean_filename(sheet_name)}.xlsx"
            output_path = os.path.join(output_dir, safe_filename)

            # 避免覆盖已有文件
            counter = 1
            while os.path.exists(output_path):
                new_name = f"{clean_filename(sheet_name)}_{counter}.xlsx"
                output_path = os.path.join(output_dir, new_name)
                counter += 1

            # 保存文件
            df.to_excel(output_path, index=False, sheet_name=safe_sheet)
            success_count += 1
        except Exception as e:
            showerror("错误", f"处理工作表 [{sheet_name}] 时出错: {str(e)}")

    # 显示最终结果
    showinfo("完成", f"成功拆分 {success_count}/{len(excel_file.sheet_names)} 个工作表\n保存路径：{output_dir}")


# 主程序
if __name__ == "__main__":
    # 初始化界面
    root = Tk()
    root.withdraw()

    # 选择文件
    file_path = select_excel_file()

    # 执行处理
    if file_path:
        split_excel_sheets(file_path)

    # 清理资源
    root.destroy()