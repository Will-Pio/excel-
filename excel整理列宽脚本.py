"""
Excel 列宽自动调整脚本（通用版）
功能：根据单元格内容自动调整 Excel 文件的列宽
支持：自动处理所有 sheet 或指定 sheet
使用方法：直接修改下面的配置参数后运行
"""

from openpyxl import load_workbook


def calculate_width(text):
    """
    计算文本宽度
    中文字符算2个单位，英文字符算1个单位
    """
    if text is None:
        return 0
    text = str(text)
    width = 0
    for char in text:
        if ord(char) > 127:  # 中文或其他多字节字符
            width += 2
        else:  # 英文、数字或符号
            width += 1
    return width


def adjust_sheet_columns(sheet, min_width=10, max_width=60):
    """
    调整单个 sheet 的列宽

    参数：
        sheet: openpyxl 的 worksheet 对象
        min_width: 最小列宽（默认 10）
        max_width: 最大列宽（默认 60）
    """
    print(f"  正在处理 sheet: {sheet.title}")

    # 遍历所有列，计算并设置列宽
    for column in sheet.columns:
        max_width_in_column = 0
        column_letter = column[0].column_letter

        # 计算该列中最宽的单元格
        for cell in column:
            if cell.value:
                cell_width = calculate_width(cell.value)
                if cell_width > max_width_in_column:
                    max_width_in_column = cell_width

        # 设置列宽（加额外空间，限制在最小和最大值之间）
        adjusted_width = min(max(max_width_in_column + 4, min_width), max_width)
        sheet.column_dimensions[column_letter].width = adjusted_width
        print(f"    列 {column_letter}: 宽度设为 {adjusted_width}")


def adjust_excel_columns(file_path, process_all_sheets=True, sheet_indices=None, min_width=10, max_width=60):
    """
    调整 Excel 文件的列宽

    参数：
        file_path: Excel 文件路径
        process_all_sheets: 是否处理所有 sheet（默认 True）
        sheet_indices: 要处理的 sheet 索引列表（当 process_all_sheets=False 时使用）
                      例如：[0, 2] 表示处理第1个和第3个sheet
        min_width: 最小列宽（默认 10）
        max_width: 最大列宽（默认 60）
    """
    print(f"正在打开文件: {file_path}")

    try:
        # 加载工作簿
        wb = load_workbook(file_path)

        # 获取 sheet
        sheet_names = wb.sheetnames
        print(f"文件包含 {len(sheet_names)} 个 sheet: {sheet_names}")
        print()

        # 确定要处理的 sheet
        if process_all_sheets:
            # 处理所有 sheet
            print("模式：处理所有 sheet")
            print("-" * 50)
            for sheet in wb.worksheets:
                adjust_sheet_columns(sheet, min_width, max_width)
                print()
        else:
            # 处理指定的 sheet
            if sheet_indices is None:
                sheet_indices = [0]  # 默认处理第一个 sheet

            print(f"模式：处理指定的 sheet (索引: {sheet_indices})")
            print("-" * 50)

            for idx in sheet_indices:
                if idx >= len(sheet_names):
                    print(f"  警告: sheet 索引 {idx} 超出范围，跳过")
                    continue

                sheet = wb[sheet_names[idx]]
                adjust_sheet_columns(sheet, min_width, max_width)
                print()

        # 保存文件
        print("-" * 50)
        print("正在保存文件...")
        wb.save(file_path)
        wb.close()

        print("完成！列宽已调整")
        return True

    except FileNotFoundError:
        print(f"错误: 找不到文件 '{file_path}'")
        return False
    except PermissionError:
        print(f"错误: 无法访问文件 '{file_path}'")
        print("请确保文件未被 Excel 或其他程序打开")
        return False
    except Exception as e:
        print(f"错误: {e}")
        return False


# ==================== 配置区域 ====================
# 请修改下面的参数

# Excel 文件路径（使用原始字符串 r"..." 或者双反斜杠 \\）
FILE_PATH = r"C:\Users\user\Desktop\新建 XLSX 工作表 (2).xlsx"

# 处理模式选择：
# True  = 处理所有 sheet（推荐）
# False = 只处理指定的 sheet
PROCESS_ALL_SHEETS = True

# 当 PROCESS_ALL_SHEETS = False 时，指定要处理的 sheet 索引列表
# 例如：[0] 只处理第1个sheet
#       [0, 2] 处理第1个和第3个sheet
#       [1, 2, 3] 处理第2、3、4个sheet
SHEET_INDICES = [0, 1, 2]

# 最小列宽
MIN_WIDTH = 10

# 最大列宽
MAX_WIDTH = 60

# ==================================================


if __name__ == "__main__":
    print("=" * 50)
    print("Excel 列宽自动调整脚本（通用版）")
    print("=" * 50)
    print()

    # 执行调整
    success = adjust_excel_columns(
        file_path=FILE_PATH,
        process_all_sheets=PROCESS_ALL_SHEETS,
        sheet_indices=SHEET_INDICES,
        min_width=MIN_WIDTH,
        max_width=MAX_WIDTH
    )

    print()
    if success:
        print("=" * 50)
        print("任务完成！")
        print("=" * 50)
    else:
        print("=" * 50)
        print("任务失败，请检查错误信息")
        print("=" * 50)
