# Excel 列宽自动调整脚本 - 使用手册（通用版）

## 📋 目录
1. [脚本功能](#脚本功能)
2. [安装要求](#安装要求)
3. [快速开始](#快速开始)
4. [详细使用说明](#详细使用说明)
5. [使用模式](#使用模式)
6. [常见问题](#常见问题)
7. [示例](#示例)

---

## 🎯 脚本功能

这个脚本可以自动调整 Excel 文件中的列宽，让所有内容完整显示，无需手动拖动调整。

**主要特点：**
- ✅ 智能计算列宽（中文字符占 2 个单位，英文占 1 个单位）
- ✅ 自动适应内容长度
- ✅ 可设置最小和最大列宽限制
- ✅ **支持自动处理所有 sheet**（新功能）
- ✅ **支持批量处理指定的多个 sheet**（新功能）
- ✅ 完善的错误提示

---

## 💻 安装要求

### 1. Python 版本
- Python 3.6 或更高版本

### 2. 安装依赖库
在终端或命令提示符中运行：
```bash
pip install openpyxl
```

---

## 🚀 快速开始

### 步骤 1: 打开脚本文件
用文本编辑器或 VS Code 打开 `excel整理列宽脚本.py`

### 步骤 2: 修改配置
找到代码中的"配置区域"（大约在第 126-149 行），修改以下参数：

```python
# Excel 文件路径
FILE_PATH = r"C:\Users\user\Desktop\新建 XLSX 工作表 (2).xlsx"

# 处理模式（True=处理所有sheet, False=只处理指定sheet）
PROCESS_ALL_SHEETS = True

# 当 PROCESS_ALL_SHEETS = False 时，指定要处理的 sheet
SHEET_INDICES = [0, 1, 2]

# 最小列宽
MIN_WIDTH = 10

# 最大列宽
MAX_WIDTH = 60
```

### 步骤 3: 关闭 Excel 文件
**重要：** 在运行脚本前，请确保目标 Excel 文件已关闭

### 步骤 4: 运行脚本
在终端中运行：
```bash
python "d:\脚本\excel整理列宽脚本.py"
```

或者在 VS Code 中按 `F5` 运行

---

## 📖 详细使用说明

### 配置参数详解

#### 1. FILE_PATH（文件路径）

**作用：** 指定要处理的 Excel 文件路径

**格式：**
- 使用原始字符串（推荐）：`r"C:\Users\user\Desktop\file.xlsx"`
- 或使用双反斜杠：`"C:\\Users\\user\\Desktop\\file.xlsx"`
- 或使用正斜杠：`"C:/Users/user/Desktop/file.xlsx"`

**示例：**
```python
# 正确 ✓
FILE_PATH = r"C:\Users\user\Desktop\数据.xlsx"
FILE_PATH = "C:/Users/user/Desktop/数据.xlsx"

# 错误 ✗（反斜杠会被当作转义字符）
FILE_PATH = "C:\Users\user\Desktop\数据.xlsx"
```

#### 2. PROCESS_ALL_SHEETS（处理模式）⭐ 新功能

**作用：** 决定是处理所有 sheet 还是只处理指定的 sheet

**说明：**
- `True`（推荐）：自动处理 Excel 文件中的所有 sheet
- `False`：只处理 `SHEET_INDICES` 中指定的 sheet

**示例：**
```python
# 处理所有 sheet（推荐）
PROCESS_ALL_SHEETS = True

# 只处理指定的 sheet
PROCESS_ALL_SHEETS = False
```

#### 3. SHEET_INDICES（sheet 索引列表）⭐ 新功能

**作用：** 当 `PROCESS_ALL_SHEETS = False` 时，指定要处理哪些 sheet

**说明：**
- 索引从 0 开始
- 可以指定多个 sheet
- 格式为列表：`[0, 1, 2]`

**示例：**
```python
SHEET_INDICES = [0]        # 只处理第1个sheet
SHEET_INDICES = [1]        # 只处理第2个sheet
SHEET_INDICES = [0, 2]     # 处理第1个和第3个sheet
SHEET_INDICES = [1, 2, 3]  # 处理第2、3、4个sheet
```

#### 4. MIN_WIDTH（最小列宽）

**作用：** 设置列的最小宽度

**说明：**
- 即使列内容很短，列宽也不会小于这个值
- 默认值：10
- 建议范围：8-15

**示例：**
```python
MIN_WIDTH = 10   # 最小列宽为 10
MIN_WIDTH = 12   # 最小列宽为 12（列会更宽一些）
```

#### 5. MAX_WIDTH（最大列宽）

**作用：** 设置列的最大宽度

**说明：**
- 即使列内容很长，列宽也不会超过这个值
- 超出部分会自动换行（如果单元格设置了自动换行）
- 默认值：60
- 建议范围：40-80

**示例：**
```python
MAX_WIDTH = 60   # 最大列宽为 60
MAX_WIDTH = 50   # 最大列宽为 50（限制更严格）
```

---

## 🔄 使用模式

### 模式 1：自动处理所有 sheet（推荐）⭐

**配置：**
```python
FILE_PATH = r"C:\Users\user\Desktop\数据.xlsx"
PROCESS_ALL_SHEETS = True  # 处理所有 sheet
MIN_WIDTH = 10
MAX_WIDTH = 60
```

**运行结果：**
```
==================================================
Excel 列宽自动调整脚本（通用版）
==================================================

正在打开文件: C:\Users\user\Desktop\数据.xlsx
文件包含 3 个 sheet: ['Sheet1', 'Sheet2', 'Sheet3']

模式：处理所有 sheet
--------------------------------------------------
  正在处理 sheet: Sheet1
    列 A: 宽度设为 15
    列 B: 宽度设为 20
    ...

  正在处理 sheet: Sheet2
    列 A: 宽度设为 12
    列 B: 宽度设为 18
    ...

  正在处理 sheet: Sheet3
    列 A: 宽度设为 16
    列 B: 宽度设为 22
    ...

--------------------------------------------------
正在保存文件...
完成！列宽已调整

==================================================
任务完成！
==================================================
```

**优点：**
- ✅ 一次性处理所有 sheet，省时省力
- ✅ 不需要记住 sheet 的索引
- ✅ 适合整理整个 Excel 文件

---

### 模式 2：只处理指定的 sheet

**配置：**
```python
FILE_PATH = r"C:\Users\user\Desktop\数据.xlsx"
PROCESS_ALL_SHEETS = False  # 只处理指定 sheet
SHEET_INDICES = [0, 2]      # 处理第1个和第3个sheet
MIN_WIDTH = 10
MAX_WIDTH = 60
```

**运行结果：**
```
==================================================
Excel 列宽自动调整脚本（通用版）
==================================================

正在打开文件: C:\Users\user\Desktop\数据.xlsx
文件包含 3 个 sheet: ['Sheet1', 'Sheet2', 'Sheet3']

模式：处理指定的 sheet (索引: [0, 2])
--------------------------------------------------
  正在处理 sheet: Sheet1
    列 A: 宽度设为 15
    列 B: 宽度设为 20
    ...

  正在处理 sheet: Sheet3
    列 A: 宽度设为 16
    列 B: 宽度设为 22
    ...

--------------------------------------------------
正在保存文件...
完成！列宽已调整

==================================================
任务完成！
==================================================
```

**优点：**
- ✅ 精确控制要处理的 sheet
- ✅ 节省处理时间（跳过不需要的 sheet）
- ✅ 适合只需要调整部分 sheet 的情况

---

## ❓ 常见问题

### Q1: 运行时提示"Permission denied"错误

**原因：** Excel 文件正在被其他程序打开

**解决方法：**
1. 关闭桌面上打开的 Excel 文件
2. 确保 Excel 软件已完全关闭
3. 重新运行脚本

---

### Q2: 提示"找不到文件"错误

**原因：** 文件路径不正确

**解决方法：**
1. 检查文件路径是否正确
2. 确保使用了 `r"..."` 格式（原始字符串）
3. 检查文件名是否正确（包括扩展名 .xlsx）

**正确示例：**
```python
FILE_PATH = r"C:\Users\user\Desktop\新建 XLSX 工作表 (2).xlsx"
```

---

### Q3: 列宽调整后还是显示不全

**可能原因：**
- 最大列宽限制太小
- 单元格内容特别长

**解决方法：**
1. 增加 `MAX_WIDTH` 的值（例如改为 80 或 100）
2. 或者手动调整那几列的宽度

```python
MAX_WIDTH = 80  # 增大最大列宽
```

---

### Q4: 如何只处理某几个特定的 sheet？

**解决方法：**
1. 设置 `PROCESS_ALL_SHEETS = False`
2. 在 `SHEET_INDICES` 中列出要处理的 sheet 索引

```python
PROCESS_ALL_SHEETS = False
SHEET_INDICES = [1, 3, 5]  # 处理第2、4、6个sheet
```

---

### Q5: 如何知道我的 sheet 索引是多少？

**方法 1：** 运行脚本时会显示所有 sheet 名称
```
文件包含 3 个 sheet: ['销售', '库存', '统计']
```
- '销售' 的索引是 0
- '库存' 的索引是 1
- '统计' 的索引是 2

**方法 2：** 在 Excel 中查看，从左到右第一个 sheet 是索引 0

---

### Q6: 中文文件名或路径出现问题

**解决方法：**
1. 确保在文件路径前加 `r` 前缀
2. 或者使用正斜杠 `/` 代替反斜杠 `\`

```python
# 方法 1（推荐）
FILE_PATH = r"C:\用户\桌面\数据.xlsx"

# 方法 2
FILE_PATH = "C:/用户/桌面/数据.xlsx"
```

---

## 📝 示例

### 示例 1: 处理所有 sheet（最常用）⭐

**场景：** 整理一个包含多个 sheet 的 Excel 报表

**配置：**
```python
FILE_PATH = r"C:\Users\user\Desktop\季度报表.xlsx"
PROCESS_ALL_SHEETS = True
MIN_WIDTH = 10
MAX_WIDTH = 60
```

**运行：**
```bash
python "d:\脚本\excel整理列宽脚本.py"
```

**结果：** 所有 sheet 的列宽都会被自动调整

---

### 示例 2: 只处理第 2 个 sheet

**场景：** 只需要调整"销售数据" sheet，其他 sheet 不需要改动

**配置：**
```python
FILE_PATH = r"D:\工作文件\年度统计.xlsx"
PROCESS_ALL_SHEETS = False
SHEET_INDICES = [1]  # 只处理第2个sheet
MIN_WIDTH = 10
MAX_WIDTH = 60
```

---

### 示例 3: 批量处理多个指定 sheet

**场景：** 需要调整第 1、3、5 个 sheet，跳过其他 sheet

**配置：**
```python
FILE_PATH = r"C:\Documents\客户数据.xlsx"
PROCESS_ALL_SHEETS = False
SHEET_INDICES = [0, 2, 4]  # 第1、3、5个sheet
MIN_WIDTH = 12
MAX_WIDTH = 80
```

---

### 示例 4: 处理包含长文本的表格

**场景：** 表格中有很长的评论或描述文字

**配置：**
```python
FILE_PATH = r"C:\Documents\客户反馈.xlsx"
PROCESS_ALL_SHEETS = True
MIN_WIDTH = 10
MAX_WIDTH = 100  # 允许更宽的列
```

---

### 示例 5: 在代码中直接调用函数

**场景：** 在其他 Python 脚本中使用这个功能

```python
from excel整理列宽脚本 import adjust_excel_columns

# 调整所有 sheet
adjust_excel_columns(
    file_path=r"C:\Users\user\Desktop\数据.xlsx",
    process_all_sheets=True,
    min_width=10,
    max_width=60
)

# 或者只调整指定 sheet
adjust_excel_columns(
    file_path=r"C:\Users\user\Desktop\数据.xlsx",
    process_all_sheets=False,
    sheet_indices=[0, 2],
    min_width=10,
    max_width=60
)
```

---

## 🔧 高级技巧

### 技巧 1: 批量处理多个文件

如果需要处理多个 Excel 文件，可以创建一个列表循环：

```python
# 在脚本末尾添加
file_list = [
    r"C:\Users\user\Desktop\文件1.xlsx",
    r"C:\Users\user\Desktop\文件2.xlsx",
    r"C:\Users\user\Desktop\文件3.xlsx"
]

for file in file_list:
    print(f"\n处理文件: {file}")
    adjust_excel_columns(file, process_all_sheets=True)
```

---

### 技巧 2: 不同 sheet 使用不同的列宽设置

如果需要对不同 sheet 使用不同的列宽限制，可以多次调用：

```python
# 处理第1个sheet，使用小列宽
adjust_excel_columns(
    file_path=FILE_PATH,
    process_all_sheets=False,
    sheet_indices=[0],
    max_width=40
)

# 处理第2个sheet，使用大列宽
adjust_excel_columns(
    file_path=FILE_PATH,
    process_all_sheets=False,
    sheet_indices=[1],
    max_width=100
)
```

---

## 📊 对比：通用版 vs 旧版

| 功能 | 旧版 | 通用版 ⭐ |
|------|------|----------|
| 处理单个 sheet | ✅ | ✅ |
| 处理所有 sheet | ❌ | ✅ |
| 批量处理指定 sheet | ❌ | ✅ |
| 智能列宽计算 | ✅ | ✅ |
| 中文字符优化 | ✅ | ✅ |
| 错误处理 | ✅ | ✅ |

---

## 📞 获取帮助

如果遇到问题：
1. 仔细阅读错误提示信息
2. 检查配置参数是否正确
3. 确保 Excel 文件已关闭
4. 确保已安装 openpyxl 库
5. 参考本手册的"常见问题"部分

---

## 📄 版本信息

- 版本：2.0（通用版）
- 更新日期：2026-01-20
- 兼容 Python 版本：3.6+
- 主要更新：
  - ✨ 新增：自动处理所有 sheet
  - ✨ 新增：批量处理指定的多个 sheet
  - 🔧 改进：更清晰的输出信息
  - 📚 改进：更完善的使用手册

---

## 🎯 快速参考

**处理所有 sheet（推荐）：**
```python
PROCESS_ALL_SHEETS = True
```

**只处理第 2 个 sheet：**
```python
PROCESS_ALL_SHEETS = False
SHEET_INDICES = [1]
```

**处理第 1、3、5 个 sheet：**
```python
PROCESS_ALL_SHEETS = False
SHEET_INDICES = [0, 2, 4]
```

**运行脚本：**
```bash
python "d:\脚本\excel整理列宽脚本.py"
```

---

**祝使用愉快！** 🎉
