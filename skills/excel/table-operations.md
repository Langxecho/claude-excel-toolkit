# 表格操作技术参考

本文档包含扩列、删列、上色、合并、拆分、筛选等常用表格操作的完整技术方案。

所有操作都必须遵守 SKILL.md 中的通用规范（编码、安全保存、操作前确认）。

---

## 通用代码基础

```python
import os
import sys
import datetime
from openpyxl import load_workbook, Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter, column_index_from_string

sys.stdout.reconfigure(encoding='utf-8')

def safe_save(wb, original_path, suffix="processed"):
    """安全保存工作簿，文件被占用时自动创建新文件"""
    try:
        wb.save(original_path)
        return original_path
    except PermissionError:
        dir_name = os.path.dirname(original_path)
        base_name = os.path.splitext(os.path.basename(original_path))[0]
        ext = os.path.splitext(original_path)[1]
        timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        new_path = os.path.join(dir_name, f"{base_name}_{suffix}_{timestamp}{ext}")
        wb.save(new_path)
        print(f"⚠ 原文件被占用，已保存到新文件: {new_path}")
        return new_path

def find_col_by_name(ws, col_name):
    """根据列名查找列号（1-based），找不到返回 None"""
    for c in range(1, ws.max_column + 1):
        if ws.cell(row=1, column=c).value == col_name:
            return c
    return None

def get_col_index(ws, col_ref):
    """
    智能解析列引用，支持：
    - 列名字符串: "原图"
    - 列号数字: 3
    - 字母列号: "C"
    返回 1-based 列号
    """
    if isinstance(col_ref, int):
        return col_ref
    if isinstance(col_ref, str):
        # 先尝试作为列名查找
        idx = find_col_by_name(ws, col_ref)
        if idx:
            return idx
        # 再尝试作为字母列号
        if col_ref.isalpha() and len(col_ref) <= 3:
            try:
                return column_index_from_string(col_ref.upper())
            except:
                pass
    return None
```

---

## 一、表格信息概览

```python
def overview(xlsx_path):
    """展示表格结构概览"""
    wb = load_workbook(xlsx_path)

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        print(f"=== Sheet: {sheet_name} ===")
        print(f"  行数: {ws.max_row}（含表头）, 数据行: {ws.max_row - 1}")
        print(f"  列数: {ws.max_column}")

        # 列名
        print(f"  列名:")
        for c in range(1, ws.max_column + 1):
            val = ws.cell(row=1, column=c).value
            letter = get_column_letter(c)
            print(f"    {letter}列 (第{c}列): {val}")

        # 图片分布
        from collections import defaultdict
        image_cols = defaultdict(int)
        for img in ws._images:
            col = img.anchor._from.col
            image_cols[col] += 1
        if image_cols:
            print(f"  图片分布:")
            for col, count in sorted(image_cols.items()):
                col_name = ws.cell(row=1, column=col+1).value or f"列{col}"
                print(f"    {col_name}: {count} 张")
        else:
            print(f"  图片: 无")

        # 数据预览（前3行）
        print(f"  数据预览（前3行文本内容）:")
        for row in range(2, min(5, ws.max_row + 1)):
            vals = []
            for c in range(1, ws.max_column + 1):
                v = ws.cell(row=row, column=c).value
                if v is not None:
                    s = str(v)[:50]
                    if len(str(v)) > 50:
                        s += "..."
                    vals.append(f"{ws.cell(row=1,column=c).value}={s}")
            if vals:
                print(f"    行{row}: {' | '.join(vals)}")
        print()
```

---

## 二、扩列（新增列）

```python
def add_column(xlsx_path, position, header_name, default_value=None):
    """
    在指定位置插入新列。

    参数:
        xlsx_path: 文件路径
        position: 插入位置，可以是：
            - 数字：列号（1-based），在该列前插入
            - "末尾"/"end"：在最后一列后追加
            - 列名字符串：在该列前插入
        header_name: 新列的表头名称
        default_value: 可选，为所有数据行填入的默认值
    """
    wb = load_workbook(xlsx_path)
    ws = wb[wb.sheetnames[0]]

    if position in ("末尾", "end", "最后"):
        col_index = ws.max_column + 1
        # 不需要 insert_cols，直接写入
    else:
        col_index = get_col_index(ws, position)
        if col_index is None:
            print(f"错误: 无法识别列位置 '{position}'")
            return
        ws.insert_cols(col_index)

    # 写表头
    ws.cell(row=1, column=col_index, value=header_name)

    # 写默认值
    if default_value is not None:
        for row in range(2, ws.max_row + 1):
            ws.cell(row=row, column=col_index, value=default_value)
        print(f"已为 {ws.max_row - 1} 行填入默认值: {default_value}")

    saved = safe_save(wb, xlsx_path)
    print(f"已在第 {col_index} 列插入新列 '{header_name}'，保存到: {saved}")
```

---

## 三、删列

```python
def delete_column(xlsx_path, col_ref):
    """
    删除指定列。

    参数:
        col_ref: 列号（数字）、列名（字符串）或字母列号（如 "C"）
    """
    wb = load_workbook(xlsx_path)
    ws = wb[wb.sheetnames[0]]

    col_index = get_col_index(ws, col_ref)
    if col_index is None:
        print(f"错误: 无法识别列 '{col_ref}'")
        return

    col_name = ws.cell(row=1, column=col_index).value
    print(f"即将删除第 {col_index} 列 (列名: {col_name})")

    # 检查该列是否有图片
    img_count = sum(1 for img in ws._images if img.anchor._from.col == col_index - 1)
    if img_count > 0:
        print(f"⚠ 该列包含 {img_count} 张图片，删除后图片也会被移除")

    ws.delete_cols(col_index)
    saved = safe_save(wb, xlsx_path)
    print(f"已删除列 '{col_name}'，保存到: {saved}")
```

---

## 四、批量填写内容

```python
def batch_fill(xlsx_path, col_ref, value, start_row=2, end_row=None):
    """
    向指定列批量填写内容。

    参数:
        col_ref: 目标列（列名/列号/字母列号）
        value: 要填写的内容
        start_row: 起始行（默认2，跳过表头）
        end_row: 结束行（默认到最后一行）
    """
    wb = load_workbook(xlsx_path)
    ws = wb[wb.sheetnames[0]]

    col_index = get_col_index(ws, col_ref)
    if col_index is None:
        print(f"错误: 无法识别列 '{col_ref}'")
        return

    if end_row is None:
        end_row = ws.max_row

    count = 0
    for row in range(start_row, end_row + 1):
        ws.cell(row=row, column=col_index, value=value)
        count += 1

    saved = safe_save(wb, xlsx_path)
    col_name = ws.cell(row=1, column=col_index).value
    print(f"已向列 '{col_name}' 的第 {start_row}-{end_row} 行填入 '{value}'，共 {count} 个单元格")
    print(f"保存到: {saved}")
```

---

## 五、单元格上色

### 指定范围上色

```python
def color_range(xlsx_path, col_ref, color_hex, start_row=2, end_row=None, target="background"):
    """
    对指定列范围的单元格上色。

    参数:
        col_ref: 目标列
        color_hex: 颜色十六进制，如 "FF0000"（红色），不含#号
        start_row: 起始行
        end_row: 结束行
        target: "background"（背景色）或 "font"（字体色）
    """
    wb = load_workbook(xlsx_path)
    ws = wb[wb.sheetnames[0]]

    col_index = get_col_index(ws, col_ref)
    if col_index is None:
        print(f"错误: 无法识别列 '{col_ref}'")
        return

    if end_row is None:
        end_row = ws.max_row

    # 确保颜色值是 6 位或 8 位（带 alpha）
    color_hex = color_hex.lstrip('#')
    if len(color_hex) == 6:
        color_hex = "FF" + color_hex  # 加上不透明度前缀

    count = 0
    for row in range(start_row, end_row + 1):
        cell = ws.cell(row=row, column=col_index)
        if target == "background":
            cell.fill = PatternFill(start_color=color_hex, end_color=color_hex, fill_type="solid")
        elif target == "font":
            cell.font = Font(color=color_hex)
        count += 1

    saved = safe_save(wb, xlsx_path)
    print(f"已为 {count} 个单元格设置{('背景色' if target=='background' else '字体色')}: #{color_hex}")
    print(f"保存到: {saved}")
```

### 条件上色

```python
def conditional_color(xlsx_path, col_ref, rules):
    """
    根据单元格内容关键词条件上色。

    参数:
        col_ref: 目标列
        rules: 规则列表，每项为 (关键词, 颜色hex, 目标)
               例: [("失败", "FF0000", "background"), ("通过", "00FF00", "background")]
    """
    wb = load_workbook(xlsx_path)
    ws = wb[wb.sheetnames[0]]

    col_index = get_col_index(ws, col_ref)
    if col_index is None:
        print(f"错误: 无法识别列 '{col_ref}'")
        return

    stats = {keyword: 0 for keyword, _, _ in rules}

    for row in range(2, ws.max_row + 1):
        cell = ws.cell(row=row, column=col_index)
        cell_value = str(cell.value) if cell.value else ""

        for keyword, color_hex, target in rules:
            if keyword in cell_value:
                color = color_hex.lstrip('#')
                if len(color) == 6:
                    color = "FF" + color
                if target == "background":
                    cell.fill = PatternFill(start_color=color, end_color=color, fill_type="solid")
                elif target == "font":
                    cell.font = Font(color=color)
                stats[keyword] += 1
                break  # 每个单元格只匹配第一条规则

    saved = safe_save(wb, xlsx_path)
    print(f"条件上色完成:")
    for keyword, count in stats.items():
        print(f"  '{keyword}': 命中 {count} 个单元格")
    print(f"保存到: {saved}")
```

---

## 六、表格合并

```python
def merge_tables(file_list, output_path):
    """
    将多个 xlsx 文件合并为一个。

    参数:
        file_list: xlsx 文件路径列表
        output_path: 输出文件路径
    """
    if not file_list:
        print("错误: 文件列表为空")
        return

    # 以第一个文件为基准
    wb_out = load_workbook(file_list[0])
    ws_out = wb_out[wb_out.sheetnames[0]]

    base_headers = []
    for c in range(1, ws_out.max_column + 1):
        base_headers.append(ws_out.cell(row=1, column=c).value)
    print(f"基准表头: {base_headers}")

    total_rows = ws_out.max_row - 1  # 不含表头
    current_row = ws_out.max_row + 1

    for filepath in file_list[1:]:
        wb_src = load_workbook(filepath)
        ws_src = wb_src[wb_src.sheetnames[0]]

        # 检查列结构
        src_headers = []
        for c in range(1, ws_src.max_column + 1):
            src_headers.append(ws_src.cell(row=1, column=c).value)

        if src_headers != base_headers:
            print(f"⚠ 文件 {os.path.basename(filepath)} 的列结构不同:")
            print(f"  基准: {base_headers}")
            print(f"  该表: {src_headers}")
            print(f"  将按列位置合并（可能存在错位）")

        # 复制数据行
        added = 0
        for row in range(2, ws_src.max_row + 1):
            for c in range(1, ws_src.max_column + 1):
                ws_out.cell(row=current_row, column=c, value=ws_src.cell(row=row, column=c).value)
            current_row += 1
            added += 1

        total_rows += added
        print(f"  合并 {os.path.basename(filepath)}: {added} 行")

    wb_out.save(output_path)
    print(f"\n合并完成! 共 {total_rows} 行数据（不含表头），保存到: {output_path}")
```

---

## 七、表格拆分

```python
def split_table(xlsx_path, col_ref, output_dir=None):
    """
    按指定列的值将表格拆分为多个文件。

    参数:
        col_ref: 拆分依据的列
        output_dir: 输出目录，默认在原文件同目录下创建 "拆分结果" 文件夹
    """
    wb = load_workbook(xlsx_path)
    ws = wb[wb.sheetnames[0]]

    col_index = get_col_index(ws, col_ref)
    if col_index is None:
        print(f"错误: 无法识别列 '{col_ref}'")
        return

    if output_dir is None:
        output_dir = os.path.join(os.path.dirname(xlsx_path), "拆分结果")
    os.makedirs(output_dir, exist_ok=True)

    # 收集表头
    headers = []
    for c in range(1, ws.max_column + 1):
        headers.append(ws.cell(row=1, column=c).value)

    # 按列值分组
    from collections import defaultdict
    groups = defaultdict(list)
    for row in range(2, ws.max_row + 1):
        key = str(ws.cell(row=row, column=col_index).value or "空值")
        row_data = []
        for c in range(1, ws.max_column + 1):
            row_data.append(ws.cell(row=row, column=c).value)
        groups[key].append(row_data)

    # 为每个分组创建新文件
    col_name = ws.cell(row=1, column=col_index).value
    for group_key, rows in groups.items():
        wb_new = Workbook()
        ws_new = wb_new.active
        # 写表头
        for c, h in enumerate(headers, 1):
            ws_new.cell(row=1, column=c, value=h)
        # 写数据
        for r, row_data in enumerate(rows, 2):
            for c, val in enumerate(row_data, 1):
                ws_new.cell(row=r, column=c, value=val)

        safe_name = re.sub(r'[\\/*?:"<>|]', '_', group_key)
        out_path = os.path.join(output_dir, f"{safe_name}.xlsx")
        wb_new.save(out_path)
        print(f"  {group_key}: {len(rows)} 行 → {out_path}")

    print(f"\n拆分完成! 按列 '{col_name}' 拆分为 {len(groups)} 个文件，保存到: {output_dir}")
```

---

## 八、行筛选导出

```python
def filter_export(xlsx_path, col_ref, keyword, output_path=None, mode="contains"):
    """
    按条件筛选行并导出。

    参数:
        col_ref: 筛选依据的列
        keyword: 筛选关键词
        output_path: 输出路径，默认自动生成
        mode: 匹配模式 "contains"(包含) / "equals"(完全匹配) / "not_contains"(不包含)
    """
    wb = load_workbook(xlsx_path)
    ws = wb[wb.sheetnames[0]]

    col_index = get_col_index(ws, col_ref)
    if col_index is None:
        print(f"错误: 无法识别列 '{col_ref}'")
        return

    # 收集表头
    headers = []
    for c in range(1, ws.max_column + 1):
        headers.append(ws.cell(row=1, column=c).value)

    # 筛选
    matched_rows = []
    for row in range(2, ws.max_row + 1):
        cell_value = str(ws.cell(row=row, column=col_index).value or "")
        match = False
        if mode == "contains":
            match = keyword in cell_value
        elif mode == "equals":
            match = cell_value == keyword
        elif mode == "not_contains":
            match = keyword not in cell_value

        if match:
            row_data = []
            for c in range(1, ws.max_column + 1):
                row_data.append(ws.cell(row=row, column=c).value)
            matched_rows.append(row_data)

    if not matched_rows:
        print(f"未找到匹配 '{keyword}' 的数据行")
        return

    # 创建新工作簿
    wb_new = Workbook()
    ws_new = wb_new.active
    for c, h in enumerate(headers, 1):
        ws_new.cell(row=1, column=c, value=h)
    for r, row_data in enumerate(matched_rows, 2):
        for c, val in enumerate(row_data, 1):
            ws_new.cell(row=r, column=c, value=val)

    if output_path is None:
        base = os.path.splitext(xlsx_path)[0]
        output_path = f"{base}_筛选_{keyword}.xlsx"

    wb_new.save(output_path)
    col_name = ws.cell(row=1, column=col_index).value
    print(f"筛选完成! 列 '{col_name}' {mode} '{keyword}': 命中 {len(matched_rows)} 行")
    print(f"保存到: {output_path}")
```

---

## 九、特定行上色

当用户需要对特定行（而非整列）上色时：

```python
def color_rows(xlsx_path, row_numbers, color_hex, start_col=1, end_col=None):
    """
    对指定行号的整行上色。

    参数:
        row_numbers: 行号列表，如 [2, 5, 8]
        color_hex: 颜色十六进制
        start_col: 起始列（默认1）
        end_col: 结束列（默认到最后一列）
    """
    wb = load_workbook(xlsx_path)
    ws = wb[wb.sheetnames[0]]

    if end_col is None:
        end_col = ws.max_column

    color = color_hex.lstrip('#')
    if len(color) == 6:
        color = "FF" + color

    fill = PatternFill(start_color=color, end_color=color, fill_type="solid")

    for row in row_numbers:
        for col in range(start_col, end_col + 1):
            ws.cell(row=row, column=col).fill = fill

    saved = safe_save(wb, xlsx_path)
    print(f"已为第 {row_numbers} 行上色: #{color_hex}")
    print(f"保存到: {saved}")
```
