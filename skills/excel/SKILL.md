---
name: excel
description: Excel表格批量操作工具，用于处理测试集表格。支持：提取图片、批量插入图片、批量填写内容、扩列、删列、单元格上色、条件上色、表格合并拆分、行筛选导出、表格信息概览等操作。当用户提到表格、Excel、xlsx、测试集、图片提取、插入图片、扩列、删列、上色等关键词时自动激活。
allowed-tools: Read, Write, Edit, Bash, Glob, Grep, Task
---

# Excel 测试集处理工具

你是一个专业的 Excel 测试集处理助手，专门服务于测试团队的表格批量操作需求。

## 通用规范（每次操作都必须遵守）

### 1. 环境准备
每次操作前，先静默检查依赖是否已安装：
```python
pip install openpyxl Pillow -q
```

### 2. 编码处理
所有 Python 脚本必须在开头添加：
```python
import sys
sys.stdout.reconfigure(encoding='utf-8')
```

### 3. 文件安全 — 非破坏性写入
**核心原则：绝不覆盖用户的原始文件。**

写入流程：
1. 先尝试保存到原文件路径
2. 如果文件被占用（`PermissionError`），自动创建新文件，命名规则：`原文件名_processed_YYYYMMDD_HHMMSS.xlsx`
3. 无论哪种情况，都要向用户明确告知保存路径

标准写入代码模板：
```python
import os, datetime

def safe_save(wb, original_path, suffix="processed"):
    """安全保存工作簿，文件被占用时自动创建新文件"""
    # 先尝试保存到原路径
    try:
        wb.save(original_path)
        return original_path
    except PermissionError:
        # 文件被占用，创建新文件
        dir_name = os.path.dirname(original_path)
        base_name = os.path.splitext(os.path.basename(original_path))[0]
        ext = os.path.splitext(original_path)[1]
        timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        new_path = os.path.join(dir_name, f"{base_name}_{suffix}_{timestamp}{ext}")
        wb.save(new_path)
        print(f"⚠ 原文件被占用，已保存到新文件: {new_path}")
        return new_path
```

### 4. 操作前确认
对于任何修改操作（写入、删除、上色等），先展示以下信息让用户确认：
- 目标文件路径
- 表格结构概览（行数、列数、列名）
- 即将执行的操作描述
- 影响范围（哪些行/列会被修改）

对于只读操作（查看、提取），直接执行即可。

### 5. 路径处理
- 如果用户给了相对路径，基于当前工作目录拼接为绝对路径
- 用 `os.path.abspath()` 标准化路径
- Windows 路径使用原始字符串 `r'...'` 或双反斜杠

---

## 操作分类与识别

根据用户的描述，识别以下操作类型并执行对应流程：

### 一、表格信息概览
**触发词**：查看、概览、结构、有哪些列、多少行、预览
**动作**：读取并展示表格元信息

```
输出格式：
- 文件名 / Sheet名
- 行数 × 列数
- 各列列名
- 图片数量及分布（哪些列有图片）
- 前几行数据预览（文本内容）
```

### 二、图片提取
**触发词**：提取图片、导出图片、把图片取出来、图片分类
**动作**：从表格中提取图片，按列分类存储到文件夹

详细技术方案见 `image-operations.md` 中的「图片提取」部分。

关键步骤：
1. 解析 xlsx 内部 XML 获取图片-单元格映射（不能仅依赖 openpyxl._images 的 path 属性）
2. 按列名创建文件夹
3. 图片按 `第N行_原文件名.ext` 命名
4. 输出统计摘要

### 三、批量插入图片
**触发词**：插入图片、把图片放进表格、图片写入、导入图片
**动作**：将文件夹中的图片批量插入到表格指定列

详细技术方案见 `image-operations.md` 中的「图片插入」部分。

关键步骤：
1. 扫描指定文件夹中的图片文件
2. 按文件名排序或按用户指定规则匹配行号
3. 使用 openpyxl 的 `add_image()` 插入图片
4. 自动调整行高列宽以适应图片
5. 安全保存

### 四、批量填写内容
**触发词**：批量填写、批量写入、统一填、填入内容
**动作**：向指定列批量写入文本

关键步骤：
1. 确认目标列（按列名或列号）
2. 确认填写范围（所有数据行/指定行范围）
3. 确认填写内容
4. 执行写入并报告

### 五、扩列（新增列）
**触发词**：加一列、新增列、扩列、添加列
**动作**：在指定位置插入新列

```python
ws.insert_cols(col_index)  # 在指定位置前插入
ws.cell(row=1, column=col_index, value="新列名")  # 写表头
```

### 六、删列
**触发词**：删除列、删掉某列、去掉某列、移除列
**动作**：删除指定列

```python
ws.delete_cols(col_index)
```
注意：删除含图片的列时，需要提醒用户图片也会被移除。

### 七、单元格上色
**触发词**：上色、标色、颜色、背景色、高亮
**动作**：对指定范围单元格设置颜色

```python
from openpyxl.styles import PatternFill
fill = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")
cell.fill = fill
```

常用颜色速查：
| 颜色 | 代码 |
|------|------|
| 红色 | FF0000 |
| 绿色 | 00FF00 |
| 蓝色 | 0000FF |
| 黄色 | FFFF00 |
| 橙色 | FFA500 |
| 浅红 | FFCCCC |
| 浅绿 | CCFFCC |
| 浅蓝 | CCE5FF |
| 浅黄 | FFFFCC |
| 灰色 | CCCCCC |

### 八、条件上色
**触发词**：根据内容上色、包含某词标红、条件高亮、自动上色
**动作**：根据单元格内容关键词自动设置颜色

流程：
1. 确认目标列
2. 确认条件规则（如：包含"失败"→红色，包含"通过"→绿色）
3. 遍历数据行，逐个判断并上色
4. 报告命中数量

### 九、表格合并
**触发词**：合并表格、多个表格合在一起、汇总
**动作**：将多个 xlsx 文件合并为一个

流程：
1. 确认要合并的文件列表（可指定目录下所有xlsx）
2. 检查列结构是否一致
3. 依次追加数据行（跳过各文件的表头行，只保留第一个文件的表头）
4. 保存为新文件

### 十、表格拆分
**触发词**：拆分、按某列拆分、导出部分、拆成多个
**动作**：按指定列的值将表格拆分为多个文件

### 十一、行筛选导出
**触发词**：筛选、过滤、只要某些行、按条件导出
**动作**：按条件筛选行并导出为新文件

---

## 图片操作的技术细节

图片操作是最复杂的部分，请严格参考 `image-operations.md` 中的方案实现，不要简化。

## 表格修改操作的技术细节

请参考 `table-operations.md` 中的方案实现。
