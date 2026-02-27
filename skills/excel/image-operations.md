# 图片操作技术参考

本文档包含 Excel 图片提取和批量插入图片的完整技术方案。**必须严格按照本文档方案实现**，不可简化。

---

## 一、图片提取

### 为什么不能简单使用 openpyxl

openpyxl 的 `ws._images` 可以获取图片列表和锚点位置（row/col），但其 `image.path` 属性对所有图片都会返回相同值（如 `/xl/media/image1.png`），无法正确区分不同图片。

因此必须通过**解析 xlsx 内部 XML** 来获取图片与单元格的精确映射。

### 正确方案：XML 解析法

xlsx 本质是 zip 压缩包，图片关系存储在以下文件中：
- `xl/drawings/drawing1.xml` — 记录每张图片的锚点位置（row, col）和关系ID（rId）
- `xl/drawings/_rels/drawing1.xml.rels` — 记录 rId 到实际图片文件路径的映射
- `xl/drawings/media/` 或 `xl/media/` — 实际图片文件存储位置

### 完整提取代码模板

```python
import zipfile
import os
import sys
import datetime
from xml.etree import ElementTree as ET
from collections import defaultdict
import openpyxl

sys.stdout.reconfigure(encoding='utf-8')

def extract_images(xlsx_path, output_base=None):
    """
    从 xlsx 中提取所有图片，按列分类存储到文件夹。

    参数:
        xlsx_path: xlsx 文件路径
        output_base: 输出目录，默认为 xlsx 同目录下的 "提取的图片" 文件夹
    """
    xlsx_path = os.path.abspath(xlsx_path)
    if output_base is None:
        output_base = os.path.join(os.path.dirname(xlsx_path), "提取的图片")

    # 1. 读取表头获取列名
    wb = openpyxl.load_workbook(xlsx_path)
    ws = wb[wb.sheetnames[0]]
    col_headers = {}
    for col in range(ws.max_column):
        val = ws.cell(row=1, column=col + 1).value
        if val:
            col_headers[col] = str(val)

    # 2. 解析 xlsx zip 结构
    zf = zipfile.ZipFile(xlsx_path)

    # 查找 drawing 文件（可能有多个 sheet 对应多个 drawing）
    drawing_files = [f for f in zf.namelist() if f.startswith('xl/drawings/drawing') and f.endswith('.xml')]

    all_mappings = []  # (row, col, image_zip_path)

    for drawing_file in drawing_files:
        # 对应的 rels 文件
        drawing_name = os.path.basename(drawing_file)
        rels_file = f'xl/drawings/_rels/{drawing_name}.rels'

        if rels_file not in zf.namelist():
            continue

        # 解析 rels: rId -> 图片文件路径
        rels_xml = zf.read(rels_file)
        rels_root = ET.fromstring(rels_xml)
        rid_to_image = {}
        for rel in rels_root:
            rid = rel.attrib.get('Id', '')
            target = rel.attrib.get('Target', '')
            if 'image' in target.lower() or 'media' in target.lower():
                rid_to_image[rid] = target

        # 解析 drawing XML: (row, col) -> rId
        drawing_xml = zf.read(drawing_file)
        root = ET.fromstring(drawing_xml)

        ns = {
            'xdr': 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing',
            'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
            'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
        }

        for anchor_type in ['twoCellAnchor', 'oneCellAnchor']:
            anchors = root.findall(f'xdr:{anchor_type}', ns)
            for anchor in anchors:
                from_el = anchor.find('xdr:from', ns)
                if from_el is None:
                    continue
                col = int(from_el.find('xdr:col', ns).text)
                row = int(from_el.find('xdr:row', ns).text)

                pic = anchor.find('.//xdr:pic', ns)
                if pic is None:
                    continue
                blip = pic.find('.//a:blip', ns)
                if blip is None:
                    continue
                embed = blip.attrib.get(
                    '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed', '')
                if embed in rid_to_image:
                    image_rel_path = rid_to_image[embed]
                    all_mappings.append((row, col, image_rel_path))

    # 3. 按列分组提取
    col_images = defaultdict(list)
    for row, col, image_path in all_mappings:
        col_images[col].append((row, image_path))

    total_saved = 0
    for col in sorted(col_images.keys()):
        col_name = col_headers.get(col, f"列{col}")
        folder = os.path.join(output_base, col_name)
        os.makedirs(folder, exist_ok=True)

        images = sorted(col_images[col], key=lambda x: x[0])
        print(f"\n[{col_name}] 文件夹 - 共 {len(images)} 张图片:")

        for row, image_path in images:
            # 尝试多种可能的 zip 内路径
            candidates = [
                'xl/drawings/' + image_path,
                'xl/' + image_path,
                image_path,
            ]
            image_data = None
            for candidate in candidates:
                if candidate in zf.namelist():
                    image_data = zf.read(candidate)
                    break

            if image_data is None:
                print(f"  警告: 找不到文件 {image_path}")
                continue

            ext = os.path.splitext(image_path)[1]
            filename = f"第{row}行_{os.path.basename(image_path)}"
            save_path = os.path.join(folder, filename)
            with open(save_path, 'wb') as f:
                f.write(image_data)
            size_kb = len(image_data) / 1024
            print(f"  已保存: {filename} ({size_kb:.1f} KB)")
            total_saved += 1

    zf.close()
    print(f"\n全部完成! 共提取 {total_saved} 张图片，保存到: {output_base}")
    return output_base
```

---

## 二、批量插入图片

### 核心要点

1. 使用 `openpyxl.drawing.image.Image` 创建图片对象
2. 使用 `ws.add_image(img, anchor_cell)` 插入到指定单元格
3. **必须调整行高和列宽**以适应图片尺寸，否则图片会重叠
4. 插入图片时 openpyxl 不支持读取已有图片（`load_workbook` 不保留原有图片），所以：
   - 如果目标表格已有图片，**警告用户**原有图片可能丢失
   - 建议保存为新文件

### 图片文件与行匹配策略

按优先级尝试以下匹配方式：
1. **文件名含行号**：如 `第3行_xxx.png` → 插入第3行（数据行，不含表头）
2. **纯数字文件名**：如 `001.png`, `002.png` → 按数字顺序对应行
3. **字母序排序**：按文件名排序后依次插入

### 完整插入代码模板

```python
import os
import re
import sys
import datetime
from openpyxl import load_workbook
from openpyxl.drawing.image import Image as XlImage
from openpyxl.utils import get_column_letter
from PIL import Image as PILImage

sys.stdout.reconfigure(encoding='utf-8')

def insert_images(xlsx_path, image_folder, target_col, start_row=2,
                  max_width=200, max_height=200):
    """
    将文件夹中的图片批量插入到 Excel 指定列。

    参数:
        xlsx_path: xlsx 文件路径
        image_folder: 图片文件夹路径
        target_col: 目标列号（1-based）或列名字符串
        start_row: 起始行号（默认2，跳过表头）
        max_width: 图片最大宽度(像素)，默认200
        max_height: 图片最大高度(像素)，默认200
    """
    xlsx_path = os.path.abspath(xlsx_path)
    image_folder = os.path.abspath(image_folder)

    # 加载工作簿（注意：这会丢失原有图片）
    wb = load_workbook(xlsx_path)
    ws = wb[wb.sheetnames[0]]

    # 如果 target_col 是字符串（列名），查找对应列号
    if isinstance(target_col, str):
        col_index = None
        for c in range(1, ws.max_column + 1):
            if ws.cell(row=1, column=c).value == target_col:
                col_index = c
                break
        if col_index is None:
            print(f"错误: 找不到列名 '{target_col}'")
            return
    else:
        col_index = target_col

    # 扫描图片文件
    image_extensions = {'.png', '.jpg', '.jpeg', '.gif', '.bmp', '.webp'}
    image_files = []
    for f in os.listdir(image_folder):
        ext = os.path.splitext(f)[1].lower()
        if ext in image_extensions:
            image_files.append(f)

    if not image_files:
        print(f"错误: 文件夹 {image_folder} 中没有找到图片文件")
        return

    # 匹配策略：尝试从文件名提取行号
    def extract_row_number(filename):
        # 匹配 "第N行" 模式
        match = re.search(r'第(\d+)行', filename)
        if match:
            return int(match.group(1))
        # 匹配纯数字前缀
        match = re.match(r'^(\d+)', filename)
        if match:
            return int(match.group(1))
        return None

    # 构建 (行号, 文件名) 列表
    row_file_pairs = []
    has_row_numbers = False
    for f in image_files:
        row_num = extract_row_number(f)
        if row_num is not None:
            has_row_numbers = True
            row_file_pairs.append((row_num, f))

    if has_row_numbers:
        # 按行号排序
        row_file_pairs.sort(key=lambda x: x[0])
        # 行号映射：文件名中的行号 + start_row 偏移（如果文件名行号从1开始则对应数据第1行）
        # 判断：如果最小行号是0或1，则加上 start_row 偏移
        min_row = min(r for r, _ in row_file_pairs)
        if min_row <= 1:
            row_file_pairs = [(r + start_row - min_row, f) for r, f in row_file_pairs]
        # 如果行号本身已经是实际行号（如从XML提取时row从1开始），则+1跳过表头
        # 这里需要智能判断，通常从文件名提取的"第N行"是数据行序号
    else:
        # 按文件名排序，依次对应行
        image_files.sort()
        row_file_pairs = [(start_row + i, f) for i, f in enumerate(image_files)]

    col_letter = get_column_letter(col_index)

    # 设置列宽（大约 max_width/7 个字符宽度单位）
    ws.column_dimensions[col_letter].width = max(max_width / 7, 30)

    print(f"准备插入 {len(row_file_pairs)} 张图片到第 {col_index} 列 ({col_letter} 列):")

    inserted = 0
    for row_num, filename in row_file_pairs:
        image_path = os.path.join(image_folder, filename)

        try:
            # 获取原始图片尺寸并等比缩放
            with PILImage.open(image_path) as pil_img:
                orig_w, orig_h = pil_img.size

            scale = min(max_width / orig_w, max_height / orig_h, 1.0)
            new_w = int(orig_w * scale)
            new_h = int(orig_h * scale)

            # 创建 openpyxl 图片对象
            img = XlImage(image_path)
            img.width = new_w
            img.height = new_h

            # 设置行高（大约 new_h * 0.75 磅）
            ws.row_dimensions[row_num].height = max(new_h * 0.75, 15)

            # 插入图片
            cell_ref = f"{col_letter}{row_num}"
            ws.add_image(img, cell_ref)
            print(f"  行 {row_num}: {filename} ({new_w}x{new_h})")
            inserted += 1

        except Exception as e:
            print(f"  行 {row_num}: {filename} — 插入失败: {e}")

    # 安全保存
    saved_path = safe_save(wb, xlsx_path)
    print(f"\n完成! 共插入 {inserted} 张图片，保存到: {saved_path}")
    return saved_path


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
```

### 插入图片时的重要注意事项

1. **openpyxl 不保留已有图片**：`load_workbook()` 加载后再保存，原表中的嵌入图片会丢失。
   - 如果表格中已有图片，务必提前告知用户，建议保存为新文件
   - 或者建议用户先提取原有图片再统一重新插入

2. **行高列宽换算**：
   - 列宽单位约等于字符宽度（1单位 ≈ 7像素）
   - 行高单位是磅（1磅 ≈ 1.333像素）

3. **大量图片时的性能**：
   - 图片数量超过100张时，提醒用户操作可能较慢
   - 建议分批处理

---

## 三、表格概览中的图片信息

查看表格概览时，图片信息获取方式：

```python
# 快速获取图片分布
wb = openpyxl.load_workbook(xlsx_path)
ws = wb[wb.sheetnames[0]]
image_cols = defaultdict(int)
for img in ws._images:
    col = img.anchor._from.col
    image_cols[col] += 1

for col, count in sorted(image_cols.items()):
    col_name = ws.cell(row=1, column=col+1).value or f"列{col}"
    print(f"  {col_name} (第{col+1}列): {count} 张图片")
```
