import os
import sys
import copy
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.formula.translate import Translator

# ======================================================
# 路径 (自适应 exe 和 py 环境)
# ======================================================

# 如果是 PyInstaller 打包后的 exe 环境
if getattr(sys, 'frozen', False):
    CURRENT_DIR = os.path.dirname(sys.executable)
# 如果是常规的 .py 脚本运行环境
else:
    CURRENT_DIR = os.path.dirname(os.path.abspath(__file__))

input_file = os.path.join(CURRENT_DIR, "123_output.xlsx")
output_file = os.path.join(CURRENT_DIR, "天猫美团闪购批量采购XX仓.xlsx")

# ======================================================
# 读取
# ======================================================

wb = load_workbook(input_file)

ws = wb["总表"] if "总表" in wb.sheetnames else wb.active

# ======================================================
# 获取表头
# ======================================================

headers = {}

for col in range(1, ws.max_column + 1):

    val = ws.cell(1, col).value

    if val:
        headers[str(val).strip()] = col

prov_col = headers.get('收货省份')
city_col = headers.get('收货城市')
dist_col = headers.get('收货区县')

if not prov_col or not city_col:

    print("缺少地区字段")

    input()

    exit()

# ======================================================
# 工作表命名
# ======================================================

def get_sheet_name(prov, city, dist):

    p = str(prov).replace('省', '').replace('自治区', '').replace('市', '')

    for keyword in ['维吾尔', '壮族', '回族']:
        p = p.replace(keyword, '')

    p = p.strip()

    c = str(city).replace(
        '市',
        ''
    ).replace(
        '自治州',
        ''
    ).replace(
        '地区',
        ''
    ).replace(
        '盟',
        ''
    ).strip()

    d = str(dist).strip()

    if d.endswith('新区'):
        d = d[:-2]

    elif d.endswith('区') or d.endswith('县'):
        d = d[:-1]

    if p in ['北京', '上海', '天津', '重庆']:

        name = p + d if d else p

    else:

        name = p if (p == c or not c) else p + c

    if not name:
        name = "未分类"

    for char in ['*', ':', '?', '/', '\\', '[', ']']:
        name = name.replace(char, '')

    return name[:31]

# ======================================================
# 分类
# ======================================================

region_rows = {}

for row in range(2, ws.max_row + 1):

    p = ws.cell(row, prov_col).value or ""
    c = ws.cell(row, city_col).value or ""
    d = ws.cell(row, dist_col).value or ""

    sheet_name = get_sheet_name(p, c, d)

    if sheet_name not in region_rows:
        region_rows[sheet_name] = []

    region_rows[sheet_name].append(row)

# ======================================================
# 删除旧sheet
# ======================================================

for s in list(wb.sheetnames):

    if s != ws.title:
        del wb[s]

# ======================================================
# 列处理
# ======================================================

cols_to_delete = ['收货地址（复制）', 'SKU编码']

cols_to_hide = ['物流公司', '物流单号', '标记']

col_mapping = {}

hidden_cols_idx = []

current_target_col = 1

for col in range(1, ws.max_column + 1):

    header_val = ws.cell(1, col).value

    header_str = str(header_val).strip() if header_val else ""

    if header_str in cols_to_delete:
        continue

    col_mapping[col] = current_target_col

    if header_str in cols_to_hide:
        hidden_cols_idx.append(current_target_col)

    current_target_col += 1

# ======================================================
# 创建sheet
# ======================================================

for sheet_name, row_indices in region_rows.items():

    if sheet_name in wb.sheetnames:
        del wb[sheet_name]

    new_ws = wb.create_sheet(title=sheet_name)

    # 条件格式复制
    for cf_range, cf_rules in ws.conditional_formatting._cf_rules.items():

        for rule in cf_rules:

            new_ws.conditional_formatting.add(
                cf_range,
                copy.deepcopy(rule)
            )

    # 列宽复制
    for source_col, target_col in col_mapping.items():

        source_letter = get_column_letter(source_col)

        target_letter = get_column_letter(target_col)

        if source_letter in ws.column_dimensions:

            dim = ws.column_dimensions[source_letter]

            if dim.width is not None:
                new_ws.column_dimensions[target_letter].width = dim.width

            if dim.hidden:
                new_ws.column_dimensions[target_letter].hidden = True

    # 自定义列宽
    for target_col in range(1, len(col_mapping) + 1):

        header_val = new_ws.cell(1, target_col).value

        header_str = str(header_val).strip() if header_val else ""

        t_letter = get_column_letter(target_col)

        if "地址" in header_str or "备注" in header_str:
            new_ws.column_dimensions[t_letter].width = 45

        elif "单号" in header_str or "订单" in header_str:
            new_ws.column_dimensions[t_letter].width = 26

        elif "电话" in header_str or "手机" in header_str:
            new_ws.column_dimensions[t_letter].width = 16

        elif (
            "省" in header_str or
            "市" in header_str or
            "区" in header_str or
            "人" in header_str
        ):
            new_ws.column_dimensions[t_letter].width = 14

        elif (
            "数量" in header_str or
            "单价" in header_str or
            "体积" in header_str
        ):
            new_ws.column_dimensions[t_letter].width = 12

    # 隐藏列
    for h_col in hidden_cols_idx:

        new_ws.column_dimensions[
            get_column_letter(h_col)
        ].hidden = True

    # 表头复制
    for source_col, target_col in col_mapping.items():

        s_cell = ws.cell(1, source_col)

        t_cell = new_ws.cell(1, target_col)

        t_cell.value = s_cell.value

        if s_cell.has_style:

            t_cell.font = copy.copy(s_cell.font)

            t_cell.border = copy.copy(s_cell.border)

            t_cell.fill = copy.copy(s_cell.fill)

            t_cell.alignment = copy.copy(s_cell.alignment)

            t_cell.number_format = s_cell.number_format

    # 数据复制
    current_new_row = 2

    for r_idx in row_indices:

        if ws.row_dimensions[r_idx].height is not None:

            new_ws.row_dimensions[current_new_row].height = (
                ws.row_dimensions[r_idx].height
            )

        else:

            new_ws.row_dimensions[current_new_row].height = 22

        for source_col, target_col in col_mapping.items():

            s_cell = ws.cell(r_idx, source_col)

            t_cell = new_ws.cell(current_new_row, target_col)

            # 公式处理
            if s_cell.value and str(s_cell.value).startswith('='):

                t_cell.value = Translator(
                    s_cell.value,
                    s_cell.coordinate
                ).translate_formula(
                    t_cell.coordinate
                )

            else:

                t_cell.value = s_cell.value

            # 样式复制
            if s_cell.has_style:

                t_cell.font = copy.copy(s_cell.font)

                t_cell.border = copy.copy(s_cell.border)

                t_cell.fill = copy.copy(s_cell.fill)

                t_cell.alignment = copy.copy(s_cell.alignment)

                t_cell.number_format = s_cell.number_format

        current_new_row += 1

# ======================================================
# 保存
# ======================================================

wb.save(output_file)

print("\n【拆分完成】")

print(output_file)

input("\n按回车退出...")
