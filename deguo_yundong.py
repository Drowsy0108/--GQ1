import time
from datetime import datetime
from pathlib import Path
from openpyxl import load_workbook
import xlwings as xw

# 处理目录：桌面 AutoDone 文件夹
BASE_DIR = Path(r"C:\Users\Administrator\Desktop\AutoDone")

# 目标工作簿和工作表
TGT_PATH = BASE_DIR / "上架表.xlsx"
TGT_SHEET = "Sheet1"

# 源工作表名固定
SRC_SHEET = "Sheet0"

# 调试模式开关
DEBUG_MODE = True  # 设置为True启用调试输出，False可以关闭调试输出

# 列映射：目标列名 -> 源表标题
COL_MAPPING = {
	"item_sku": "自定义SKU",
	"item_name": "自定义标题",
	"color_name": "新颜色",
	"size_name": "新尺寸",
	"outer_material_type": "英文材质",
	"inner_material_type": "英文材质",
	"material_type1": "英文材质",
	"fabric_type": "英文材质",
	"material_type": "英文材质",
	"merchant_shipping_group_name": "运费",
	"standard_price": "自定价",
	"recommended_browse_nodes": "节点",
	"generic_keywords": "关键词",
	"bullet_point1": "描述1",
	"bullet_point2": "描述2",
	"bullet_point3": "描述3",
	"bullet_point4": "描述4",
	"bullet_point5": "描述5",
	"bullet_point6": "描述6",
	"product_description": "长描述",
	"main_image_url": "主图",
	"other_image_url1": "其他图1",
	"other_image_url2": "其他图2",
	"other_image_url3": "其他图3",
	"other_image_url4": "其他图4",
	"other_image_url5": "其他图5",
	"swatch_image_url": "缩略图",
	"shirt_size": "新尺寸",
	"apparel_size": "新尺寸",
	"bottoms_size": "新尺寸",
	"skirt_size": "新尺寸",
	"shapewear_size": "新尺寸",
	"model": "模型",
	"closure_type": "闭合方式",
	"care_instructions1": "护理方式",
	"style_name": "风格",
}


def timer_now():
	return time.perf_counter()


def find_last_row(ws, col_index):
	max_row = ws.max_row
	for r in range(max_row, 0, -1):
		if ws.cell(row=r, column=col_index).value not in (None, ""):
			return r
	return 1


def find_last_col_in_row(ws, row_index):
	max_col = ws.max_column
	last = 1
	for c in range(1, max_col + 1):
		if ws.cell(row=row_index, column=c).value not in (None, ""):
			last = c
	return last


def build_header_index(ws, header_row):
	last_col = find_last_col_in_row(ws, header_row)
	idx = {}
	for c in range(1, last_col + 1):
		v = ws.cell(row=header_row, column=c).value
		if v is not None and v != "":
			idx[str(v).strip()] = c
	return idx, last_col


def read_2d(ws, start_row, start_col, end_row, end_col):
	data = []
	for r in range(start_row, end_row + 1):
		row_vals = []
		for c in range(start_col, end_col + 1):
			row_vals.append(ws.cell(row=r, column=c).value)
		data.append(row_vals)
	return data


def write_2d(ws, start_row, start_col, data):
	for i, row_vals in enumerate(data):
		r = start_row + i
		for j, val in enumerate(row_vals):
			c = start_col + j
			ws.cell(row=r, column=c).value = val


# 全局变量用于缓存Excel应用程序和工作簿
_excel_app = None
_workbooks = {}

def get_excel_app():
	"""获取Excel应用程序实例"""
	global _excel_app
	if _excel_app is None:
		_excel_app = xw.App(visible=False)
	return _excel_app

def get_workbook(file_path):
	"""获取工作簿实例，使用缓存"""
	global _workbooks
	file_path_str = str(file_path)
	if file_path_str not in _workbooks:
		app = get_excel_app()
		_workbooks[file_path_str] = app.books.open(file_path_str)
	return _workbooks[file_path_str]

def close_all_workbooks():
	"""关闭所有工作簿和Excel应用程序"""
	global _excel_app, _workbooks
	try:
		for wb in _workbooks.values():
			wb.close()
		_workbooks.clear()
		if _excel_app:
			_excel_app.quit()
			_excel_app = None
	except:
		pass

def get_cell_color_xlwings(file_path, sheet_name, row, col):
	"""使用xlwings获取单元格的背景颜色"""
	try:
		# 获取工作簿
		wb = get_workbook(file_path)
		ws = wb.sheets[sheet_name]
		
		# 获取单元格对象
		cell = ws.cells(row, col)
		
		# 获取背景颜色
		color = cell.color
		
		if color:
			# 将颜色转换为RGB十六进制
			r = color[0] if len(color) > 0 else 0
			g = color[1] if len(color) > 1 else 0
			b = color[2] if len(color) > 2 else 0
			rgb_hex = f"{r:02X}{g:02X}{b:02X}"
			return rgb_hex
		
		return None
		
	except Exception as e:
		if DEBUG_MODE:
			print(f"[错误] xlwings获取颜色时出错 {sheet_name}!{row}:{col}: {e}")
		return None
def to_number(val, default=0.0):
	if val in (None, ""):
		return default
	try:
		return float(val)
	except Exception:
		try:
			return float(str(val).strip())
		except Exception:
			return default


def process_one_source(src_path, tgt_wb, start_time):
	try:
		src_wb = load_workbook(src_path, data_only=True)
	except Exception as e:
		print(f"打开源工作簿失败: {src_path} -> {e}")
		return

	if SRC_SHEET not in src_wb.sheetnames:
		print(f"源表不存在工作表 {SRC_SHEET}: {src_path}")
		return

	if TGT_SHEET not in tgt_wb.sheetnames:
		print(f"目标表缺少工作表 {TGT_SHEET}")
		return

	src_ws = src_wb[SRC_SHEET]
	tgt_ws = tgt_wb[TGT_SHEET]

	# 源表
	src_headers, last_src_col = build_header_index(src_ws, header_row=1)
	last_src_row = find_last_row(src_ws, 1)
	if last_src_row < 2:
		print(f"源表无数据可处理: {src_path}")
		return

	# 目标表
	tgt_headers, last_tgt_col = build_header_index(tgt_ws, header_row=3)
	last_tgt_row = find_last_row(tgt_ws, 1)
	start_row = 4 if last_tgt_row < 4 else (last_tgt_row + 1)

	# 扩展目标模板行（第5行）
	template_row_idx = 5
	template_vals = read_2d(tgt_ws, template_row_idx, 1, template_row_idx, last_tgt_col)[0]

	rows_to_add = (last_src_row - 1)
	if rows_to_add > 0:
		for k in range(rows_to_add):
			r = start_row + k
			for c in range(1, last_tgt_col + 1):
				tgt_ws.cell(row=r, column=c).value = template_vals[c - 1]

	# 源数据缓存
	src_data = read_2d(src_ws, 1, 1, last_src_row, last_src_col)

	# 写入与计算
	for i in range(2, last_src_row + 1):
		out_r = start_row + (i - 2)
		for key, src_title in COL_MAPPING.items():
			tgt_col = tgt_headers.get(key)
			src_col = src_headers.get(src_title)
			if tgt_col is None or src_col is None:
				continue

			if key == "item_sku":
				src_cell = src_ws.cell(row=i, column=src_col)
				tgt_cell = tgt_ws.cell(row=out_r, column=tgt_col)
				tgt_cell.value = src_cell.value
				try:
					tgt_cell.number_format = src_cell.number_format
				except Exception:
					pass
			else:
				value = src_data[i - 1][src_col - 1]
				tgt_ws.cell(row=out_r, column=tgt_col).value = value

		# 计算列
		lpwt_col = tgt_headers.get("list_price_with_tax")
		std_col = tgt_headers.get("standard_price")
		ship_col = tgt_headers.get("merchant_shipping_group_name")
		if lpwt_col and std_col and ship_col:
			std_val = to_number(tgt_ws.cell(row=out_r, column=std_col).value, 0.0)
			ship_val = to_number(tgt_ws.cell(row=out_r, column=ship_col).value, 0.0)
			cell = tgt_ws.cell(row=out_r, column=lpwt_col)
			cell.value = std_val + ship_val
			cell.number_format = "0.00"

	# 数值格式
	std_col = tgt_headers.get("standard_price")
	if std_col:
		for r in range(start_row, start_row + rows_to_add):
			tgt_ws.cell(row=r, column=std_col).number_format = "0.00"

	# 父子关系 - 基于源数据表自定义SKU列的颜色
	pc_col = tgt_headers.get("parent_child", 0)
	ps_col = tgt_headers.get("parent_sku", 0)
	rt_col = tgt_headers.get("relationship_type", 0)
	isku_col = tgt_headers.get("item_sku", 0)
	xt_col = tgt_headers.get("target_gender", 0)
	ct_col = tgt_headers.get("age_range_description", 0)

	required_ok = all([pc_col, ps_col, rt_col, isku_col])
	if not required_ok:
		print("目标表缺少必要列：parent_child / parent_sku / relationship_type / item_sku")
		return

	# 获取源数据表中"自定义SKU"列的索引
	src_sku_col = src_headers.get("自定义SKU")
	if src_sku_col is None:
		print("源数据表中未找到'自定义SKU'列")
		return

	print("开始处理商品父子关系...")

	# 基于源数据表自定义SKU列的颜色来识别父子关系
	arr_data = read_2d(tgt_ws, start_row, 1, start_row + rows_to_add - 1, last_tgt_col)
	parent_count = 0
	child_count = 0
	
	for i in range(rows_to_add):
		src_row = 2 + i  # 源数据从第2行开始（第1行是标题）
		tgt_row = start_row + i
		
		# 检查源数据表中自定义SKU列的颜色
		color = get_cell_color_xlwings(str(src_path), SRC_SHEET, src_row, src_sku_col)
		is_yellow = False
		if color:
			# 只检测纯黄色 (RGB: #FFFF00)
			if color == "FFFF00":
				is_yellow = True
		
		if is_yellow:
			# 黄色 = 父商品
			arr_data[i][pc_col - 1] = "Parent"
			arr_data[i][ps_col - 1] = ""  # 父商品的parent_sku为空
			if rt_col:
				arr_data[i][rt_col - 1] = ""  # 父商品 relationship_type 为空
			parent_count += 1
		else:
			# 非黄色 = 子商品
			arr_data[i][pc_col - 1] = "Child"
			if rt_col:
				arr_data[i][rt_col - 1] = "Variation"  # 子商品 relationship_type = Variation
			child_count += 1
	
	print(f"[父子关系] 识别完成: {parent_count}个父商品, {child_count}个子商品")
	
	# 处理子商品的parent_sku逻辑
	
	for i in range(rows_to_add):
		if arr_data[i][pc_col - 1] == "Child":  # 如果是子商品
			if i > 0:  # 不是第一行
				prev_pc = arr_data[i - 1][pc_col - 1]  # 上一行的parent_child值
				
				if prev_pc == "Parent":
					# 上一行是父商品，使用父商品的SKU
					parent_sku = arr_data[i - 1][isku_col - 1]
					arr_data[i][ps_col - 1] = parent_sku
				elif prev_pc == "Child":
					# 上一行是子商品，使用上一行子商品的parent_sku
					prev_ps = arr_data[i - 1][ps_col - 1]
					arr_data[i][ps_col - 1] = prev_ps
				else:
					# 上一行不是Parent也不是Child，保持空值
					arr_data[i][ps_col - 1] = ""
			else:
				# 第一行是子商品，保持空值
				arr_data[i][ps_col - 1] = ""
	
	# 清空其他相关列（不覆盖已设置的 relationship_type）
	for i in range(rows_to_add):
		if xt_col:
			arr_data[i][xt_col - 1] = ""
		if ct_col:
			arr_data[i][ct_col - 1] = ""
	
	# 写入处理后的数据
	write_2d(tgt_ws, start_row, 1, arr_data)

	print(f"已处理：{src_path.name} (父商品: {parent_count}, 子商品: {child_count})")


def main():
	start_time = timer_now()

	if not TGT_PATH.exists():
		print(f"未找到目标上架表模板：{TGT_PATH}")
		return

	# 匹配文件：文件夹内所有以 -SKU信息表.xlsx 结尾的原表（排除模板与已输出上架表）
	all_xlsx_files = list(BASE_DIR.glob("*.xlsx"))
	print(f"找到的Excel文件: {[f.name for f in all_xlsx_files]}")
	
	src_files = [
		p for p in all_xlsx_files
		if p.name.endswith("-SKU信息表.xlsx")
		and p.name != TGT_PATH.name
		and not p.name.endswith("-上架表.xlsx")
	]
	
	print(f"筛选后的源文件: {[f.name for f in src_files]}")

	if not src_files:
		print(f"未找到源文件（以 -SKU信息表.xlsx 结尾）于：{BASE_DIR}")
		return

	for src_path in src_files:
		# 每个源文件都基于模板输出独立的上架表
		try:
			tgt_wb = load_workbook(TGT_PATH)
		except Exception as e:
			print(f"打开目标模板失败: {e}")
			continue

		process_one_source(src_path, tgt_wb, start_time)

		# 生成输出文件名：将 -SKU信息表.xlsx 替换为 -上架表.xlsx
		if src_path.name.endswith("-SKU信息表.xlsx"):
			out_name = src_path.name[:-len("-SKU信息表.xlsx")] + "-上架表.xlsx"
		else:
			out_name = src_path.stem + "-上架表.xlsx"
		out_path = BASE_DIR / out_name

		try:
			tgt_wb.save(out_path)
			print(f"已保存：{out_path}")
		except Exception as e:
			print(f"保存失败 {out_path}: {e}")

	print(f"全部完成，耗时：{time.perf_counter() - start_time:.2f}秒")
	
	# 清理Excel应用程序
	close_all_workbooks()


if __name__ == "__main__":
	main()