import os
import sys
import re
import argparse
import glob
import pandas as pd
import numpy as np
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

def parse_args():
    parser = argparse.ArgumentParser(description="电商招商对账与供应商拆分自动化脚本")
    parser.add_argument("--month", type=str, help="指定处理的月份（如 202606、202607）")
    parser.add_argument("--root-dir", type=str, help="项目根目录路径（默认自动检测包含 供应商合并对应表.xlsx 的目录）")
    parser.add_argument("--mall", type=str, help="商城对账表 Excel 文件路径（覆盖默认）")
    parser.add_argument("--mall-cost", type=str, help="商城成本表 Excel 文件路径（覆盖默认）")
    parser.add_argument("--yz", type=str, help="有赞对账表 Excel 文件路径（覆盖默认）")
    parser.add_argument("--yz-cost", type=str, help="有赞成本表 Excel 文件路径（覆盖默认）")
    parser.add_argument("--supplier-map", type=str, help="供应商合并对应表 Excel 文件路径（覆盖默认）")
    parser.add_argument("--out-dir", type=str, help="供应商拆分对账单输出文件夹路径（覆盖默认）")
    parser.add_argument("--merged-out", type=str, help="合并主表输出文件路径（覆盖默认）")
    parser.add_argument("--summary-out", type=str, help="供应商月度汇总表输出文件路径（覆盖默认）")
    return parser.parse_args()

def find_file(search_paths):
    for p in search_paths:
        if p and os.path.exists(p):
            return p
    return None

def clean_code(val):
    if pd.isnull(val):
        return ''
    if isinstance(val, (int, float)):
        if isinstance(val, float) and val.is_integer():
            return str(int(val))
        return str(val)
    s = str(val).strip()
    if s.endswith('.0') and s[:-2].isdigit():
        return s[:-2]
    return s

def load_excel_smart_sheet(file_path, preferred_sheets=['对账单', 'Sheet1', 'Sheet0', '0']):
    """智能读取 Excel 工作表：优先匹配名称，若未找到则默认读取第 1 个工作表"""
    if not file_path or not os.path.exists(file_path):
        return None
    try:
        xl = pd.ExcelFile(file_path)
        sheet_to_use = xl.sheet_names[0]
        for pref in preferred_sheets:
            if pref in xl.sheet_names:
                sheet_to_use = pref
                break
        return pd.read_excel(file_path, sheet_name=sheet_to_use, dtype=str)
    except Exception as e:
        print(f"读取文件警告 [{file_path}]: {e}")
        return None

def combine_address(row, cols=['收货省份', '收货城市', '收货区域', '收货地址']):
    parts = []
    for c in cols:
        if c in row and pd.notnull(row[c]):
            val = str(row[c]).strip()
            if val != '' and val != 'nan':
                parts.append(val)
    return ' '.join(parts)

def map_yz_status(row):
    """有赞状态映射：凡标记含退款/售后、订单类型为售后退货或数量为负数，均归类为已退款"""
    tag = str(row.get('标记', '')).strip() if pd.notnull(row.get('标记')) else ''
    order_type = str(row.get('订单类型', '')).strip() if pd.notnull(row.get('订单类型')) else ''
    try:
        qty = float(row.get('数量', 0))
    except Exception:
        qty = 0
    if '退款' in tag or '售后' in tag or '退货' in order_type or qty < 0:
        return '已退款'
    return '已收货'

def sanitize_filename(name):
    return re.sub(r'[\/\\\:\*\?\"\<\>\|]', '_', str(name))

def set_sheet_styles_and_widths(ws, is_summary_present=True):
    """设置明细表专业财务排版样式与自适应列宽"""
    header_fill = PatternFill(start_color='D9D9D9', end_color='D9D9D9', fill_type='solid')
    header_font = Font(name='微软雅黑', size=11, bold=True)
    data_font = Font(name='微软雅黑', size=10)
    
    thin_border = Border(
        left=Side(style='thin', color='D9D9D9'),
        right=Side(style='thin', color='D9D9D9'),
        top=Side(style='thin', color='D9D9D9'),
        bottom=Side(style='thin', color='D9D9D9')
    )

    # 表头样式
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    data_max_row = ws.max_row - 1 if is_summary_present else ws.max_row

    # 数据行格式化
    for row in ws.iter_rows(min_row=2, max_row=data_max_row, min_col=1, max_col=ws.max_column):
        for cell in row:
            cell.font = data_font
            cell.border = thin_border
            if cell.column in [3, 5, 16]:  # 子订单编号, 商品编号, 联系电话
                cell.number_format = '@'
                cell.alignment = Alignment(horizontal='center', vertical='center')
            elif cell.column in [8, 9, 11, 13]:  # 成本价, 结算金额, 退款金额, 退差价金额
                cell.number_format = '#,##0.00'
                cell.alignment = Alignment(horizontal='right', vertical='center')
            elif cell.column in [7]:  # 购买数量
                cell.number_format = '#,##0'
                cell.alignment = Alignment(horizontal='right', vertical='center')
            elif cell.column in [2, 10]:  # 下单时间, 状态
                cell.alignment = Alignment(horizontal='center', vertical='center')
            else:
                cell.alignment = Alignment(horizontal='left', vertical='center')

    # 自适应列宽设置
    col_width_defaults = {
        1: 28,  # 供应商
        2: 20,  # 下单时间
        3: 28,  # 子订单编号
        4: 35,  # 商品名称
        5: 22,  # 商品编号
        6: 22,  # 规格
        7: 12,  # 购买数量
        8: 12,  # 成本价
        9: 14,  # 结算金额
        10: 12, # 状态
        11: 12, # 退款金额
        12: 18, # 退款原因
        13: 14, # 退差价金额
        14: 18, # 退差价原因
        15: 14, # 联系人
        16: 16, # 联系电话
        17: 45  # 收货地址
    }
    for col_idx in range(1, ws.max_column + 1):
        col_letter = get_column_letter(col_idx)
        ws.column_dimensions[col_letter].width = col_width_defaults.get(col_idx, 15)

    ws.freeze_panes = 'A2'

def set_summary_sheet_styles_and_widths(ws):
    """设置【供应商对账汇总表】专属排版与列宽"""
    header_fill = PatternFill(start_color='1F497D', end_color='1F497D', fill_type='solid') # 深蓝表头
    header_font = Font(name='微软雅黑', size=11, bold=True, color='FFFFFF')
    data_font = Font(name='微软雅黑', size=10)
    summary_font = Font(name='微软雅黑', size=11, bold=True, color='000000')
    
    thin_border = Border(
        left=Side(style='thin', color='D9D9D9'),
        right=Side(style='thin', color='D9D9D9'),
        top=Side(style='thin', color='D9D9D9'),
        bottom=Side(style='thin', color='D9D9D9')
    )
    summary_border = Border(
        left=Side(style='thin', color='D9D9D9'),
        right=Side(style='thin', color='D9D9D9'),
        top=Side(style='medium', color='000000'),
        bottom=Side(style='double', color='000000')
    )
    summary_fill = PatternFill(start_color='F2F2F2', end_color='F2F2F2', fill_type='solid')

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal='center', vertical='center')

    data_max_row = ws.max_row - 1

    for row in ws.iter_rows(min_row=2, max_row=data_max_row, min_col=1, max_col=ws.max_column):
        for cell in row:
            cell.font = data_font
            cell.border = thin_border
            if cell.column == 1: # 序号
                cell.alignment = Alignment(horizontal='center', vertical='center')
            elif cell.column == 2: # 供应商
                cell.alignment = Alignment(horizontal='left', vertical='center')
            elif cell.column in [3, 4]: # 总订单笔数, 购买数量
                cell.number_format = '#,##0'
                cell.alignment = Alignment(horizontal='right', vertical='center')
            elif cell.column in [5, 6, 7]: # 结算金额, 退款金额, 退差价金额
                cell.number_format = '#,##0.00'
                cell.alignment = Alignment(horizontal='right', vertical='center')

    # 合计行格式化
    sum_row = ws.max_row
    for cell in ws[sum_row]:
        cell.font = summary_font
        cell.border = summary_border
        cell.fill = summary_fill
        if cell.column in [1, 2]:
            cell.alignment = Alignment(horizontal='center', vertical='center')
        elif cell.column in [3, 4]:
            cell.number_format = '#,##0'
            cell.alignment = Alignment(horizontal='right', vertical='center')
        elif cell.column in [5, 6, 7]:
            cell.number_format = '#,##0.00'
            cell.alignment = Alignment(horizontal='right', vertical='center')

    # 设置列宽
    col_widths = {1: 8, 2: 36, 3: 14, 4: 14, 5: 18, 6: 16, 7: 16}
    for col_idx in range(1, ws.max_column + 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = col_widths.get(col_idx, 16)

    ws.freeze_panes = 'A2'

def main():
    args = parse_args()
    cwd = os.getcwd()
    
    # 查找根目录 (包含 供应商合并对应表.xlsx 的目录)
    root_dir = args.root_dir or cwd
    if not os.path.exists(os.path.join(root_dir, '供应商合并对应表.xlsx')) and os.path.exists(os.path.join(os.path.dirname(root_dir), '供应商合并对应表.xlsx')):
        root_dir = os.path.dirname(root_dir)

    # 确定处理月份
    month = args.month
    if not month:
        current_name = os.path.basename(cwd)
        if re.match(r'^\d{6}$', current_name):
            month = current_name
        else:
            subfolders = [d for d in os.listdir(root_dir) if os.path.isdir(os.path.join(root_dir, d)) and re.match(r'^\d{6}$', d)]
            if subfolders:
                month = sorted(subfolders)[-1]
            else:
                month = "202606"

    month_dir = os.path.join(root_dir, month) if not os.path.isabs(month) and os.path.exists(os.path.join(root_dir, month)) else (cwd if not month else os.path.join(root_dir, month))
    if not os.path.exists(month_dir):
        month_dir = cwd

    print("==========================================")
    print(f" 招商电商对账与供应商拆分流水线 [{month}] ")
    print("==========================================")
    print(f" 根目录: {root_dir}")
    print(f" 月份目录: {month_dir}")

    # 查找输入文件
    supplier_map_file = args.supplier_map or find_file([
        os.path.join(root_dir, '供应商合并对应表.xlsx'),
        os.path.join(month_dir, '供应商合并对应表.xlsx')
    ])
    
    mall_file = args.mall or find_file([
        os.path.join(month_dir, '商城对账表.xlsx'),
        os.path.join(month_dir, f'{month}商城对账表.xlsx')
    ])

    mall_cost_file = args.mall_cost or find_file([
        os.path.join(month_dir, '商城成本表.xlsx'),
        os.path.join(month_dir, '商品成本表.xlsx'),
        os.path.join(month_dir, f'{month}商城成本表.xlsx')
    ])

    yz_file = args.yz or find_file([
        os.path.join(month_dir, '有赞对账表.xlsx'),
        os.path.join(month_dir, f'{month}有赞对账表.xlsx')
    ])

    yz_cost_file = args.yz_cost or find_file([
        os.path.join(month_dir, '有赞成本表.xlsx'),
        os.path.join(month_dir, f'{month}有赞成本表.xlsx')
    ])

    merged_out = args.merged_out or os.path.join(month_dir, '合并对账表.xlsx')
    summary_out = args.summary_out or os.path.join(month_dir, f'【{month}】供应商对账汇总表.xlsx')
    out_dir = args.out_dir or os.path.join(month_dir, '供应商对账单')

    # ---------------------------------------------------------
    # STAGE 1: 数据读取与预过滤（剔除内部自营业务）
    # ---------------------------------------------------------
    print("\n[Stage 1] 预过滤与数据清洗（剔除自营业务）...")
    if not mall_file or not yz_file:
        print(f"错误: 未找到商城或有赞对账表！(mall: {mall_file}, yz: {yz_file})")
        sys.exit(1)

    df_mall_raw = load_excel_smart_sheet(mall_file, preferred_sheets=['对账单', 'Sheet1'])
    df_yz_raw = load_excel_smart_sheet(yz_file, preferred_sheets=['Sheet1', 'Sheet0', '对账单'])

    if df_mall_raw is None or df_yz_raw is None:
        print("错误: 读取原始对账表失败！")
        sys.exit(1)

    filter_targets = ['乐刻集市', '乐刻集市（lelepop）']
    
    df_mall = df_mall_raw[~df_mall_raw['供应商'].astype(str).str.strip().isin(filter_targets)].copy()
    df_yz = df_yz_raw[~df_yz_raw['发货仓库'].astype(str).str.strip().isin(filter_targets)].copy()

    print(f"  - 商城原始行数: {len(df_mall_raw)} => 过滤后有效行数: {len(df_mall)}")
    print(f"  - 有赞原始行数: {len(df_yz_raw)} => 过滤后有效行数: {len(df_yz)}")

    # ---------------------------------------------------------
    # STAGE 2: 表头对齐与双渠道合并
    # ---------------------------------------------------------
    print("\n[Stage 2] 表头对齐与双渠道合并...")
    
    mall_qty = pd.to_numeric(df_mall['购买数量'], errors='coerce').fillna(0)
    mall_cost = pd.to_numeric(df_mall['成本价'], errors='coerce')
    
    mall_merged = pd.DataFrame({
        '供应商': df_mall['供应商'].astype(str).str.strip(),
        '下单时间': df_mall['下单时间'],
        '子订单编号': df_mall['子订单编号'].apply(clean_code),
        '商品名称': df_mall['商品名称'],
        '商品编号': df_mall['商品编号'].apply(clean_code),
        '规格': df_mall['规格'],
        '购买数量': mall_qty,
        '成本价': mall_cost,
        '状态': df_mall['状态'],
        '退款金额': pd.to_numeric(df_mall['退款金额'], errors='coerce').fillna(0.0),
        '退款原因': df_mall['退款原因'],
        '退差价金额': pd.to_numeric(df_mall['退差价金额'], errors='coerce').fillna(0.0),
        '退差价原因': df_mall['退差价原因'],
        '联系人': df_mall['联系人'],
        '联系电话': df_mall['联系电话'].apply(clean_code),
        '收货地址': df_mall.apply(combine_address, axis=1)
    })

    # 有赞字段映射：子订单号优先取货品网店子订单号；商品编号严格取 SKU 级的 网店规格编码/条码
    yz_suborder = df_yz['货品网店子订单号'].fillna(df_yz['订单编号']).apply(clean_code)
    yz_sku = df_yz['网店规格编码'].fillna(df_yz['条码']).fillna(df_yz['货品编号']).apply(clean_code)
    yz_qty = pd.to_numeric(df_yz['数量'], errors='coerce').fillna(0)

    yz_merged = pd.DataFrame({
        '供应商': df_yz['发货仓库'].astype(str).str.strip(),
        '下单时间': df_yz['付款时间'],
        '子订单编号': yz_suborder,
        '商品名称': df_yz['货品名称'],
        '商品编号': yz_sku,
        '规格': df_yz['规格'],
        '购买数量': yz_qty,
        '成本价': np.nan,
        '状态': df_yz.apply(map_yz_status, axis=1),
        '退款金额': 0.0,
        '退款原因': np.nan,
        '退差价金额': 0.0,
        '退差价原因': np.nan,
        '联系人': df_yz['收货人'],
        '联系电话': df_yz['手机'].apply(clean_code),
        '收货地址': df_yz['收货地址']
    })

    df_merged = pd.concat([mall_merged, yz_merged], ignore_index=True)
    print(f"  - 两表合并完成，合计行数: {len(df_merged)}")

    # ---------------------------------------------------------
    # STAGE 3: 有赞成本补齐与结算金额计算（核心规则：已退款/待发货=>0）
    # ---------------------------------------------------------
    print("\n[Stage 3] 有赞成本补齐与结算金额计算...")
    if yz_cost_file and os.path.exists(yz_cost_file):
        df_yz_cost = load_excel_smart_sheet(yz_cost_file, preferred_sheets=['Sheet0', 'Sheet1'])
        for col in ['规格编码', '商品编码', '规格条码', '商品条码']:
            if col in df_yz_cost.columns:
                df_yz_cost[col+'_clean'] = df_yz_cost[col].apply(clean_code)

        cost_df = df_yz_cost.copy()
        cost_df['成本价_num'] = pd.to_numeric(cost_df['成本价（元）'], errors='coerce')

        # 严格限定在 SKU 级别编码（规格编码 / 规格条码），严禁退化匹配 SPU 级别的商品编码
        cost_by_guige = cost_df[cost_df['规格编码_clean'].notnull() & (cost_df['规格编码_clean'] != '')].drop_duplicates('规格编码_clean', keep='last').set_index('规格编码_clean')['成本价_num'].to_dict()
        cost_by_tiaoma = cost_df[cost_df['规格条码_clean'].notnull() & (cost_df['规格条码_clean'] != '')].drop_duplicates('规格条码_clean', keep='last').set_index('规格条码_clean')['成本价_num'].to_dict()

        df_yz_clean = df_yz.copy()
        for col in ['网店规格编码', '条码']:
            if col in df_yz_clean.columns:
                df_yz_clean[col+'_clean'] = df_yz_clean[col].apply(clean_code)

        c1 = df_yz_clean['网店规格编码_clean'].map(cost_by_guige)
        c2 = df_yz_clean['条码_clean'].map(cost_by_guige)
        c3 = df_yz_clean['网店规格编码_clean'].map(cost_by_tiaoma)
        c4 = df_yz_clean['条码_clean'].map(cost_by_tiaoma)

        yz_cost_matched = c1.fillna(c2).fillna(c3).fillna(c4)
        df_merged.loc[len(mall_merged):, '成本价'] = yz_cost_matched.round(2).values
        print(f"  - 有赞成本严格按 SKU 匹配完成，补齐数量: {yz_cost_matched.notnull().sum()}/{len(df_yz)}")
    else:
        print("  - 注意: 未找到有赞成本表，有赞成本价保留空值")

    # 结算金额核心计算（财务严谨逻辑：已退款 或 待发货 强制归零 ¥0.00）
    def calc_settlement(row):
        st = str(row['状态']).strip()
        if st in ['已退款', '待发货']:
            return 0.0
        qty = float(row['购买数量']) if pd.notnull(row['购买数量']) else 0.0
        cost = float(row['成本价']) if pd.notnull(row['成本价']) else 0.0
        return round(qty * cost, 2)

    df_merged['结算金额'] = df_merged.apply(calc_settlement, axis=1)

    cols = list(df_merged.columns)
    cols.remove('结算金额')
    cost_idx = cols.index('成本价')
    cols.insert(cost_idx + 1, '结算金额')
    df_merged = df_merged[cols]

    refund_cnt = (df_merged['状态'] == '已退款').sum()
    unshipped_cnt = (df_merged['状态'] == '待发货').sum()
    total_settlement = df_merged['结算金额'].sum()
    print(f"  - 结算金额计算完成 (已退款行数: {refund_cnt}, 待发货行数: {unshipped_cnt}, 结算金额均为 ¥0.00)")
    print(f"  - 全表总结算金额: ¥ {total_settlement:,.2f}")

    # ---------------------------------------------------------
    # STAGE 4: 供应商标准化（字典词典 + 级联智能降级规则）
    # ---------------------------------------------------------
    print("\n[Stage 4] 供应商标准化归并...")
    ref_dict = {}
    if supplier_map_file and os.path.exists(supplier_map_file):
        try:
            df_ref = pd.read_excel(supplier_map_file, sheet_name=0, dtype=str)
            if '原始录入供应商名称' in df_ref.columns and '规范标准供应商名称' in df_ref.columns:
                ref_dict = df_ref.set_index(df_ref['原始录入供应商名称'].astype(str).str.strip())['规范标准供应商名称'].astype(str).str.strip().to_dict()
                print(f"  - 加载基准【供应商合并对应表】成功，包含 {len(ref_dict)} 条对应规则")
        except Exception as e:
            print(f"  - 读取供应商对应表警告: {e}")

    def standardize_supplier(raw_name):
        name = str(raw_name).strip()
        if name in ref_dict:
            return ref_dict[name]
        
        # 级联清洗引擎：依次剥离各类仓库后缀与新标
        cleaned = re.sub(r'(?:（执炼）)?(?:委外仓|虚拟仓|供应商虚拟仓|-记录用|仓库)$', '', name).strip()
        cleaned = re.sub(r'[\（\(]新[\）\)]|（新）|新$', '', cleaned).strip()
        
        if cleaned in ref_dict:
            return ref_dict[cleaned]
        return cleaned

    df_merged['供应商'] = df_merged['供应商'].apply(standardize_supplier)
    unique_supp_cnt = df_merged['供应商'].nunique()
    print(f"  - 归并标准化完成，提炼出 {unique_supp_cnt} 家标准供应商")

    # 保存合并总表
    with pd.ExcelWriter(merged_out, engine='openpyxl') as writer:
        df_merged.to_excel(writer, sheet_name='合并对账单', index=False)

    wb_m = openpyxl.load_workbook(merged_out)
    ws_m = wb_m['合并对账单']
    set_sheet_styles_and_widths(ws_m, is_summary_present=False)
    wb_m.save(merged_out)
    print(f"  - 保存月度合并主表成功: {merged_out}")

    # ---------------------------------------------------------
    # STAGE 5: 生成【月度供应商对账汇总表】（按供应商聚合全局总账）
    # ---------------------------------------------------------
    print("\n[Stage 5] 生成【月度供应商对账汇总表】...")
    
    supp_summary = df_merged.groupby('供应商', as_index=False).agg(
        总订单笔数=('子订单编号', 'count'),
        购买数量=('购买数量', 'sum'),
        结算金额=('结算金额', 'sum'),
        退款金额=('退款金额', 'sum'),
        退差价金额=('退差价金额', 'sum')
    ).sort_values(by='结算金额', ascending=False).reset_index(drop=True)

    supp_summary.insert(0, '序号', range(1, len(supp_summary) + 1))
    
    # 写入汇总表 Excel
    with pd.ExcelWriter(summary_out, engine='openpyxl') as writer:
        supp_summary.to_excel(writer, sheet_name=f'{month}供应商汇总', index=False)

    wb_sum = openpyxl.load_workbook(summary_out)
    ws_sum = wb_sum[f'{month}供应商汇总']

    # 底部添加合计行
    sum_row_idx = ws_sum.max_row + 1
    ws_sum.cell(row=sum_row_idx, column=1, value='合计')
    ws_sum.cell(row=sum_row_idx, column=2, value=f'共 {len(supp_summary)} 家供应商')
    ws_sum.cell(row=sum_row_idx, column=3, value=supp_summary['总订单笔数'].sum())
    ws_sum.cell(row=sum_row_idx, column=4, value=supp_summary['购买数量'].sum())
    ws_sum.cell(row=sum_row_idx, column=5, value=round(supp_summary['结算金额'].sum(), 2))
    ws_sum.cell(row=sum_row_idx, column=6, value=round(supp_summary['退款金额'].sum(), 2))
    ws_sum.cell(row=sum_row_idx, column=7, value=round(supp_summary['退差价金额'].sum(), 2))

    set_summary_sheet_styles_and_widths(ws_sum)
    wb_sum.save(summary_out)
    print(f"  - 保存月度供应商汇总表成功: {summary_out}")

    # ---------------------------------------------------------
    # STAGE 6: 批量按供应商拆分导出（含自适应列宽与底部合计行）
    # ---------------------------------------------------------
    print("\n[Stage 6] 批量按供应商拆分导出明细对账单...")
    os.makedirs(out_dir, exist_ok=True)

    for old_f in glob.glob(os.path.join(out_dir, '*.xlsx')):
        try:
            os.remove(old_f)
        except Exception:
            pass

    summary_font = Font(name='微软雅黑', size=11, bold=True)
    summary_border = Border(
        left=Side(style='thin', color='D9D9D9'),
        right=Side(style='thin', color='D9D9D9'),
        top=Side(style='medium', color='000000'),
        bottom=Side(style='double', color='000000')
    )
    summary_fill = PatternFill(start_color='F2F2F2', end_color='F2F2F2', fill_type='solid')

    suppliers = df_merged['供应商'].unique().tolist()
    generated_cnt = 0

    for supp_name in suppliers:
        sub_df = df_merged[df_merged['供应商'] == supp_name].copy()
        safe_name = sanitize_filename(supp_name)
        file_path = os.path.join(out_dir, f'【{month}】对账单_{safe_name}.xlsx')
        
        with pd.ExcelWriter(file_path, engine='openpyxl') as writer:
            sub_df.to_excel(writer, sheet_name='对账明细', index=False)
            
        wb_s = openpyxl.load_workbook(file_path)
        ws_s = wb_s['对账明细']
        
        # 底部添加合计行
        sum_row_idx = ws_s.max_row + 1
        ws_s.cell(row=sum_row_idx, column=1, value='合计').font = summary_font
        
        total_qty = sub_df['购买数量'].sum()
        total_amount = sub_df['结算金额'].sum()
        total_refund = sub_df['退款金额'].sum()
        total_diff_refund = sub_df['退差价金额'].sum()
        
        ws_s.cell(row=sum_row_idx, column=7, value=total_qty)
        ws_s.cell(row=sum_row_idx, column=9, value=round(total_amount, 2))
        ws_s.cell(row=sum_row_idx, column=11, value=round(total_refund, 2))
        ws_s.cell(row=sum_row_idx, column=13, value=round(total_diff_refund, 2))
        
        for c in range(1, ws_s.max_column + 1):
            cell = ws_s.cell(row=sum_row_idx, column=c)
            cell.font = summary_font
            cell.border = summary_border
            cell.fill = summary_fill
            if c in [9, 11, 13]:
                cell.number_format = '#,##0.00'
                cell.alignment = Alignment(horizontal='right', vertical='center')
            elif c == 7:
                cell.number_format = '#,##0'
                cell.alignment = Alignment(horizontal='right', vertical='center')
            elif c == 1:
                cell.alignment = Alignment(horizontal='center', vertical='center')

        # 应用格式与自适应列宽
        set_sheet_styles_and_widths(ws_s, is_summary_present=True)
        wb_s.save(file_path)
        generated_cnt += 1

    print(f"\n==========================================")
    print(f" 流水线执行成功!")
    print(f" 1. 合并主表: {merged_out}")
    print(f" 2. 供应商汇总表: {summary_out}")
    print(f" 3. 供应商拆分对账单 ({generated_cnt} 份): {out_dir}")
    print(f"==========================================")

if __name__ == '__main__':
    main()
