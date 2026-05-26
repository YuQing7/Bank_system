import os
import pandas as pd
import glob
from datetime import datetime
import shutil
import traceback
from openpyxl import load_workbook

# --- 常量定义 ---
# 银行流水文件配置
BANK_FILE_KEYWORDS = ["银行", "流水", "对账单"]
BANK_HEADER_ROW = 15 # pandas读取时是0-based，所以16行是15
BANK_DATA_START_ROW = 16

# 预收款文件配置
PREPAYMENT_FILE_KEYWORDS = ["预收款"]
PREPAYMENT_HEADER_ROW = 2 # 3行是2
PREPAYMENT_DATA_START_ROW = 3

# --- 列名关键词 (取代硬编码的常量) ---
BANK_CREDIT_AMOUNT_KEYWORD = "贷方发生额"
PREPAY_AMOUNT_KEYWORD = "收款金额"
PREPAY_BILL_NO_KEYWORD = "单据编号"
PREPAY_CUSTOMER_KEYWORD = "结算客户"
PREPAY_ORDER_NO_KEYWORD = "订单编号"


def find_column_by_keyword(df_columns, keyword, file_type_for_log):
    """根据关键词模糊查找列名"""
    for col in df_columns:
        if keyword in str(col):
            return col
    # 如果循环结束都没找到，说明该列不存在
    raise ValueError(f"在{file_type_for_log}的表头中未能找到包含 '{keyword}' 关键词的列。")


# --- 主处理函数 ---

def process_reconciliation(bank_dir, prepay_dir, output_dir, bank_sheet_name, log_callback):
    """
    对账流程的主函数
    :param bank_dir: 银行流水文件夹路径
    :param prepay_dir: 预收款文件夹路径
    :param output_dir: 输出文件夹路径
    :param bank_sheet_name: 用户选择的银行流水工作表名
    :param log_callback: 用于在UI上显示日志的回调函数
    """
    try:
        log_callback("任务开始：正在查找文件...")
        
        # 1. 查找文件
        bank_file_path = find_file(bank_dir, BANK_FILE_KEYWORDS)
        prepayment_file_path = find_file(prepay_dir, PREPAYMENT_FILE_KEYWORDS)

        if not bank_file_path or not prepayment_file_path:
            log_callback("错误：未能找到必要的Excel文件，请检查文件命名和路径。")
            return

        # 2. 读取和预处理数据
        log_callback("正在读取和预处理数据...")
        bank_df, prepay_df, invalid_rows, column_mapping = read_and_preprocess_data(
            bank_file_path, prepayment_file_path, bank_sheet_name, log_callback
        )

        # 3. 核心匹配逻辑
        log_callback("正在进行数据匹配与分析...")
        results = perform_matching(bank_df, prepay_df, column_mapping, log_callback)

        # 将无效行也加入到异常报告中
        results['invalid_rows'] = invalid_rows
        
        # 4. 处理异常数据并生成报告
        log_callback("正在生成异常数据报告...")
        generate_exception_report(results, output_dir, log_callback)

        # 5. 生成最终结果文件
        log_callback("正在生成最终对账结果文件...")
        generate_reconciled_file(
            bank_file_path,
            results['matched'],
            output_dir,
            bank_sheet_name, # 传递工作表名
            column_mapping,
            log_callback
        )

        # --- 最终总结日志 ---
        log_callback("\n" + "="*30)
        log_callback("--- 对账任务最终总结 ---")
        log_callback(f"成功匹配: {len(results['matched'])} 条")
        log_callback(f"未匹配的银行流水: {len(results['unmatched_bank'])} 条")
        log_callback(f"未匹配的预收款: {len(results['unmatched_prepayment'])} 条")
        
        num_exceptions = len(results['one_to_many'][0]) + len(results['many_to_one'][0]) + len(results['many_to_many'][0])
        log_callback(f"需要人工干预的异常匹配: {num_exceptions} 条（详情请见异常报告）")
        
        if 'invalid_rows' in results:
            num_invalid = len(results['invalid_rows']['bank']) + len(results['invalid_rows']['prepayment'])
            log_callback(f"金额字段为空的无效数据: {num_invalid} 条")

        if len(results['matched']) == 0:
            log_callback("\n重要提示：由于成功匹配为0条，程序没有生成'已核对'的银行流水文件。")
            log_callback("请重点检查《异常情况报告.xlsx》以分析原因。")
        
        log_callback("="*30)
        log_callback(f"\n对账任务成功完成！\n结果文件已保存至: {output_dir}")

    except Exception as e:
        log_callback(f"发生严重错误: {e}")
        log_callback("--- 错误详细信息 ---")
        log_callback(traceback.format_exc())
        raise

def read_and_preprocess_data(bank_path, prepay_path, bank_sheet_name, log_callback):
    """读取、清洗并预处理两个Excel文件"""
    
    # 读取银行流水
    try:
        log_callback(f"正在从银行流水文件 '{os.path.basename(bank_path)}' 的 '{bank_sheet_name}' 工作表中读取数据...")
        bank_df_full = pd.read_excel(bank_path, sheet_name=bank_sheet_name, header=None, engine='openpyxl')
        bank_df_full['original_row_index'] = bank_df_full.index + 1
        header = bank_df_full.iloc[BANK_HEADER_ROW]
        bank_df = bank_df_full.iloc[BANK_DATA_START_ROW-1:].copy()
        bank_df.columns = header
        bank_df['original_row_index'] = bank_df_full['original_row_index'].iloc[BANK_DATA_START_ROW-1:]
    except Exception as e:
        log_callback(f"读取银行流水文件 '{os.path.basename(bank_path)}' 失败: {e}")
        log_callback("请检查文件是否损坏，或您在UI上选择的工作表/表头行号配置是否正确。")
        raise

    # 读取预收款
    try:
        log_callback(f"正在从预收款文件 '{os.path.basename(prepay_path)}' 的第一个工作表中读取数据...")
        prepay_df = pd.read_excel(prepay_path, sheet_name=0, header=PREPAYMENT_HEADER_ROW, engine='openpyxl')
    except Exception as e:
        log_callback(f"读取预收款文件 '{os.path.basename(prepay_path)}' 失败: {e}")
        log_callback("请检查文件是否损坏，或确认数据在第一个工作表中。")
        raise
    
    log_callback("数据读取完成，开始动态查找列名...")

    # --- 动态列名查找 ---
    column_mapping = {
        'bank_credit': find_column_by_keyword(bank_df.columns, BANK_CREDIT_AMOUNT_KEYWORD, "银行流水"),
        'prepay_amount': find_column_by_keyword(prepay_df.columns, PREPAY_AMOUNT_KEYWORD, "预收款"),
        'prepay_bill_no': find_column_by_keyword(prepay_df.columns, PREPAY_BILL_NO_KEYWORD, "预收款"),
        'prepay_customer': find_column_by_keyword(prepay_df.columns, PREPAY_CUSTOMER_KEYWORD, "预收款"),
        'prepay_order_no': find_column_by_keyword(prepay_df.columns, PREPAY_ORDER_NO_KEYWORD, "预收款"),
    }
    log_callback("动态列名查找成功:")
    for key, value in column_mapping.items():
        log_callback(f"  - {key}: '{value}'")


    # --- 数据清洗 ---
    bank_original_rows = len(bank_df)
    prepay_original_rows = len(prepay_df)

    # 转换金额为数字，无效的转为NaN
    bank_credit_col = column_mapping['bank_credit']
    prepay_amount_col = column_mapping['prepay_amount']
    bank_df[bank_credit_col] = pd.to_numeric(bank_df[bank_credit_col], errors='coerce')
    prepay_df[prepay_amount_col] = pd.to_numeric(prepay_df[prepay_amount_col], errors='coerce')

    # 找出金额为空的行，并从主DataFrame中移除它们
    invalid_bank_rows = bank_df[bank_df[bank_credit_col].isnull()]
    invalid_prepay_rows = prepay_df[prepay_df[prepay_amount_col].isnull()]
    
    invalid_rows = {
        "bank": invalid_bank_rows,
        "prepayment": invalid_prepay_rows
    }

    bank_df.dropna(subset=[bank_credit_col], inplace=True)
    prepay_df.dropna(subset=[prepay_amount_col], inplace=True)

    log_callback(f"银行流水：原始 {bank_original_rows} 行，移除 {len(invalid_bank_rows)} 行无效金额记录，剩余 {len(bank_df)} 行。")
    log_callback(f"预收款：原始 {prepay_original_rows} 行，移除 {len(invalid_prepay_rows)} 行无效金额记录，剩余 {len(prepay_df)} 行。")

    return bank_df, prepay_df, invalid_rows, column_mapping

def perform_matching(bank_df, prepay_df, column_mapping, log_callback):
    """执行核心匹配逻辑，区分唯一匹配和重复匹配"""
    
    # 从映射中获取动态列名
    bank_credit_col = column_mapping['bank_credit']
    prepay_amount_col = column_mapping['prepay_amount']

    # 1. 统计每个金额的出现次数
    log_callback("开始分析数据分布...")
    bank_counts = bank_df[bank_credit_col].value_counts()
    prepay_counts = prepay_df[prepay_amount_col].value_counts()
    log_callback(f"银行流水中，共 {len(bank_counts)} 种不同金额。其中 {len(bank_counts[bank_counts > 1])} 种金额存在重复。")
    log_callback(f"预收款中，共 {len(prepay_counts)} 种不同金额。其中 {len(prepay_counts[prepay_counts > 1])} 种金额存在重复。")

    # 2. 找出只出现一次的金额（用于1对1匹配）
    unique_in_bank = bank_counts[bank_counts == 1].index
    unique_in_prepay = prepay_counts[prepay_counts == 1].index
    
    # 3. 找出共同的、且只出现一次的金额，作为完美匹配的key
    perfect_match_keys = list(set(unique_in_bank) & set(unique_in_prepay))
    log_callback(f"找到 {len(perfect_match_keys)} 组可进行唯一匹配的金额。")

    # 4. 筛选出用于完美匹配的子数据集
    perfect_bank_df = bank_df[bank_df[bank_credit_col].isin(perfect_match_keys)]
    perfect_prepay_df = prepay_df[prepay_df[prepay_amount_col].isin(perfect_match_keys)]

    # 5. 执行完美匹配 (1 to 1 merge)
    matched_data = pd.merge(
        perfect_bank_df,
        perfect_prepay_df,
        left_on=bank_credit_col,
        right_on=prepay_amount_col,
        how='inner',
        suffixes=('_bank', '_prepay')
    )

    # 6. 识别所有异常和未匹配的数据
    matched_amounts = matched_data[bank_credit_col]
    unmatched_bank_all = bank_df[~bank_df[bank_credit_col].isin(matched_amounts)]
    unmatched_prepay_all = prepay_df[~prepay_df[prepay_amount_col].isin(matched_amounts)]
    
    log_callback(f"成功匹配 {len(matched_data)} 条记录。")
    log_callback(f"银行流水中剩余 {len(unmatched_bank_all)} 条记录待归类。")
    log_callback(f"预收款中剩余 {len(unmatched_prepay_all)} 条记录待归类。")

    # 7. 对剩余部分进行分类
    multi_in_bank = bank_counts[bank_counts > 1].index
    multi_in_prepay = prepay_counts[prepay_counts > 1].index
    one_to_many_keys = list(set(unique_in_bank) & set(multi_in_prepay))
    one_to_many_bank = unmatched_bank_all[unmatched_bank_all[bank_credit_col].isin(one_to_many_keys)]
    one_to_many_prepay = unmatched_prepay_all[unmatched_prepay_all[prepay_amount_col].isin(one_to_many_keys)]
    many_to_one_keys = list(set(multi_in_bank) & set(unique_in_prepay))
    many_to_one_bank = unmatched_bank_all[unmatched_bank_all[bank_credit_col].isin(many_to_one_keys)]
    many_to_one_prepay = unmatched_prepay_all[unmatched_prepay_all[prepay_amount_col].isin(many_to_one_keys)]
    many_to_many_keys = list(set(multi_in_bank) & set(multi_in_prepay))
    many_to_many_bank = unmatched_bank_all[unmatched_bank_all[bank_credit_col].isin(many_to_many_keys)]
    many_to_many_prepay = unmatched_prepay_all[unmatched_prepay_all[prepay_amount_col].isin(many_to_many_keys)]
    ambiguous_amounts = set(one_to_many_keys) | set(many_to_one_keys) | set(many_to_many_keys)
    final_unmatched_bank = unmatched_bank_all[~unmatched_bank_all[bank_credit_col].isin(ambiguous_amounts)]
    final_unmatched_prepay = unmatched_prepay_all[~unmatched_prepay_all[prepay_amount_col].isin(ambiguous_amounts)]

    return {
        "matched": matched_data,
        "unmatched_bank": final_unmatched_bank,
        "unmatched_prepayment": final_unmatched_prepay,
        "one_to_many": (one_to_many_bank, one_to_many_prepay),
        "many_to_one": (many_to_one_bank, many_to_one_prepay),
        "many_to_many": (many_to_many_bank, many_to_many_prepay),
    }

def generate_exception_report(results, output_dir, log_callback):
    """生成包含所有异常情况的Excel报告"""
    log_callback("防御性日志：进入 'generate_exception_report' 函数。")
    report_path = os.path.join(output_dir, f"异常情况报告_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx")
    log_callback(f"准备生成异常报告: {os.path.basename(report_path)}")

    with pd.ExcelWriter(report_path, engine='openpyxl') as writer:
        # 无效行
        if not results['invalid_rows']['bank'].empty:
            results['invalid_rows']['bank'].to_excel(writer, sheet_name="匹配字段为空_银行流水", index=False)
        if not results['invalid_rows']['prepayment'].empty:
            results['invalid_rows']['prepayment'].to_excel(writer, sheet_name="匹配字段为空_预收款", index=False)

        # 未匹配
        if not results['unmatched_bank'].empty:
            results['unmatched_bank'].to_excel(writer, sheet_name="未匹配到的银行流水", index=False)
        if not results['unmatched_prepayment'].empty:
            results['unmatched_prepayment'].to_excel(writer, sheet_name="未匹配到的预收款", index=False)

        # 组合复杂匹配的报告
        one_to_many_bank, one_to_many_prepay = results['one_to_many']
        if not one_to_many_bank.empty:
            log_callback(f"发现 {len(one_to_many_bank)} 笔银行流水存在一对多匹配。")
            one_to_many_bank.to_excel(writer, sheet_name="一对多_银行流水", index=False)
            one_to_many_prepay.to_excel(writer, sheet_name="一对多_预收款明细", index=False)

        many_to_one_bank, many_to_one_prepay = results['many_to_one']
        if not many_to_one_bank.empty:
            log_callback(f"发现 {len(many_to_one_prepay)} 笔预收款存在多对一匹配。")
            many_to_one_bank.to_excel(writer, sheet_name="多对一_银行流水明细", index=False)
            many_to_one_prepay.to_excel(writer, sheet_name="多对一_预收款", index=False)

        many_to_many_bank, many_to_many_prepay = results['many_to_many']
        if not many_to_many_bank.empty:
            log_callback(f"发现存在多对多匹配的金额。")
            many_to_many_bank.to_excel(writer, sheet_name="多对多_银行流水明细", index=False)
            many_to_many_prepay.to_excel(writer, sheet_name="多对多_预收款明细", index=False)

    log_callback("异常报告生成完毕。")

def generate_reconciled_file(bank_file_path, matched_df, output_dir, bank_sheet_name, column_mapping, log_callback):
    """复制并更新银行流水文件，填充匹配到的信息"""
    log_callback("防御性日志：进入 'generate_reconciled_file' 函数。")
    if matched_df.empty:
        log_callback("重要日志：没有任何成功匹配的记录，因此跳过生成'已核对'的银行流水文件。")
        return

    # 1. 复制原始文件到输出目录
    original_filename = os.path.basename(bank_file_path)
    filename, ext = os.path.splitext(original_filename)
    new_filename = f"{filename}_已核对_{datetime.now().strftime('%Y%m%d_%H%M%S')}{ext}"
    reconciled_path = os.path.join(output_dir, new_filename)
    
    log_callback(f"复制原始银行流水文件到: {new_filename}")
    shutil.copy(bank_file_path, reconciled_path)

    # 2. 使用 openpyxl 打开新文件进行修改
    log_callback("开始向已核对文件填充数据...")
    workbook = load_workbook(reconciled_path)
    
    # 确保我们操作的是用户选择的那个工作表
    sheet_name_map = {name.lower(): name for name in workbook.sheetnames}
    actual_sheet_name = sheet_name_map.get(bank_sheet_name.lower())
    if not actual_sheet_name:
        raise ValueError(f"在复制后的文件 {new_filename} 中找不到工作表 '{bank_sheet_name}'")
    sheet = workbook[actual_sheet_name]

    # 3. 添加新的表头
    header_row_index = BANK_HEADER_ROW + 1 # openpyxl是1-based
    sheet.cell(row=header_row_index, column=15, value="单据编号")
    sheet.cell(row=header_row_index, column=16, value="客户")
    sheet.cell(row=header_row_index, column=17, value="订单号")

    # 4. 填充数据 (使用修正后的、绝对可靠的行号索引)
    prepay_bill_no_col = column_mapping['prepay_bill_no']
    prepay_customer_col = column_mapping['prepay_customer']
    prepay_order_no_col = column_mapping['prepay_order_no']

    for _, row_data in matched_df.iterrows():
        # 从匹配结果中获取绝对可靠的原始Excel行号
        excel_row_index = row_data['original_row_index']
        
        sheet.cell(row=excel_row_index, column=15, value=row_data[prepay_bill_no_col])
        sheet.cell(row=excel_row_index, column=16, value=row_data[prepay_customer_col])
        sheet.cell(row=excel_row_index, column=17, value=row_data[prepay_order_no_col])

    # 5. 保存文件
    workbook.save(reconciled_path)
    log_callback("数据填充完成，已保存文件。")



def find_file(directory, keywords):
    """在指定目录中根据关键词查找文件"""
    for keyword in keywords:
        for ext in ('*.xlsx', '*.xls'):
            search_pattern = os.path.join(directory, f'*{keyword}*{ext}')
            files = glob.glob(search_pattern)
            if files:
                return files[0]  # 返回找到的第一个匹配文件
    return None


def get_sheet_names(file_path, log_callback):
    """获取Excel文件中的所有工作表名称"""
    try:
        if not file_path or not os.path.exists(file_path):
            log_callback("错误：银行流水文件路径无效或文件不存在。")
            return []
        log_callback(f"正在分析文件: {os.path.basename(file_path)} ...")
        xls = pd.ExcelFile(file_path)
        log_callback(f"成功读取文件，找到以下工作表: {', '.join(xls.sheet_names)}")
        return xls.sheet_names
    except Exception as e:
        log_callback(f"读取工作表列表失败: {e}")
        log_callback(traceback.format_exc())
        return []


if __name__ == '__main__':
    # 用于独立测试 core_logic.py 的代码
    def console_logger(message):
        print(f"[{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}] {message}")

    # 在这里设置测试用的文件夹路径
    # 请确保这些路径存在，或者修改为您本地的测试路径
    test_bank_dir = "./test_data/bank"
    test_prepayment_dir = "./test_data/prepayment"
    test_output_dir = "./test_data/output"
    
    # 确保测试目录存在
    for dir_path in [test_bank_dir, test_prepayment_dir, test_output_dir]:
        if not os.path.exists(dir_path):
            os.makedirs(dir_path)

    console_logger("--- 开始独立测试核心逻辑 ---")
    # 由于现在没有文件，测试会提示找不到文件
    process_reconciliation(test_bank_dir, test_prepayment_dir, test_output_dir, console_logger)
    console_logger("--- 核心逻辑测试结束 ---")