import os
from openpyxl import load_workbook, Workbook

# 配置参数
SOURCE_FILE = "匹配结果.xlsx"   # 输入文件
OUTPUT_FILE = "采样结果.xlsx"    # 输出文件
TARGET_SHEET = "区间声压匹配"    # 原始数据Sheet名
TRIG_PER_LINE = 3                # 每n个触发段为1组（n-1个有效段+1个移动段）
POINT_STEP = 10                  # 事件段编号步长 + 采样步长计算分母
START_POINT = 4                  # 采样起始点（1-indexed，从第3个元素开始）

# 根据TRIG_PER_LINE动态计算移动段索引
MOVE_SEGMENT_INDEX = TRIG_PER_LINE - 1  # 组内最后一个索引为移动段

def process_match_result():
    # 1. 读取原始匹配结果文件
    if not os.path.exists(SOURCE_FILE):
        print(f"错误：未找到输入文件 {SOURCE_FILE}")
        return
    
    wb_original = load_workbook(SOURCE_FILE)
    print(f"文件内所有工作表：{wb_original.sheetnames}")
    print(f"配置：每组{TRIG_PER_LINE}行，移动段在组内索引{MOVE_SEGMENT_INDEX}（第{MOVE_SEGMENT_INDEX+1}行）")
    
    if TARGET_SHEET not in wb_original.sheetnames:
        print(f"错误：未找到目标Sheet {TARGET_SHEET}")
        return
    
    ws_original = wb_original[TARGET_SHEET]
    print(f"成功读取目标Sheet，总行数：{ws_original.max_row}，总列数：{ws_original.max_column}")

    # 2. 新建输出工作簿，创建两个Sheet
    wb_output = Workbook()
    ws_valid = wb_output.active
    ws_valid.title = "有效采样结果"
    ws_sample = wb_output.create_sheet("移动窗口采样结果")

    # 3. 处理表头
    # 3.1 有效采样结果Sheet表头
    original_headers = [cell.value for cell in ws_original[1]]
    valid_headers = ["事件段"] + original_headers
    for col_idx, header in enumerate(valid_headers, 1):
        ws_valid.cell(1, col_idx, value=header)
    
    # 3.2 移动窗口采样结果Sheet表头
    sample_headers = ["事件段"]
    max_seq_len = 0
    for original_row_idx in range(2, ws_original.max_row + 1):
        seq_len = ws_original.cell(original_row_idx, 5).value
        if seq_len and seq_len > max_seq_len:
            max_seq_len = seq_len
    
    max_sample_col = max_seq_len if max_seq_len > 0 else 100  # 默认100列
    for i in range(1, max_sample_col + 1):
        sample_headers.append(f"采样值{i}")
    
    for col_idx, header in enumerate(sample_headers, 1):
        ws_sample.cell(1, col_idx, value=header)

    # 4. 遍历数据行，处理过滤+采样
    valid_row = 2
    sample_row = 2
    total_raw_data = ws_original.max_row - 1
    print(f"原始有效数据行数：{total_raw_data}")

    if total_raw_data == 0:
        print("警告：目标Sheet内没有任何数据行！")
        wb_output.save(OUTPUT_FILE)
        return

    skipped_count = 0
    processed_count = 0

    for original_row_idx in range(2, ws_original.max_row + 1):
        # 4.1 移动段过滤逻辑
        group_idx = (original_row_idx - 2) // TRIG_PER_LINE
        in_group_idx = (original_row_idx - 2) % TRIG_PER_LINE
        
        # 检查是否为移动段（组的最后一行）
        if in_group_idx == MOVE_SEGMENT_INDEX:
            print(f"跳过移动段，原始行号：{original_row_idx}，组号：{group_idx+1}，组内索引：{in_group_idx}")
            skipped_count += 1
            continue

        # 4.2 生成事件段编号
        event_group = group_idx + 1
        event_seq = in_group_idx * POINT_STEP + 1
        event_id = f"{event_group}-{event_seq}"

        # 4.3 写入有效采样结果Sheet
        ws_valid.cell(valid_row, 1, value=event_id)
        for col_idx in range(1, ws_original.max_column + 1):
            cell_value = ws_original.cell(original_row_idx, col_idx).value
            ws_valid.cell(valid_row, col_idx + 1, value=cell_value)
        valid_row += 1

        # 4.4 移动窗口采样逻辑
        seq_len = ws_original.cell(original_row_idx, 5).value
        sound_values = []
        if seq_len and seq_len > 0:
            for col_idx in range(6, min(6 + seq_len, ws_original.max_column + 1)):
                val = ws_original.cell(original_row_idx, col_idx).value
                if val is not None:
                    sound_values.append(val)
        
        # 4.4.2 计算采样步长
        if len(sound_values) == 0:
            step = 1
        else:
            step = max(1, int(len(sound_values) / POINT_STEP))
        
        # 4.4.3 执行移动窗口采样
        sample_values = []
        start_idx = START_POINT - 1
        if start_idx < len(sound_values):
            for i in range(start_idx, len(sound_values), step):
                sample_values.append(sound_values[i])
        
        # 4.4.4 写入移动窗口采样结果Sheet
        ws_sample.cell(sample_row, 1, value=event_id)
        for val_idx, val in enumerate(sample_values, 1):
            if val_idx + 1 <= len(sample_headers):  # 防止超出表头列数
                ws_sample.cell(sample_row, val_idx + 1, value=val)
        sample_row += 1
        processed_count += 1

    # 5. 保存输出文件
    wb_output.save(OUTPUT_FILE)
    print(f"\n处理完成！")
    print(f"原始总数据行数：{total_raw_data}")
    print(f"过滤掉移动段行数：{skipped_count}")
    print(f"保留有效段数：{processed_count}")
    print(f"有效采样结果写入行数：{valid_row - 2}")
    print(f"移动窗口采样结果写入行数：{sample_row - 2}")
    print(f"结果文件已生成：{os.path.abspath(OUTPUT_FILE)}")

if __name__ == "__main__":
    process_match_result()