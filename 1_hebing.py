import os
import pandas as pd
from openpyxl import load_workbook, Workbook

# 全局配置参数
POINTS_PER_LINE = 40       # 单行横向最大采集点数
POINTS_PER_TRIG = 10       # 每间隔多少点触发一次信号
TRIG_PER_LINE = POINTS_PER_LINE // POINTS_PER_TRIG + 1  # 每行触发次数
SOURCE_FILE = "处理前.xlsx"
OUTPUT_FILE = "匹配结果.xlsx"
SHEET_SOUND = "shengya"
SHEET_TRIG = "xinhao"
RESULT_SHEET = "区间声压匹配"

def load_sound_data(file_path):
    wb = load_workbook(file_path, data_only=True)
    ws = wb[SHEET_SOUND]
    z_row = [cell.value for cell in ws[1]]
    time_row = [cell.value for cell in ws[3]]   # 仅读取第三行时间，不读第二行日期
    sound_row = [cell.value for cell in ws[4]]

    data_list = []
    # 过滤无效数据，保留所有正常时间
    for idx, z_val in enumerate(z_row):
        t_raw = time_row[idx]
        s_val = sound_row[idx]
        if z_val is None or s_val is None or t_raw is None:
            continue
        time_str = str(t_raw).strip()
        if time_str == "Time:":
            continue
        if "0000/01/01" in time_str or "-" in time_str:
            continue
        # 双层解析兜底，兼容毫秒格式
        try:
            full_dt = pd.to_datetime(f"2026-07-10 {time_str}", format="%Y-%m-%d %H:%M:%S:%f")
            pure_time = full_dt.time()
        except Exception:
            try:
                full_dt = pd.to_datetime(f"2026-07-10 {time_str}")
                pure_time = full_dt.time()
            except:
                continue
        data_list.append({
            "full_datetime": full_dt,
            "pure_time": pure_time,
            "Z-index": z_val,
            "sound_val": s_val
        })
    if len(data_list) == 0:
        print("No valid sound data")
        return pd.DataFrame()
    df_sound = pd.DataFrame(data_list)
    df_sound = df_sound.sort_values("full_datetime").reset_index(drop=True)
    print(f"Sound data loaded: {len(df_sound)} points")
    return df_sound

def load_trig_data(file_path):
    df_trig_raw = pd.read_excel(file_path, header=None, sheet_name=SHEET_TRIG)
    trig_list = []
    for row_val in df_trig_raw[0]:
        if row_val is None:
            continue
        time_str = str(row_val).split("]")[0].strip("[")
        try:
            full_dt = pd.to_datetime(time_str)
            pure_time = full_dt.time()
        except Exception:
            continue
        trig_list.append({
            "full_datetime": full_dt,
            "pure_time": pure_time
        })
    if len(trig_list) == 0:
        print("No valid trigger data")
        return pd.DataFrame()
    df_trig = pd.DataFrame(trig_list)
    df_trig = df_trig.sort_values("full_datetime").reset_index(drop=True)
    print(f"平台触发信号加载完成，总触发次数：{len(df_trig)}")
    return df_trig

def time_to_ms(time_obj):
    """将time对象转为当日总毫秒数，用于区间比对"""
    h = time_obj.hour
    m = time_obj.minute
    s = time_obj.second
    us = time_obj.microsecond
    return h * 3600 * 1000 + m * 60 * 1000 + s * 1000 + us / 1000

def get_sound_strict(start_t, end_t, sound_df):
    """严格无容错区间匹配，返回区间内所有声压值列表"""
    start_ms = time_to_ms(start_t)
    end_ms = time_to_ms(end_t)
    seq = []
    for _, row in sound_df.iterrows():
        s_ms = time_to_ms(row["pure_time"])
        if start_ms <= s_ms <= end_ms:
            seq.append(row["sound_val"])
    return seq

def generate_match_result(sound_df, trig_df):
    """保留所有触发区间，不过滤任何移动段"""
    if sound_df.empty or trig_df.empty:
        return pd.DataFrame()
    res_list = []
    total_trig = len(trig_df)
    for i in range(total_trig - 1):
        t1 = trig_df.loc[i]
        t2 = trig_df.loc[i+1]
        st = t1["pure_time"]
        et = t2["pure_time"]
        sound_seq = get_sound_strict(st, et, sound_df)
        # 【核心修改】去掉采样数过滤，所有区间全部保留
        print(f"区间 {st} ~ {et}，采样数：{len(sound_seq)}")
        res_list.append({
            "触发起始完整时间": str(t1["full_datetime"]),
            "触发结束完整时间": str(t2["full_datetime"]),
            "起始时分毫秒": str(st),
            "结束时分毫秒": str(et),
            "序列长度": len(sound_seq),
            "声压序列": sound_seq  # 直接存列表，不拼接字符串
        })
    result_df = pd.DataFrame(res_list)
    print(f"\n总区间数：{len(result_df)}")
    return result_df

def save_output(df):
    """每个声压值单独占一个单元格，自动适配最大采样长度"""
    wb = Workbook()
    ws = wb.create_sheet(RESULT_SHEET)
    
    # 基础表头
    base_headers = ["触发起始完整时间", "触发结束完整时间", "起始时分毫秒", "结束时分毫秒", "序列长度"]
    # 计算最大采样数，生成声压值表头
    max_seq_len = df["序列长度"].max() if not df.empty else 0
    sound_headers = [f"声压值{i+1}" for i in range(max_seq_len)]
    all_headers = base_headers + sound_headers
    
    # 写入表头
    for col_idx, head in enumerate(all_headers, 1):
        ws.cell(1, col_idx, value=head)
    
    # 写入数据
    row_num = 2
    if not df.empty:
        for _, row in df.iterrows():
            # 写入基础字段
            for col_idx, val in enumerate(row[base_headers], 1):
                ws.cell(row_num, col_idx, value=val)
            # 每个声压值单独写入对应列
            sound_seq = row["声压序列"]
            for val_idx, val in enumerate(sound_seq, 1):
                ws.cell(row_num, len(base_headers) + val_idx, value=val)
            row_num += 1
    
    wb.save(OUTPUT_FILE)
    print(f"\n结果文件已生成：{os.path.abspath(OUTPUT_FILE)}")

if __name__ == "__main__":
    cur_dir = os.getcwd()
    full_path = os.path.join(cur_dir, SOURCE_FILE)
    print(f"Current dir: {cur_dir}")
    print(f"Read file: {full_path}")
    if not os.path.exists(full_path):
        print("Error: File not found")
    else:
        df_sound = load_sound_data(full_path)
        df_trig = load_trig_data(full_path)
        match_df = generate_match_result(df_sound, df_trig)
        save_output(match_df)
        print("All done")
