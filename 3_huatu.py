import os
import pandas as pd
from openpyxl import load_workbook, Workbook
import matplotlib.pyplot as plt

# 全局配置
INPUT_FILE = "采样结果.xlsx"
OUTPUT_FILE = "40x40网格结果.xlsx"
RAW_SHEET = "移动窗口采样结果"
GRID_SHEET = "40x40网格数据"
PIC_NAME = "40x40声压热力图.png"
PER_LINE_SEG = 2    # 每行4段：1-1,1-11,1-21,1-31
SEG_POINT = 10      # 每段10个采样值，4*10=40
TOTAL_LINE = 40
TOTAL_COL = 20

def load_raw_sample():
    if not os.path.exists(INPUT_FILE):
        print(f"错误：找不到{INPUT_FILE}，请先运行第二步采样程序！")
        return None
    df = pd.read_excel(INPUT_FILE, sheet_name=RAW_SHEET)
    if "事件段" not in df.columns:
        print("数据表缺少【事件段】列，数据异常")
        return None
    # 拆分 行号-段标识
    df[["grid_row", "seg_id"]] = df["事件段"].str.split("-", expand=True)
    df["grid_row"] = df["grid_row"].astype(int)
    df["seg_id"] = df["seg_id"].astype(int)
    df = df.sort_values(["grid_row", "seg_id"]).reset_index(drop=True)
    print(f"原始采样数据读取完成，共{len(df)}条事件段")
    return df

def build_40x40_data(raw_df):
    # 提取所有采样列名
    sample_cols = [c for c in raw_df.columns if c.startswith("采样值")]
    full_grid = []
    for line_num in range(1, TOTAL_LINE + 1):
        line_data = raw_df[raw_df["grid_row"] == line_num].reset_index(drop=True)
        row_vals = []
        # 循环拼接4个段
        for _, seg in line_data.iterrows():
            seg_all = []
            for col in sample_cols:
                v = seg[col]
                seg_all.append(float(v) if pd.notna(v) else 0.0)
            seg_fix = seg_all[:SEG_POINT]
            if len(seg_fix) < SEG_POINT:
                seg_fix += [0.0] * (SEG_POINT - len(seg_fix))
            row_vals.extend(seg_fix)
        # 统一40列
        if len(row_vals) < TOTAL_COL:
            row_vals += [0.0] * (TOTAL_COL - len(row_vals))
        if len(row_vals) > TOTAL_COL:
            row_vals = row_vals[:TOTAL_COL]
        full_grid.append(row_vals)
    # 构造df，同时保存数字行索引
    grid_df = pd.DataFrame(full_grid)
    grid_df.index = [f"第{i+1}行" for i in range(TOTAL_LINE)]
    grid_df.columns = [f"第{i+1}列" for i in range(TOTAL_COL)]
    print("40×40网格构造完成")
    return grid_df

def save_grid_excel(raw_df, grid_df):
    wb = Workbook()
    # 写入原始采样Sheet
    ws_raw = wb.active
    ws_raw.title = RAW_SHEET
    raw_header = raw_df.columns.tolist()
    for col_idx, h in enumerate(raw_header, 1):
        ws_raw.cell(1, col_idx, h)
    for row_idx, row_data in raw_df.iterrows():
        for c_idx, val in enumerate(row_data, 1):
            ws_raw.cell(row_idx + 2, c_idx, val)
    # 写入40*40网格Sheet
    ws_grid = wb.create_sheet(GRID_SHEET)
    grid_header = ["行标识"] + grid_df.columns.tolist()
    for c, h in enumerate(grid_header, 1):
        ws_grid.cell(1, c, h)
    # 修复报错：不用r_name.index，改用enumerate取数字行号
    for real_row_idx, (row_name, row_data) in enumerate(grid_df.iterrows()):
        excel_row = real_row_idx + 2
        ws_grid.cell(excel_row, 1, row_name)
        for c_idx, val in enumerate(row_data, 2):
            ws_grid.cell(excel_row, c_idx, val)
    # 保存文件
    try:
        wb.save(OUTPUT_FILE)
        print(f"网格文件已输出：{os.path.abspath(OUTPUT_FILE)}")
    except PermissionError:
        print("保存失败！关闭Excel窗口后重新运行！")

def draw_heatmap(grid_df):
    plt.rcParams["font.family"] = ["SimHei", "Microsoft YaHei", "DejaVu Sans"]
    plt.rcParams["axes.unicode_minus"] = False
    
    # 计算图形比例，使每个格子为正方形
    n_rows = TOTAL_LINE
    n_cols = TOTAL_COL
    
    # 根据行列数自动计算图形大小
    # 基础尺寸：每个格子0.6英寸，同时保证最小尺寸
    base_size = 0.6
    fig_width = n_cols * base_size + 2  # 加2英寸用于colorbar和边距
    fig_height = n_rows * base_size + 1  # 加1英寸用于标题和边距
    
    # 限制最大尺寸，避免图形过大
    max_size = 30
    if fig_width > max_size:
        fig_width = max_size
    if fig_height > max_size:
        fig_height = max_size
    
    fig, ax = plt.subplots(figsize=(fig_width, fig_height), dpi=120)
    
    mat = grid_df.values
    
    # ✅ 已更换为 plasma 色系
    im = ax.imshow(mat, cmap="plasma", aspect="equal")
    
    # 添加colorbar
    cb = fig.colorbar(im, ax=ax)
    cb.set_label("声压幅值", fontsize=11)
    
    ax.set_title("40×40扫描面声压热力分布图", fontsize=15, pad=18)
    ax.set_xlabel("扫描列", fontsize=12)
    ax.set_ylabel("扫描行", fontsize=12)
    
    # 设置刻度
    ax.set_xticks(range(n_cols))
    ax.set_xticklabels(grid_df.columns, rotation=45, ha="right", fontsize=9)
    ax.set_yticks(range(n_rows))
    ax.set_yticklabels(grid_df.index, fontsize=9)
    
    # 设置坐标轴等比例
    ax.set_aspect('equal')
    
    plt.tight_layout()
    plt.savefig(PIC_NAME, dpi=300, bbox_inches="tight")
    print(f"热力图图片保存成功：{os.path.abspath(PIC_NAME)}")
    plt.show()

if __name__ == "__main__":
    print("===== 最终40×40网格生成+热力图程序 =====")
    df_raw = load_raw_sample()
    if df_raw is not None:
        df_4040 = build_40x40_data(df_raw)
        save_grid_excel(df_raw, df_4040)
        draw_heatmap(df_4040)
    print("全部流程执行完毕！")