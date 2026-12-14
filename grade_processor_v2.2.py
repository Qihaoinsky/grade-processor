import openpyxl
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import os

def calculate_grades_lightweight(sheet, score_col_idx, grade_col_idx, thresholds, labels):
    """
    使用 openpyxl 直接处理数据，不依赖 Pandas
    修复同分不同等级问题：相同分数统一使用最高位次计算百分比
    """
    data = [] # 存储 (分数, 行号)
    
    # 1. 读取所有分数，空值/非数字直接填空等地
    for row in range(2, sheet.max_row + 1):
        val = sheet.cell(row=row, column=score_col_idx).value
        try:
            if val is not None:
                data.append([float(val), row])
            else:
                sheet.cell(row=row, column=grade_col_idx).value = ""
        except (ValueError, TypeError):
            sheet.cell(row=row, column=grade_col_idx).value = ""

    if not data:
        return

    # 2. 分数从大到小排序
    data.sort(key=lambda x: x[0], reverse=True)
    total_count = len(data)

    # ========== 新增逻辑：按分数分组，同分归为一组 ==========
    group_list = []
    current_score = None
    current_group_rows = []
    start_index = 0  # 当前分组第一个元素的下标
    
    for idx, (score, row_num) in enumerate(data):
        if score != current_score:
            # 上一组存入列表
            if current_group_rows:
                group_list.append((current_score, current_group_rows, start_index))
            # 新建分组
            current_score = score
            current_group_rows = [row_num]
            start_index = idx
        else:
            current_group_rows.append(row_num)
    # 存入最后一组
    if current_group_rows:
        group_list.append((current_score, current_group_rows, start_index))

    # 3. 按分组统一计算等级，同一分组所有学生共用同一个百分比
    for score, row_list, group_start_idx in group_list:
        # 使用本组最靠前的排名计算百分比（同分全部共用此比例）
        pct = (group_start_idx + 1) / total_count
        assigned_label = labels[-1]
        for boundary, label in zip(thresholds, labels):
            if pct <= boundary:
                assigned_label = label
                break
        # 组内所有行写入相同等地
        for original_row in row_list:
            sheet.cell(row=original_row, column=grade_col_idx).value = assigned_label

def process_file():
    mode = grade_mode_combo.get()
    if "初一" in mode:
        thresholds, labels = [0.35, 0.60, 0.90], ['A', 'B', 'C', 'D']
    else:
        thresholds, labels = [0.15, 0.35, 0.60, 0.90], ['A+', 'A', 'B', 'C', 'D']

    file_path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx")])
    if not file_path: return

    try:
        wb = openpyxl.load_workbook(file_path)
        sheet = wb.active
        
        # 获取表头
        headers = [sheet.cell(row=1, column=c).value for c in range(1, sheet.max_column + 1)]
        
        subjects = {
            "语文": "语文等地", "数学": "数学等地", "英语": "英语等地",
            "物理": "物理等地", "化学": "化学等地", "政治": "政治等地",
            "历史": "历史等地", "生物": "生物等地", "地理": "地理等地",
            "总分": "总分等地"
        }

        processed_count = 0
        for s_name, g_name in subjects.items():
            if s_name in headers:
                s_idx = headers.index(s_name) + 1
                # 如果找不到等地列，就在最后新建一列
                if g_name in headers:
                    g_idx = headers.index(g_name) + 1
                else:
                    g_idx = sheet.max_column + 1
                    sheet.cell(row=1, column=g_idx).value = g_name
                    headers.append(g_name) # 更新本地表头记录
                
                calculate_grades_lightweight(sheet, s_idx, g_idx, thresholds, labels)
                processed_count += 1

        if processed_count == 0:
            messagebox.showwarning("提示", "未找到匹配科目")
            return

        out_path = os.path.join(os.path.dirname(file_path), "处理结果_" + os.path.basename(file_path))
        wb.save(out_path)
        messagebox.showinfo("成功", f"处理完成！已保存至：\n{out_path}")

    except Exception as e:
        messagebox.showerror("错误", f"失败：{str(e)}")

# --- UI 保持不变 ---
root = tk.Tk()
root.title("轻量版成绩工具")
root.geometry("400x320")
tk.Label(root, text="成绩等级处理工具 (精简版)", font=("微软雅黑", 12, "bold")).pack(pady=10)
grade_mode_combo = ttk.Combobox(root, values=["初一、初二 (A:35%)", "初三 (A+:15%)"], state="readonly")
grade_mode_combo.current(0)
grade_mode_combo.pack(pady=10)
tk.Label(root, text="比例说明：\n初一: 35-60-90\n初三: 15-35-60-90", fg="gray").pack()
tk.Button(root, text="开始处理", command=process_file, bg="#4CAF50", fg="white", padx=20).pack(pady=20)
root.mainloop()
