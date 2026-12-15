import os
import sys
import pandas as pd
from datetime import datetime
from tkinterdnd2 import DND_FILES, TkinterDnD
import tkinter as tk
from tkinter import messagebox


def safe_str(s):
    if pd.isna(s):
        return ""
    return str(s).strip()


def run_check(file_a, file_b, key_a, key_b, root):
    """核心比对逻辑"""
    if not file_a or not file_b:
        messagebox.showwarning("提示", "请先拖入两个Excel文件！")
        return
    if not key_a or not key_b:
        messagebox.showwarning("提示", "请填写用于比对的列名（主键）！")
        return

    name_a = os.path.splitext(os.path.basename(file_a))[0]
    name_b = os.path.splitext(os.path.basename(file_b))[0]

    def safe_sheet_name(s):
        bad_chars = r'\/:*?"<>|'
        for c in bad_chars:
            s = s.replace(c, "_")
        return s[:15]

    safe_name_a = safe_sheet_name(name_a)
    safe_name_b = safe_sheet_name(name_b)

    try:
        df_a = pd.read_excel(file_a, dtype=str)
        df_b = pd.read_excel(file_b, dtype=str)
    except Exception as e:
        messagebox.showerror("读取失败", f"请检查文件是否损坏、占用或不是Excel！\n错误: {e}")
        return

    # 清除无名列
    df_a = df_a.loc[:, ~df_a.columns.str.contains(r'^Unnamed')]
    df_b = df_b.loc[:, ~df_b.columns.str.contains(r'^Unnamed')]

    if key_a not in df_a.columns or key_b not in df_b.columns:
        messagebox.showerror(
            "列名错误",
            f"找不到列名！\n表A的列有: {list(df_a.columns)}\n表B的列有: {list(df_b.columns)}"
        )
        return

    # 清洗：全部转为安全字符串
    for col in df_a.columns:
        df_a[col] = df_a[col].apply(safe_str)
    for col in df_b.columns:
        df_b[col] = df_b[col].apply(safe_str)

    df_a = df_a.dropna(subset=[key_a]).rename(columns={key_a: "比对主键"})
    df_b = df_b.dropna(subset=[key_b]).rename(columns={key_b: "比对主键"})

    merged = pd.merge(
        df_a,
        df_b,
        how="outer",
        on="比对主键",
        suffixes=("_A表", "_B表"),
        indicator=True
    )

    both_in = merged[merged["_merge"] == "both"].drop(columns=["_merge"])
    only_in_a = merged[merged["_merge"] == "left_only"].drop(columns=["_merge"])
    only_in_b = merged[merged["_merge"] == "right_only"].drop(columns=["_merge"])

    conflicts = pd.DataFrame()
    common_cols = [col for col in df_a.columns if col in df_b.columns and col != "比对主键"]
    if common_cols:
        mask = pd.Series(False, index=both_in.index)
        for col in common_cols:
            mask |= (both_in[f"{col}_A表"] != both_in[f"{col}_B表"])
        conflicts = both_in[mask]

    current_time = datetime.now().strftime("%Y%m%d_%H%M%S")
    desktop_path = os.path.join(os.path.expanduser("~"), "Desktop")
    output_file = os.path.join(desktop_path, f"核对报告_{current_time}.xlsx")

    try:
        with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
            summary = pd.DataFrame({
                "核对项": [
                    f"{safe_name_a}总数",
                    f"{safe_name_b}总数",
                    "重合数量",
                    f"仅{safe_name_a}存在",
                    f"仅{safe_name_b}存在",
                    "字段不一致冲突数"
                ],
                "数量": [
                    len(df_a),
                    len(df_b),
                    len(both_in),
                    len(only_in_a),
                    len(only_in_b),
                    len(conflicts)
                ]
            })
            summary.to_excel(writer, sheet_name="汇总", index=False)

            if not only_in_a.empty:
                only_in_a.to_excel(writer, sheet_name=f"{safe_name_a}有_{safe_name_b}无", index=False)
            if not only_in_b.empty:
                only_in_b.to_excel(writer, sheet_name=f"{safe_name_b}有_{safe_name_a}无", index=False)
            if not conflicts.empty:
                conflicts.to_excel(writer, sheet_name="信息冲突", index=False)
            if not both_in.empty:
                both_in.to_excel(writer, sheet_name="重合名单", index=False)

        messagebox.showinfo(
            "核对成功",
            f"核对完成！\n文件保存到桌面：\n{os.path.basename(output_file)}"
        )
    except PermissionError:
        messagebox.showerror("导出失败", "请先关闭桌面上正在打开的Excel报告！")
    except Exception as e:
        messagebox.showerror("导出失败", f"导出异常: {e}")


def drop_a(event):
    paths = event.data
    # 处理 tkinterdnd2 带 {} 多路径格式
    files = []
    if paths.startswith("{"):
        import re
        files = re.findall(r"\{([^}]+)\}", paths)
    else:
        files = paths.split()
    if not files:
        return
    file_path = files[0]
    lbl_a.config(text=f"已选A表: {os.path.basename(file_path)}", fg="green")
    root.file_a = file_path


def drop_b(event):
    paths = event.data
    files = []
    if paths.startswith("{"):
        import re
        files = re.findall(r"\{([^}]+)\}", paths)
    else:
        files = paths.split()
    if not files:
        return
    file_path = files[0]
    lbl_b.config(text=f"已选B表: {os.path.basename(file_path)}", fg="green")
    root.file_b = file_path


# UI
root = TkinterDnD.Tk()
root.title("Excel 智能核对工具 v3.1")
root.geometry("550x450")

root.file_a = ""
root.file_b = ""

tk.Label(
    root,
    text=" 请将两个 Excel 文件拖拽到下方区域",
    font=("微软雅黑", 14, "bold")
).pack(pady=15)

# A 拖拽区
frame_a = tk.Frame(root, bg="#f0f0f0", bd=2, relief="groove", height=100)
frame_a.pack(fill="x", padx=30, pady=10)
lbl_a = tk.Label(
    frame_a,
    text="拖入【表A】 (基准名单)",
    bg="#f0f0f0",
    font=("微软雅黑", 12),
    fg="gray"
)
lbl_a.pack(expand=True, fill="both", pady=30)
lbl_a.drop_target_register(DND_FILES)
lbl_a.dnd_bind("<<Drop>>", drop_a)

# B 拖拽区
frame_b = tk.Frame(root, bg="#f0f0f0", bd=2, relief="groove", height=100)
frame_b.pack(fill="x", padx=30, pady=10)
lbl_b = tk.Label(
    frame_b,
    text="拖入【表B】 (上报名单)",
    bg="#f0f0f0",
    font=("微软雅黑", 12),
    fg="gray"
)
lbl_b.pack(expand=True, fill="both", pady=30)
lbl_b.drop_target_register(DND_FILES)
lbl_b.dnd_bind("<<Drop>>", drop_b)

# 主键输入
frame_input = tk.Frame(root)
frame_input.pack(pady=15)

tk.Label(frame_input, text="A表比对列名:", font=("微软雅黑", 10)).grid(row=0, column=0, padx=5)
entry_key_a = tk.Entry(frame_input, width=15)
entry_key_a.grid(row=0, column=1, padx=5)
entry_key_a.insert(0, "姓名")

tk.Label(frame_input, text="B表比对列名:", font=("微软雅黑", 10)).grid(row=0, column=2, padx=5)
entry_key_b = tk.Entry(frame_input, width=15)
entry_key_b.grid(row=0, column=3, padx=5)
entry_key_b.insert(0, "姓名")

btn_run = tk.Button(
    root,
    text="开始核对",
    font=("微软雅黑", 12, "bold"),
    bg="#4CAF50",
    fg="white",
    command=lambda: run_check(
        root.file_a,
        root.file_b,
        entry_key_a.get().strip(),
        entry_key_b.get().strip(),
        root
    )
)
btn_run.pack(pady=20, ipadx=20, ipady=5)

root.mainloop()
