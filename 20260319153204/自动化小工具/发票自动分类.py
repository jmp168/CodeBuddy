import pandas as pd
import shutil
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, ttk

# ================= 配置区域 =================
BASE_DIR = Path(r"D:\3.代理业务\1.贺州市望宝山石材有限公司")

# 发票电子版存档（搜索来源）
SRC_INVOICE_STORE = BASE_DIR / r"3.发票\发票电子版存档"

# 目标根目录
DEST_ROOT = BASE_DIR / r"3.发票\已分采点发票"

# ================= 主逻辑 =================

def pick_excel_file():
    """弹出文件选择框，让用户选择 Excel 文件"""
    root = tk.Tk()
    root.withdraw()  # 隐藏主窗口
    root.attributes("-topmost", True)
    file_path = filedialog.askopenfilename(
        title="请选择要处理的 Excel 文件",
        filetypes=[("Excel 文件", "*.xlsx *.xls")],
        initialdir=BASE_DIR / r"22.原始数据\发票原数数据\发票分采点"
    )
    root.destroy()
    return Path(file_path) if file_path else None


def pick_sheet(excel_path):
    """弹出对话框让用户选择 Sheet"""
    xl = pd.ExcelFile(excel_path)
    sheet_names = xl.sheet_names

    if len(sheet_names) == 1:
        return sheet_names[0]

    selected = [""]

    def on_confirm():
        selected[0] = combo.get()
        dialog.destroy()

    def on_cancel():
        dialog.destroy()

    dialog = tk.Tk()
    dialog.title("选择工作表")
    dialog.attributes("-topmost", True)
    dialog.resizable(False, False)

    tk.Label(dialog, text="请选择要处理的工作表：", padx=20, pady=10).pack()

    combo = ttk.Combobox(dialog, values=sheet_names, state="readonly", width=30)
    combo.current(0)
    combo.pack(padx=20, pady=5)

    btn_frame = tk.Frame(dialog)
    btn_frame.pack(pady=10)
    tk.Button(btn_frame, text="确定", width=10, command=on_confirm).pack(side=tk.LEFT, padx=5)
    tk.Button(btn_frame, text="取消", width=10, command=on_cancel).pack(side=tk.LEFT, padx=5)

    # 居中显示
    dialog.update_idletasks()
    w, h = dialog.winfo_width(), dialog.winfo_height()
    sw, sh = dialog.winfo_screenwidth(), dialog.winfo_screenheight()
    dialog.geometry(f"{w}x{h}+{(sw-w)//2}+{(sh-h)//2}")

    dialog.mainloop()
    return selected[0]


def classify_invoices(excel_path, sheet_name):
    """读 Excel -> 搜 PDF -> 复制到目标结构"""
    task_name = sheet_name  # 用 Sheet 名作为一级文件夹

    try:
        df = pd.read_excel(excel_path, sheet_name=sheet_name)
        # D 列 (idx 3)=发票号码，H 列 (idx 7)=部门，从第 2 行 (idx 0) 开始
        data = df.iloc[0:, [3, 7]].dropna(subset=[df.columns[3]])

        success, fail = 0, 0

        for _, row in data.iterrows():
            inv_no = str(row.iloc[0]).strip()
            dept   = str(row.iloc[1]).strip() if pd.notna(row.iloc[1]) else "未知部门"

            if not inv_no:
                continue

            # 搜索 PDF
            found = None
            for f in SRC_INVOICE_STORE.rglob("*.pdf"):
                if inv_no in f.name:
                    found = f
                    break

            if not found:
                print(f"⚠️  未找到发票：{inv_no}")
                fail += 1
                continue

            # 目标路径：根目录 / Sheet名 / 部门名 / 文件
            dest_dir = DEST_ROOT / task_name / dept
            try:
                dest_dir.mkdir(parents=True, exist_ok=True)
                shutil.copy2(found, dest_dir / found.name)
                success += 1
            except Exception as e:
                print(f"❌ 复制失败 {inv_no}: {e}")
                fail += 1

        print(f"\n📊 [{task_name}] 完成：成功 {success}，未找到 {fail}")

    except Exception as e:
        print(f"❌ 异常：{e}")


def main():
    print("🚀 发票分类工具启动...\n")

    # 1. 选择 Excel 文件
    excel_path = pick_excel_file()
    if not excel_path:
        print("❌ 未选择文件，程序退出。")
        return
    print(f"📂 已选择文件：{excel_path.name}")

    # 2. 选择 Sheet
    sheet_name = pick_sheet(excel_path)
    if not sheet_name:
        print("❌ 未选择有效工作表，程序退出。")
        return
    print(f"📋 已选择工作表：{sheet_name}\n")

    # 3. 执行分类
    classify_invoices(excel_path, sheet_name)

    print("\n🎉 任务结束！")


if __name__ == "__main__":
    main()
