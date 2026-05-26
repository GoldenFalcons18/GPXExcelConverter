import os
import threading
import math
import tkinter as tk
from tkinter import filedialog, messagebox
from tkinter import ttk
from lxml import etree
import pandas as pd
from openpyxl import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.worksheet.table import Table, TableStyleInfo

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    DND_AVAILABLE = True
except ImportError:
    DND_AVAILABLE = False


APP_NAME = "GPX → Excel 変換アプリ Pro"


def debug_log(message):
    log_text.insert(tk.END, message + "\n")
    log_text.see(tk.END)
    root.update_idletasks()


def haversine(lat1, lon1, lat2, lon2):
    if None in [lat1, lon1, lat2, lon2]:
        return 0

    r = 6371000
    phi1 = math.radians(lat1)
    phi2 = math.radians(lat2)

    d_phi = math.radians(lat2 - lat1)
    d_lambda = math.radians(lon2 - lon1)

    a = (
        math.sin(d_phi / 2) ** 2
        + math.cos(phi1) * math.cos(phi2) * math.sin(d_lambda / 2) ** 2
    )

    c = 2 * math.atan2(math.sqrt(a), math.sqrt(1 - a))

    return r * c


def parse_gpx(gpx_path):
    tree = etree.parse(gpx_path)
    root_xml = tree.getroot()

    namespace_uri = root_xml.nsmap.get(None)

    if namespace_uri:
        ns = {"gpx": namespace_uri}
        trkpts = root_xml.findall(".//gpx:trkpt", ns)
    else:
        trkpts = root_xml.findall(".//trkpt")

    rows = []

    for trkpt in trkpts:
        lat = trkpt.get("lat")
        lon = trkpt.get("lon")

        if namespace_uri:
            ele = trkpt.find("gpx:ele", ns)
            time = trkpt.find("gpx:time", ns)
        else:
            ele = trkpt.find("ele")
            time = trkpt.find("time")

        rows.append({
            "latitude": float(lat) if lat else None,
            "longitude": float(lon) if lon else None,
            "elevation_m": float(ele.text) if ele is not None and ele.text else None,
            "timestamp_utc": time.text if time is not None else None
        })

    return pd.DataFrame(rows)


def enrich_dataframe(df):
    df["timestamp_utc"] = pd.to_datetime(df["timestamp_utc"], errors="coerce", utc=True)

    df["timestamp_jst"] = df["timestamp_utc"].dt.tz_convert("Asia/Tokyo")
    df["timestamp_utc"] = df["timestamp_utc"].dt.tz_localize(None)
    df["timestamp_jst"] = df["timestamp_jst"].dt.tz_localize(None)

    distances = [0]
    speeds = [0]
    total_distances = [0]

    total = 0

    for i in range(1, len(df)):
        d = haversine(
            df.loc[i - 1, "latitude"],
            df.loc[i - 1, "longitude"],
            df.loc[i, "latitude"],
            df.loc[i, "longitude"]
        )

        total += d

        t1 = df.loc[i - 1, "timestamp_utc"]
        t2 = df.loc[i, "timestamp_utc"]

        seconds = 0
        if pd.notna(t1) and pd.notna(t2):
            seconds = (t2 - t1).total_seconds()

        speed_kmh = (d / seconds) * 3.6 if seconds > 0 else 0

        distances.append(round(d, 2))
        total_distances.append(round(total, 2))
        speeds.append(round(speed_kmh, 2))

    df["distance_from_prev_m"] = distances
    df["total_distance_m"] = total_distances
    df["speed_kmh"] = speeds

    return df


def save_excel(df, output_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "GPX Track"

    for row in dataframe_to_rows(df, index=False, header=True):
        ws.append(row)

    header_fill = PatternFill("solid", fgColor="D9EAF7")

    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    for col in ws.columns:
        max_len = 0
        col_letter = col[0].column_letter

        for cell in col:
            value = "" if cell.value is None else str(cell.value)
            max_len = max(max_len, len(value))

        ws.column_dimensions[col_letter].width = min(max_len + 2, 35)

    table_ref = ws.dimensions
    table = Table(displayName="GPXTrackTable", ref=table_ref)

    style = TableStyleInfo(
        name="TableStyleMedium2",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False
    )

    table.tableStyleInfo = style
    ws.add_table(table)

    summary = wb.create_sheet("Summary")

    total_distance_km = round(df["total_distance_m"].max() / 1000, 3)
    max_speed = round(df["speed_kmh"].max(), 2)
    avg_speed = round(df[df["speed_kmh"] > 0]["speed_kmh"].mean(), 2)

    start_time = df["timestamp_jst"].min()
    end_time = df["timestamp_jst"].max()

    summary_data = [
        ["項目", "値"],
        ["ポイント数", len(df)],
        ["総距離 km", total_distance_km],
        ["最高速度 km/h", max_speed],
        ["平均速度 km/h", avg_speed],
        ["開始時刻 JST", start_time],
        ["終了時刻 JST", end_time],
    ]

    for row in summary_data:
        summary.append(row)

    for cell in summary[1]:
        cell.font = Font(bold=True)
        cell.fill = header_fill

    summary.column_dimensions["A"].width = 20
    summary.column_dimensions["B"].width = 30

    wb.save(output_path)


def convert_one_file(gpx_path):
    debug_log("--------------------------------")
    debug_log(f"入力: {gpx_path}")

    if not os.path.exists(gpx_path):
        debug_log("エラー: ファイルが存在しません")
        return False

    if not gpx_path.lower().endswith(".gpx"):
        debug_log("スキップ: GPXファイルではありません")
        return False

    try:
        df = parse_gpx(gpx_path)

        if df.empty:
            debug_log("エラー: トラックポイントがありません")
            return False

        df = enrich_dataframe(df)

        output_path = os.path.splitext(gpx_path)[0] + ".xlsx"

        save_excel(df, output_path)

        debug_log(f"ポイント数: {len(df)}")
        debug_log(f"出力: {output_path}")
        debug_log("成功")

        return True

    except Exception as e:
        debug_log(f"エラー: {e}")
        return False


def convert_files_thread():
    files = file_listbox.get(0, tk.END)

    if not files:
        messagebox.showwarning("警告", "GPXファイルを追加してください")
        return

    convert_button.config(state="disabled")
    progress_bar["maximum"] = len(files)
    progress_bar["value"] = 0

    success_count = 0

    debug_log("=== 変換開始 ===")

    for index, file_path in enumerate(files, start=1):
        result = convert_one_file(file_path)

        if result:
            success_count += 1

        progress_bar["value"] = index
        root.update_idletasks()

    debug_log("=== 変換完了 ===")
    debug_log(f"成功: {success_count} / {len(files)}")

    convert_button.config(state="normal")

    messagebox.showinfo(
        "完了",
        f"変換完了\n\n成功: {success_count} / {len(files)}"
    )


def start_convert():
    thread = threading.Thread(target=convert_files_thread)
    thread.daemon = True
    thread.start()


def add_files(paths):
    for path in paths:
        path = path.strip()

        if path.startswith("{") and path.endswith("}"):
            path = path[1:-1]

        if os.path.isfile(path) and path.lower().endswith(".gpx"):
            if path not in file_listbox.get(0, tk.END):
                file_listbox.insert(tk.END, path)
                debug_log(f"追加: {path}")
        else:
            debug_log(f"スキップ: {path}")


def select_files():
    files = filedialog.askopenfilenames(
        title="GPXファイルを選択",
        filetypes=[("GPX files", "*.gpx"), ("All files", "*.*")]
    )

    if files:
        add_files(files)


def clear_files():
    file_listbox.delete(0, tk.END)
    progress_bar["value"] = 0
    debug_log("リストをクリアしました")


def drop_files(event):
    raw_data = event.data

    paths = root.tk.splitlist(raw_data)
    add_files(paths)


def open_output_folder():
    files = file_listbox.get(0, tk.END)

    if not files:
        messagebox.showwarning("警告", "ファイルがありません")
        return

    folder = os.path.dirname(files[0])

    if os.path.exists(folder):
        os.startfile(folder)


# =========================
# GUI
# =========================
if DND_AVAILABLE:
    root = TkinterDnD.Tk()
else:
    root = tk.Tk()

root.title(APP_NAME)
root.geometry("780x620")
root.resizable(False, False)

title_label = tk.Label(
    root,
    text=APP_NAME,
    font=("Yu Gothic", 20, "bold")
)
title_label.pack(pady=12)

drop_label = tk.Label(
    root,
    text="GPXファイルをここにドラッグ&ドロップ",
    relief="ridge",
    width=90,
    height=4,
    bg="#f5f5f5",
    font=("Yu Gothic", 10)
)
drop_label.pack(pady=8)

if DND_AVAILABLE:
    drop_label.drop_target_register(DND_FILES)
    drop_label.dnd_bind("<<Drop>>", drop_files)

button_frame = tk.Frame(root)
button_frame.pack(pady=8)

select_button = tk.Button(
    button_frame,
    text="ファイル追加",
    command=select_files,
    width=16
)
select_button.grid(row=0, column=0, padx=5)

clear_button = tk.Button(
    button_frame,
    text="リストクリア",
    command=clear_files,
    width=16
)
clear_button.grid(row=0, column=1, padx=5)

folder_button = tk.Button(
    button_frame,
    text="保存先を開く",
    command=open_output_folder,
    width=16
)
folder_button.grid(row=0, column=2, padx=5)

file_listbox = tk.Listbox(root, width=110, height=8)
file_listbox.pack(pady=8)

convert_button = tk.Button(
    root,
    text="Excelに変換",
    command=start_convert,
    font=("Yu Gothic", 13, "bold"),
    width=24,
    height=2
)
convert_button.pack(pady=8)

progress_bar = ttk.Progressbar(
    root,
    orient="horizontal",
    length=650,
    mode="determinate"
)
progress_bar.pack(pady=8)

log_label = tk.Label(root, text="デバッグログ")
log_label.pack()

log_text = tk.Text(root, width=95, height=13)
log_text.pack(pady=5)

debug_log("アプリ起動完了")

if not DND_AVAILABLE:
    debug_log("注意: ドラッグ&ドロップ機能が無効です")
    debug_log("pip install tkinterdnd2 を実行してください")

root.mainloop()