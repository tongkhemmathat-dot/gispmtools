import os
import sys
import traceback
import tkinter as tk
from tkinter import filedialog
from collections import Counter
import pandas as pd


def get_app_dir():
    """คืนค่า Path ของโฟลเดอร์ที่ไฟล์ .exe (หรือ .py) ตั้งอยู่จริง"""
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


def summarize_arcgis_stats():
    # 1. เปิดหน้าต่าง Browse เลือกโฟลเดอร์หลัก
    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)

    folder_path = filedialog.askdirectory(
        title="เลือกโฟลเดอร์ Statistics ของ ArcGIS Server (ระบบจะอ่านเฉพาะไฟล์ .dat-u)"
    )

    if not folder_path:
        print("ยกเลิกการเลือกโฟลเดอร์")
        return

    print(f"กำลังค้นหาไฟล์ .dat-u ทั้งหมดใน: {folder_path} ...")

    df_list = []
    file_count = 0
    skipped_files = []
    node_counts = Counter()

    # 2. วนลูปอ่านเฉพาะไฟล์ .dat-u แบบ Recursive (ข้าม .dat-i, .dat-uu, .dat-l)
    for dirpath, _, filenames in os.walk(folder_path):
        for filename in filenames:
            if filename.startswith("Summary_ArcGIS_"):
                continue

            if filename.lower().endswith(".dat-u"):
                full_file_path = os.path.join(dirpath, filename)
                if os.path.getsize(full_file_path) > 0:
                    try:
                        # อ่านเฉพาะ Index คอลัมน์ 0, 1, 2 (รองรับทั้งไฟล์ 9 และ 13 คอลัมน์) และระบุ UTF-8
                        temp_df = pd.read_csv(
                            full_file_path,
                            header=None,
                            usecols=[0, 1, 2],
                            names=["timestamp_ms", "full_path", "total_requests"],
                            dtype=str,
                            encoding="utf-8",
                            encoding_errors="replace",
                            on_bad_lines="skip"
                        )

                        # แปลงคอลัมน์ตัวเลขและกรองเฉพาะแถวที่ข้อมูลสมบูรณ์
                        temp_df["timestamp_ms"] = pd.to_numeric(temp_df["timestamp_ms"], errors="coerce")
                        temp_df["total_requests"] = pd.to_numeric(temp_df["total_requests"], errors="coerce")
                        temp_df = temp_df.dropna(subset=["timestamp_ms", "full_path", "total_requests"])

                        if not temp_df.empty:
                            df_list.append(temp_df)
                            file_count += 1
                            node_name = filename.split("-20")[0] if "-20" in filename else os.path.basename(dirpath)
                            node_counts[node_name] += 1
                    except Exception as e:
                        skipped_files.append((filename, str(e)))

    if not df_list:
        print("ไม่พบไฟล์ .dat-u ที่ถูกต้องในโฟลเดอร์ที่เลือก")
        return

    print(f"อ่านข้อมูลสำเร็จทั้งหมด {file_count} ไฟล์ (.dat-u)")
    print("\n--- จำนวนไฟล์ที่อ่านได้แยกตามเครื่อง (Cluster Nodes) ---")
    for node, count in sorted(node_counts.items()):
        print(f"  • {node}: {count} ไฟล์")
    if skipped_files:
        print("\n--- รายชื่อไฟล์ที่ถูกข้าม ---")
        for fname, err in skipped_files:
            print(f"  ! {fname} ({err})")
    print("-" * 50)
    print("กำลังประมวลผลรวมยอดทุกเครื่อง...")

    # 3. รวมข้อมูลทั้งหมดและแปลง Timestamp เป็นเวลาประเทศไทย (UTC+7) โดยไม่ง้อแพ็กเกจ tzdata
    df = pd.concat(df_list, ignore_index=True)
    df["full_path"] = df["full_path"].str.strip()
    df["dt_th"] = pd.to_datetime(df["timestamp_ms"], unit="ms") + pd.Timedelta(hours=7)
    df["Month_Period"] = df["dt_th"].dt.to_period("M")

    # 4. รวมยอด Total Requests ของทุกเครื่องและทุกเวอร์ชัน แยกตาม Service และ เดือน
    grouped = df.groupby(["full_path", "Month_Period"], as_index=False)["total_requests"].sum()

    # สร้างตาราง Pivot (แถว = Full_Path, คอลัมน์ = เดือน)
    pivot_df = grouped.pivot(
        index="full_path",
        columns="Month_Period",
        values="total_requests"
    ).fillna(0).astype(int)

    # เรียงลำดับคอลัมน์ตามปฏิทินจริง และเปลี่ยนชื่อคอลัมน์เป็นรูปแบบ Jan-2025, Dec-2026
    pivot_df = pivot_df.reindex(sorted(pivot_df.columns), axis=1)
    month_cols = [period.strftime("%b-%Y") for period in pivot_df.columns]
    pivot_df.columns = month_cols

    # เพิ่มคอลัมน์ Total_Requests รวมทุกเดือนไว้ท้ายสุด
    pivot_df["Total_Requests"] = pivot_df[month_cols].sum(axis=1)
    pivot_df = pivot_df.reset_index()

    # 5. แยก Folder, Service_Name และ Service_Type ออกจาก Full_Path
    split_folder = pivot_df["full_path"].str.split("/", n=1, expand=True)
    pivot_df["Folder"] = split_folder[0].where(split_folder[1].notna(), "Root")
    service_with_type = split_folder[1].fillna(split_folder[0])

    split_type = service_with_type.str.rsplit(".", n=1, expand=True)
    pivot_df["Service_Name"] = split_type[0]
    pivot_df["Service_Type"] = split_type[1].fillna("Unknown")

    # จัดเรียงคอลัมน์และเรียงแถวตาม Folder -> Service_Name
    final_cols = ["Folder", "Service_Name", "Service_Type", "full_path"] + month_cols + ["Total_Requests"]
    pivot_df = pivot_df[final_cols].rename(columns={"full_path": "Full_Path"})
    pivot_df = pivot_df.sort_values(by=["Folder", "Service_Name"], ascending=[True, True])

    # เพิ่มแถว GRAND TOTAL ไว้บรรทัดล่างสุด
    grand_total = {"Folder": "GRAND TOTAL", "Service_Name": "", "Service_Type": "", "Full_Path": ""}
    for col in month_cols + ["Total_Requests"]:
        grand_total[col] = pivot_df[col].sum()
    pivot_df = pd.concat([pivot_df, pd.DataFrame([grand_total])], ignore_index=True)

    # 6. บันทึกไฟล์ CSV ลงในโฟลเดอร์เดียวกับตัว .exe (หรือ .py)
    app_dir = get_app_dir()
    output_csv = os.path.join(app_dir, "Summary_ArcGIS_Total_Requests.csv")
    pivot_df.to_csv(output_csv, index=False, encoding="utf-8-sig")

    print("-" * 50)
    print(f"ประมวลผลเสร็จสมบูรณ์! พบทั้งหมด {len(pivot_df) - 1} Services")
    print(f"บันทึกไฟล์สรุปผลไว้ที่:\n{output_csv}")


if __name__ == "__main__":
    try:
        summarize_arcgis_stats()
    except Exception:
        print("\n[เกิดข้อผิดพลาดระหว่างทำงาน]")
        traceback.print_exc()
    finally:
        input("\nกดปุ่ม Enter เพื่อปิดหน้าต่าง...")