import random
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

random.seed(42)

def create_30_row_demo():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "元件量測原始資料"

    headers = [
        "量測編號", "量測日期", "元件類別", "元件型號",
        "標稱值", "實測值", "量測電壓(V)", "量測環境溫度(°C)", "負責學生", "備註"
    ]
    ws.append(headers)

    # Style header
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, name="Microsoft JhengHei")
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    rows = [
        ["M001", "2026/11/01", "電阻", "R-10K", "10 kΩ", "9.98", "5.0", "25.1", "王小明", "正常"],
        ["M002", "2026-11-01", "電阻 ", "r-10k", "10kΩ", "10.05 kΩ", "5.0", "25.2", " 李大華 ", "正常"],
        ["M003", "2026/11/02", "電容", "C-100uF", "100 μF", "98.4", "3.3", "24.8", "張美玲", ""],
        ["M004", "11/02/2026", "CAPACITOR", "C-100uF", "100uF", "102.1", "3.3V", "25.0", "陳志豪", "正常"],
        ["M005", "2026/11/03", "電感", "L-10mH", "10 mH", "N/A", "5.0", "25.3", "林怡君", "儀器未歸零"],
        ["M006", "2026/11/03", "電阻", "R-1K", "1 kΩ", "1.01", "5.0", "25.1", "王小明", "正常"],
        ["M006", "2026/11/03", "電阻", "R-1K", "1 kΩ", "1.01", "5.0", "25.1", "王小明", "正常"], # 重複列
        ["M007", "2026/11/04", "二極體", "1N4148", "0.7 V", "0.68", "5.0", "24.9", "黃冠宇", "順向壓降"],
        ["M008", "2026/11/04", "  電阻", "R-4.7K", "4.7 kΩ", "-4.65", "5.0", "25.0", "吳雅婷", "異常負值"],
        ["M009", "2026/11/05", "電容", "C-10uF", "10 μF", "9.92", "3.3", "999", "李大華", "溫度感測器異常"],
        ["M010", "2026-11-05", "電晶體", "2N2222", "hFE 100", "112", "5.0", "25.4", "張美玲", "正常"],
        ["M011", "2026/11/06", "運算放大器", "LM358", "Gain 10", "9.95", "12.0", "25.2", "陳志豪", ""],
        ["M012", "2026/11/06", "電阻", "R-220", "220 Ω", "219.5 Ω", "5.0", "25.1", "林怡君", "正常"],
        ["M013", "2026/11/07", "電容", "C-47uF", "47 μF", "", "3.3", "24.7", "黃冠宇", "漏填實測值"],
        ["M014", "2026/11/07", "電感", "L-100uH", "100 μH", "99.8", "5.0", "25.0", "吳雅婷", "正常"],
        ["M015", "2026/11/08", "resistor", "R-100K", "100 kΩ", "100.2", "5.0", "25.3", "王小明", "正常"],
        ["M016", "2026/11/08", "二極體", "1N4007", "0.7 V", "0.71", "5.0", "25.1", "李大華", "正常"],
        ["M017", "2026/11/09", "電阻", "R-330", "330 Ω", "328.4", "5.0", "24.8", "張美玲", "正常"],
        ["M018", "2026/11/09", "電容", "C-220uF", "220 μF", "215.0", "3.3", "25.0", "陳志豪", "正常"],
        ["M019", "2026/11/10", "電晶體", "2N3904", "hFE 150", "148", "5.0", "25.2", "林怡君", "正常"],
        ["M020", "2026/11/10", "運算放大器", "TL072", "Gain 5", "5.01", "12.0", "25.1", "黃冠宇", "正常"],
        ["M021", "2026/11/11", "電阻", "R-10K", "10 kΩ", "10.01", "5.0", "25.0", "吳雅婷", "正常"],
        ["M022", "2026/11/11", "電容", "C-1uF", "1 μF", "0.98", "3.3", "24.9", "王小明", "正常"],
        ["M023", "2026/11/12", "電感", "L-1mH", "1 mH", "1.02", "5.0", "25.1", "李大華", "正常"],
        ["M024", "2026/11/12", "二極體", "1N5819", "0.3 V", "0.32", "5.0", "25.3", "張美玲", "蕭特基二極體"],
        ["M025", "2026/11/13", "電阻", "R-2.2K", "2.2 kΩ", "2.19", "5.0", "25.0", "陳志豪", "正常"],
        ["M026", "2026/11/13", "電容", "C-100nF", "100 nF", "99.1", "3.3", "24.8", "林怡君", "正常"],
        ["M027", "2026/11/14", "電晶體", "BC547", "hFE 200", "205", "5.0", "25.2", "黃冠宇", "正常"],
        ["M028", "2026/11/14", "運算放大器", "NE5532", "Gain 20", "19.9", "12.0", "25.1", "吳雅婷", "正常"],
        ["M029", "2026/11/15", "電阻", "R-47K", "47 kΩ", "46.8", "5.0", "25.0", "王小明", "正常"],
    ]

    for r in rows:
        ws.append(r)

    # Adjust column widths
    widths = [12, 14, 14, 14, 12, 14, 14, 18, 12, 18]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

    wb.save("電子系實驗室元件量測資料_30筆示範.xlsx")
    print("Saved 30-row demo file.")

def create_300_row_practice():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "感測器測試原始資料"

    headers = [
        "測試ID", "測試日期", "感測器類型", "感測器型號",
        "供電電壓(V)", "輸出電流", "量測讀數", "誤差率(%)", "實驗室組別", "狀態備註"
    ]
    ws.append(headers)

    header_fill = PatternFill(start_color="2F5597", end_color="2F5597", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, name="Microsoft JhengHei")
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    sensors = [
        ("溫濕度感測器", "DHT22", 5.0, (1.0, 2.5), (20.0, 30.0)),
        ("超音波感測器", "HC-SR04", 5.0, (10.0, 15.0), (10.0, 200.0)),
        ("光敏電阻模組", "LDR-01", 3.3, (0.5, 1.5), (100.0, 800.0)),
        ("霍爾感測器", "A3144", 5.0, (3.0, 5.0), (0.0, 1.0)),
        ("紅外線避障", "IR-08H", 3.3, (15.0, 25.0), (0.0, 1.0)),
    ]
    groups = ["A組", "B組", "C組", "D組"]

    for i in range(1, 301):
        s_type, s_model, v_supply, c_range, val_range = random.choice(sensors)
        day = random.randint(1, 28)
        date_str = f"2026/11/{day:02d}"
        # Inject format variations
        if i % 15 == 0:
            date_str = f"2026-11-{day:02d}"
        elif i % 23 == 0:
            date_str = f"11/{day:02d}/2026"

        # Inject spaces or case issues
        if i % 12 == 0:
            s_type = f" {s_type} "
        if i % 18 == 0:
            s_model = s_model.lower()

        curr = round(random.uniform(*c_range), 2)
        curr_str = f"{curr}"
        if i % 10 == 0:
            curr_str = f"{curr} mA"
        elif i % 25 == 0:
            curr_str = f"{round(curr/1000, 4)} A"

        val = round(random.uniform(*val_range), 2)
        val_str = f"{val}"
        if i % 20 == 0:
            val_str = "N/A"
        elif i % 35 == 0:
            val_str = ""
        elif i % 40 == 0:
            val_str = "-999" # 異常值

        err = round(random.uniform(0.1, 4.5), 2)
        grp = random.choice(groups)
        note = "正常" if val_str not in ("N/A", "", "-999") else "待確認"

        row = [f"T{i:03d}", date_str, s_type, s_model, v_supply, curr_str, val_str, err, grp, note]
        ws.append(row)

        # Inject 5 duplicate rows
        if i in (50, 120, 180, 240, 290):
            ws.append(row)

    widths = [10, 14, 16, 14, 14, 14, 12, 12, 12, 14]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

    wb.save("電子系專題實驗室感測器與電路測試資料_300筆練習.xlsx")
    print("Saved 300-row practice file.")

if __name__ == "__main__":
    create_30_row_demo()
    create_300_row_practice()
