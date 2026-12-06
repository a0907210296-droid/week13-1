import os
from PIL import Image, ImageDraw, ImageFont

os.makedirs("screenshots", exist_ok=True)

# Try to load Microsoft JhengHei on Windows
FONT_PATH = r"C:\Windows\Fonts\msjh.ttc"
if not os.path.exists(FONT_PATH):
    FONT_PATH = r"C:\Windows\Fonts\arial.ttf"

def get_font(size, bold=False):
    try:
        return ImageFont.truetype(FONT_PATH, size)
    except Exception:
        return ImageFont.load_default()

def draw_box(draw, xy, fill, outline=None, width=1):
    draw.rectangle(xy, fill=fill, outline=outline, width=width)

def draw_callout(draw, xy, text, arrow_to=None, color=(200, 30, 30)):
    f = get_font(16)
    x, y = xy
    bbox = draw.textbbox((x, y), text, font=f)
    pad = 6
    draw.rectangle((bbox[0]-pad, bbox[1]-pad, bbox[2]+pad, bbox[3]+pad), fill=(255, 245, 245), outline=color, width=2)
    draw.text((x, y), text, fill=color, font=f)
    if arrow_to:
        draw.line([(x + (bbox[2]-bbox[0])//2, bbox[3]+pad), arrow_to], fill=color, width=2)
        ax, ay = arrow_to
        draw.ellipse((ax-4, ay-4, ax+4, ay+4), fill=color)

def make_fig1_excel_ui():
    W, H = 1100, 620
    img = Image.new("RGB", (W, H), (255, 255, 255))
    d = ImageDraw.Draw(img)
    f_sm = get_font(14)
    f_md = get_font(16)
    f_lg = get_font(18)

    # Title bar (Excel Green)
    draw_box(d, (0, 0, W, 38), (33, 115, 70))
    d.text((15, 8), "自動儲存  [開]   |   💾  ↩  ↪   |   電子系實驗室元件量測資料_30筆示範.xlsx - Excel", fill=(255, 255, 255), font=f_md)

    # Ribbon Tabs
    draw_box(d, (0, 38, W, 72), (33, 115, 70))
    tabs = ["檔案", "常用", "插入", "版面配置", "公式", "資料", "校閱", "檢視"]
    tx = 20
    for t in tabs:
        if t == "資料":
            draw_box(d, (tx-8, 42, tx+48, 72), (243, 242, 241))
            d.text((tx, 46), t, fill=(33, 115, 70), font=f_md)
        else:
            d.text((tx, 46), t, fill=(255, 255, 255), font=f_md)
        tx += 78

    # Ribbon Content
    draw_box(d, (0, 72, W, 150), (243, 242, 241), outline=(210, 210, 210))
    groups = ["取得及轉換資料", "查詢與連線", "排序與篩選 (篩選/排序)", "資料工具 (資料剖析 / 移除重複項 / 資料驗證)"]
    gx = 20
    for g in groups:
        w = len(g) * 14 + 30
        draw_box(d, (gx, 80, gx+w, 142), (255, 255, 255), outline=(200, 200, 200))
        d.text((gx+10, 102), g, fill=(50, 50, 50), font=f_sm)
        gx += w + 15

    # Name Box & Formula Bar
    draw_box(d, (0, 150, W, 186), (255, 255, 255), outline=(210, 210, 210))
    draw_box(d, (10, 155, 110, 181), (255, 255, 255), outline=(180, 180, 180))
    d.text((20, 158), "C2", fill=(0, 0, 0), font=f_md)
    draw_box(d, (125, 155, 1080, 181), (255, 255, 255), outline=(180, 180, 180))
    d.text((135, 158), "fx   =TRIM(C2)", fill=(0, 0, 0), font=f_md)

    # Grid Header
    cols = ["", "A (量測編號)", "B (量測日期)", "C (元件類別)", "D (元件型號)", "E (標稱值)", "F (實測值)"]
    col_w = [50, 140, 150, 160, 150, 140, 150]
    y = 186
    x = 0
    for c, w in zip(cols, col_w):
        draw_box(d, (x, y, x+w, y+30), (230, 230, 230), outline=(180, 180, 180))
        d.text((x+10, y+6), c, fill=(50, 50, 50), font=f_sm)
        x += w

    # Grid Rows
    sample_rows = [
        ["1", "M001", "2026/11/01", "電阻", "R-10K", "10 kΩ", "9.98"],
        ["2", "M002", "2026-11-01", "電阻 ", "r-10k", "10kΩ", "10.05 kΩ"],
        ["3", "M003", "2026/11/02", "電容", "C-100uF", "100 μF", "98.4"],
        ["4", "M004", "11/02/2026", "CAPACITOR", "C-100uF", "100uF", "102.1"],
        ["5", "M005", "2026/11/03", "電感", "L-10mH", "10 mH", "N/A"],
    ]
    for r_idx, row in enumerate(sample_rows):
        ry = y + 30 + r_idx * 32
        x = 0
        for c_idx, (val, w) in enumerate(zip(row, col_w)):
            bg = (255, 255, 255)
            if c_idx == 0:
                bg = (230, 230, 230)
            outline = (33, 115, 70) if (r_idx == 1 and c_idx == 3) else (200, 200, 200)
            lw = 3 if (r_idx == 1 and c_idx == 3) else 1
            draw_box(d, (x, ry, x+w, ry+32), bg, outline=outline, width=lw)
            d.text((x+10, ry+7), val, fill=(0, 0, 0), font=f_sm)
            x += w

    # Sheet Tabs & Status Bar
    draw_box(d, (0, 550, W, 585), (240, 240, 240), outline=(200, 200, 200))
    draw_box(d, (20, 554, 180, 585), (255, 255, 255), outline=(33, 115, 70))
    d.text((30, 560), "元件量測原始資料", fill=(33, 115, 70), font=f_sm)
    d.text((200, 560), "+   新增工作表", fill=(100, 100, 100), font=f_sm)

    draw_box(d, (0, 585, W, H), (33, 115, 70))
    d.text((15, 592), "就緒   |   平均值: 55.2   計數: 30   總和: 220.53", fill=(255, 255, 255), font=f_sm)

    # Callouts
    draw_callout(d, (140, 390), "① 快速存取工具列 (儲存/復原)", arrow_to=(210, 20))
    draw_callout(d, (460, 390), "② 功能區 (Ribbon)：資料前處理核心在「資料」與「常用」", arrow_to=(560, 110))
    draw_callout(d, (40, 460), "③ 名稱方塊 (顯示目前儲存格 C2)", arrow_to=(60, 170))
    draw_callout(d, (350, 460), "④ 資料編輯列 (Formula Bar)：輸入/檢視函數", arrow_to=(380, 170))
    draw_callout(d, (720, 460), "⑤ 工作表標籤與狀態列 (即時統計)", arrow_to=(100, 570))

    img.save("screenshots/fig1_excel_ui.png")

def make_fig2_dirty_data():
    W, H = 1000, 420
    img = Image.new("RGB", (W, H), (255, 255, 255))
    d = ImageDraw.Draw(img)
    f_md = get_font(16)
    f_sm = get_font(14)

    d.text((20, 15), "30 筆電子系元件量測資料 — 常見「髒資料」問題標註", fill=(31, 78, 120), font=get_font(20))

    headers = ["編號", "日期", "元件類別", "型號", "實測值", "環境溫度", "問題類型"]
    widths = [70, 120, 130, 110, 120, 110, 280]
    y = 60
    x = 20
    for h, w in zip(headers, widths):
        draw_box(d, (x, y, x+w, y+34), (31, 78, 120), outline=(255, 255, 255))
        d.text((x+8, y+8), h, fill=(255, 255, 255), font=f_sm)
        x += w

    rows = [
        ["M002", "2026-11-01", "電阻 ", "r-10k", "10.05 kΩ", "25.2", "多餘空白、大小寫不一、單位混雜"],
        ["M004", "11/02/2026", "CAPACITOR", "C-100uF", "102.1", "25.0", "日期格式不同、中英文類別混用"],
        ["M005", "2026/11/03", "電感", "L-10mH", "N/A", "25.3", "文字型遺漏值 (N/A) 無法計算"],
        ["M006", "2026/11/03", "電阻", "R-1K", "1.01", "25.1", "重複列 (Duplicate) 導致統計膨脹"],
        ["M008", "2026/11/04", "  電阻", "R-4.7K", "-4.65", "25.0", "異常負值 (電阻不可能為負)"],
        ["M009", "2026/11/05", "電容", "C-10uF", "9.92", "999", "離群值/感測器異常 (999°C)"],
        ["M013", "2026/11/07", "電容", "C-47uF", "(空白)", "24.7", "漏填實測值 (Missing Value)"],
    ]

    for r_i, row in enumerate(rows):
        ry = y + 34 + r_i * 42
        x = 20
        for c_i, (val, w) in enumerate(zip(row, widths)):
            bg = (255, 240, 240) if c_i == 6 else (255, 255, 255)
            draw_box(d, (x, ry, x+w, ry+42), bg, outline=(200, 200, 200))
            color = (180, 0, 0) if c_i == 6 else (0, 0, 0)
            d.text((x+8, ry+11), val, fill=color, font=f_sm)
            x += w

    img.save("screenshots/fig2_dirty_data_30.png")

def make_fig3_remove_duplicates():
    W, H = 800, 420
    img = Image.new("RGB", (W, H), (245, 245, 245))
    d = ImageDraw.Draw(img)
    f_md = get_font(16)
    f_sm = get_font(14)

    draw_box(d, (150, 40, 650, 370), (255, 255, 255), outline=(120, 120, 120), width=2)
    draw_box(d, (150, 40, 650, 78), (33, 115, 70))
    d.text((170, 48), "移除重複項 (Remove Duplicates)", fill=(255, 255, 255), font=f_md)

    d.text((175, 95), "☑  我的資料有標題 (My data has headers)", fill=(0, 0, 0), font=f_sm)
    draw_box(d, (175, 130, 625, 290), (250, 250, 250), outline=(180, 180, 180))
    cols = ["☑ 量測編號", "☑ 量測日期", "☑ 元件類別", "☑ 元件型號", "☑ 標稱值", "☑ 實測值"]
    for i, c in enumerate(cols):
        d.text((195, 140 + i*24), c, fill=(0, 0, 0), font=f_sm)

    draw_box(d, (430, 315, 520, 350), (33, 115, 70))
    d.text((455, 322), "確定", fill=(255, 255, 255), font=f_md)
    draw_box(d, (535, 315, 625, 350), (230, 230, 230), outline=(180, 180, 180))
    d.text((560, 322), "取消", fill=(0, 0, 0), font=f_md)

    d.text((160, 385), "提示：點選「資料」→「移除重複項」，勾選要比對的欄位後按「確定」。", fill=(31, 78, 120), font=f_sm)
    img.save("screenshots/fig3_remove_duplicates.png")

def make_fig4_trim_substitute():
    W, H = 950, 340
    img = Image.new("RGB", (W, H), (255, 255, 255))
    d = ImageDraw.Draw(img)
    f_md = get_font(16)
    f_sm = get_font(14)

    d.text((20, 15), "常用清理函數公式示範：TRIM() 與 SUBSTITUTE()", fill=(31, 78, 120), font=get_font(20))

    draw_box(d, (20, 60, 920, 100), (243, 242, 241), outline=(180, 180, 180))
    d.text((35, 70), 'fx   =VALUE(TRIM(SUBSTITUTE(F3, "kΩ", "")))', fill=(0, 100, 0), font=f_md)

    headers = ["儲存格", "原始內容", "套用公式", "清理後結果"]
    widths = [100, 200, 420, 180]
    y = 125
    x = 20
    for h, w in zip(headers, widths):
        draw_box(d, (x, y, x+w, y+34), (33, 115, 70), outline=(255, 255, 255))
        d.text((x+10, y+8), h, fill=(255, 255, 255), font=f_sm)
        x += w

    data = [
        ["C3", '"電阻 "', '=TRIM(C3)', '"電阻"'],
        ["F3", '"10.05 kΩ"', '=VALUE(TRIM(SUBSTITUTE(F3,"kΩ","")))', "10.05 (數值)"],
        ["D3", '"r-10k"', '=UPPER(D3)', '"R-10K"'],
    ]
    for r_i, row in enumerate(data):
        ry = y + 34 + r_i * 45
        x = 20
        for c_i, (val, w) in enumerate(zip(row, widths)):
            draw_box(d, (x, ry, x+w, ry+45), (255, 255, 255), outline=(200, 200, 200))
            d.text((x+10, ry+12), val, fill=(0, 0, 0), font=f_sm)
            x += w

    img.save("screenshots/fig4_trim_substitute.png")

def make_fig5_conditional_formatting():
    W, H = 900, 360
    img = Image.new("RGB", (W, H), (255, 255, 255))
    d = ImageDraw.Draw(img)
    f_sm = get_font(14)

    d.text((20, 15), "條件式格式設定 (Conditional Formatting) 自動標示異常值", fill=(31, 78, 120), font=get_font(20))
    d.text((20, 50), "路徑：常用 → 條件式格式設定 → 醒目提示儲存格規則 → 小於 0 / 等於 999", fill=(80, 80, 80), font=f_sm)

    headers = ["編號", "元件類別", "實測值", "環境溫度(°C)", "自動標示狀態"]
    widths = [100, 140, 160, 160, 280]
    y = 90
    x = 20
    for h, w in zip(headers, widths):
        draw_box(d, (x, y, x+w, y+34), (31, 78, 120), outline=(255, 255, 255))
        d.text((x+10, y+8), h, fill=(255, 255, 255), font=f_sm)
        x += w

    rows = [
        ["M001", "電阻", "9.98", "25.1", "正常"],
        ["M008", "電阻", "-4.65", "25.0", "紅底標示：實測值小於 0"],
        ["M009", "電容", "9.92", "999", "紅底標示：溫度離群值 (>100)"],
        ["M013", "電容", "(空白)", "24.7", "黃底標示：儲存格為空白"],
    ]
    for r_i, row in enumerate(rows):
        ry = y + 34 + r_i * 45
        x = 20
        for c_i, (val, w) in enumerate(zip(row, widths)):
            bg = (255, 255, 255)
            if r_i == 1 and c_i == 2: bg = (255, 199, 206)
            if r_i == 2 and c_i == 3: bg = (255, 199, 206)
            if r_i == 3 and c_i == 2: bg = (255, 235, 156)
            draw_box(d, (x, ry, x+w, ry+45), bg, outline=(200, 200, 200))
            d.text((x+10, ry+12), val, fill=(0, 0, 0), font=f_sm)
            x += w

    img.save("screenshots/fig5_conditional_formatting.png")

def make_fig6_300_summary():
    W, H = 900, 320
    img = Image.new("RGB", (W, H), (255, 255, 255))
    d = ImageDraw.Draw(img)
    f_sm = get_font(14)

    d.text((20, 15), "300 筆感測器測試資料 — 前處理前後品質對比", fill=(31, 78, 120), font=get_font(20))

    headers = ["檢查項目", "前處理前 (原始檔)", "前處理後 (乾淨資料)", "使用功能 / 函數"]
    widths = [200, 200, 200, 250]
    y = 65
    x = 20
    for h, w in zip(headers, widths):
        draw_box(d, (x, y, x+w, y+34), (47, 85, 151), outline=(255, 255, 255))
        d.text((x+10, y+8), h, fill=(255, 255, 255), font=f_sm)
        x += w

    rows = [
        ["總資料筆數", "305 筆 (含 5 筆重複)", "300 筆 (已去重)", "資料 → 移除重複項"],
        ["日期格式", "3 種混用 (/ , - , 美式)", "統一 YYYY/MM/DD", "資料剖析 / 儲存格格式"],
        ["輸出電流單位", "混用 mA 與 A", "統一為數值 (mA)", "SUBSTITUTE + IF + VALUE"],
        ["異常值 (-999) / 空白", "多筆無法直接平均", "標記並排除或補值", "條件式格式 / IFERROR"],
    ]
    for r_i, row in enumerate(rows):
        ry = y + 34 + r_i * 45
        x = 20
        for c_i, (val, w) in enumerate(zip(row, widths)):
            bg = (242, 248, 255) if c_i == 2 else (255, 255, 255)
            draw_box(d, (x, ry, x+w, ry+45), bg, outline=(200, 200, 200))
            d.text((x+10, ry+12), val, fill=(0, 0, 0), font=f_sm)
            x += w

    img.save("screenshots/fig6_clean_data_300_summary.png")

if __name__ == "__main__":
    make_fig1_excel_ui()
    make_fig2_dirty_data()
    make_fig3_remove_duplicates()
    make_fig4_trim_substitute()
    make_fig5_conditional_formatting()
    make_fig6_300_summary()
    print("All 6 screenshots generated.")
