from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
blank_layout = prs.slide_layouts[6]

NAVY = RGBColor(31, 78, 120)
EXCEL_GREEN = RGBColor(33, 115, 70)
DARK_TEXT = RGBColor(30, 41, 59)
MUTED_TEXT = RGBColor(71, 85, 105)
WHITE = RGBColor(255, 255, 255)
LIGHT_BG = RGBColor(241, 245, 249)

def set_run_font(run, size=16, bold=False, color=DARK_TEXT, name="Microsoft JhengHei"):
    run.font.name = name
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color

def add_header(slide, title_text, tag_text):
    # Top bar
    bar = slide.shapes.add_shape(1, Inches(0.5), Inches(1.05), Inches(12.333), Inches(0.05))
    bar.fill.solid()
    bar.fill.fore_color.rgb = EXCEL_GREEN
    bar.line.fill.background()

    tb = slide.shapes.add_textbox(Inches(0.5), Inches(0.35), Inches(10.0), Inches(0.65))
    tf = tb.text_frame
    p = tf.paragraphs[0]
    r = p.add_run()
    r.text = title_text
    set_run_font(r, size=26, bold=True, color=NAVY)

    tb_tag = slide.shapes.add_textbox(Inches(10.8), Inches(0.45), Inches(2.0), Inches(0.45))
    p_tag = tb_tag.text_frame.paragraphs[0]
    p_tag.alignment = PP_ALIGN.RIGHT
    r_tag = p_tag.add_run()
    r_tag.text = tag_text
    set_run_font(r_tag, size=14, bold=True, color=MUTED_TEXT)

def add_bullets(slide, left, top, width, height, items, font_size=16):
    tb = slide.shapes.add_textbox(left, top, width, height)
    tf = tb.text_frame
    tf.word_wrap = True
    for idx, (prefix, text) in enumerate(items):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.space_after = Pt(10)
        if prefix:
            rp = p.add_run()
            rp.text = prefix
            set_run_font(rp, size=font_size, bold=True, color=NAVY)
        rt = p.add_run()
        rt.text = text
        set_run_font(rt, size=font_size, bold=False, color=DARK_TEXT)

# Slide 1: Cover
s1 = prs.slides.add_slide(blank_layout)
bg = s1.background.fill
bg.solid()
bg.fore_color.rgb = NAVY

tb1 = s1.shapes.add_textbox(Inches(1.2), Inches(1.8), Inches(10.9), Inches(2.0))
tf1 = tb1.text_frame
tf1.word_wrap = True
p1 = tf1.paragraphs[0]
p1.alignment = PP_ALIGN.CENTER
r1 = p1.add_run()
r1.text = "電子工程學系\nMS Excel 資料前處理基礎教學"
set_run_font(r1, size=40, bold=True, color=WHITE)

tb2 = s1.shapes.add_textbox(Inches(1.5), Inches(4.0), Inches(10.3), Inches(1.5))
tf2 = tb2.text_frame
tf2.word_wrap = True
p2 = tf2.paragraphs[0]
p2.alignment = PP_ALIGN.CENTER
r2 = p2.add_run()
r2.text = "從實驗室量測數據清理到基礎資料分析的必備實戰指南\n適用對象：電子系初學者 ｜ 隨附 30 筆示範檔 & 300 筆練習檔"
set_run_font(r2, size=18, color=RGBColor(226, 232, 240))

# Slide 2: Chapter 1
s2 = prs.slides.add_slide(blank_layout)
add_header(s2, "第 1 章：認識 Microsoft Excel 操作介面", "Chapter 1")
s2.shapes.add_picture("screenshots/fig1_excel_ui.png", Inches(0.5), Inches(1.35), width=Inches(6.6))
add_bullets(s2, Inches(7.3), Inches(1.4), Inches(5.5), Inches(5.5), [
    ("① 快速存取工具列：", "儲存與復原 (Ctrl+Z)，資料清理必備救命鍵。"),
    ("② 功能區 (Ribbon)：", "核心指令集中在「常用」與「資料」索引標籤。"),
    ("③ 名稱方塊：", "顯示目前儲存格座標（如 C2），可快速選取範圍。"),
    ("④ 資料編輯列：", "檢視儲存格真實內容與輸入函數公式。"),
    ("⑤ 工作表與狀態列：", "務必保留「原始資料」工作表，複製後再清理。")
], font_size=16)

# Slide 3: Chapter 2
s3 = prs.slides.add_slide(blank_layout)
add_header(s3, "第 2 章：資料前處理的基本常識 (Garbage In, Garbage Out)", "Chapter 2")
add_bullets(s3, Inches(0.7), Inches(1.4), Inches(11.8), Inches(5.5), [
    ("1. 重複值 (Duplicates)：", "同一筆量測被重複記錄，導致平均值與總數膨脹。"),
    ("2. 多餘空白：", "儲存格前後多出空白鍵（如 \"電阻 \"），造成分類統計錯誤。"),
    ("3. 格式與大小寫不一：", "日期混用 / 與 -，或型號混用 r-10k 與 R-10K。"),
    ("4. 數值與單位混雜：", "輸入 \"10.05 kΩ\" 會被當成文字，無法直接進行加減乘除。"),
    ("5. 遺漏值 (Missing)：", "漏填空白或輸入 N/A，導致統計公式出現 #VALUE! 錯誤。"),
    ("6. 異常值 (Outliers)：", "違反物理常識的數據，例如負電阻 -4.65 或室溫 999°C。")
], font_size=18)

# Slide 4: Chapter 3-1
s4 = prs.slides.add_slide(blank_layout)
add_header(s4, "第 3 章：30 筆元件量測資料實戰 — 認識髒資料與去重", "Chapter 3-1")
s4.shapes.add_picture("screenshots/fig2_dirty_data_30.png", Inches(0.5), Inches(1.4), width=Inches(6.2))
s4.shapes.add_picture("screenshots/fig3_remove_duplicates.png", Inches(6.9), Inches(1.4), width=Inches(5.9))
add_bullets(s4, Inches(0.5), Inches(5.3), Inches(12.3), Inches(1.6), [
    ("操作重點：", "先複製「元件量測原始資料」工作表為「清理後資料」，再點選「資料」→「移除重複項」，移除 M006 重複列。")
], font_size=16)

# Slide 5: Chapter 3-2
s5 = prs.slides.add_slide(blank_layout)
add_header(s5, "第 3 章：函數清理與異常值偵測", "Chapter 3-2")
s5.shapes.add_picture("screenshots/fig4_trim_substitute.png", Inches(0.5), Inches(1.4), width=Inches(6.2))
s5.shapes.add_picture("screenshots/fig5_conditional_formatting.png", Inches(6.9), Inches(1.4), width=Inches(5.9))
add_bullets(s5, Inches(0.5), Inches(5.0), Inches(12.3), Inches(2.0), [
    ("常用清理函數：", "=TRIM(C2) 去空白 ｜ =UPPER(D2) 轉大寫 ｜ =VALUE(SUBSTITUTE(F2,\"kΩ\",\"\")) 轉純數值 ｜ =IFERROR(VALUE(F2),\"\")"),
    ("異常值偵測：", "使用「常用」→「條件式格式設定」→「醒目提示儲存格規則」，自動標示負電阻 (-4.65) 與 999°C。")
], font_size=15)

# Slide 6: Chapter 4-1
s6 = prs.slides.add_slide(blank_layout)
add_header(s6, "第 4 章：300 筆感測器與電路測試案例練習", "Chapter 4-1")
add_bullets(s6, Inches(0.5), Inches(1.4), Inches(6.0), Inches(5.5), [
    ("練習檔案：", "電子系專題實驗室感測器與電路測試資料_300筆練習.xlsx"),
    ("任務 1：", "移除 5 筆重複測試紀錄，保留 300 筆唯一資料。"),
    ("任務 2：", "清理「感測器類型」空白並將型號統一為大寫。"),
    ("任務 3：", "統一「測試日期」為 YYYY/MM/DD 格式。"),
    ("任務 4：", "將混用的 mA 與 A 全部換算為 mA 純數值。"),
    ("任務 5：", "排除 -999 與 N/A 後計算各組平均誤差率。")
], font_size=16)
s6.shapes.add_picture("screenshots/fig6_clean_data_300_summary.png", Inches(6.7), Inches(1.6), width=Inches(6.1))

# Slide 7: Chapter 4-2
s7 = prs.slides.add_slide(blank_layout)
add_header(s7, "第 4 章：300 筆案例參考解題 SOP", "Chapter 4-2")
add_bullets(s7, Inches(0.6), Inches(1.4), Inches(12.1), Inches(5.5), [
    ("步驟 1 (去重)：", "複製工作表後，選取 A1:J306 →「資料」→「移除重複項」。"),
    ("步驟 2 (文字)：", "輔助欄輸入 =TRIM(C2) 與 =UPPER(D2)，再「選擇性貼上 → 值」。"),
    ("步驟 3 (電流單位換算為 mA)：", "=IF(ISNUMBER(FIND(\"mA\",F2)), VALUE(SUBSTITUTE(F2,\"mA\",\"\")), IF(ISNUMBER(FIND(\"A\",F2)), VALUE(SUBSTITUTE(F2,\"A\",\"\"))*1000, VALUE(F2)))"),
    ("步驟 4 (排除異常)：", "使用「篩選」取消勾選 N/A、(空白) 與 -999。"),
    ("步驟 5 (分組統計)：", "=AVERAGEIFS(H2:H301, I2:I301, \"A組\", G2:G301, \"<>-999\", G2:G301, \"<>N/A\")")
], font_size=16)

# Slide 8: Chapter 5
s8 = prs.slides.add_slide(blank_layout)
add_header(s8, "第 5 章：參考資料與學習建議", "Chapter 5")
add_bullets(s8, Inches(0.7), Inches(1.5), Inches(11.8), Inches(5.0), [
    ("1. Microsoft Support (2026)：", "Excel 文字函數 (TRIM, SUBSTITUTE, UPPER) 與邏輯函數 (IF, IFERROR) 官方說明文件。"),
    ("2. Microsoft Support (2026)：", "在 Excel 中尋找並移除重複項、資料剖析精靈操作指南。"),
    ("3. Wickham, H. (2014)：", "Tidy Data. Journal of Statistical Software, 59(10), 1-23."),
    ("4. IEEE Instrumentation & Measurement Society：", "電子量測實驗數據記錄與誤差分析基礎規範。")
], font_size=18)

output_pptx = "電子系Excel資料前處理教學簡報.pptx"
prs.save(output_pptx)
print(f"Saved {output_pptx}")
