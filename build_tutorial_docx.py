import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

def set_font(run, name="Microsoft JhengHei", size=11, bold=False, color=None):
    run.font.name = name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), name)
    run.font.size = Pt(size)
    run.bold = bold
    if color:
        run.font.color.rgb = RGBColor(*color)

def add_page_number_to_footer(section):
    footer = section.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r1 = p.add_run("第 ")
    set_font(r1, size=9, color=(100, 100, 100))

    fldSimple = OxmlElement("w:fldSimple")
    fldSimple.set(qn("w:instr"), "PAGE")
    p._p.append(fldSimple)

    r2 = p.add_run(" 頁 / 共 ")
    set_font(r2, size=9, color=(100, 100, 100))

    fldSimple2 = OxmlElement("w:fldSimple")
    fldSimple2.set(qn("w:instr"), "NUMPAGES")
    p._p.append(fldSimple2)

    r3 = p.add_run(" 頁")
    set_font(r3, size=9, color=(100, 100, 100))

def add_header(section, text):
    header = section.header
    p = header.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r = p.add_run(text)
    set_font(r, size=9, color=(120, 120, 120))

def add_toc_field(doc, instr):
    p = doc.add_paragraph()
    run = p.add_run()
    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls('w'))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> %s </w:instrText>' % (nsdecls('w'), instr))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls('w'))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls('w'))
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)

def add_heading_styled(doc, text, level=1):
    h = doc.add_heading(text, level=level)
    for r in h.runs:
        size = 18 if level == 1 else (14 if level == 2 else 12)
        color = (31, 78, 120) if level == 1 else (47, 85, 151)
        set_font(r, size=size, bold=True, color=color)
    return h

def add_body(doc, text, bold_prefix=None):
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing = 1.35
    p.paragraph_format.space_after = Pt(6)
    if bold_prefix:
        rb = p.add_run(bold_prefix)
        set_font(rb, size=11, bold=True, color=(31, 78, 120))
    r = p.add_run(text)
    set_font(r, size=11)
    return p

def add_bullet(doc, text, bold_prefix=None):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.line_spacing = 1.3
    if bold_prefix:
        rb = p.add_run(bold_prefix)
        set_font(rb, size=11, bold=True)
    r = p.add_run(text)
    set_font(r, size=11)
    return p

def add_figure(doc, img_path, caption, width_inches=6.0):
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.add_run().add_picture(img_path, width=Inches(width_inches))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p_cap.add_run(caption)
    set_font(r, size=10, bold=True, color=(80, 80, 80))

def build_doc():
    doc = docx.Document()

    # Page setup
    section = doc.sections[0]
    section.different_first_page_header_footer = True
    add_header(section, "電子系 Excel 資料前處理基礎教學手冊")
    add_page_number_to_footer(section)

    # ================= 封面 (Cover Page) =================
    for _ in range(4):
        doc.add_paragraph()

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_title = p_title.add_run("電子工程學系\nMicrosoft Excel 資料前處理\n基礎操作教學手冊")
    set_font(r_title, size=26, bold=True, color=(31, 78, 120))

    doc.add_paragraph()
    p_sub = doc.add_paragraph()
    p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_sub = p_sub.add_run("從實驗室量測數據清理到基礎資料分析的必備實戰指南")
    set_font(r_sub, size=14, color=(80, 80, 80))

    for _ in range(6):
        doc.add_paragraph()

    meta_lines = [
        "適用對象：電子工程學系大一／大二初學者",
        "示範工具：Microsoft Excel (Office 365 / 2021 / 2019)",
        "隨附範例：30 筆元件量測示範檔、300 筆感測器測試練習檔",
        "編撰日期：2026 年 12 月"
    ]
    for line in meta_lines:
        pm = doc.add_paragraph()
        pm.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rm = pm.add_run(line)
        set_font(rm, size=12, color=(60, 60, 60))

    # ================= 目錄 (TOC & TOF) =================
    doc.add_page_break()
    add_heading_styled(doc, "章節目錄", level=1)
    add_body(doc, "（提示：在 Microsoft Word 中開啟本文件時，請於目錄上按右鍵選擇「更新功能變數」，即可自動更新頁碼。）")
    add_toc_field(doc, 'TOC \\o "1-3" \\h \\z \\u')

    toc_preview = [
        "第 1 章：認識 Microsoft Excel 操作介面",
        "第 2 章：資料前處理的基本常識",
        "第 3 章：30 筆電子系元件量測資料實戰示範",
        "第 4 章：300 筆電子系感測器與電路測試案例練習與參考解題",
        "第 5 章：參考資料與延伸閱讀"
    ]
    for item in toc_preview:
        add_bullet(doc, item)

    doc.add_paragraph()
    add_heading_styled(doc, "圖表目錄", level=1)
    figures_list = [
        "圖 1-1：Microsoft Excel 核心操作介面與資料前處理常用區域標註",
        "圖 3-1：30 筆電子系元件量測資料常見「髒資料」問題標註",
        "圖 3-2：「資料」索引標籤 →「移除重複項」對話方塊操作示意",
        "圖 3-3：資料編輯列使用 TRIM() 與 SUBSTITUTE() 函數清理空白與單位",
        "圖 3-4：使用「條件式格式設定」自動標示負值與溫度離群值",
        "圖 4-1：300 筆感測器測試資料前處理前後品質對比摘要"
    ]
    for fig in figures_list:
        add_bullet(doc, fig)

    # ================= 第 1 章 =================
    doc.add_page_break()
    add_heading_styled(doc, "第 1 章：認識 Microsoft Excel 操作介面", level=1)
    add_body(doc, "對於電子系的同學來說，無論是進行「基礎電子學實驗」的電阻/電容/二極體量測，還是專題製作時的感測器數據記錄，Microsoft Excel 都是最直覺、最普及的數據處理工具。在開始清理資料之前，我們必須先熟悉 Excel 的工作環境。")

    add_figure(doc, "screenshots/fig1_excel_ui.png", "圖 1-1：Microsoft Excel 核心操作介面與資料前處理常用區域標註")

    add_heading_styled(doc, "1.1 核心介面元件說明", level=2)
    add_bullet(doc, "位於視窗最上方左側，預設包含「儲存」、「復原 (Ctrl+Z)」、「取消復原 (Ctrl+Y)」。做資料前處理時，若不小心刪錯資料，Ctrl+Z 是最重要的救命鍵。", bold_prefix="① 快速存取工具列：")
    add_bullet(doc, "Excel 所有指令的集合處。資料前處理最常使用的兩個索引標籤為「常用」（格式設定、尋找與取代、條件式格式設定）與「資料」（排序、篩選、資料剖析、移除重複項、資料驗證）。", bold_prefix="② 功能區 (Ribbon)：")
    add_bullet(doc, "顯示目前選取的儲存格座標（例如 C2 代表第 C 欄、第 2 列）。您也可以在此直接輸入範圍（如 A1:J31）快速選取大量資料。", bold_prefix="③ 名稱方塊 (Name Box)：")
    add_bullet(doc, "顯示或編輯儲存格內的「真實內容」或「函數公式」。當儲存格顯示數字但無法計算時，看這裡就能發現是否夾雜了隱藏空白或文字單位。", bold_prefix="④ 資料編輯列 (Formula Bar)：")
    add_bullet(doc, "一個 Excel 檔案稱為「活頁簿 (Workbook)」，下方可切換不同的「工作表 (Worksheet)」。強烈建議保留一份「原始資料」工作表，複製一份到「清理後資料」工作表再進行修改。", bold_prefix="⑤ 工作表標籤與狀態列：")

    # ================= 第 2 章 =================
    doc.add_page_break()
    add_heading_styled(doc, "第 2 章：資料前處理的基本常識", level=1)
    add_body(doc, "在資料科學與工程實驗中，有一句經典名言：「Garbage In, Garbage Out（垃圾進，垃圾出）」。如果我們直接把未經整理的實驗室原始數據丟進圖表或統計公式中，往往會算出錯誤的平均值、畫出扭曲的曲線，甚至導致專題結論完全錯誤。")

    add_heading_styled(doc, "2.1 什麼是資料前處理 (Data Preprocessing)？", level=2)
    add_body(doc, "資料前處理是指在進行正式的統計分析或繪製圖表之前，對原始資料進行「檢查、清理、轉換、標準化」的過程，使資料達到「完整、一致、準確、可計算」的狀態。")

    add_heading_styled(doc, "2.2 電子系實驗數據常見的 7 大髒資料問題", level=2)
    add_bullet(doc, "同一筆量測數據被重複記錄兩次以上，會導致平均值與總數膨脹。", bold_prefix="1. 重複值 (Duplicates)：")
    add_bullet(doc, "儲存格前後或中間不小心多按了空白鍵（如 \"電阻 \"），Excel 會將 \"電阻\" 與 \"電阻 \" 視為兩種不同類別。", bold_prefix="2. 多餘空白與不可見字元：")
    add_bullet(doc, "日期混用「2026/11/01」、「2026-11-01」、「11/02/2026」；或類別混用「電阻」、「resistor」、「RESISTOR」。", bold_prefix="3. 格式與大小寫不一致：")
    add_bullet(doc, "在數值欄位中直接輸入單位（如 \"10.05 kΩ\" 或 \"3.3V\"），會導致 Excel 將其視為「文字」而非「數字」，無法進行加減乘除或求平均。", bold_prefix="4. 數值與單位混雜：")
    add_bullet(doc, "儀器未歸零或學生漏填，出現空白儲存格或 \"N/A\"、\"-\" 等符號。", bold_prefix="5. 遺漏值 (Missing Values)：")
    add_bullet(doc, "例如電阻實測值出現負數（-4.65），或室溫記錄為 999°C，這類明顯違反物理常識的數值必須標記並排除。", bold_prefix="6. 異常值 / 離群值 (Outliers)：")
    add_bullet(doc, "數字被存成文字格式（儲存格左上角常有綠色小三角形），導致 SUM() 或 AVERAGE() 忽略該儲存格。", bold_prefix="7. 資料型別錯誤：")

    add_heading_styled(doc, "2.3 建議的資料前處理標準作業流程 (SOP)", level=2)
    add_body(doc, "1. 備份原始資料 → 2. 移除重複列 → 3. 清理空白與統一文字大小寫 → 4. 拆分或移除單位並轉換為純數值 → 5. 統一日期與時間格式 → 6. 偵測並處理遺漏值與異常值 → 7. 鎖定格式與建立資料驗證。")

    # ================= 第 3 章 =================
    doc.add_page_break()
    add_heading_styled(doc, "第 3 章：30 筆電子系元件量測資料實戰示範", level=1)
    add_body(doc, "本章將使用隨附的示範檔案「電子系實驗室元件量測資料_30筆示範.xlsx」，帶您一步步完成資料前處理。該檔案模擬了 30 筆電子系實驗室常見的元件（電阻、電容、電感、二極體、電晶體、運算放大器）量測紀錄，並刻意埋入了第 2 章所述的各種髒資料。")

    add_figure(doc, "screenshots/fig2_dirty_data_30.png", "圖 3-1：30 筆電子系元件量測資料常見「髒資料」問題標註")

    add_heading_styled(doc, "3.1 步驟一：備份工作表與移除重複項", level=2)
    add_body(doc, "在工作表標籤「元件量測原始資料」上按右鍵 →「移動或複製」→ 勾選「建立副本」，將新工作表命名為「清理後資料」。接著選取資料範圍 A1:J31，點選功能區「資料」→「移除重複項」。")
    add_figure(doc, "screenshots/fig3_remove_duplicates.png", "圖 3-2：「資料」索引標籤 →「移除重複項」對話方塊操作示意", width_inches=5.2)
    add_body(doc, "執行後，Excel 會提示「發現 1 個重複值並已移除」（即 M006 重複列），保留 30 筆唯一資料。")

    add_heading_styled(doc, "3.2 步驟二：使用函數清理空白、大小寫與單位混雜", level=2)
    add_body(doc, "針對元件類別的多餘空白與中英文混用、實測值夾帶 \"kΩ\" 或 \"Ω\" 單位的問題，我們可以在右側建立輔助欄，使用以下常用函數：")
    add_bullet(doc, "移除文字前後多餘的空白鍵。例如 =TRIM(C2) 可將 \"電阻 \" 變成 \"電阻\"。", bold_prefix="TRIM(儲存格)：")
    add_bullet(doc, "將英文字母統一轉為大寫（或小寫 LOWER），例如 =UPPER(D2) 可將 \"r-10k\" 統一為 \"R-10K\"。", bold_prefix="UPPER(儲存格)：")
    add_bullet(doc, "將指定文字取代為空字串。例如 =SUBSTITUTE(F2, \"kΩ\", \"\") 可移除單位。", bold_prefix="SUBSTITUTE(儲存格, 舊文字, 新文字)：")
    add_bullet(doc, "將清理後的純數字文字轉換為真正可計算的數值格式。", bold_prefix="VALUE(文字)：")
    add_figure(doc, "screenshots/fig4_trim_substitute.png", "圖 3-3：資料編輯列使用 TRIM() 與 SUBSTITUTE() 函數清理空白與單位", width_inches=5.8)

    add_heading_styled(doc, "3.3 步驟三：統一日期格式與處理遺漏值/異常值", level=2)
    add_body(doc, "1. 日期統一：選取 B 欄（量測日期）→「常用」→ 數值格式下拉選單選擇「簡短日期」，或使用「資料」→「資料剖析」→ 下一步 → 下一步 → 選取「日期 (YMD)」強制轉換。")
    add_body(doc, "2. 異常值偵測：選取 F 欄（實測值）與 H 欄（環境溫度），點選「常用」→「條件式格式設定」→「醒目提示儲存格規則」，設定「小於 0」或「大於 100」以紅底標示，即可一眼揪出 M008 的負電阻 (-4.65) 與 M009 的異常溫度 (999°C)。")
    add_figure(doc, "screenshots/fig5_conditional_formatting.png", "圖 3-4：使用「條件式格式設定」自動標示負值與溫度離群值", width_inches=5.8)
    add_body(doc, "3. 遺漏值處理：針對 M005 的 \"N/A\" 與 M013 的空白，可搭配 =IFERROR(VALUE(F2), \"\") 避免計算平均值時出現 #VALUE! 錯誤。")

    # ================= 第 4 章 =================
    doc.add_page_break()
    add_heading_styled(doc, "第 4 章：300 筆電子系感測器與電路測試案例練習與參考解題", level=1)
    add_body(doc, "為了讓同學能將所學應用於真實的專題實驗規模，我們準備了「電子系專題實驗室感測器與電路測試資料_300筆練習.xlsx」。檔案包含 DHT22 溫濕度、HC-SR04 超音波、LDR-01 光敏電阻、A3144 霍爾感測器與 IR-08H 紅外線避障模組共 300 筆（含重複共 305 列）測試數據。")

    add_heading_styled(doc, "4.1 練習題任務要求", level=2)
    add_bullet(doc, "移除重複的測試紀錄，確認最終資料筆數為 300 筆。")
    add_bullet(doc, "清理「感測器類型」的前後空白，並將「感測器型號」統一為大寫。")
    add_bullet(doc, "將「測試日期」統一為 YYYY/MM/DD 格式。")
    add_bullet(doc, "將「輸出電流」欄位中混用的 mA 與 A（安培）全部轉換為以「mA」為單位的純數值（提示：1 A = 1000 mA）。")
    add_bullet(doc, "找出「量測讀數」中的 N/A、空白與異常值 (-999)，並計算各組別（A/B/C/D 組）的有效平均誤差率。")

    add_figure(doc, "screenshots/fig6_clean_data_300_summary.png", "圖 4-1：300 筆感測器測試資料前處理前後品質對比摘要", width_inches=5.8)

    add_heading_styled(doc, "4.2 參考解題過程 (Step-by-Step)", level=2)
    add_body(doc, "1. 備份與去重：複製工作表後，選取 A1:J306 →「資料」→「移除重複項」→ 全選欄位按確定，系統將移除 5 筆重複列，剩餘 300 筆。")
    add_body(doc, "2. 文字清理：新增輔助欄，輸入 =TRIM(C2) 清理感測器類型空白；輸入 =UPPER(D2) 統一型號大小寫。完成後複製輔助欄，於原欄位按右鍵「選擇性貼上 → 值」。")
    add_body(doc, "3. 單位換算（電流 mA 統一）：假設輸出電流在 F 欄，於輔助欄輸入公式：\n=IF(ISNUMBER(FIND(\"mA\", F2)), VALUE(SUBSTITUTE(F2, \"mA\", \"\")), IF(ISNUMBER(FIND(\"A\", F2)), VALUE(SUBSTITUTE(F2, \"A\", \"\"))*1000, VALUE(F2)))")
    add_body(doc, "4. 異常值與遺漏值排除：使用「資料」→「篩選」，在「量測讀數 (G 欄)」取消勾選 \"N/A\"、\"(空白)\" 與 \"-999\"，或於「狀態備註」篩選「正常」的資料。")
    add_body(doc, "5. 分組統計驗證：使用 =AVERAGEIFS(H2:H301, I2:I301, \"A組\", G2:G301, \"<>-999\", G2:G301, \"<>N/A\") 即可精準算出各組別排除異常值後的平均誤差率。")

    # ================= 第 5 章 =================
    doc.add_page_break()
    add_heading_styled(doc, "第 5 章：參考資料與延伸閱讀", level=1)
    add_body(doc, "本教學手冊之操作介面名詞、函數語法與資料清理建議，參考自以下官方文件與標準規範：")
    add_bullet(doc, "Microsoft Support. (2026). Excel 函數 (依類別) — 文字函數 TRIM、SUBSTITUTE、UPPER 與邏輯函數 IF、IFERROR 官方說明文件。https://support.microsoft.com/zh-tw/excel", bold_prefix="1. ")
    add_bullet(doc, "Microsoft Support. (2026). 在 Excel 中尋找並移除重複項、資料剖析精靈操作指南。", bold_prefix="2. ")
    add_bullet(doc, "Wickham, H. (2014). Tidy Data. Journal of Statistical Software, 59(10), 1-23.（資料清理與整齊資料結構核心概念）", bold_prefix="3. ")
    add_bullet(doc, "IEEE Instrumentation & Measurement Society. 電子量測實驗數據記錄與誤差分析基礎規範。", bold_prefix="4. ")

    output_path = "電子系Excel資料前處理基礎教學手冊.docx"
    doc.save(output_path)
    print(f"Saved {output_path}")

if __name__ == "__main__":
    build_doc()
