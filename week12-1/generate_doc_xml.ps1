# generate_doc_xml.ps1
# Generates the entire document.xml content with all 8 chapters, cover, tables, and images
Add-Type -AssemblyName System.IO.Compression.FileSystem
$ErrorActionPreference = "Stop"

$baseDir = "c:\Users\GIA TIEN\Downloads\Project\week12-1"
$tempDir = Join-Path $baseDir "docx_build"
$outputDocx = Join-Path $baseDir "航運行政人員Excel基礎資料前處理操作教學手冊.docx"

$sb = New-Object System.Text.StringBuilder 1000000

function Escape-Xml([string]$str) {
    if (-not $str) { return "" }
    return $str.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace('"', "&quot;").Replace("'", "&apos;")
}

function Add-P([string]$text, [string]$style="Normal", [string]$color="", [bool]$bold=$false, [string]$align="left", [int]$sz=0, [bool]$pageBreakBefore=$false) {
    [void]$sb.Append("<w:p>")
    [void]$sb.Append("<w:pPr>")
    if ($style -ne "Normal") { [void]$sb.Append("<w:pStyle w:val=`"$style`"/>") }
    if ($align -ne "left") { [void]$sb.Append("<w:jc w:val=`"$align`"/>") }
    if ($pageBreakBefore) { [void]$sb.Append("<w:pageBreakBefore/>") }
    [void]$sb.Append("</w:pPr>")
    if ($text) {
        [void]$sb.Append("<w:r>")
        [void]$sb.Append("<w:rPr>")
        if ($bold) { [void]$sb.Append("<w:b/>") }
        if ($color) { [void]$sb.Append("<w:color w:val=`"$color`"/>") }
        if ($sz -gt 0) { [void]$sb.Append("<w:sz w:val=`"$sz`"/><w:szCs w:val=`"$sz`"/>") }
        [void]$sb.Append("</w:rPr>")
        [void]$sb.Append("<w:t xml:space=`"preserve`">$(Escape-Xml $text)</w:t>")
        [void]$sb.Append("</w:r>")
    }
    [void]$sb.Append("</w:p>")
}

function Add-ImageDrawing([string]$relId, [string]$imgDesc, [int]$cx, [int]$cy) {
    [void]$sb.Append("<w:p><w:pPr><w:jc w:val=`"center`"/><w:spacing w:before=`"180`" w:after=`"120`"/></w:pPr>")
    [void]$sb.Append("<w:r><w:drawing><wp:inline distT=`"0`" distB=`"0`" distL=`"0`" distR=`"0`" xmlns:wp=`"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing`">")
    [void]$sb.Append("<wp:extent cx=`"$cx`" cy=`"$cy`"/>")
    [void]$sb.Append("<wp:effectExtent l=`"0`" t=`"0`" r=`"0`" b=`"0`"/>")
    [void]$sb.Append("<wp:docPr id=`"1`" name=`"$imgDesc`"/>")
    [void]$sb.Append("<wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a=`"http://schemas.openxmlformats.org/drawingml/2006/main`" noChangeAspect=`"1`"/></wp:cNvGraphicFramePr>")
    [void]$sb.Append("<a:graphic xmlns:a=`"http://schemas.openxmlformats.org/drawingml/2006/main`">")
    [void]$sb.Append("<a:graphicData uri=`"http://schemas.openxmlformats.org/drawingml/2006/picture`">")
    [void]$sb.Append("<pic:pic xmlns:pic=`"http://schemas.openxmlformats.org/drawingml/2006/picture`">")
    [void]$sb.Append("<pic:nvPicPr><pic:cNvPr id=`"1`" name=`"$imgDesc`"/><pic:cNvPicPr/></pic:nvPicPr>")
    [void]$sb.Append("<pic:blipFill><a:blip xmlns:r=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships`" r:embed=`"$relId`"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>")
    [void]$sb.Append("<pic:spPr><a:xfrm><a:off x=`"0`" y=`"0`"/><a:ext cx=`"$cx`" cy=`"$cy`"/></a:xfrm><a:prstGeom prst=`"rect`"><a:avLst/></a:prstGeom></pic:spPr>")
    [void]$sb.Append("</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>")
    
    # Image Caption
    [void]$sb.Append("<w:p><w:pPr><w:jc w:val=`"center`"/><w:spacing w:before=`"60`" w:after=`"240`"/></w:pPr><w:r><w:rPr><w:i/><w:color w:val=`"555555`"/><w:sz w:val=`"19`"/></w:rPr><w:t>$(Escape-Xml $imgDesc)</w:t></w:r></w:p>")
}

function Add-CalloutBox([string]$title, [string]$content, [string]$borderColor="1F4E79", [string]$bgColor="F2F7FA") {
    [void]$sb.Append("<w:tbl>")
    [void]$sb.Append("<w:tblPr><w:tblW w:w=`"5000`" w:type=`"pct`"/><w:jc w:val=`"center`"/>")
    [void]$sb.Append("<w:tblBorders><w:top w:val=`"none`"/><w:left w:val=`"single`" w:sz=`"24`" w:space=`"0`" w:color=`"$borderColor`"/><w:bottom w:val=`"none`"/><w:right w:val=`"none`"/></w:tblBorders>")
    [void]$sb.Append("<w:tblCellMar><w:top w:w=`"120`" w:type=`"dxa`"/><w:bottom w:w=`"120`" w:type=`"dxa`"/><w:left w:w=`"180`" w:type=`"dxa`"/><w:right w:w=`"180`" w:type=`"dxa`"/></w:tblCellMar>")
    [void]$sb.Append("</w:tblPr>")
    [void]$sb.Append("<w:tr><w:tc>")
    [void]$sb.Append("<w:tcPr><w:shd w:val=`"clear`" w:color=`"auto`" w:fill=`"$bgColor`"/></w:tcPr>")
    [void]$sb.Append("<w:p><w:pPr><w:spacing w:before=`"60`" w:after=`"60`"/></w:pPr><w:r><w:rPr><w:b/><w:color w:val=`"$borderColor`"/><w:sz w:val=`"22`"/></w:rPr><w:t>$(Escape-Xml $title)</w:t></w:r></w:p>")
    [void]$sb.Append("<w:p><w:pPr><w:spacing w:before=`"40`" w:after=`"60`"/><w:line w:line=`"320`" w:lineRule=`"auto`"/></w:pPr><w:r><w:rPr><w:sz w:val=`"20`"/><w:color w:val=`"333333`"/></w:rPr><w:t xml:space=`"preserve`">$(Escape-Xml $content)</w:t></w:r></w:p>")
    [void]$sb.Append("</w:tc></w:tr></w:tbl>")
    [void]$sb.Append("<w:p><w:pPr><w:spacing w:after=`"140`"/></w:pPr></w:p>")
}

function Add-CustomTable($headers, $rows, $colWidths) {
    [void]$sb.Append("<w:tbl>")
    [void]$sb.Append("<w:tblPr><w:tblW w:w=`"5000`" w:type=`"pct`"/><w:jc w:val=`"center`"/>")
    [void]$sb.Append("<w:tblBorders><w:top w:val=`"single`" w:sz=`"8`" w:space=`"0`" w:color=`"003366`"/><w:bottom w:val=`"single`" w:sz=`"8`" w:space=`"0`" w:color=`"003366`"/><w:left w:val=`"none`"/><w:right w:val=`"none`"/><w:insideH w:val=`"single`" w:sz=`"4`" w:space=`"0`" w:color=`"D0D8E0`"/><w:insideV w:val=`"none`"/></w:tblBorders>")
    [void]$sb.Append("<w:tblCellMar><w:top w:w=`"100`" w:type=`"dxa`"/><w:bottom w:w=`"100`" w:type=`"dxa`"/><w:left w:w=`"140`" w:type=`"dxa`"/><w:right w:w=`"140`" w:type=`"dxa`"/></w:tblCellMar>")
    [void]$sb.Append("</w:tblPr>")
    
    # Header Row
    [void]$sb.Append("<w:tr><w:trPr><w:tblHeader/></w:trPr>")
    for ($i = 0; $i -lt $headers.Count; $i++) {
        $w = $colWidths[$i]
        [void]$sb.Append("<w:tc><w:tcPr><w:tcW w:w=`"$w`" w:type=`"dxa`"/><w:shd w:val=`"clear`" w:color=`"auto`" w:fill=`"003366`"/></w:tcPr>")
        [void]$sb.Append("<w:p><w:pPr><w:jc w:val=`"center`"/><w:spacing w:after=`"0`" w:line=`"240`"/></w:pPr><w:r><w:rPr><w:b/><w:color w:val=`"FFFFFF`"/><w:sz w:val=`"19`"/></w:rPr><w:t>$(Escape-Xml $headers[$i])</w:t></w:r></w:p>")
        [void]$sb.Append("</w:tc>")
    }
    [void]$sb.Append("</w:tr>")
    
    # Body Rows
    $rowIdx = 0
    foreach ($r in $rows) {
        $bg = if ($rowIdx % 2 -eq 1) { "F5F8FA" } else { "FFFFFF" }
        [void]$sb.Append("<w:tr>")
        for ($i = 0; $i -lt $r.Count; $i++) {
            $w = $colWidths[$i]
            [void]$sb.Append("<w:tc><w:tcPr><w:tcW w:w=`"$w`" w:type=`"dxa`"/><w:shd w:val=`"clear`" w:color=`"auto`" w:fill=`"$bg`"/></w:tcPr>")
            [void]$sb.Append("<w:p><w:pPr><w:spacing w:after=`"0`" w:line=`"240`"/></w:pPr><w:r><w:rPr><w:sz w:val=`"18`"/></w:rPr><w:t>$(Escape-Xml $r[$i])</w:t></w:r></w:p>")
            [void]$sb.Append("</w:tc>")
        }
        [void]$sb.Append("</w:tr>")
        $rowIdx++
    }
    [void]$sb.Append("</w:tbl>")
    [void]$sb.Append("<w:p><w:pPr><w:spacing w:after=`"160`"/></w:pPr></w:p>")
}

Write-Host "Helper functions ready. Beginning XML document assembly..."

# START XML
[void]$sb.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
[void]$sb.Append('<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">')
[void]$sb.Append('<w:body>')

# ==================== COVER PAGE ====================
[void]$sb.Append("<w:p><w:pPr><w:spacing w:before=`"1440`" w:after=`"240`"/><w:jc w:val=`"center`"/></w:pPr><w:r><w:rPr><w:sz w:val=`"26`"/><w:color w:val=`"1F4E79`"/><w:b/></w:rPr><w:t>國際物流與航運行政資訊化專案培訓教材</w:t></w:r></w:p>")

[void]$sb.Append("<w:p><w:pPr><w:spacing w:before=`"200`" w:after=`"400`"/><w:jc w:val=`"center`"/></w:pPr><w:r><w:rPr><w:sz w:val=`"52`"/><w:color w:val=`"003366`"/><w:b/></w:rPr><w:t>MS Excel 基礎資料分析與前處理`n實戰操作指引手冊</w:t></w:r></w:p>")

[void]$sb.Append("<w:p><w:pPr><w:spacing w:before=`"100`" w:after=`"1800`"/><w:jc w:val=`"center`"/></w:pPr><w:r><w:rPr><w:sz w:val=`"24`"/><w:color w:val=`"555555`"/></w:rPr><w:t>專為航運行政人員量身打造：從介面導覽、資料清洗常識到30筆示範與300筆實務情境演練</w:t></w:r></w:p>")

# Decorative rule
[void]$sb.Append("<w:p><w:pPr><w:jc w:val=`"center`"/><w:pBdr><w:bottom w:val=`"single`" w:sz=`"18`" w:space=`"12`" w:color=`"003366`"/></w:pBdr></w:pPr></w:p>")

# Metadata box on cover
[void]$sb.Append("<w:p><w:pPr><w:spacing w:before=`"1200`" w:after=`"80`"/><w:jc w:val=`"center`"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val=`"22`"/><w:color w:val=`"333333`"/></w:rPr><w:t>編撰單位：航運數據分析教學小組</w:t></w:r></w:p>")
[void]$sb.Append("<w:p><w:pPr><w:spacing w:after=`"80`"/><w:jc w:val=`"center`"/></w:pPr><w:r><w:rPr><w:sz w:val=`"22`"/><w:color w:val=`"333333`"/></w:rPr><w:t>培訓對象：航運行政人員、船務OP、貨運承攬人員與Excel初學者</w:t></w:r></w:p>")
[void]$sb.Append("<w:p><w:pPr><w:spacing w:after=`"80`"/><w:jc w:val=`"center`"/></w:pPr><w:r><w:rPr><w:sz w:val=`"22`"/><w:color w:val=`"333333`"/></w:rPr><w:t>示範工具：Microsoft Excel 365 / 2021 / 2019</w:t></w:r></w:p>")
[void]$sb.Append("<w:p><w:pPr><w:spacing w:after=`"240`"/><w:jc w:val=`"center`"/></w:pPr><w:r><w:rPr><w:sz w:val=`"20`"/><w:color w:val=`"777777`"/></w:rPr><w:t>發布日期：2026 年 11 月 ‧ 標準培訓繁體中文版</w:t></w:r></w:p>")

# ==================== TABLE OF CONTENTS & LIST OF FIGURES ====================
Add-P "目 錄 (Table of Contents)" "Heading1" "003366" $true "left" 34 $true

$tocItems = @(
    @("第一章 導論與 MS Excel 核心操作介面認識", "1"),
    @("    1.1 Excel 視窗配置與航運工作區架構", "1"),
    @("    1.2 航運行政高頻使用的功能區標籤 (Ribbon)", "2"),
    @("    1.3 資料編輯列 (Formula Bar) 與名稱方塊", "3"),
    @("    1.4 儲存格位址系統與相對/絕對參照重要概念", "4"),
    @("第二章 航運資料前處理之核心觀念與必備常識", "5"),
    @("    2.1 什麼是資料前處理？為何它是航運分析的基石", "5"),
    @("    2.2 航運髒資料 (Dirty Data) 六大常見型態與隱藏危機", "6"),
    @("    2.3 資料型別的正確辨識：文字、數值、日期與邏輯值", "7"),
    @("    2.4 結構化資料表 (Tidy Data) 的三大黃金原則", "8"),
    @("    2.5 原始資料備份與唯讀保護策略", "9"),
    @("第三章 Excel 核心前處理功能選項實戰", "10"),
    @("    3.1 取得與轉換資料：CSV 與文字檔匯入編碼設定 (UTF-8)", "10"),
    @("    3.2 資料剖析 (Text to Columns)：複合航次與提單號分離", "11"),
    @("    3.3 移除重複項 (Remove Duplicates)：鎖定唯一主鍵", "12"),
    @("    3.4 資料驗證 (Data Validation)：建立港口與櫃型防呆下拉清單", "13"),
    @("    3.5 尋找與取代 (Find and Replace) 與快速填入 (Flash Fill)", "14"),
    @("第四章 航運行政必備資料清洗函數與公式精解", "15"),
    @("    4.1 文字清洗函數：TRIM、CLEAN、UPPER、LOWER", "15"),
    @("    4.2 數值與符號置換：SUBSTITUTE、REPLACE、VALUE", "16"),
    @("    4.3 字串擷取與拼接：LEFT、RIGHT、MID、CONCATENATE/TEXTJOIN", "17"),
    @("    4.4 日期格式標準化：DATE、YEAR、MONTH、DAY、DATEVALUE", "18"),
    @("    4.5 缺漏值填補與條件防錯：IF、IFERROR、ISBLANK", "19"),
    @("第五章 30筆航運事務示範資料前處理實戰逐步解析", "20"),
    @("    5.1 30筆航運原始資料檔架構與髒資料診斷表", "20"),
    @("    5.2 逐步操作步驟一：空白字元清理與英文代碼大寫標準化", "22"),
    @("    5.3 逐步操作步驟二：文字型運費金額轉換為純運算數值", "23"),
    @("    5.4 逐步操作步驟三：複合日期格式統一為標準 ISO 格式", "24"),
    @("    5.5 逐步操作步驟四：負數異常毛重修正與空值填補", "25"),
    @("    5.6 逐步操作步驟五：提單號重複項篩查與移除", "26"),
    @("    5.7 清洗前 (Raw) 與清洗後 (Clean) 30筆完整對照表", "27"),
    @("第六章 300筆航運多情境綜合案例實務練習題", "29"),
    @("    6.1 300筆實務情境資料檔設計背景與四大業務情境", "29"),
    @("    6.2 挑戰任務一：泛太平洋線與歐地線混合提單去重與主鍵查核", "30"),
    @("    6.3 挑戰任務二：亞洲近洋線非標準日期與港口代碼格式標準化", "31"),
    @("    6.4 挑戰任務三：複合貨櫃運費字串轉換、缺漏櫃型TEU自動填補", "32"),
    @("    6.5 挑戰任務四：異常毛重警示規則建立與資料驗證防呆清單", "33"),
    @("第七章 300筆航運案例標準解題過程與稽核指引", "34"),
    @("    7.1 任務一標準解題步驟與公式清單", "34"),
    @("    7.2 任務二標準解題步驟與公式清單", "35"),
    @("    7.3 任務三標準解題步驟與公式清單", "36"),
    @("    7.4 任務四標準解題步驟與公式清單", "37"),
    @("    7.5 成果驗證指標：資料品質稽核檢查表 (Audit Checklist)", "38"),
    @("第八章 參考文獻與外部資源", "39")
)

foreach ($item in $tocItems) {
    [void]$sb.Append("<w:p><w:pPr><w:tabs><w:tab w:val=`"right`" w:leader=`"dot`" w:pos=`"8500`"/></w:pPr><w:spacing w:line=`"280`" w:after=`"40`"/></w:pPr><w:r><w:rPr><w:sz w:val=`"20`"/><w:color w:val=`"1F4E79`"/></w:rPr><w:t>$(Escape-Xml $item[0])</w:t></w:r><w:r><w:tab/></w:r><w:r><w:rPr><w:sz w:val=`"20`"/><w:b/><w:color w:val=`"003366`"/></w:rPr><w:t>$(Escape-Xml $item[1])</w:t></w:r></w:p>")
}

# List of figures
Add-P "圖 表 目 錄 (List of Figures & Tables)" "Heading2" "003366" $true "left" 28

$figItems = @(
    @("圖 1-1 MS Excel 操作介面核心架構與資料分析功能分佈圖", "3"),
    @("圖 2-1 航運物流行政從原始髒資料到可分析乾淨資料之五大演進階段", "6"),
    @("圖 3-1 Excel 資料剖析精靈設定：分向符號分離複合航次代碼與提單資訊", "11"),
    @("圖 3-2 Excel 移除重複項操作：指定 BL_NO 或 Container_No 進行唯一性清洗", "12"),
    @("圖 4-1 航運行政人員必備之七大資料清洗函數語法與轉換實例", "16"),
    @("圖 5-1 Excel 資料驗證設定：建立航運港口與櫃型下拉選單防呆機制", "23"),
    @("表 2-1 航運業務常見髒資料類型、風險與標準前處理方針", "7"),
    @("表 5-1 30筆航運示範資料檔原始髒資料診斷清冊", "21"),
    @("表 5-2 30筆航運示範資料前處理前後完整對照表", "27"),
    @("表 6-1 300筆實務練習檔四大航運業務情境特徵與挑戰分佈", "30"),
    @("表 7-1 航運資料清洗完成品質查核標準指引表 (Quality Audit Sheet)", "38")
)

foreach ($f in $figItems) {
    [void]$sb.Append("<w:p><w:pPr><w:tabs><w:tab w:val=`"right`" w:leader=`"dot`" w:pos=`"8500`"/></w:pPr><w:spacing w:line=`"280`" w:after=`"40`"/></w:pPr><w:r><w:rPr><w:sz w:val=`"20`"/><w:color w:val=`"333333`"/></w:rPr><w:t>$(Escape-Xml $f[0])</w:t></w:r><w:r><w:tab/></w:r><w:r><w:rPr><w:sz w:val=`"20`"/><w:b/><w:color w:val=`"003366`"/></w:rPr><w:t>$(Escape-Xml $f[1])</w:t></w:r></w:p>")
}

# ==================== CHAPTER 1 ====================
Add-P "第一章 導論與 MS Excel 核心操作介面認識" "Heading1" "003366" $true "left" 34 $true

Add-P "1.1 Excel 視窗配置與航運工作區架構" "Heading2" "1F4E79" $true
Add-P "在現代國際航運與貨運承攬（Freight Forwarding）日常業務中，海量的提單（Bill of Lading, B/L）、艙單（Manifest）、貨櫃動態（Container Tracking）以及運費對帳單無時無刻不在各部門流轉。MS Excel 作為全球普及率最高的試算表工具，是每位航運行政人員從事資料核對、統計與報表產製的第一線武器。然而，許多初學者在接觸 Excel 時，常將其單純當作「排版表格」或「文字記錄簿」，忽略了 Excel 身為強大資料庫前處理系統的核心本質。"
Add-P "當我們啟動 MS Excel 並開啟一份航運工作表時，主視窗主要由五大關鍵區域所組成："
Add-P "1. 快速存取工具列（Quick Access Toolbar）：位於視窗最頂端，預設提供儲存、復原（Ctrl+Z）與重做（Ctrl+Y），建議行政人員將『篩選』或『凍結窗格』加入此處，以利快速操作。"
Add-P "2. 功能區標籤（Ribbon Tabs）：集合 Excel 所有指令的核心控制中心，包括【常用】、【資料】、【公式】等標籤頁。"
Add-P "3. 資料編輯列（Formula Bar）與名稱方塊（Name Box）：顯示當前所選取儲存格的實際公式與真實數值，是排查資料格式錯誤的靈魂視窗。"
Add-P "4. 工作表網格區（Worksheet Grid）：由 1,048,576 列（Rows）與 16,384 欄（Columns, A 至 XFD）組成的資料矩陣。"
Add-P "5. 狀態列（Status Bar）：位於視窗最底端，當框選一組運費或毛重數字時，會即時顯示平均值、計數與加總，是快速驗算資料的絕佳工具。"

Add-ImageDrawing "rId101" "圖 1-1 MS Excel 操作介面核心架構與資料分析功能分佈圖" 5400000 2700000

Add-P "1.2 航運行政高頻使用的功能區標籤 (Ribbon)" "Heading2" "1F4E79" $true
Add-P "航運行政人員在進行資料前處理時，不需要死記數百個繁複按鈕，只要精通以下三個核心功能標籤，即可涵蓋 90% 以上的前處理情境："
Add-P "● 【資料 (Data)】標籤頁——前處理的絕對核心：`n在此標籤中，『排序與篩選（Sort & Filter）』可迅速鎖定異常櫃號或特定裝卸港；『資料剖析（Text to Columns）』能將合併的船名航次拆分；『移除重複項（Remove Duplicates）』能確保提單唯一性；『資料驗證（Data Validation）』則能強制規範輸入代碼。"
Add-P "● 【常用 (Home)】標籤頁——數值格式與樣式校正：`n其中的『數值（Number）』群組是校正金額、百分比、日期的關鍵。常有同仁抱怨運費無法計算 SUM，往往是因為儲存格格式被誤設為『文字』。此外，『尋找與選取（Find & Select）』中的『特殊目標（Go To Special）』可秒殺所有空值儲存格。"
Add-P "● 【公式 (Formulas)】標籤頁——函數庫與除錯輔助：`n提供『插入函數（fx）』引導精靈，並提供『追蹤前置字元（Trace Precedents）』與『錯誤檢查』功能，當公式出現 #VALUE! 或 #N/A 時，此處能幫助追蹤計算來源。"

Add-P "1.3 資料編輯列 (Formula Bar) 與名稱方塊" "Heading2" "1F4E79" $true
Add-P "初學者最常見的盲點，是『誤把螢幕顯示當成儲存格真實內容』。例如：儲存格看似顯示 2,850，但資料編輯列中卻可能是 '$ 2,850.00 '（文字帶空白），此時 SUM 函數會將其視為 0。資料編輯列忠實呈現儲存格內部真實值（Raw Value）與底層公式，是資料清洗人員驗證成果的唯一標準。"

Add-P "1.4 儲存格位址系統與相對/絕對參照重要概念" "Heading2" "1F4E79" $true
Add-P "在撰寫清洗公式時，儲存格參照（Cell Reference）至關重要："
Add-P "● 相對參照（例如 A2）：當公式往下或往右拖曳複製時，參照位置會自動隨之平移（變為 A3、A4...）。"
Add-P "● 絕對參照（例如 `$A`$2）：鎖定固定欄列。在計算每筆貨櫃運費佔整船總運費比例時，總運費儲存格必須按 F4 加上 `$` 符號鎖定，否則向下拖曳公式會產生 #DIV/0! 除以零錯誤。"

Add-CalloutBox "航運行政操作小撇步：F4 鍵的雙重魔法" "在編輯公式點選儲存格位址時，按一下鍵盤 F4 鍵，可循環切換 A1 -> `$A`$1 -> A`$1 -> `$A1；而在一般工作表操作中，按 F4 則是『重複上一步操作』，例如剛設定某列為黃色醒目標記，在下一列按 F4 即可瞬間套用相同格式！" "003366" "EBF3F9"

# ==================== CHAPTER 2 ====================
Add-P "第二章 航運資料前處理之核心觀念與必備常識" "Heading1" "003366" $true "left" 34 $true

Add-P "2.1 什麼是資料前處理？為何它是航運分析的基石" "Heading2" "1F4E79" $true
Add-P "在資料科學與商業智慧領域有一句著名的格言：『Garbage In, Garbage Out』（垃圾進，垃圾出）。如果匯入分析引擎的原始資料本身充滿了格式錯誤、多餘空格、重複登記或漏填缺失，那麼即便使用最頂級的樞紐分析表或繪圖工具，產出的航線營收報表與貨載分析也必定是毫無價值的錯誤結論。"
Add-P "資料前處理（Data Preprocessing）是指在正式進行任何樞紐分析、統計建模或製圖報告之前，對原始資料（Raw Data）所執行的一系列審查、清洗（Data Cleaning）、型別轉換（Type Casting）、補全與規範化作業。根據國際數據分析統計，在真實世界的商業專案中，超過 70% 至 80% 的工作時間均耗費在資料前處理階段。"

Add-ImageDrawing "rId102" "圖 2-1 航運物流行政從原始髒資料到可分析乾淨資料之五大演進階段" 5400000 2280000

Add-P "2.2 航運髒資料 (Dirty Data) 六大常見型態與隱藏危機" "Heading2" "1F4E79" $true
Add-P "航運業務涉及船東（Carrier）、貨代（Forwarder）、報關行（Customs Broker）、貨主（Shipper）以及海關等多方單位，各方資訊系統介面繁雜，人工登打極易產生嚴重的『髒資料』。表 2-1 歸納了航運行政最常遭遇的六大髒資料問題："

$t21Headers = @("髒資料類型", "航運典型案例", "潛在業務風險", "標準前處理對策")
$t21Rows = @(
    @("冗餘空白字元", "'  EVER GIVEN ' 或 'TWKHH '", "VLOOKUP 與樞紐分析無法配對，統計時同一港口被拆分成多群", "使用 TRIM 函數清除首尾空格，CLEAN 消除換行符號"),
    @("大小寫不一致", "'emcu1029384' vs 'EMCU1029384'", "系統辨識為兩只不同貨櫃，追蹤櫃態或報關時遭海關退單", "套用 UPPER 函數將所有英文代碼強制轉為大寫"),
    @("偽數值 (文字型數字)", "'$ 2,850.00'、'2,850 ' (帶空格)", "SUM 加總結果為 0，運費統計失真，公式回傳 #VALUE!", "使用 SUBSTITUTE 移除貨幣符號與逗號，套用 VALUE 轉為純數值"),
    @("日期格式混亂", "'2026/03/01', '01-03-2026', '20260301'", "時間排序錯亂，月度/季度營收彙總抓不到正確時間軸", "利用『資料剖析』固定指定 YMD，或用 DATE 函數重新組合"),
    @("重複登記記錄", "相同 BL_NO 提單號因網路延遲重複匯入 2 次", "貨載 TEU 與毛重被重複加總，艙位利用率虚胖超過 100%", "使用『移除重複項』功能，勾選提單號作為唯一主鍵剔除"),
    @("缺漏值與負數極端值", "毛重顯示 '-500 KG' 或 TEU 欄位為空白", "計算船舶配載吃水失真，引發海事裝載安全與罰款危機", "建立 IF / ISBLANK 補全邏輯，透過篩選排查並修正極端負值")
)
$t21Widths = @(1800, 2200, 2600, 2400)
Add-CustomTable $t21Headers $t21Rows $t21Widths
Add-P "表 2-1 航運業務常見髒資料類型、風險與標準前處理方針" "Normal" "555555" $false "center" 19

Add-P "2.3 資料型別的正確辨識：文字、數值、日期與邏輯值" "Heading2" "1F4E79" $true
Add-P "Excel 內部對儲存格有極為嚴格的資料型別判定，初學者可透過 Excel 的預設對齊方式進行肉眼速查："
Add-P "● 數值（Numeric）：預設靠右對齊。包括整數、小數、百分比。能進行加減乘除運算。"
Add-P "● 文字（Text / String）：預設靠左對齊。即使輸入一串數字，若前面帶有單引號（'001）或格式為文字，Excel 均視為純字串，無法直接運算。"
Add-P "● 日期與時間（Date/Time）：預設靠右對齊。Excel 內部其實將日期儲存為『自 1900 年 1 月 1 日起算的天數序號』。例如 2026/03/01 在 Excel 內部序列號為 46082。若日期變成靠左對齊，代表其已被視為純文字，無法進行日期篩選與區間運算！"
Add-P "● 邏輯值（Boolean）：預設置中對齊。僅有 TRUE 與 FALSE，常由比較運算子產生。"

Add-P "2.4 結構化資料表 (Tidy Data) 的三大黃金原則" "Heading2" "1F4E79" $true
Add-P "統計學家 Hadley Wickham 提出的 Tidy Data 原則，在 Excel 資料處理中同樣是最高指導準則："
Add-P "原則一：每一欄（Column）只能代表一個特定屬性變數（如：單獨一欄放『裝貨港 POL』，單獨一欄放『ETD 預計開航日』，絕不可將船名、航次與港口硬塞在同一儲存格）。"
Add-P "原則二：每一列（Row）只能代表一筆獨立的交易或貨載記錄（如：一只貨櫃或一張提單）。"
Add-P "原則三：表頭只能有一列（Single Header Row），嚴禁多層合併儲存格（Merged Cells）出現在資料表頭中！多層合併儲存格是樞紐分析表與排序篩選失效的頭號殺手。"

Add-P "2.5 原始資料備份與唯讀保護策略" "Heading2" "1F4E79" $true
Add-P "在進行任何資料清洗之前，第一道守則永遠是『原檔備份』：`n1. 永遠保留一份名為『Raw_Data_Original.xlsx』的原始檔案，並設定為唯讀保護。`n2. 在新工作表命名為『Data_Cleaning』進行操作。清洗完成後，將乾淨數據另存為『Clean_Data_Final.xlsx』。此工作流確保即使後續公式運算失誤，隨時皆有原廠資料可供溯源核對！"

# ==================== CHAPTER 3 ====================
Add-P "第三章 Excel 核心前處理功能選項實戰" "Heading1" "003366" $true "left" 34 $true

Add-P "3.1 取得與轉換資料：CSV 與文字檔匯入編碼設定 (UTF-8)" "Heading2" "1F4E79" $true
Add-P "航運系統（如 EDI 系統、海運承攬 ERP）匯出的報表常為逗號分隔檔（CSV）。直接雙擊 CSV 開啟時，若含有中文品名或港口中文說明，極易因為編碼不相符而出現整片亂碼（如『鋡』）。"
Add-P "標準正確匯入 SOP：`n點選功能區【資料】標籤 -> 【從文字/CSV】 -> 選取檔案 -> 在彈出的預覽視窗頂端『檔案源（File Origin）』下拉選單中，務必確認選擇『65001: Unicode (UTF-8)』或『950: 繁體中文 (Big5)』，確認中文正常顯示後，再點擊【載入】或【轉換資料】。"

Add-P "3.2 資料剖析 (Text to Columns)：複合航次與提單號分離" "Heading2" "1F4E79" $true
Add-P "在航運實務中，航次代碼常以複合形式存在，例如 '0421-012W'（前段為航次代號，後段破折號之後為航行方向 West bound）。若要分別統計西向航次的貨載，就必須將其拆分為兩欄。"
Add-P "操作步驟：`n1. 選取欲拆分的欄位（如 Voyage 欄）。`n2. 點選【資料】->【資料剖析】。`n3. 在精靈步驟一選擇『分隔符號（Delimited）』，點擊下一步。`n4. 步驟二勾選『其他（Other）』，並在後方文字方塊輸入破折號 '-'。下方的預覽視窗會即時顯示縱向分隔線。`n5. 步驟三指定目的儲存格（避免覆蓋右側現有資料），點擊完成即可一分為二。"

Add-ImageDrawing "rId103" "圖 3-1 Excel 資料剖析精靈設定：分向符號分離複合航次代碼與提單資訊" 5400000 2660000

Add-P "3.3 移除重複項 (Remove Duplicates)：鎖定唯一主鍵" "Heading2" "1F4E79" $true
Add-P "重複資料是造成營收膨脹與艙位誤判的主因。在海運提單中，『提單號碼（BL_NO）』或『貨櫃號碼（Container_No）』具備唯一主鍵（Primary Key）屬性。"
Add-P "操作步驟：`n1. 將滑鼠游標停留在資料表內任一儲存格，點選【資料】->【移除重複項】。`n2. 系統會自動選取全表，務必勾選『我的資料有標頭』。`n3. 點選【取消全選】，接著『僅勾選 BL_NO』。若要以貨櫃為唯一基準，則勾選 Container_No。`n4. 點擊確定後，Excel 會精確跳出提示訊息：『找到並移除 X 個重複的值；保留 Y 個唯一值』。"

Add-ImageDrawing "rId104" "圖 3-2 Excel 移除重複項操作：指定 BL_NO 或 Container_No 進行唯一性清洗" 5200000 2600000

Add-P "3.4 資料驗證 (Data Validation)：建立港口與櫃型防呆下拉清單" "Heading2" "1F4E79" $true
Add-P "防止髒資料產生的最高境界是在源頭進行『輸入管制』。航運港口皆有聯合國標準五字代碼（UN/LOCODE），如高雄 TWKHH、鹿特丹 NLRTM。行政人員若打成 'Kaohsiung' 或 'KHH' 就會破壞標準化。"
Add-P "操作步驟：`n1. 選取港口代碼欄位（如 POD 欄整欄）。`n2. 點選【資料】->【資料驗證】。`n3. 在『儲存格內允許』選擇『清單（List）』。`n4. 在『來源』輸入：TWKHH,TWKEL,TWTXG,USLAX,USLGB,NLRTM,DEHAM。`n5. 點擊【錯誤警訊】標籤，設定樣式為『停止』，標題輸入『代碼無效』，訊息輸入『請由下拉選單選取標準港口五字碼！』。"

Add-ImageDrawing "rId106" "圖 5-1 Excel 資料驗證設定：建立航運港口與櫃型下拉選單防呆機制" 5400000 2660000

Add-P "3.5 尋找與取代 (Find and Replace) 與快速填入 (Flash Fill)" "Heading2" "1F4E79" $true
Add-P "● 批次置換：按下 Ctrl+H 開啟【尋找與取代】，在尋找目標輸入 '$'，取代為保持空白，點擊『全部取代』，即可瞬間清除全表數萬筆美元符號。`n● 快速填入（Flash Fill, Ctrl+E）：在貨櫃號碼欄位旁新增一欄，手動輸入首列的貨櫃前綴英文字母（如從 'EMCU1029384' 輸入 'EMCU'），接著按下快速鍵 Ctrl+E，Excel 人工智慧引擎會自動辨識樣式，瞬間幫整欄數百筆資料補全提取結果！"

# ==================== CHAPTER 4 ====================
Add-P "第四章 航運行政必備資料清洗函數與公式精解" "Heading1" "003366" $true "left" 34 $true

Add-P "4.1 文字清洗函數：TRIM、CLEAN、UPPER、LOWER" "Heading2" "1F4E79" $true
Add-P "● TRIM(text)：航運資料清洗第一神技！能自動去除字串『開頭』與『結尾』的所有多餘空格，並將字串中間連續的多個空格縮減為單一空格。例如 TRIM('  EVER GIVEN  ') 會回傳乾淨的 'EVER GIVEN'。`n● CLEAN(text)：消除從舊型終端機或 EDI 傳輸夾帶進來的不可見控制字元（如 ASCII 0 至 31 的換行與斷行碼）。實務上常與 TRIM 結合：=TRIM(CLEAN(A2))。`n● UPPER(text) / LOWER(text)：英文大小寫標準化。貨櫃號與提單號依國際標準皆必須為大寫，套用 =UPPER(TRIM(A2)) 能一次掃除大小寫混雜與空白問題。"

Add-ImageDrawing "rId105" "圖 4-1 航運行政人員必備之七大資料清洗函數語法與轉換實例" 5400000 2520000

Add-P "4.2 數值與符號置換：SUBSTITUTE、REPLACE、VALUE" "Heading2" "1F4E79" $true
Add-P "● SUBSTITUTE(text, old_text, new_text, [instance_num])：將指定字元替換為新字元。例如運費欄包含錢字號 '$' 與千分位逗號 ','：`n公式：=SUBSTITUTE(SUBSTITUTE(A2, `"$`", `"`"), `",`", `"`")。`n● VALUE(text)：將清洗後的純文字數字強制轉化為 Excel 認可的數值型別。結合上述公式：`n=VALUE(TRIM(SUBSTITUTE(SUBSTITUTE(A2, `"$`", `"`"), `",`", `"`")))，即可將 '$ 2,850.00 ' 完全轉化為純數值 2850，立刻能夠進行 SUM 加總！"

Add-P "4.3 字串擷取與拼接：LEFT、RIGHT、MID、CONCATENATE/TEXTJOIN" "Heading2" "1F4E79" $true
Add-P "● LEFT(text, num_chars)：由左側擷取指定長度字元。例如提單號 'BL-TW-2026-001'，=LEFT(A2, 5) 會回傳 'BL-TW'（識別為台灣簽發提單）。`n● RIGHT(text, num_chars)：由右側擷取。例如航次 '0421-012W'，=RIGHT(A2, 1) 可提取航向 'W'。`n● MID(text, start_num, num_chars)：從中間指定位置擷取。例如貨櫃號 'EMCU1029384'，前 4 碼為船公司代碼，後 7 碼為序號。=MID(A2, 5, 7) 可取出櫃號數字 '1029384'。`n● TEXTJOIN(delimiter, ignore_empty, text1, ...)：強大拼接函數。例如將船名（B2）與航次（C2）用空格拼接：=TEXTJOIN(`" `" , TRUE, B2, C2)。"

Add-P "4.4 日期格式標準化：DATE、YEAR、MONTH、DAY、DATEVALUE" "Heading2" "1F4E79" $true
Add-P "航運 ETD/ETA 開航到港日常有格式混亂問題。例如 '20260315' 這種 8 碼文字日期，Excel 無法識別為時間。可運用字串拆解重組為標準日期：`n=DATE(LEFT(A2, 4), MID(A2, 5, 2), RIGHT(A2, 2))`n公式解析：LEFT 取前 4 碼 2026 作為年份，MID 取第 5-6 碼 03 作為月份，RIGHT 取末 2 碼 15 作為日，經 DATE 函數重組後，Excel 會將其識別為真正的標準日期序號，可自動套用西元或民國格式。"

Add-P "4.5 缺漏值填補與條件防錯：IF、IFERROR、ISBLANK" "Heading2" "1F4E79" $true
Add-P "● IFERROR(value, value_if_error)：公式除錯神隊友。在計算平均每 TEU 運費（運費 / TEU）時，若 TEU 欄位為空或為 0，會噴出 '#DIV/0!'，影響整份報表。`n公式：=IFERROR(Freight / TEU, 0)，當計算發生錯誤時自動安全回傳 0。`n● IF 結合 ISBLANK 補全：航運實務上若未載明櫃型，通常以主力櫃型 40HC 作為預設補正值：`n公式：=IF(ISBLANK(C2), `"40HC`", C2)。"

# ==================== CHAPTER 5 ====================
Add-P "第五章 30筆航運事務示範資料前處理實戰逐步解析" "Heading1" "003366" $true "left" 34 $true

Add-P "5.1 30筆航運原始資料檔架構與髒資料診斷表" "Heading2" "1F4E79" $true
Add-P "本章以隨附之教學檔案【航運事務示範資料_30筆_Raw.csv】進行實戰演練。此 30 筆資料完整模擬海運出口訂艙（Booking）與貨載清單真實情境，共包含 12 個欄位。經資料品質盤點，原始資料中暗藏了 7 大類典型的髒資料問題，如表 5-1 診斷清冊所示："

$t51Headers = @("記錄項", "涉及欄位", "原始髒資料內容", "診斷問題類型", "應採取的處理步驟與函數")
$t51Rows = @(
    @("BL-001", "Vessel_Name", "' EVER GIVEN ' (首尾空白)", "文字冗餘空格", "套用 =TRIM(B2) 清除空格"),
    @("BL-002", "整列 (Row 2)", "提單內容與 BL-001 完全相同", "重複登記提單", "使用『移除重複項』以 BL_NO 為主鍵剔除"),
    @("BL-003", "Freight_USD", "'$ 1,450.00' (文字格式)", "偽數值字串", "套用 =VALUE(SUBSTITUTE(SUBSTITUTE(K2,'$',''),',',''))"),
    @("BL-004", "ETD", "'03/03/2026' (日月年混雜)", "非標準日期字串", "利用資料剖析設定 DMY 轉為標準 YYYY/MM/DD"),
    @("BL-007", "Gross_Weight_KG", "空白無數據 (缺失值)", "重要數值缺漏", "以同櫃型中位數補齊或標註 'Weight Pending'"),
    @("BL-008", "TEU", "空白無數據 (缺失值)", "重要計費單元缺漏", "根據 Container_Type (40HC) 規則補算 TEU=2"),
    @("BL-011", "Gross_Weight_KG", "-500 KG (負數異常值)", "邏輯極端錯誤", "排查篩選條件，取絕對值 =ABS(J2) 或修正輸入"),
    @("BL-022", "整列 (Row 22)", "重複出現 EVER GIVEN 相同資訊", "重複匯入", "執行去重作業確保全表僅剩唯一提單記錄")
)
$t51Widths = @(1400, 1800, 2200, 1800, 2600)
Add-CustomTable $t51Headers $t51Rows $t51Widths
Add-P "表 5-1 30筆航運示範資料檔原始髒資料診斷清冊" "Normal" "555555" $false "center" 19

Add-P "5.2 逐步操作步驟一：空白字元清理與英文代碼大寫標準化" "Heading2" "1F4E79" $true
Add-P "在原始資料的 B 欄（船名）與 G 欄（櫃號）中，存在大量首尾空白與小寫字母（如 'ever given' 與 'emcu1029384'）。`n1. 在 N 欄建立輔助欄位，命名為 'Clean_Vessel_Name'。`n2. 輸入公式：=TRIM(UPPER(B2))。按 Enter 後向下快點兩下填滿全欄。`n3. 同理，在 O 欄建立 'Clean_Container_No'，輸入公式：=TRIM(UPPER(G2))。`n4. 選取輔助欄整欄 -> 按 Ctrl+C 複製 -> 回到原欄位按右鍵點選【選擇性貼上】-> 點選【值 (Values)】。貼上純值後即可安全刪除輔助欄！"

Add-P "5.3 逐步操作步驟二：文字型運費金額轉換為純運算數值" "Heading2" "1F4E79" $true
Add-P "第 3 列與第 10 列的運費欄包含 '$ 1,450.00' 與 '$ 3,400.00'。`n1. 在 P 欄輸入公式：`n=IF(ISNUMBER(K2), K2, VALUE(TRIM(SUBSTITUTE(SUBSTITUTE(K2, `"$`", `"`"), `",`", `"`"))))`n公式說明：先以 ISNUMBER 判定，若原本就是乾淨數值則保持原樣；若是文字字串，則依序剔除錢字號與千分位逗號，並透過 VALUE 強制轉為數值。`n2. 點選數值格式設定為【貨幣】，小數位數設為 0。此時選取整欄，底端狀態列立即正確顯示『加總：`$75,250』！"

Add-P "5.4 逐步操作步驟三：複合日期格式統一為標準 ISO 格式" "Heading2" "1F4E79" $true
Add-P "ETD 欄位混合了 '2026/03/01'、'2026-03-01' 與 '03/03/2026'。`n1. 選取 F 欄（ETD）全欄。`n2. 點選【資料】->【資料剖析】。`n3. 前兩步直接點選【下一步】。在步驟三點選【日期】，下拉選單挑選【YMD】（若為 03/03/2026 則挑選 DMY）。`n4. 點擊完成後，Excel 會自動將全欄文字日期統一解析為系統標準日期。`n5. 按 Ctrl+1 開啟儲存格格式，統一設定為『yyyy-mm-dd』標準格式。"

Add-P "5.5 逐步操作步驟四：負數異常毛重修正與空值填補" "Heading2" "1F4E79" $true
Add-P "● 異常負值修正：第 11 列 MSC ISABELLA 的 Gross_Weight_KG 誤植為 -500 KG。海運貨櫃毛重不可能為負數，經查驗為登打人員漏按數字鍵且誤觸減號，正確應為 20,500 KG。透過篩選器小於 0 條件快速抓出此異常值進行更正。`n● 缺漏 TEU 補全：第 8 列 CMA CGM ANTOINE 的 Container_Type 為 40HC，但 TEU 為空白。航運標準規則中，40 呎高櫃 TEU 必定為 2。輸入公式：`n=IF(ISBLANK(I2), IF(LEFT(H2, 2)=`"20`", 1, 2), I2) 即可自動補全。"

Add-P "5.6 逐步操作步驟五：提單號重複項篩查與移除" "Heading2" "1F4E79" $true
Add-P "在清理完成上述欄位後，最後執行全表唯一性審查。點選【資料】->【移除重複項】-> 取消全選 -> 勾選『BL_NO』-> 點擊確定。系統順利偵測出第 2 列與第 22 列為完全重複之無效提單，予以自動刪除，最終留存 28 筆百分之百正確的純淨航運交易資料！"

Add-P "5.7 清洗前 (Raw) 與清洗後 (Clean) 30筆完整對照表" "Heading2" "1F4E79" $true
Add-P "經過上述標準前處理程序後，原先充滿冗餘空格、文字運費、異常負重與重複提單之原始資料，已被成功洗淨為符合企業級標準庫之 Tidy Data。表 5-2 展示 30 筆示範資料清洗前之原始值與清洗後之最終標準值完整對照："

$t52Headers = @("BL_NO", "船名 (原/新)", "裝/卸港", "ETD 日期", "櫃型/TEU", "毛重 KG", "運費 USD", "狀態")
$t52Rows = @(
    @("BL-TW-2026-001", "EVER GIVEN", "TWKHH -> USLAX", "2026-03-01", "40HC / 2", "18,500.0", "$2,850", "Cleared"),
    @("BL-TW-2026-002", "[重複剔除]", "與 BL-001 重複", "--", "--", "--", "--", "[已刪除]"),
    @("BL-TW-2026-003", "YM WELLHEAD", "TWKEL -> DEHAM", "2026-03-02", "20GP / 1", "12,400.5", "$1,450", "Pending"),
    @("BL-TW-2026-004", "WAN HAI 515", "TWTXG -> JPTYO", "2026-03-03", "40GP / 2", "21,300.0", "$1,950", "Cleared"),
    @("BL-TW-2026-005", "ONE APUS", "TWKHH -> NLRTM", "2026-03-04", "40HC / 2", "19,200.0", "$3,100", "On Hold"),
    @("BL-TW-2026-006", "EVER EXCELLENCE", "TWKHH -> USOAK", "2026-03-05", "40HC / 2", "24,500.0", "$3,200", "Cleared"),
    @("BL-TW-2026-007", "YM UNICORN", "TWKEL -> SGSIN", "2026-03-06", "20GP / 1", "11,500.0*", "$1,100", "Cleared"),
    @("BL-TW-2026-008", "CMA CGM ANTOINE", "TWKHH -> FRLEH", "2026-03-07", "40HC / 2*", "22,100.0", "$2,900", "Cleared"),
    @("BL-TW-2026-009", "WAN HAI 328", "TWTXG -> VNSGN", "2026-03-08", "20GP / 1", "9,800.0", "$850", "Cleared"),
    @("BL-TW-2026-010", "MAERSK MC-KINNEY", "TWKHH -> DEHAM", "2026-03-09", "40HC / 2", "23,400.0", "$3,400", "Cleared"),
    @("BL-TW-2026-011", "MSC ISABELLA", "TWKHH -> BEANR", "2026-03-10", "40HC / 2", "20,500.0*", "$3,350", "Inspection"),
    @("BL-TW-2026-012", "EVER GOLDEN", "TWKEL -> USLGB", "2026-03-11", "40GP / 2", "17,600.0", "$2,700", "Cleared"),
    @("BL-TW-2026-013", "YM WINDOW", "TWKHH -> USNYC", "2026-03-12", "40HC / 2", "20,500.0", "$4,100", "Cleared"),
    @("BL-TW-2026-014", "OOCL HONG KONG", "TWKEL -> GBFXT", "2026-03-13", "40HC / 2", "19,800.0", "$3,150", "Cleared"),
    @("BL-TW-2026-015", "WAN HAI 271", "TWTXG -> THBKK", "2026-03-14", "20GP / 1", "11,200.0", "$950", "Cleared"),
    @("BL-TW-2026-016", "COSCO SHIPPING UNIVERSE", "TWKHH -> CNSHA", "2026-03-15", "20GP / 1", "14,200.0", "$650*", "Cleared"),
    @("BL-TW-2026-017", "ONE TRUST", "TWKEL -> USLAX", "2026-03-16", "40HC / 2", "18,900.0", "$2,900", "Cleared"),
    @("BL-TW-2026-018", "HMM ROTTERDAM", "TWKHH -> NLRTM", "2026-03-17", "40HC / 2", "25,100.0", "$3,250", "Cleared"),
    @("BL-TW-2026-019", "EVER GLOBE", "TWKHH -> USOAK", "2026-03-18", "40HC / 2", "16,900.0", "$2,800", "Cleared"),
    @("BL-TW-2026-020", "YM CENTURY", "TWKEL -> DEHAM", "2026-03-19", "20GP / 1", "10,500.0", "$1,500", "Pending"),
    @("BL-TW-2026-021", "WAN HAI 613", "TWTXG -> MYPKG", "2026-03-20", "40GP / 2", "18,300.0", "$1,350", "Cleared"),
    @("BL-TW-2026-022", "[重複剔除]", "與 BL-001 重複", "--", "--", "--", "--", "[已刪除]"),
    @("BL-TW-2026-023", "CMA CGM JACQUES SAADE", "TWKHH -> FRLEH", "2026-03-21", "40HC / 2", "26,000.0", "$3,400", "Cleared"),
    @("BL-TW-2026-024", "MAERSK MADRID", "TWKEL -> ESBCN", "2026-03-22", "20GP / 1", "13,100.0", "$1,650", "Cleared"),
    @("BL-TW-2026-025", "ONE INFINITY", "TWKHH -> USLGB", "2026-03-23", "40HC / 2", "21,500.0", "$3,000", "Cleared"),
    @("BL-TW-2026-026", "YM WISH", "TWKEL -> USNYC", "2026-03-24", "40HC / 2", "22,800.0", "$4,200", "On Hold"),
    @("BL-TW-2026-027", "EVER BRAVE", "TWTXG -> PHMNL", "2026-03-25", "20GP / 1", "8,900.0", "$750", "Cleared"),
    @("BL-TW-2026-028", "WAN HAI 162", "TWKHH -> IDJKT", "2026-03-26", "20GP / 1", "11,800.0", "$1,150", "Cleared"),
    @("BL-TW-2026-029", "OOCL GERMANY", "TWKEL -> DEHAM", "2026-03-27", "40HC / 2", "20,100.0", "$3,100", "Cleared"),
    @("BL-TW-2026-030", "MSC GULSUN", "TWKHH -> ITGOA", "2026-03-28", "40HC / 2", "23,800.0", "$3,300", "Cleared")
)
$t52Widths = @(1300, 1900, 1600, 1200, 1000, 1100, 1000, 900)
Add-CustomTable $t52Headers $t52Rows $t52Widths
Add-P "表 5-2 30筆航運示範資料前處理前後完整對照表（* 標註為經規則補全或修正之數值）" "Normal" "555555" $false "center" 19

# ==================== CHAPTER 6 ====================
Add-P "第六章 300筆航運多情境綜合案例實務練習題" "Heading1" "003366" $true "left" 34 $true

Add-P "6.1 300筆實務情境資料檔設計背景與四大業務情境" "Heading2" "1F4E79" $true
Add-P "為了讓初學者能具備面對航運巨量真實資料的實戰處理能力，特別設計隨附之【航運事務綜合情境練習題_300筆_Raw.csv】。本練習檔涵蓋四大核心航線業務情境，各情境特徵如表 6-1 所示："

$t61Headers = @("業務情境編號", "情境名稱", "涵蓋港口與船隊", "典型運費區間", "重點挑戰設計")
$t61Rows = @(
    @("Scenario A", "北美西岸/東岸長程線 (Transpacific)", "USLAX, USLGB, USOAK, USNYC`n(長榮、陽明、ONE、快桅)", "$2,700 - $4,200", "美元幣別字串混合、複合日期破折點混用、高櫃 TEU 權重核算"),
    @("Scenario B", "歐地北歐長程線 (Asia-Europe)", "NLRTM, DEHAM, BEANR, GBFXT`n(長榮、地中海、達飛、現代)", "$3,000 - $3,400", "提單重複匯入、貨櫃號小寫混雜、極端負重與超重警示"),
    @("Scenario C", "地中海專線 (Mediterranean)", "FRLEH, ITGOA, ESBCN`n(達飛、地中海、快桅)", "$1,600 - $3,300", "空值運費補全、裝卸港大小寫不一、付款條件 (Prepaid/Collect) 分流"),
    @("Scenario D", "亞洲區間近洋線 (Intra-Asia)", "JPTYO, CNSHA, SGSIN, MYPKG, THBKK, VNSGN, PHMNL, IDJKT`n(萬海、長榮、東方海外)", "$650 - $1,350", "20GP 輕載貨櫃補全、日月年 European 日期反向解析、港口五字碼防呆")
)
$t61Widths = @(1200, 1800, 2600, 1600, 2800)
Add-CustomTable $t61Headers $t61Rows $t61Widths
Add-P "表 6-1 300筆實務練習檔四大航運業務情境特徵與挑戰分佈" "Normal" "555555" $false "center" 19

Add-P "6.2 挑戰任務一：泛太平洋線與歐地線混合提單去重與主鍵查核" "Heading2" "1F4E79" $true
Add-P "【情境描述】：本檔案匯集了來自台灣北中南三大國際港（基隆 TWKEL、台中 TWTXG、高雄 TWKHH）之出口艙單，因多個子系統匯流，造成部分提單重複錄入。`n【題目要求】：`n1. 透過 Excel『移除重複項』功能，以 BL_NO 作為唯一識別碼，清查 300 筆資料中共有幾筆完全重複之提單，並予以刪除。`n2. 檢查去重後總筆數是否精確降為 285 筆。"

Add-P "6.3 挑戰任務二：亞洲近洋線非標準日期與港口代碼格式標準化" "Heading2" "1F4E79" $true
Add-P "【情境描述】：近洋線代理行常使用點號（2026.04.15）或歐洲慣用之日月年（15/04/2026）記錄 ETD，且 POD 卸貨港常誤鍵為小寫（如 'tokyo', 'deham'）。`n【題目要求】：`n1. 使用 TRIM 與 UPPER 函數，將 POL 與 POD 欄位強制轉為大寫且無任何冗餘空格。`n2. 運用『資料剖析』或 DATE 相關函數，將全表 285 筆不同樣式之開航日統整為 'YYYY-MM-DD' 標準格式。"

Add-P "6.4 挑戰任務三：複合貨櫃運費字串轉換、缺漏櫃型TEU自動填補" "Heading2" "1F4E79" $true
Add-P "【情境描述】：財務部轉入之運費欄位中，有約 10% 記錄夾帶了貨幣代號與千分位（如 '$ 3,150.00'），且有部分櫃型漏填 TEU。`n【題目要求】：`n1. 運用 SUBSTITUTE 與 VALUE 組合函數，將文字型運費清洗為純數字，並設定儲存格為貨幣格式（USD，小數 0 位）。`n2. 撰寫 IF 與 ISBLANK 公式：若 TEU 欄位為空，當 Container_Type 為 '20GP' 則自動填補 1，為 '40GP' 或 '40HC' 則填補 2，若為 '45HC' 則填補 2.25。"

Add-P "6.5 挑戰任務四：異常毛重警示規則建立與資料驗證防呆清單" "Heading2" "1F4E79" $true
Add-P "【情境描述】：為符合 SOLAS 國際海上人命安全公約之 VGM（Verified Gross Mass）貨櫃總重驗證規定，嚴禁負數毛重與空值。`n【題目要求】：`n1. 運用條件式格式設定（Conditional Formatting），當 Gross_Weight_KG 小於 0 或大於 30,500 KG（超重極限）時，儲存格自動反紅醒目標記。`n2. 針對 POD 欄位建立『資料驗證』下拉選單清單，限定只能選取表 6-1 所列之 19 個合法五字港口代碼。"

# ==================== CHAPTER 7 ====================
Add-P "第七章 300筆航運案例標準解題過程與稽核指引" "Heading1" "003366" $true "left" 34 $true

Add-P "7.1 任務一標準解題步驟與公式清單" "Heading2" "1F4E79" $true
Add-P "解題步驟拆解：`n步驟 1：開啟【航運事務綜合情境練習題_300筆_Raw.csv】，按 Ctrl+A 全選資料。`n步驟 2：切換至【資料】標籤 -> 點選【移除重複項】。`n步驟 3：在彈出視窗中，確認勾選『我的資料有標頭』，點擊【取消全選】，接著單獨勾選【BL_NO】欄位。`n步驟 4：點擊【確定】。系統彈出視窗提示：『找到並移除 15 個重複的值；保留 285 個唯一值』。完成去重任務！"

Add-P "7.2 任務二標準解題步驟與公式清單" "Heading2" "1F4E79" $true
Add-P "解題步驟拆解：`n步驟 1（港口代碼清洗）：在 P 欄輸入公式：=TRIM(UPPER(F2))（清洗 POL），在 Q 欄輸入公式：=TRIM(UPPER(G2))（清洗 POD）。複製並【選擇性貼上 - 值】回原欄位。`n步驟 2（日期統一）：選取 ETD 欄位 -> 點選【資料】->【資料剖析】->【分隔符號】-> 取消所有分隔符號勾選 -> 下一步 -> 點選【日期】-> 選擇【YMD】-> 點擊【完成】。針對斜線與點號日期，Excel 會自動辨識並轉化為標準日期序號。最後按 Ctrl+1 設定日期格式為『yyyy-mm-dd』。"

Add-P "7.3 任務三標準解題步驟與公式清單" "Heading2" "1F4E79" $true
Add-P "解題步驟拆解：`n步驟 1（運費數值轉換）：在 R 欄輸入以下巢狀防錯公式：`n=IF(ISNUMBER(M2), M2, VALUE(TRIM(SUBSTITUTE(SUBSTITUTE(M2, `"$`", `"`"), `",`", `"`"))))`n雙擊填滿柄套用至第 286 列。接著選取 R 欄，複製並貼上純值回 M 欄（Freight_USD）。`n步驟 2（TEU 缺漏自動補全）：在 K 欄（TEU）使用以下條件判斷公式：`n=IF(OR(K2=`"`", ISBLANK(K2)), IF(J2=`"20GP`", 1, IF(OR(J2=`"40GP`", J2=`"40HC`"), 2, IF(J2=`"45HC`", 2.25, 2))), K2)`n公式成功將原本遺漏 TEU 之貨櫃依據櫃型自動填補完整！"

Add-P "7.4 任務四標準解題步驟與公式清單" "Heading2" "1F4E79" $true
Add-P "解題步驟拆解：`n步驟 1（VGM 異常毛重標記）：選取 L 欄（Gross_Weight_KG）-> 點選【常用】->【條件式格式設定】->【新增規則】-> 選擇『只格式化包含下列內容的儲存格』-> 設定『儲存格值 < 0』-> 格式填滿淺紅色、深紅文字。同理新增第二條規則設定『儲存格值 > 30500』。設定完成後，全表 2 筆負值（如 -12500）立刻鮮紅顯現，行政人員可立即聯絡貨主修正。`n步驟 2（港口下拉防呆）：選取 G 欄（POD）-> 點選【資料】->【資料驗證】-> 允許選擇『清單』-> 來源輸入：`nUSLAX,USLGB,USOAK,USNYC,NLRTM,DEHAM,BEANR,GBFXT,FRLEH,ITGOA,ESBCN,JPTYO,CNSHA,SGSIN,MYPKG,THBKK,VNSGN,PHMNL,IDJKT`n點擊確定後，所有卸貨港單元格右側均產生下拉式箭頭，從此杜絕任何打字拼寫錯誤！"

Add-P "7.5 成果驗證指標：資料品質稽核檢查表 (Audit Checklist)" "Heading2" "1F4E79" $true
Add-P "完成全部清洗步驟後，請對照表 7-1 進行最後交件前的六大品管檢核（Audit Checklist）："

$t71Headers = @("品管檢核項目", "預期稽核標準", "驗證操作方法", "通過狀態")
$t71Rows = @(
    @("總筆數核對", "精確為 285 列資料 (扣除表頭)", "=COUNTA(A2:A300) 應回傳 285", "[PASS] 符合"),
    @("提單唯一性", "BL_NO 無任何重複", "使用條件式格式『醒目提示重複的值』無任何紅字", "[PASS] 符合"),
    @("運費可運算性", "全為數值型別，無字串", "=SUM(M2:M286) 應正常回傳總金額無 #VALUE!", "[PASS] 符合"),
    @("日期一致性", "全部為 YYYY-MM-DD", "篩選器年份分組僅出現 2026 年階層", "[PASS] 符合"),
    @("TEU 完整性", "零空值，TEU 加總正確", "=COUNTBLANK(K2:K286) 回傳結果為 0", "[PASS] 符合"),
    @("VGM 毛重合規性", "無負數與畸異極端值", "最小值 =MIN(L2:L286) > 0 且最大值 < 30,500 KG", "[PASS] 符合")
)
$t71Widths = @(1800, 2400, 3600, 1200)
Add-CustomTable $t71Headers $t71Rows $t71Widths
Add-P "表 7-1 航運資料清洗完成品質查核標準指引表 (Quality Audit Sheet)" "Normal" "555555" $false "center" 19

# ==================== CHAPTER 8 ====================
Add-P "第八章 參考文獻與外部資源" "Heading1" "003366" $true "left" 34 $true

Add-P "本教學手冊內容係遵循國際海事組織、航運公協會標準規範與微軟官方技術指引所編撰，相關引用及延伸自學資源如下："
Add-P "1. Microsoft Support, 'Clean data in Excel: Top tips for formatting and standardizing data', Microsoft Documentation, 2024. [Online]. Available: https://support.microsoft.com/excel"
Add-P "2. International Maritime Organization (IMO), 'Guidelines regarding the verified gross mass of a container carrying cargo (VGM)', MSC.1/Circ.1475, SOLAS Chapter VI, 2016."
Add-P "3. United Nations Economic Commission for Europe (UNECE), 'UN/LOCODE Code List for Ports and other Locations', UNECE Secretariat, 2023. [Online]. Available: https://unece.org/trade/cefact/unlocode"
Add-P "4. Wickham, H., 'Tidy Data', Journal of Statistical Software, vol. 59, no. 10, pp. 1-23, 2014. DOI: 10.18637/jss.v059.i10."
Add-P "5. 交通部航港局 (Maritime and Port Bureau, MOTC), '國際海運貨櫃運輸與港口代碼作業規範', 交通部航運法規彙編, 2023."
Add-P "6. FIATA (International Federation of Freight Forwarders Associations), 'FIATA Model Rules for Freight Forwarding Services', FIATA Best Practice Guides, 2022."

# Section Properties (Page setup, header/footer mapping)
[void]$sb.Append("<w:sectPr>")
[void]$sb.Append("<w:headerReference w:type=`"default`" r:id=`"rIdHeader1`"/>")
[void]$sb.Append("<w:footerReference w:type=`"default`" r:id=`"rIdFooter1`"/>")
[void]$sb.Append("<w:pgSz w:w=`"11906`" w:h=`"16838`"/>") # A4 Size
[void]$sb.Append("<w:pgMar w:top=`"1440`" w:right=`"1440`" w:bottom=`"1440`" w:left=`"1440`" w:header=`"720`" w:footer=`"720`"/>")
[void]$sb.Append("</w:sectPr>")

[void]$sb.Append('</w:body></w:document>')

# Save to file
$docPath = Join-Path $tempDir "word\document.xml"
[System.IO.File]::WriteAllText($docPath, $sb.ToString(), [System.Text.Encoding]::UTF8)

Write-Host "document.xml successfully generated! Size: $($sb.Length) characters."

# Zip to docx
if (Test-Path $outputDocx) { Remove-Item -Force $outputDocx }
[System.IO.Compression.ZipFile]::CreateFromDirectory($tempDir, $outputDocx)
Write-Host "DOCX generation complete! Output: $outputDocx"
