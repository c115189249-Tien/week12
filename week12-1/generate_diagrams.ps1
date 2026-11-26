# generate_diagrams.ps1
# Generate high quality mockups & screenshots for Excel training manual
Add-Type -AssemblyName System.Drawing
$ErrorActionPreference = "Stop"

$imgDir = "c:\Users\GIA TIEN\Downloads\Project\week12-1\images"
if (-not (Test-Path $imgDir)) { New-Item -ItemType Directory -Path $imgDir -Force | Out-Null }

function Save-ImageWithHeader($filename, $width, $height, $drawAction) {
    $bmp = New-Object System.Drawing.Bitmap $width, $height
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $g.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::ClearTypeGridFit
    
    # Background
    $bgBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(250, 252, 255))
    $g.FillRectangle($bgBrush, 0, 0, $width, $height)
    
    # Outer border
    $borderPen = New-Object System.Drawing.Pen ([System.Drawing.Color]::FromArgb(180, 195, 210), 1)
    $g.DrawRectangle($borderPen, 0, 0, $width - 1, $height - 1)
    
    & $drawAction $g $width $height
    
    $g.Dispose()
    $savePath = Join-Path $imgDir $filename
    $bmp.Save($savePath, [System.Drawing.Imaging.ImageFormat]::Png)
    $bmp.Dispose()
    Write-Host "Created image: $savePath"
}

# 1. Excel Ribbon UI Overview (Figure 1-1)
Save-ImageWithHeader "fig1_1_excel_interface.png" 900 450 {
    param($g, $w, $h)
    
    # Title bar (Excel Green)
    $titleBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(16, 124, 65))
    $g.FillRectangle($titleBrush, 0, 0, $w, 40)
    $fontTitle = New-Object System.Drawing.Font("Segoe UI", 12, [System.Drawing.FontStyle]::Bold)
    $whiteBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::White)
    $g.DrawString("AutoSave [ON]    航運貨載清單_2026.xlsx - Excel", $fontTitle, $whiteBrush, 20, 10)
    
    # Ribbon Tabs
    $tabBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(240, 243, 246))
    $g.FillRectangle($tabBrush, 0, 40, $w, 35)
    $fontTab = New-Object System.Drawing.Font("Segoe UI", 10, [System.Drawing.FontStyle]::Regular)
    $fontActiveTab = New-Object System.Drawing.Font("Segoe UI", 10, [System.Drawing.FontStyle]::Bold)
    $darkBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(33, 33, 33))
    $greenPen = New-Object System.Drawing.Pen ([System.Drawing.Color]::FromArgb(16, 124, 65), 3)
    
    $tabs = @("檔案 (File)", "常用 (Home)", "插入 (Insert)", "版面配置 (Page Layout)", "公式 (Formulas)", "資料 (Data)", "校閱 (Review)", "檢視 (View)")
    $tx = 20
    foreach ($tab in $tabs) {
        if ($tab -like "*資料*") {
            $g.DrawString($tab, $fontActiveTab, $titleBrush, $tx, 48)
            $g.DrawLine($greenPen, $tx, 73, $tx + 60, 73)
        } else {
            $g.DrawString($tab, $fontTab, $darkBrush, $tx, 48)
        }
        $tx += 105
    }
    
    # Ribbon Command Bar
    $ribbonBg = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(248, 249, 250))
    $g.FillRectangle($ribbonBg, 0, 75, $w, 85)
    $linePen = New-Object System.Drawing.Pen ([System.Drawing.Color]::FromArgb(220, 224, 230), 1)
    $g.DrawLine($linePen, 0, 160, $w, 160)
    
    # Draw ribbon group boxes
    $fontSm = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Regular)
    $fontGroup = New-Object System.Drawing.Font("Segoe UI", 8, [System.Drawing.FontStyle]::Regular)
    $grayBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(110, 110, 110))
    
    # Group 1: 取得與轉換資料
    $g.DrawRectangle($linePen, 15, 80, 180, 70)
    $g.DrawString("[取得外部資料 / CSV匯入]", $fontSm, $darkBrush, 25, 95)
    $g.DrawString("取得與轉換資料 (Power Query)", $fontGroup, $grayBrush, 25, 132)
    
    # Group 2: 排序與篩選
    $g.DrawRectangle($linePen, 205, 80, 180, 70)
    $g.DrawString("[A->Z 升冪]  [Z->A 降冪]", $fontSm, $darkBrush, 215, 90)
    $g.DrawString("[T 篩選 (Filter)]", $fontSm, $darkBrush, 215, 110)
    $g.DrawString("排序與篩選 (Sort & Filter)", $fontGroup, $grayBrush, 225, 132)
    
    # Group 3: 資料工具 (Data Tools)
    $g.DrawRectangle($linePen, 395, 80, 320, 70)
    $g.DrawString("[資料剖析 (Text to Columns)]  [移除重複 (Remove Duplicates)]", $fontSm, $titleBrush, 405, 90)
    $g.DrawString("[資料驗證 (Data Validation)]  [快速填入 (Flash Fill)]", $fontSm, $darkBrush, 405, 110)
    $g.DrawString("資料工具 (Data Tools - 前處理核心)", $fontGroup, $grayBrush, 450, 132)
    
    # Formula Bar
    $g.FillRectangle($whiteBrush, 0, 161, $w, 30)
    $g.DrawLine($linePen, 0, 191, $w, 191)
    $g.DrawString("B4", $fontActiveTab, $darkBrush, 15, 167)
    $g.DrawLine($linePen, 55, 161, 55, 191)
    $g.DrawString("fx", $fontTab, $grayBrush, 65, 167)
    $g.DrawString("=TRIM(CLEAN(UPPER(B2)))", $fontSm, $titleBrush, 95, 167)
    
    # Grid area with Callout markers
    $g.DrawString("A", $fontGroup, $grayBrush, 40, 198)
    $g.DrawString("B (Vessel_Name)", $fontGroup, $grayBrush, 140, 198)
    $g.DrawString("C (POL)", $fontGroup, $grayBrush, 310, 198)
    $g.DrawString("D (POD)", $fontGroup, $grayBrush, 410, 198)
    $g.DrawString("E (Freight_USD)", $fontGroup, $grayBrush, 520, 198)
    
    # Highlight Callout Boxes with arrows
    $calloutBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(235, 245, 255))
    $calloutPen = New-Object System.Drawing.Pen ([System.Drawing.Color]::FromArgb(0, 102, 204), 2)
    
    # Callout 1
    $g.FillRectangle($calloutBrush, 50, 240, 240, 80)
    $g.DrawRectangle($calloutPen, 50, 240, 240, 80)
    $g.DrawString("[標註 1] 功能區 (Ribbon)", $fontActiveTab, $darkBrush, 60, 248)
    $g.DrawString("集結所有資料分析、排序、篩選`n與文字清理功能的指令核心。", $fontSm, $darkBrush, 60, 270)
    
    # Callout 2
    $g.FillRectangle($calloutBrush, 330, 240, 240, 80)
    $g.DrawRectangle($calloutPen, 330, 240, 240, 80)
    $g.DrawString("[標註 2] 資料編輯列 (Formula Bar)", $fontActiveTab, $darkBrush, 340, 248)
    $g.DrawString("檢視儲存格真實內容與輸入`n清理函數公式（如 TRIM/SUBSTITUTE）。", $fontSm, $darkBrush, 340, 270)
    
    # Callout 3
    $g.FillRectangle($calloutBrush, 610, 240, 260, 80)
    $g.DrawRectangle($calloutPen, 610, 240, 260, 80)
    $g.DrawString("[標註 3] 資料工具群組 (Data Tools)", $fontActiveTab, $darkBrush, 620, 248)
    $g.DrawString("包含『資料剖析』、『移除重複項』`n與『資料驗證』等關鍵前處理工具。", $fontSm, $darkBrush, 620, 270)
    
    # Legend at bottom
    $footFont = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Italic)
    $g.DrawString("圖 1-1 MS Excel 操作介面核心架構與資料分析功能分佈圖", $footFont, $grayBrush, 280, 420)
}

# 2. Text to Columns Wizard Step (Figure 3-1)
Save-ImageWithHeader "fig3_1_text_to_columns.png" 850 420 {
    param($g, $w, $h)
    
    # Dialog Window Header
    $winBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(230, 235, 242))
    $g.FillRectangle($winBrush, 50, 20, 750, 360)
    $borderPen = New-Object System.Drawing.Pen ([System.Drawing.Color]::FromArgb(100, 120, 140), 2)
    $g.DrawRectangle($borderPen, 50, 20, 750, 360)
    
    $titleBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(0, 51, 102))
    $g.FillRectangle($titleBrush, 50, 20, 750, 35)
    $whiteFont = New-Object System.Drawing.Font("Segoe UI", 11, [System.Drawing.FontStyle]::Bold)
    $whiteBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::White)
    $g.DrawString("文字探討精靈 - 步驟 2/3 (分向符號設定) [航運CSV/航次資料剖析]", $whiteFont, $whiteBrush, 65, 27)
    
    $fontText = New-Object System.Drawing.Font("Segoe UI", 10, [System.Drawing.FontStyle]::Regular)
    $fontBold = New-Object System.Drawing.Font("Segoe UI", 10, [System.Drawing.FontStyle]::Bold)
    $dark = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::Black)
    
    $g.DrawString("此畫面讓您設定分隔符號。您可以在下方的預覽視窗檢視欄位的切割結果：", $fontText, $dark, 70, 70)
    
    # Delimiters Checkbox group
    $boxPen = New-Object System.Drawing.Pen ([System.Drawing.Color]::FromArgb(180, 180, 180), 1)
    $g.DrawRectangle($boxPen, 70, 100, 220, 130)
    $g.DrawString("分隔符號 (Delimiters):", $fontBold, $dark, 80, 108)
    $g.DrawString("[  ] Tab 鍵 (T)", $fontText, $dark, 90, 130)
    $g.DrawString("[  ] 分號 (S)", $fontText, $dark, 90, 150)
    $g.DrawString("[V] 逗號 (C) -> [勾選]", $fontBold, [System.Drawing.Brushes]::ForestGreen, 90, 170)
    $g.DrawString("[  ] 空格 (Space)", $fontText, $dark, 90, 190)
    $g.DrawString("[V] 其他 (O): [ - ] (航次破折號剖析)", $fontBold, [System.Drawing.Brushes]::RoyalBlue, 90, 210)
    
    # Preview Window
    $g.DrawString("資料預覽 (Data Preview):", $fontBold, $dark, 310, 100)
    $g.FillRectangle([System.Drawing.Brushes]::White, 310, 120, 470, 110)
    $g.DrawRectangle($boxPen, 310, 120, 470, 110)
    
    # Draw preview grid lines
    $g.DrawLine($borderPen, 400, 120, 400, 230)
    $g.DrawLine($borderPen, 520, 120, 520, 230)
    $g.DrawLine($borderPen, 640, 120, 640, 230)
    $g.DrawLine($boxPen, 310, 145, 780, 145)
    
    $fontMono = New-Object System.Drawing.Font("Consolas", 9, [System.Drawing.FontStyle]::Regular)
    $g.DrawString("BL_NO", $fontBold, $dark, 320, 125)
    $g.DrawString("Vessel_Name", $fontBold, $dark, 410, 125)
    $g.DrawString("Voyage_No", $fontBold, $dark, 530, 125)
    $g.DrawString("Direction", $fontBold, $dark, 650, 125)
    
    $g.DrawString("BL-001", $fontMono, $dark, 320, 152)
    $g.DrawString("EVER GIVEN", $fontMono, $dark, 410, 152)
    $g.DrawString("0421", $fontMono, $dark, 530, 152)
    $g.DrawString("012W", $fontMono, $dark, 650, 152)
    
    $g.DrawString("BL-002", $fontMono, $dark, 320, 175)
    $g.DrawString("YM WELLHEAD", $fontMono, $dark, 410, 175)
    $g.DrawString("108", $fontMono, $dark, 530, 175)
    $g.DrawString("E", $fontMono, $dark, 650, 175)
    
    $g.DrawString("BL-003", $fontMono, $dark, 320, 198)
    $g.DrawString("WAN HAI 515", $fontMono, $dark, 410, 198)
    $g.DrawString("082", $fontMono, $dark, 530, 198)
    $g.DrawString("W", $fontMono, $dark, 650, 198)
    
    # Dialog Buttons
    $btnBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(220, 225, 230))
    $g.FillRectangle($btnBrush, 450, 320, 90, 32)
    $g.DrawRectangle($boxPen, 450, 320, 90, 32)
    $g.DrawString("< 上一步", $fontText, $dark, 462, 327)
    
    $g.FillRectangle([System.Drawing.Brushes]::DodgerBlue, 560, 320, 90, 32)
    $g.DrawRectangle($boxPen, 560, 320, 90, 32)
    $g.DrawString("下一步 >", $fontBold, $whiteBrush, 574, 327)
    
    $g.FillRectangle($btnBrush, 670, 320, 90, 32)
    $g.DrawRectangle($boxPen, 670, 320, 90, 32)
    $g.DrawString("完成", $fontText, $dark, 698, 327)
    
    $footFont = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Italic)
    $g.DrawString("圖 3-1 Excel 資料剖析精靈設定：分向符號分離複合航次代碼與提單資訊", $footFont, [System.Drawing.Brushes]::DimGray, 190, 395)
}

# 3. Remove Duplicates Dialog (Figure 3-2)
Save-ImageWithHeader "fig3_2_remove_duplicates.png" 800 400 {
    param($g, $w, $h)
    
    $winBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(235, 238, 245))
    $g.FillRectangle($winBrush, 80, 30, 640, 320)
    $borderPen = New-Object System.Drawing.Pen ([System.Drawing.Color]::FromArgb(120, 140, 160), 2)
    $g.DrawRectangle($borderPen, 80, 30, 640, 320)
    
    $titleBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(20, 80, 140))
    $g.FillRectangle($titleBrush, 80, 30, 640, 35)
    $whiteFont = New-Object System.Drawing.Font("Segoe UI", 11, [System.Drawing.FontStyle]::Bold)
    $g.DrawString("移除重複項 (Remove Duplicates) - 航運提單查核", $whiteFont, [System.Drawing.Brushes]::White, 95, 37)
    
    $fontText = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Regular)
    $fontBold = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $dark = [System.Drawing.Brushes]::Black
    
    $g.DrawString("若要刪除重複的值，請選取包含您要檢查之重複資料的資料欄：", $fontText, $dark, 100, 75)
    $g.DrawString("[V] 我的資料有標頭 (My data has headers)", $fontBold, [System.Drawing.Brushes]::Navy, 100, 100)
    
    # Columns listbox
    $g.FillRectangle([System.Drawing.Brushes]::White, 100, 125, 420, 160)
    $boxPen = New-Object System.Drawing.Pen ([System.Drawing.Color]::FromArgb(180, 180, 180), 1)
    $g.DrawRectangle($boxPen, 100, 125, 420, 160)
    
    $g.DrawString("[V] BL_NO (提單號碼 - 核心主鍵)", $fontBold, [System.Drawing.Brushes]::Crimson, 115, 135)
    $g.DrawString("[  ] Vessel_Name (船名)", $fontText, $dark, 115, 160)
    $g.DrawString("[  ] Port_Of_Loading (裝貨港)", $fontText, $dark, 115, 185)
    $g.DrawString("[  ] Port_Of_Discharge (卸貨港)", $fontText, $dark, 115, 210)
    $g.DrawString("[V] Container_No (貨櫃號碼 - 輔助主鍵)", $fontBold, [System.Drawing.Brushes]::Navy, 115, 235)
    $g.DrawString("[  ] Gross_Weight_KG (總毛重)", $fontText, $dark, 115, 260)
    
    # Side action buttons
    $btnBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(240, 240, 240))
    $g.FillRectangle($btnBrush, 540, 125, 120, 28)
    $g.DrawRectangle($boxPen, 540, 125, 120, 28)
    $g.DrawString("全選 (Select All)", $fontText, $dark, 548, 131)
    
    $g.FillRectangle($btnBrush, 540, 160, 120, 28)
    $g.DrawRectangle($boxPen, 540, 160, 120, 28)
    $g.DrawString("取消全選 (Uncheck)", $fontText, $dark, 545, 166)
    
    # OK / Cancel
    $g.FillRectangle([System.Drawing.Brushes]::ForestGreen, 430, 305, 90, 30)
    $g.DrawString("確定 (OK)", $fontBold, [System.Drawing.Brushes]::White, 446, 311)
    $g.FillRectangle($btnBrush, 540, 305, 90, 30)
    $g.DrawRectangle($boxPen, 540, 305, 90, 30)
    $g.DrawString("取消", $fontText, $dark, 568, 311)
    
    $footFont = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Italic)
    $g.DrawString("圖 3-2 Excel 移除重複項操作：指定 BL_NO 或 Container_No 進行唯一性清洗", $footFont, [System.Drawing.Brushes]::DimGray, 150, 375)
}

# 4. Data Cleaning Formulas Comparison (Figure 4-1)
Save-ImageWithHeader "fig4_1_cleaning_formulas.png" 900 420 {
    param($g, $w, $h)
    
    # Header
    $titleBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(30, 80, 130))
    $g.FillRectangle($titleBrush, 0, 0, $w, 50)
    $whiteFont = New-Object System.Drawing.Font("Segoe UI", 12, [System.Drawing.FontStyle]::Bold)
    $g.DrawString("航運行政關鍵資料清洗函數對照表 (Functions Quick Reference)", $whiteFont, [System.Drawing.Brushes]::White, 20, 15)
    
    # Table layout
    $borderPen = New-Object System.Drawing.Pen ([System.Drawing.Color]::FromArgb(200, 210, 220), 1)
    $headBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(235, 242, 250))
    $g.FillRectangle($headBrush, 20, 65, 860, 35)
    $g.DrawRectangle($borderPen, 20, 65, 860, 35)
    
    $fontHead = New-Object System.Drawing.Font("Segoe UI", 10, [System.Drawing.FontStyle]::Bold)
    $fontRow = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Regular)
    $fontCode = New-Object System.Drawing.Font("Consolas", 9, [System.Drawing.FontStyle]::Bold)
    $dark = [System.Drawing.Brushes]::Black
    $blue = [System.Drawing.Brushes]::DarkBlue
    $green = [System.Drawing.Brushes]::DarkGreen
    
    $g.DrawString("清洗目的", $fontHead, $dark, 30, 72)
    $g.DrawString("Excel 常用函數語法", $fontHead, $dark, 180, 72)
    $g.DrawString("航運原始髒資料 (Raw Input)", $fontHead, $dark, 470, 72)
    $g.DrawString("清洗後標準化結果 (Output)", $fontHead, $dark, 690, 72)
    
    $rows = @(
        @{ Aim="去除前後冗餘空白"; Fn="=TRIM(A2)"; Raw="'  EVER GIVEN  '"; Out="'EVER GIVEN'" },
        @{ Aim="英文大小寫統一"; Fn="=UPPER(A2) / =LOWER(A2)"; Raw="'emcu1029384'"; Out="'EMCU1029384'" },
        @{ Aim="清除不可見控制字元"; Fn="=CLEAN(A2)"; Raw="'TWKHH[換行符]'"; Out="'TWKHH'" },
        @{ Aim="替換幣別符號轉數值"; Fn="=VALUE(SUBSTITUTE(A2,'$',''))"; Raw="'$ 2,850.00'"; Out="2850 (可運算數值)" },
        @{ Aim="複合代碼左右提取"; Fn="=LEFT(A2,4) / =RIGHT(A2,3)"; Raw="'0421-012W'"; Out="LEFT->'0421', RIGHT->'12W'" },
        @{ Aim="防呆防錯預設值"; Fn="=IFERROR(A2/B2, 0)"; Raw="'#DIV/0!' 錯誤"; Out="0 (安全容錯)" },
        @{ Aim="缺漏值自動填補"; Fn="=IF(A2='', '40HC', A2)"; Raw="[空白空白無櫃型]"; Out="'40HC' (規則補正)" }
    )
    
    $y = 105
    for ($i = 0; $i -lt $rows.Count; $i++) {
        $r = $rows[$i]
        $rowBg = if ($i % 2 -eq 0) { [System.Drawing.Brushes]::White } else { New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(248, 250, 253)) }
        $g.FillRectangle($rowBg, 20, $y, 860, 36)
        $g.DrawRectangle($borderPen, 20, $y, 860, 36)
        
        $g.DrawString($r.Aim, $fontRow, $dark, 30, $y + 8)
        $g.DrawString($r.Fn, $fontCode, $blue, 180, $y + 8)
        $g.DrawString($r.Raw, $fontRow, [System.Drawing.Brushes]::Firebrick, 470, $y + 8)
        $g.DrawString($r.Out, $fontRow, $green, 690, $y + 8)
        
        $y += 36
    }
    
    $footFont = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Italic)
    $g.DrawString("圖 4-1 航運行政人員必備之七大資料清洗函數語法與轉換實例", $footFont, [System.Drawing.Brushes]::DimGray, 250, 390)
}

# 5. Data Validation & Rules (Figure 5-1)
Save-ImageWithHeader "fig5_1_data_validation.png" 850 420 {
    param($g, $w, $h)
    
    # Dialog Window Header
    $winBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(240, 242, 246))
    $g.FillRectangle($winBrush, 70, 25, 710, 350)
    $borderPen = New-Object System.Drawing.Pen ([System.Drawing.Color]::FromArgb(120, 140, 160), 2)
    $g.DrawRectangle($borderPen, 70, 25, 710, 350)
    
    $titleBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(16, 124, 65))
    $g.FillRectangle($titleBrush, 70, 25, 710, 35)
    $whiteFont = New-Object System.Drawing.Font("Segoe UI", 11, [System.Drawing.FontStyle]::Bold)
    $g.DrawString("資料驗證 (Data Validation) - 航運代碼防呆規則設定", $whiteFont, [System.Drawing.Brushes]::White, 85, 32)
    
    $fontText = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Regular)
    $fontBold = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $dark = [System.Drawing.Brushes]::Black
    
    # Tabs inside dialog
    $g.DrawString("[設定 (Settings)]", $fontBold, [System.Drawing.Brushes]::ForestGreen, 90, 75)
    $g.DrawString("[輸入訊息 (Input Message)]", $fontText, $dark, 230, 75)
    $g.DrawString("[錯誤警訊 (Error Alert)]", $fontText, $dark, 410, 75)
    $g.DrawLine($borderPen, 70, 95, 780, 95)
    
    # Settings content
    $g.DrawString("儲存格內允許 (Allow):", $fontBold, $dark, 90, 115)
    $g.FillRectangle([System.Drawing.Brushes]::White, 90, 135, 280, 28)
    $boxPen = New-Object System.Drawing.Pen ([System.Drawing.Color]::FromArgb(160, 160, 160), 1)
    $g.DrawRectangle($boxPen, 90, 135, 280, 28)
    $g.DrawString("清單 (List)  [V]", $fontBold, [System.Drawing.Brushes]::DarkBlue, 100, 140)
    
    $g.DrawString("來源 (Source) - 下拉選單指定有效港口代碼:", $fontBold, $dark, 90, 180)
    $g.FillRectangle([System.Drawing.Brushes]::White, 90, 205, 500, 30)
    $g.DrawRectangle($boxPen, 90, 205, 500, 30)
    $codeFont = New-Object System.Drawing.Font("Consolas", 10, [System.Drawing.FontStyle]::Bold)
    $g.DrawString("TWKHH, TWKEL, TWTXG, USLAX, USNYC, NLRTM, DEHAM", $codeFont, [System.Drawing.Brushes]::DarkSlateGray, 100, 211)
    
    $g.DrawString("[V] 忽略空白儲存格 (Ignore blank)", $fontText, $dark, 90, 250)
    $g.DrawString("[V] 提供儲存格內下拉選單 (In-cell dropdown)", $fontBold, [System.Drawing.Brushes]::ForestGreen, 90, 275)
    
    # Visual Demonstration of dropdown cell
    $g.FillRectangle([System.Drawing.Brushes]::LightYellow, 450, 115, 280, 70)
    $g.DrawRectangle($borderPen, 450, 115, 280, 70)
    $g.DrawString("前端操作呈現效果：", $fontBold, [System.Drawing.Brushes]::DarkOrange, 460, 122)
    $g.DrawString("點擊儲存格自動彈出 7 大港口清單，`n防止行政人員打錯字元或遺漏代碼！", $fontText, $dark, 460, 142)
    
    # OK / Cancel
    $btnBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(230, 230, 230))
    $g.FillRectangle([System.Drawing.Brushes]::ForestGreen, 540, 325, 90, 30)
    $g.DrawString("確定", $fontBold, [System.Drawing.Brushes]::White, 568, 331)
    $g.FillRectangle($btnBrush, 650, 325, 90, 30)
    $g.DrawRectangle($boxPen, 650, 325, 90, 30)
    $g.DrawString("取消", $fontText, $dark, 678, 331)
    
    $footFont = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Italic)
    $g.DrawString("圖 5-1 Excel 資料驗證設定：建立航運港口與櫃型下拉選單防呆機制", $footFont, [System.Drawing.Brushes]::DimGray, 180, 395)
}

# 6. Cleaning Workflow Architecture (Figure 2-1)
Save-ImageWithHeader "fig2_1_workflow_pipeline.png" 900 380 {
    param($g, $w, $h)
    
    $titleBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(24, 76, 120))
    $g.FillRectangle($titleBrush, 0, 0, $w, 45)
    $whiteFont = New-Object System.Drawing.Font("Segoe UI", 12, [System.Drawing.FontStyle]::Bold)
    $g.DrawString("航運行政資料分析標準前處理作業流程 (Standard Data Preprocessing Pipeline)", $whiteFont, [System.Drawing.Brushes]::White, 20, 12)
    
    # 5 Process Steps Blocks
    $steps = @(
        @{ Step="第 1 階段"; Title="結構審查與型別統一"; Desc="檢查欄位定義`n辨識數值/文字/日期`n避免型別混淆"; Color=[System.Drawing.Color]::FromArgb(70, 130, 180) },
        @{ Step="第 2 階段"; Title="格式清洗與去除冗餘"; Desc="TRIM 去除空白`nUPPER 統一代碼`nSUBSTITUTE 清洗符號"; Color=[System.Drawing.Color]::FromArgb(50, 150, 120) },
        @{ Step="第 3 階段"; Title="主鍵查核與去重"; Desc="鎖定 BL_NO 唯一性`n核對 Container_No`n移除重複項與覆蓋"; Color=[System.Drawing.Color]::FromArgb(200, 120, 50) },
        @{ Step="第 4 階段"; Title="缺漏與極端值處理"; Desc="空值補齊或標註`n篩選負數與畸異毛重`n邏輯防呆檢查"; Color=[System.Drawing.Color]::FromArgb(180, 80, 80) },
        @{ Step="第 5 階段"; Title="防呆驗證與分析交付"; Desc="建立資料驗證清單`n樞紐分析與報表彙整`n歸檔乾淨標準庫"; Color=[System.Drawing.Color]::FromArgb(40, 120, 70) }
    )
    
    $fontStep = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $fontTitle = New-Object System.Drawing.Font("Segoe UI", 10, [System.Drawing.FontStyle]::Bold)
    $fontDesc = New-Object System.Drawing.Font("Segoe UI", 8.5, [System.Drawing.FontStyle]::Regular)
    $white = [System.Drawing.Brushes]::White
    
    $x = 25
    for ($i = 0; $i -lt $steps.Count; $i++) {
        $s = $steps[$i]
        $brush = New-Object System.Drawing.SolidBrush $s.Color
        
        # Main Card Box
        $g.FillRectangle($brush, $x, 80, 145, 230)
        
        # Step tag
        $g.FillRectangle([System.Drawing.Brushes]::White, $x + 10, 95, 125, 24)
        $g.DrawString($s.Step, $fontStep, $brush, $x + 25, 98)
        
        # Content
        $g.DrawString($s.Title, $fontTitle, $white, $x + 8, 135)
        $g.DrawString($s.Desc, $fontDesc, $white, $x + 10, 185)
        
        # Arrow to next
        if ($i -lt $steps.Count - 1) {
            $arrowBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(120, 140, 160))
            $arrowPoints = @(
                New-Object System.Drawing.PointF ($x + 152), 190
                New-Object System.Drawing.PointF ($x + 168), 195
                New-Object System.Drawing.PointF ($x + 152), 200
            )
            $g.FillPolygon($arrowBrush, $arrowPoints)
        }
        
        $x += 175
    }
    
    $footFont = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Italic)
    $g.DrawString("圖 2-1 航運物流行政從原始髒資料 (Raw Data) 到可分析乾淨資料 (Clean Data) 之五大演進階段", $footFont, [System.Drawing.Brushes]::DimGray, 130, 345)
}

Write-Host "All 5 diagram mockups generated successfully!"
