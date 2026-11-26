# generate_slides_xml.ps1
# Generates all 11 slides with rich layouts, text boxes, and images in PPTX
Add-Type -AssemblyName System.IO.Compression.FileSystem
$ErrorActionPreference = "Stop"

$baseDir = "c:\Users\GIA TIEN\Downloads\Project\week12-1"
$tempDir = Join-Path $baseDir "pptx_build"
$outputPptx = Join-Path $baseDir "航運行政人員Excel基礎資料前處理操作教學手冊_簡報.pptx"

function Escape-Xml([string]$str) {
    if (-not $str) { return "" }
    return $str.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace('"', "&quot;").Replace("'", "&apos;")
}

# Shape & text builders
function New-TextBox([int]$id, [string]$name, [int]$x, [int]$y, [int]$cx, [int]$cy, [string]$text, [int]$fontSize=2000, [string]$color="1E293B", [bool]$bold=$false, [string]$align="l") {
    $al = if ($align -eq "ctr") { "algn=`"ctr`"" } elseif ($align -eq "r") { "algn=`"r`"" } else { "" }
    $b = if ($bold) { "b=`"1`"" } else { "" }
    
    # Split paragraphs by newline
    $lines = $text.Split("`n")
    $pXml = ""
    foreach ($line in $lines) {
        $pXml += @"
        <a:p>
          <a:pPr $al/>
          <a:r>
            <a:rPr lang="zh-TW" altLang="en-US" sz="$fontSize" $b>
              <a:solidFill><a:srgbClr val="$color"/></a:solidFill>
              <a:latin typeface="Calibri"/>
              <a:ea typeface="Microsoft JhengHei"/>
            </a:rPr>
            <a:t>$(Escape-Xml $line)</a:t>
          </a:r>
        </a:p>
"@
    }

    return @"
      <p:sp>
        <p:nvSpPr>
          <p:cNvPr id="$id" name="$name"/>
          <p:cNvSpPr txBox="1"/>
          <p:nvPr/>
        </p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="$x" y="$y"/><a:ext cx="$cx" cy="$cy"/></a:xfrm>
          <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
          <a:noFill/>
        </p:spPr>
        <p:txBody>
          <a:bodyPr wrap="square" rtlCol="0">
            <a:spAutoFit/>
          </a:bodyPr>
          <a:lstStyle/>
          $pXml
        </p:txBody>
      </p:sp>
"@
}

function New-Card([int]$id, [string]$name, [int]$x, [int]$y, [int]$cx, [int]$cy, [string]$bgColor="F8FAFC", [string]$borderColor="CBD5E1") {
    return @"
      <p:sp>
        <p:nvSpPr>
          <p:cNvPr id="$id" name="$name"/>
          <p:cNvSpPr/>
          <p:nvPr/>
        </p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="$x" y="$y"/><a:ext cx="$cx" cy="$cy"/></a:xfrm>
          <a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 4000"/></a:avLst></p:prstGeom>
          <a:solidFill><a:srgbClr val="$bgColor"/></a:solidFill>
          <a:ln w="12700"><a:solidFill><a:srgbClr val="$borderColor"/></a:solidFill></a:ln>
        </p:spPr>
      </p:sp>
"@
}

function New-Pic([int]$id, [string]$name, [string]$relId, [int]$x, [int]$y, [int]$cx, [int]$cy) {
    return @"
      <p:pic>
        <p:nvPicPr>
          <p:cNvPr id="$id" name="$name"/>
          <p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>
          <p:nvPr/>
        </p:nvPicPr>
        <p:blipFill>
          <a:blip r:embed="$relId"/>
          <a:stretch><a:fillRect/></a:stretch>
        </p:blipFill>
        <p:spPr>
          <a:xfrm><a:off x="$x" y="$y"/><a:ext cx="$cx" cy="$cy"/></a:xfrm>
          <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
          <a:ln w="9525"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:ln>
        </p:spPr>
      </p:pic>
"@
}

function Write-SlideFile([int]$slideNum, [string]$spTreeInner, [hashtable]$rels=@{}) {
    $slideXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr/>
      $spTreeInner
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>
"@
    $slidePath = Join-Path $tempDir "ppt\slides\slide$slideNum.xml"
    [System.IO.File]::WriteAllText($slidePath, $slideXml, [System.Text.Encoding]::UTF8)

    # Relationship file
    $sbRels = New-Object System.Text.StringBuilder
    [void]$sbRels.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">')
    [void]$sbRels.Append('<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>')
    foreach ($k in $rels.Keys) {
        $target = $rels[$k]
        [void]$sbRels.Append("<Relationship Id=`"$k`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image`" Target=`"$target`"/>")
    }
    [void]$sbRels.Append('</Relationships>')
    $relsPath = Join-Path $tempDir "ppt\slides\_rels\slide$slideNum.xml.rels"
    [System.IO.File]::WriteAllText($relsPath, $sbRels.ToString(), [System.Text.Encoding]::UTF8)
}

function New-SlideHeader([string]$category, [string]$title) {
    $c = New-TextBox 10 "Cat" 685800 380000 10800000 300000 $category 1400 "107C41" $true
    $t = New-TextBox 11 "Title" 685800 680000 10800000 550000 $title 2800 "003366" $true
    # Divider line
    $line = @"
      <p:sp>
        <p:nvSpPr><p:cNvPr id="12" name="Line"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="685800" y="1280000"/><a:ext cx="10800000" cy="0"/></a:xfrm>
          <a:prstGeom prst="line"><a:avLst/></a:prstGeom>
          <a:ln w="19050"><a:solidFill><a:srgbClr val="E2E8F0"/></a:solidFill></a:ln>
        </p:spPr>
      </p:sp>
"@
    return "$c`n$t`n$line"
}

Write-Host "Compiling individual slides..."

# ==================== SLIDE 1: COVER ====================
$s1_bg = New-Card 2 "BgCard" 685800 685800 10820400 5486400 "F1F5F9" "CBD5E1"
$s1_badge = New-TextBox 3 "Badge" 1200000 1200000 9792000 400000 "國際物流與航運行政資訊化專案培訓" 1600 "1F4E79" $true "ctr"
$s1_title = New-TextBox 4 "H1" 1200000 1800000 9792000 1600000 "MS Excel 基礎資料分析與前處理`n實戰操作指引教學" 4400 "003366" $true "ctr"
$s1_sub = New-TextBox 5 "Sub" 1500000 3600000 9192000 800000 "專為航運行政人員打造：從介面導覽、資料清洗常識到 30 筆示範與 300 筆多情境演練" 2000 "475569" $false "ctr"
$s1_meta = New-TextBox 6 "Meta" 1200000 4800000 9792000 600000 "編撰單位：航運數據分析教學小組   |   示範工具：MS Excel 365 / 2021   |   適用對象：航運行政新手 / 初學者" 1600 "64748B" $true "ctr"
Write-SlideFile 1 "$s1_bg`n$s1_badge`n$s1_title`n$s1_sub`n$s1_meta"

# ==================== SLIDE 2: CHAPTER 1 INTERFACE ====================
$s2_h = New-SlideHeader "CHAPTER 01 ‧ INTERFACE ARCHITECTURE" "第一章：Excel 核心操作介面與航運工作區配置"
$s2_c1 = New-Card 20 "Card1" 685800 1500000 5200000 4800000 "F8FAFC" "E2E8F0"
$s2_t1 = New-TextBox 21 "Text1" 900000 1700000 4800000 4400000 @"
● 功能區標籤 (Ribbon Tabs)
  - 【資料】前處理核心：排序篩選、資料剖析、移除重複項。
  - 【常用】數值校正：金額幣別、日期格式與文字型別轉換。
  - 【公式】運算除錯：插入函數精靈、追蹤前置字元。

● 資料編輯列 (Formula Bar)
  - 檢視儲存格真實內容與底層公式。
  - 辨識文字型數字 (如帶有 '$' 或空格之偽數值)。

● 儲存格位址系統與 F4 絕對參照
  - 相對參照 (A2)：隨拖曳公式平移。
  - 絕對參照 (`$A`$2)：按 F4 鍵鎖定整船總運費欄位，防止向下計算佔比時出現 #DIV/0! 除以零錯誤。

💡 航運初學者速查法：
純數值與正確日期預設【靠右對齊】；純文字預設【靠左對齊】。若運費靠左，代表已被判定為純文字！
"@ 1700 "334155" $false

$s2_pic = New-Pic 22 "Pic1" "rId2" 6100000 1600000 5400000 4500000
Write-SlideFile 2 "$s2_h`n$s2_c1`n$s2_t1`n$s2_pic" @{ "rId2"="../media/fig1_1_excel_interface.png" }

# ==================== SLIDE 3: CHAPTER 2 DIRTY DATA ====================
$s3_h = New-SlideHeader "CHAPTER 02 ‧ PREPROCESSING ESSENTIALS" "第二章：航運髒資料 (Dirty Data) 六大型態與風險防範"
# 6 Cards Grid (2 rows x 3 cols)
# Row 1: y=1500000, h=2200000; Row 2: y=3900000, h=2200000
# Col 1: 685800, Col 2: 4400000, Col 3: 8100000, w=3400000
$s3_cards = ""
$dirtyCards = @(
    @{ Title="1. 首尾冗餘空白"; Desc="例：' EVER GIVEN '`n風險：VLOOKUP 查無此船、樞紐分析將同一港口拆成兩筆。`n對策：套用 TRIM 函數清除。"; X=685800; Y=1500000 },
    @{ Title="2. 英文大小寫混亂"; Desc="例：'emcu1029384'`n風險：海關系統判定為相異櫃號引發退單罰款。`n對策：套用 UPPER 函數轉大寫。"; X=4400000; Y=1500000 },
    @{ Title="3. 偽數值文字串"; Desc="例：'$ 2,850.00'`n風險：SUM 加總為 0，運費報表失真。`n對策：SUBSTITUTE 配合 VALUE 轉數值。"; X=8100000; Y=1500000 },
    @{ Title="4. 日期格式混雜"; Desc="例：03/04/2026 (日月年 vs 月日年)`n風險：時間排序錯亂，月度營收抓不到正確軸線。`n對策：資料剖析統一為 YMD。"; X=685800; Y=3900000 },
    @{ Title="5. 重複登記提單"; Desc="例：同一 BL_NO 匯入 2 次`n風險：艙位利用率虚胖超過 100%。`n對策：移除重複項並勾選 BL_NO。"; X=4400000; Y=3900000 },
    @{ Title="6. 負數異常與空值"; Desc="例：毛重 -500 KG、漏填 TEU`n風險：威脅船舶吃水與 SOLAS 公約合規。`n對策：IF/ISBLANK 補全與條件警示。"; X=8100000; Y=3900000 }
)
$idx = 30
foreach ($dc in $dirtyCards) {
    $c = New-Card $idx "Card_$idx" $dc.X $dc.Y 3400000 2200000 "F8FAFC" "CBD5E1"
    $t = New-TextBox ($idx+1) "Text_$idx" ($dc.X + 200000) ($dc.Y + 200000) 3000000 1800000 "$($dc.Title)`n`n$($dc.Desc)" 1600 "1E293B" $false
    $s3_cards += "$c`n$t`n"
    $idx += 2
}
Write-SlideFile 3 "$s3_h`n$s3_cards"

# ==================== SLIDE 4: CHAPTER 2 PIPELINE ====================
$s4_h = New-SlideHeader "CHAPTER 02 ‧ STANDARD PIPELINE" "航運物流從原始髒資料到分析資料庫之五大演進階段"
$s4_pic = New-Pic 40 "PipelinePic" "rId2" 685800 1500000 5800000 4800000
$s4_c = New-Card 41 "PipeCard" 6700000 1500000 4800000 4800000 "F8FAFC" "E2E8F0"
$s4_t = New-TextBox 42 "PipeText" 6900000 1700000 4400000 4400000 @"
【第 1 階段】結構審查與型別統一
檢查欄位定義，肉眼速查靠左文字與靠右數值，避免型別混淆。

【第 2 階段】格式清洗與去除冗餘
運用 TRIM 去除空白、UPPER 統一英文大寫、SUBSTITUTE 清除貨幣代碼。

【第 3 階段】主鍵查核與重複剔除
鎖定提單號 (BL_NO) 唯一性，精準剔除重複登記之貨載。

【第 4 階段】缺漏補全與極端值修正
依櫃型自動補算 TEU，排查並修正小於 0 負數異常毛重。

【第 5 階段】防呆驗證與分析交付
建立港口下拉驗證清單，歸檔乾淨標準庫進行樞紐分析與報表彙整。
"@ 1700 "334155" $false
Write-SlideFile 4 "$s4_h`n$s4_pic`n$s4_c`n$s4_t" @{ "rId2"="../media/fig2_1_workflow_pipeline.png" }

# ==================== SLIDE 5: CHAPTER 3 TEXT TO COLUMNS ====================
$s5_h = New-SlideHeader "CHAPTER 03 ‧ EXCEL DATA TOOLS" "第三章：資料剖析 (Text to Columns) 實戰拆解"
$s5_c = New-Card 50 "CardT2C" 685800 1500000 5200000 4800000 "F8FAFC" "E2E8F0"
$s5_t = New-TextBox 51 "TextT2C" 900000 1700000 4800000 4400000 @"
航運典型情境：複合航次與提單號分離
航運 ERP 系統常將航次記錄為 '0421-012W'。若要單獨統計特定航次 (0421) 或西向航線 (W)，必須將其縱向拆分。

【操作 SOP 步驟】
1. 選取 Voyage 欄位，點選【資料】->【資料剖析】。
2. 步驟 1 選擇「分隔符號 (Delimited)」，點擊下一步。
3. 步驟 2 勾選「其他 (Other)」，輸入破折號 '-'。
4. 預覽視窗即時產生垂直分隔線。
5. 步驟 3 指定目的儲存格，點擊完成即可一分為二！

💡 效益：秒拆數萬筆資料，無須人工手動剪下貼上。
"@ 1750 "334155" $false
$s5_pic = New-Pic 52 "PicT2C" "rId2" 6100000 1600000 5400000 4500000
Write-SlideFile 5 "$s5_h`n$s5_c`n$s5_t`n$s5_pic" @{ "rId2"="../media/fig3_1_text_to_columns.png" }

# ==================== SLIDE 6: CHAPTER 3 DEDUPLICATION & VALIDATION ====================
$s6_h = New-SlideHeader "CHAPTER 03 ‧ DUPLICATE & VALIDATION" "第三章：移除重複項 (Remove Duplicates) 與資料驗證"
$s6_pic = New-Pic 60 "PicDedup" "rId2" 685800 1600000 5200000 4500000
$s6_c1 = New-Card 61 "CardDedup" 6100000 1500000 5400000 2300000 "F8FAFC" "CBD5E1"
$s6_t1 = New-TextBox 62 "TextDedup" 6300000 1650000 5000000 2000000 @"
🛡️ 移除重複項關鍵心法：
切忌全選所有欄位去重！在航運提單中，只有【BL_NO】具備唯一主鍵屬性。點選【資料】->【移除重複項】->【取消全選】-> 僅勾選 BL_NO，精確剔除重複匯入提單。
"@ 1700 "1E293B" $false

$s6_c2 = New-Card 63 "CardVal" 6100000 4000000 5400000 2300000 "F8FAFC" "CBD5E1"
$s6_t2 = New-TextBox 64 "TextVal" 6300000 4150000 5000000 2000000 @"
🔒 資料驗證 (下拉選單防呆)：
選取卸貨港 POD 欄 -> 點選【資料驗證】-> 允許【清單】-> 來源填入合法港口五字碼：TWKHH,TWKEL,USLAX,NLRTM,DEHAM。徹底阻絕打字錯誤與非標簡寫！
"@ 1700 "1E293B" $false
Write-SlideFile 6 "$s6_h`n$s6_pic`n$s6_c1`n$s6_t1`n$s6_c2`n$s6_t2" @{ "rId2"="../media/fig3_2_remove_duplicates.png" }

# ==================== SLIDE 7: CHAPTER 4 FORMULAS ====================
$s7_h = New-SlideHeader "CHAPTER 04 ‧ FORMULA CHEAT SHEET" "第四章：航運行政必備之七大資料清洗函數"
$s7_c = New-Card 70 "CardFn" 685800 1500000 5200000 4800000 "F8FAFC" "E2E8F0"
$s7_t = New-TextBox 71 "TextFn" 900000 1650000 4800000 4500000 @"
【七大清洗函數速查清冊】
1. =TRIM(text)
   去除字串首尾多餘空白 (如 '  EVER GIVEN  ')。
2. =UPPER(text) / =LOWER(text)
   英文大小寫強制統一 (貨櫃代碼必備)。
3. =CLEAN(text)
   消除換行符號與 EDI 不可見控制碼。
4. =SUBSTITUTE(text, "$", "")
   剔除貨幣符號與千分位逗號。
5. =VALUE(text)
   將文字數字強制轉換為純數值型別。
6. =DATE(Y, M, D)
   配合 LEFT/MID 將 8 碼文字日期重組為標準日期。
7. =IFERROR(運算式, 0)
   公式除錯防呆，避免均價計算噴出 #DIV/0!。
"@ 1650 "1E293B" $false
$s7_pic = New-Pic 72 "PicFn" "rId2" 6100000 1600000 5400000 4500000
Write-SlideFile 7 "$s7_h`n$s7_c`n$s7_t`n$s7_pic" @{ "rId2"="../media/fig4_1_cleaning_formulas.png" }

# ==================== SLIDE 8: CHAPTER 5 DEMO 30 ROWS ====================
$s8_h = New-SlideHeader "CHAPTER 05 ‧ 30-ROW DEMO CASE STUDY" "第五章：30筆航運示範資料前處理逐步解析與成果"
$s8_c1 = New-Card 80 "CardDemo1" 685800 1500000 5200000 4800000 "F8FAFC" "E2E8F0"
$s8_t1 = New-TextBox 81 "TextDemo1" 900000 1700000 4800000 4400000 @"
30 筆示範資料清洗五大實戰步驟：

步驟 1：空白與大小寫清理
輔助欄輸入 =TRIM(UPPER(B2))，複製並【選擇性貼上 - 值】。

步驟 2：文字運費轉純數值
輸入 =IF(ISNUMBER(K2), K2, VALUE(TRIM(SUBSTITUTE(SUBSTITUTE(K2, "$", ""), ",", ""))))，金額加總順利回傳 $75,250。

步驟 3：非標準日期統一
利用資料剖析 YMD 指定，統一設定為 yyyy-mm-dd。

步驟 4：負數毛重與缺漏 TEU 補全
排查 -500 KG 更正為 20,500 KG；40HC 補算 TEU=2。

步驟 5：提單重複項移除
勾選 BL_NO，刪除 BL-002 與 BL-022 兩筆重複資料！
"@ 1700 "334155" $false

$s8_c2 = New-Card 82 "CardDemo2" 6100000 1500000 5400000 4800000 "F0FDF4" "86EFAC"
$s8_t2 = New-TextBox 83 "TextDemo2" 6300000 1700000 5000000 4400000 @"
🎉 清洗前後成果對照總結：

● 總記錄筆數：
  從原始 30 筆 (含 2 筆無效重複提單) 精確清洗為 28 筆乾淨資料庫。

● 運費欄位加總：
  清洗前因夾帶 '$' 符號加總為 0；
  清洗後完全支援 SUM 加總，總運費精確呈現 $75,250 USD！

● 貨櫃號與港口碼：
  100% 達成首尾零空格、英文全大寫 (UN/LOCODE 標準)。

● 檔案對應：
  已產出【航運事務示範資料_30筆_Raw.csv】供對照演練。
"@ 1750 "166534" $false
Write-SlideFile 8 "$s8_h`n$s8_c1`n$s8_t1`n$s8_c2`n$s8_t2"

# ==================== SLIDE 9: CHAPTER 6 300 ROWS SCENARIOS ====================
$s9_h = New-SlideHeader "CHAPTER 06 ‧ 300-ROW MULTI-SCENARIO CASE" "第六章：300筆航運四大核心情境綜合練習題"
$s9_cards = ""
$scenarios = @(
    @{ Title="Scenario A：泛太平洋線"; Desc="港口：USLAX, USLGB, USOAK, USNYC`n運費：$2,700 - $4,200`n挑戰：美元字串混合、複合日期斜線點號混用、高低櫃 TEU 權重核算。"; X=685800; Y=1500000 },
    @{ Title="Scenario B：歐地北歐線"; Desc="港口：NLRTM, DEHAM, BEANR, GBFXT`n運費：$3,000 - $3,400`n挑戰：提單重複匯入排查、小寫櫃號轉大寫、VGM 負數毛重警示。"; X=6100000; Y=1500000 },
    @{ Title="Scenario C：地中海專線"; Desc="港口：FRLEH, ITGOA, ESBCN`n運費：$1,600 - $3,300`n挑戰：空值運費補全、裝卸港大小寫不一、Prepaid/Collect 付款分流。"; X=685800; Y=3900000 },
    @{ Title="Scenario D：亞洲近洋線"; Desc="港口：JPTYO, CNSHA, SGSIN, MYPKG, THBKK`n運費：$650 - $1,350`n挑戰：20GP 輕載補全、歐洲慣用日月年反向解析、港口代碼防呆。"; X=6100000; Y=3900000 }
)
$idx = 90
foreach ($sc in $scenarios) {
    $c = New-Card $idx "CardSc_$idx" $sc.X $sc.Y 5200000 2200000 "F8FAFC" "CBD5E1"
    $t = New-TextBox ($idx+1) "TextSc_$idx" ($sc.X + 200000) ($sc.Y + 200000) 4800000 1800000 "$($sc.Title)`n`n$($sc.Desc)" 1650 "1E293B" $false
    $s9_cards += "$c`n$t`n"
    $idx += 2
}
Write-SlideFile 9 "$s9_h`n$s9_cards"

# ==================== SLIDE 10: CHAPTER 7 AUDIT CHECKLIST ====================
$s10_h = New-SlideHeader "CHAPTER 07 ‧ AUDIT & QUALITY CONTROL" "第七章：300筆案例解題指引與六大品管檢核表"
$s10_c1 = New-Card 100 "CardAud1" 685800 1500000 5800000 4800000 "F8FAFC" "E2E8F0"
$s10_t1 = New-TextBox 101 "TextAud1" 900000 1700000 5400000 4400000 @"
【六大資料品質檢驗表 (Quality Checklist)】

[PASS] 1. 總筆數核對
  - 標準：精確降為 285 列 (剔除 15 筆重複項)。
  - 檢驗：=COUNTA(A2:A300) 應回傳 285。

[PASS] 2. 提單唯一性
  - 標準：BL_NO 零重複。
  - 檢驗：條件式格式「醒目提示重複的值」無紅字。

[PASS] 3. 運費可加總性
  - 標準：全為純數值型別，無字串。
  - 檢驗：=SUM(M2:M286) 正常加總無 #VALUE!。

[PASS] 4. 日期標準化
  - 標準：全表統一為 YYYY-MM-DD。
  - 檢驗：篩選器年份分組僅出現 2026 年階層。

[PASS] 5. TEU 完整性
  - 標準：零空值，規則補齊。
  - 檢驗：=COUNTBLANK(K2:K286) 回傳為 0。

[PASS] 6. VGM 合規性
  - 標準：毛重 > 0 且 < 30,500 KG。
"@ 1600 "334155" $false

$s10_c2 = New-Card 102 "CardAud2" 6700000 1500000 4800000 4800000 "F0FDF4" "86EFAC"
$s10_t2 = New-TextBox 103 "TextAud2" 6900000 1700000 4400000 4400000 @"
🎯 核心任務公式速查清冊：

● 運費轉純數值公式：
=IF(ISNUMBER(M2), M2, VALUE(TRIM(SUBSTITUTE(SUBSTITUTE(M2, "$", ""), ",", ""))))

● TEU 缺漏自動補全公式：
=IF(ISBLANK(K2), IF(J2="20GP", 1, 2), K2)

● VGM 異常毛重標記：
條件式格式設定【儲存格值 < 0】或【> 30500】，儲存格自動反紅醒目標記。

● 港口下拉防呆：
資料驗證清單指定 19 大合法五字碼，從源頭杜絕非標輸入！
"@ 1650 "166534" $false
Write-SlideFile 10 "$s10_h`n$s10_c1`n$s10_t1`n$s10_c2`n$s10_t2"

# ==================== SLIDE 11: CHAPTER 8 REFERENCES & CONCLUSION ====================
$s11_h = New-SlideHeader "CHAPTER 08 ‧ REFERENCES & SUMMARY" "第八章：國際航運法規引用與前處理總結"
$s11_c1 = New-Card 110 "CardRef1" 685800 1500000 5400000 4800000 "F8FAFC" "E2E8F0"
$s11_t1 = New-TextBox 111 "TextRef1" 900000 1700000 5000000 4400000 @"
權威引用與外部自學資源：

1. Microsoft Support
   'Clean data in Excel: Top tips for formatting and standardizing data', Microsoft Documentation, 2024.

2. IMO 國際海事組織
   SOLAS 公約 Chapter VI - VGM 貨櫃總重驗證操作準則 (MSC.1/Circ.1475).

3. 聯合國 UNECE
   UN/LOCODE 國際海港五字代碼標準資料庫.

4. Hadley Wickham
   'Tidy Data', Journal of Statistical Software, 2014.

5. 交通部航港局
   國際海運貨櫃運輸與港口代碼作業手冊.
"@ 1650 "334155" $false

$s11_c2 = New-Card 112 "CardRef2" 6300000 1500000 5200000 4800000 "F1F5F9" "CBD5E1"
$s11_t2 = New-TextBox 113 "TextRef2" 6500000 1700000 4800000 4400000 @"
🎉 恭喜完成 Excel 基礎資料前處理課程！

資料前處理雖是資料分析中最繁瑣的一環，但也是決定航運分析成敗的基石。

只要熟練掌握本教材的「三大原則」、「五大階段」與「七大函數」，未來的艙位預估、運費結算與排船規劃必能事半功倍！

📂 配套完整教學資源：
- 教學手冊：航運行政人員Excel基礎資料前處理操作教學手冊.docx
- 示範檔：航運事務示範資料_30筆_Raw.csv
- 練習檔：航運事務綜合情境練習題_300筆_Raw.csv
- 網頁版：航運行政人員Excel基礎資料前處理操作教學手冊_互動簡報.html
"@ 1650 "1E293B" $false
Write-SlideFile 11 "$s11_h`n$s11_c1`n$s11_t1`n$s11_c2`n$s11_t2"

Write-Host "All 11 slides generated. Packing PPTX..."

if (Test-Path $outputPptx) { Remove-Item -Force $outputPptx }
[System.IO.Compression.ZipFile]::CreateFromDirectory($tempDir, $outputPptx)
Write-Host "PPTX package created successfully: $outputPptx"
