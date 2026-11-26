# build_docx_manual.ps1
# Full OpenXML Word (.docx) Generator for Shipping Excel Preprocessing Manual
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -AssemblyName System.Drawing
$ErrorActionPreference = "Stop"

$baseDir = "c:\Users\GIA TIEN\Downloads\Project\week12-1"
$tempDir = Join-Path $baseDir "docx_build"
$outputDocx = Join-Path $baseDir "航運行政人員Excel基礎資料前處理操作教學手冊.docx"

if (Test-Path $tempDir) { Remove-Item -Recurse -Force $tempDir }
New-Item -ItemType Directory -Path (Join-Path $tempDir "_rels") -Force | Out-Null
New-Item -ItemType Directory -Path (Join-Path $tempDir "word\_rels") -Force | Out-Null
New-Item -ItemType Directory -Path (Join-Path $tempDir "word\media") -Force | Out-Null
New-Item -ItemType Directory -Path (Join-Path $tempDir "docProps") -Force | Out-Null

Write-Host "Directory structure initialized."

# Copy images into word/media
$images = @(
    @{ Src="fig1_1_excel_interface.png"; RelId="rId101"; Desc="圖 1-1 MS Excel 操作介面核心架構與資料分析功能分佈圖"; Cx=5400000; Cy=2700000 },
    @{ Src="fig2_1_workflow_pipeline.png"; RelId="rId102"; Desc="圖 2-1 航運物流行政從原始髒資料到可分析乾淨資料之五大演進階段"; Cx=5400000; Cy=2280000 },
    @{ Src="fig3_1_text_to_columns.png"; RelId="rId103"; Desc="圖 3-1 Excel 資料剖析精靈設定：分向符號分離複合航次代碼與提單資訊"; Cx=5400000; Cy=2660000 },
    @{ Src="fig3_2_remove_duplicates.png"; RelId="rId104"; Desc="圖 3-2 Excel 移除重複項操作：指定 BL_NO 或 Container_No 進行唯一性清洗"; Cx=5200000; Cy=2600000 },
    @{ Src="fig4_1_cleaning_formulas.png"; RelId="rId105"; Desc="圖 4-1 航運行政人員必備之七大資料清洗函數語法與轉換實例"; Cx=5400000; Cy=2520000 },
    @{ Src="fig5_1_data_validation.png"; RelId="rId106"; Desc="圖 5-1 Excel 資料驗證設定：建立航運港口與櫃型下拉選單防呆機制"; Cx=5400000; Cy=2660000 }
)

foreach ($img in $images) {
    $srcPath = Join-Path $baseDir "images\$($img.Src)"
    $destPath = Join-Path $tempDir "word\media\$($img.Src)"
    Copy-Item -Path $srcPath -Destination $destPath -Force
}

# 1. [Content_Types].xml
$contentTypes = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
  <Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>
'@
[System.IO.File]::WriteAllText((Join-Path $tempDir "[Content_Types].xml"), $contentTypes, [System.Text.Encoding]::UTF8)

# 2. _rels/.rels
$dotRels = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>
'@
[System.IO.File]::WriteAllText((Join-Path $tempDir "_rels\.rels"), $dotRels, [System.Text.Encoding]::UTF8)

# 3. docProps/core.xml & app.xml
$coreXml = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/">
  <dc:title>航運行政人員Excel基礎資料分析與前處理實戰操作手冊</dc:title>
  <dc:subject>航運物流數據分析與資料清洗教學手冊</dc:subject>
  <dc:creator>航運數據分析教學小組</dc:creator>
  <cp:lastModifiedBy>航運行政培訓專班</cp:lastModifiedBy>
  <cp:revision>1</cp:revision>
</cp:coreProperties>
'@
[System.IO.File]::WriteAllText((Join-Path $tempDir "docProps\core.xml"), $coreXml, [System.Text.Encoding]::UTF8)

$appXml = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">
  <Application>Microsoft Office Word</Application>
  <DocSecurity>0</DocSecurity>
  <Lines>1200</Lines>
  <Paragraphs>450</Paragraphs>
  <Company>國際航運物流培訓中心</Company>
</Properties>
'@
[System.IO.File]::WriteAllText((Join-Path $tempDir "docProps\app.xml"), $appXml, [System.Text.Encoding]::UTF8)

# 4. word/_rels/document.xml.rels
$docRels = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rIdHeader1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
  <Relationship Id="rIdFooter1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>
  <Relationship Id="rId101" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/fig1_1_excel_interface.png"/>
  <Relationship Id="rId102" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/fig2_1_workflow_pipeline.png"/>
  <Relationship Id="rId103" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/fig3_1_text_to_columns.png"/>
  <Relationship Id="rId104" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/fig3_2_remove_duplicates.png"/>
  <Relationship Id="rId105" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/fig4_1_cleaning_formulas.png"/>
  <Relationship Id="rId106" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/fig5_1_data_validation.png"/>
</Relationships>
"@
[System.IO.File]::WriteAllText((Join-Path $tempDir "word\_rels\document.xml.rels"), $docRels, [System.Text.Encoding]::UTF8)

# 5. word/header1.xml & footer1.xml
$headerXml = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p>
    <w:pPr>
      <w:pStyle w:val="Header"/>
      <w:jc w:val="right"/>
      <w:pBdr>
        <w:bottom w:val="single" w:sz="6" w:space="4" w:color="003366"/>
      </w:pBdr>
    </w:pPr>
    <w:r>
      <w:rPr>
        <w:rFonts w:ascii="Microsoft JhengHei" w:eastAsia="Microsoft JhengHei"/>
        <w:sz w:val="18"/>
        <w:color w:val="708090"/>
      </w:rPr>
      <w:t>航運行政人員 Excel 基礎資料分析前處理實戰操作手冊</w:t>
    </w:r>
  </w:p>
</w:hdr>
'@
[System.IO.File]::WriteAllText((Join-Path $tempDir "word\header1.xml"), $headerXml, [System.Text.Encoding]::UTF8)

$footerXml = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p>
    <w:pPr>
      <w:pStyle w:val="Footer"/>
      <w:jc w:val="center"/>
      <w:pBdr>
        <w:top w:val="single" w:sz="4" w:space="4" w:color="CCCCCC"/>
      </w:pBdr>
    </w:pPr>
    <w:r>
      <w:rPr>
        <w:rFonts w:ascii="Segoe UI" w:eastAsia="Microsoft JhengHei"/>
        <w:sz w:val="18"/>
        <w:color w:val="666666"/>
      </w:rPr>
      <w:t>第 </w:t>
    </w:r>
    <w:fldSimple w:instr="PAGE"/>
    <w:r>
      <w:rPr>
        <w:rFonts w:ascii="Segoe UI" w:eastAsia="Microsoft JhengHei"/>
        <w:sz w:val="18"/>
        <w:color w:val="666666"/>
      </w:rPr>
      <w:t> 頁 / 共 </w:t>
    </w:r>
    <w:fldSimple w:instr="NUMPAGES"/>
    <w:r>
      <w:rPr>
        <w:rFonts w:ascii="Segoe UI" w:eastAsia="Microsoft JhengHei"/>
        <w:sz w:val="18"/>
        <w:color w:val="666666"/>
      </w:rPr>
      <w:t> 頁</w:t>
    </w:r>
  </w:p>
</w:ftr>
'@
[System.IO.File]::WriteAllText((Join-Path $tempDir "word\footer1.xml"), $footerXml, [System.Text.Encoding]::UTF8)

# 6. word/styles.xml
$stylesXml = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii="Calibri" w:eastAsia="Microsoft JhengHei" w:hAnsi="Calibri"/>
        <w:sz w:val="22"/>
        <w:szCs w:val="22"/>
        <w:lang w:val="en-US" w:eastAsia="zh-TW"/>
      </w:rPr>
    </w:rPrDefault>
    <w:pPrDefault>
      <w:pPr>
        <w:spacing w:line="360" w:lineRule="auto" w:after="160"/>
      </w:pPr>
    </w:pPrDefault>
  </w:docDefaults>

  <w:style w:type="paragraph" w:styleId="Normal" w:default="1">
    <w:name w:val="Normal"/>
  </w:style>

  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/>
    <w:basedOn w:val="Normal"/>
    <w:next w:val="Normal"/>
    <w:pPr>
      <w:keepNext/>
      <w:spacing w:before="360" w:after="180"/>
      <w:outlineLvl w:val="0"/>
    </w:pPr>
    <w:rPr>
      <w:rFonts w:ascii="Segoe UI Semibold" w:eastAsia="Microsoft JhengHei" w:hAnsi="Segoe UI Semibold"/>
      <w:b/>
      <w:color w:val="003366"/>
      <w:sz w:val="34"/>
      <w:szCs w:val="34"/>
    </w:rPr>
  </w:style>

  <w:style w:type="paragraph" w:styleId="Heading2">
    <w:name w:val="heading 2"/>
    <w:basedOn w:val="Normal"/>
    <w:next w:val="Normal"/>
    <w:pPr>
      <w:keepNext/>
      <w:spacing w:before="240" w:after="120"/>
      <w:outlineLvl w:val="1"/>
    </w:pPr>
    <w:rPr>
      <w:rFonts w:ascii="Segoe UI Semibold" w:eastAsia="Microsoft JhengHei" w:hAnsi="Segoe UI Semibold"/>
      <w:b/>
      <w:color w:val="1F4E79"/>
      <w:sz w:val="28"/>
      <w:szCs w:val="28"/>
    </w:rPr>
  </w:style>

  <w:style w:type="paragraph" w:styleId="Heading3">
    <w:name w:val="heading 3"/>
    <w:basedOn w:val="Normal"/>
    <w:next w:val="Normal"/>
    <w:pPr>
      <w:keepNext/>
      <w:spacing w:before="180" w:after="80"/>
      <w:outlineLvl w:val="2"/>
    </w:pPr>
    <w:rPr>
      <w:rFonts w:ascii="Segoe UI Semibold" w:eastAsia="Microsoft JhengHei" w:hAnsi="Segoe UI Semibold"/>
      <w:b/>
      <w:color w:val="2E75B6"/>
      <w:sz w:val="24"/>
      <w:szCs w:val="24"/>
    </w:rPr>
  </w:style>

  <w:style w:type="paragraph" w:styleId="Header">
    <w:name w:val="header"/>
    <w:basedOn w:val="Normal"/>
    <w:pPr>
      <w:spacing w:after="0" w:line="240"/>
    </w:pPr>
  </w:style>

  <w:style w:type="paragraph" w:styleId="Footer">
    <w:name w:val="footer"/>
    <w:basedOn w:val="Normal"/>
    <w:pPr>
      <w:spacing w:after="0" w:line="240"/>
    </w:pPr>
  </w:style>
</w:styles>
'@
[System.IO.File]::WriteAllText((Join-Path $tempDir "word\styles.xml"), $stylesXml, [System.Text.Encoding]::UTF8)

Write-Host "Supporting OpenXML files generated."
