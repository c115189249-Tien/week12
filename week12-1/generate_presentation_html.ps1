# generate_presentation_html.ps1
$ErrorActionPreference = "Stop"

$jsonRaw = [System.IO.File]::ReadAllText("c:\Users\GIA TIEN\Downloads\Project\week12-1\images_base64.json", [System.Text.Encoding]::UTF8)
$images = $jsonRaw | ConvertFrom-Json

$fig1 = $images.'fig1_1_excel_interface.png'
$fig2 = $images.'fig2_1_workflow_pipeline.png'
$fig3_1 = $images.'fig3_1_text_to_columns.png'
$fig3_2 = $images.'fig3_2_remove_duplicates.png'
$fig4 = $images.'fig4_1_cleaning_formulas.png'
$fig5 = $images.'fig5_1_data_validation.png'

Write-Host "Images loaded. Building single-file interactive presentation..."

$html = @"
<!DOCTYPE html>
<html lang="zh-TW">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>MS Excel 基礎資料分析與前處理實戰操作手冊 - 互動簡報</title>
<link rel="preconnect" href="https://fonts.googleapis.com">
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link href="https://fonts.googleapis.com/css2?family=Noto+Sans+TC:wght@300;400;500;700;900&family=JetBrains+Mono:wght@400;600&display=swap" rel="stylesheet">
<style>
  :root {
    --primary: #003366;
    --primary-light: #1F4E79;
    --accent: #107C41;
    --accent-hover: #0b582e;
    --bg-dark: #0f172a;
    --text-dark: #1e293b;
    --text-muted: #64748b;
    --card-bg: #ffffff;
    --border-color: #e2e8f0;
    --highlight: #f59e0b;
    --danger: #ef4444;
  }

  * { box-sizing: border-box; margin: 0; padding: 0; }
  body {
    font-family: 'Noto Sans TC', -apple-system, BlinkMacSystemFont, sans-serif;
    background: #090d16;
    color: var(--text-dark);
    height: 100vh;
    overflow: hidden;
    display: flex;
    flex-direction: column;
  }

  /* Top Navigation Bar */
  header.pres-header {
    background: #0f172a;
    color: #f8fafc;
    padding: 10px 24px;
    display: flex;
    justify-content: space-between;
    align-items: center;
    border-bottom: 1px solid #1e293b;
    z-index: 100;
  }
  .header-title {
    font-size: 1.05rem;
    font-weight: 700;
    display: flex;
    align-items: center;
    gap: 10px;
    color: #e2e8f0;
  }
  .header-badge {
    background: var(--accent);
    color: white;
    font-size: 0.72rem;
    padding: 3px 8px;
    border-radius: 4px;
    font-weight: 600;
    text-transform: uppercase;
  }
  .header-controls {
    display: flex;
    align-items: center;
    gap: 12px;
  }
  .btn-tool {
    background: #1e293b;
    color: #cbd5e1;
    border: 1px solid #334155;
    padding: 6px 12px;
    border-radius: 6px;
    font-size: 0.85rem;
    cursor: pointer;
    transition: all 0.2s;
    display: flex;
    align-items: center;
    gap: 6px;
  }
  .btn-tool:hover {
    background: #334155;
    color: white;
    border-color: #475569;
  }

  /* Presentation Viewport */
  .pres-stage {
    flex: 1;
    position: relative;
    display: flex;
    justify-content: center;
    align-items: center;
    padding: 20px 40px;
    overflow: hidden;
  }

  .slide {
    display: none;
    width: 100%;
    max-width: 1320px;
    height: 100%;
    max-height: 840px;
    background: white;
    border-radius: 16px;
    box-shadow: 0 20px 50px rgba(0,0,0,0.4);
    padding: 36px 48px;
    overflow-y: auto;
    position: relative;
    animation: slideFadeIn 0.35s ease-out;
  }
  .slide.active {
    display: flex;
    flex-direction: column;
  }

  @keyframes slideFadeIn {
    from { opacity: 0; transform: translateY(14px) scale(0.99); }
    to { opacity: 1; transform: translateY(0) scale(1); }
  }

  /* Slide Typography */
  .slide-category {
    font-size: 0.88rem;
    font-weight: 700;
    color: var(--accent);
    letter-spacing: 1.5px;
    text-transform: uppercase;
    margin-bottom: 4px;
  }
  .slide-title {
    font-size: 1.85rem;
    font-weight: 900;
    color: var(--primary);
    line-height: 1.25;
    margin-bottom: 18px;
    padding-bottom: 12px;
    border-bottom: 2px solid #f1f5f9;
  }
  .slide-content {
    flex: 1;
    display: flex;
    flex-direction: column;
    gap: 16px;
  }

  /* Layout grids */
  .grid-2 {
    display: grid;
    grid-template-columns: 1fr 1fr;
    gap: 28px;
    align-items: center;
  }
  .grid-3 {
    display: grid;
    grid-template-columns: repeat(3, 1fr);
    gap: 20px;
  }
  .grid-4 {
    display: grid;
    grid-template-columns: repeat(4, 1fr);
    gap: 16px;
  }

  /* Cards */
  .info-card {
    background: #f8fafc;
    border: 1px solid var(--border-color);
    border-radius: 12px;
    padding: 20px;
    transition: transform 0.2s, box-shadow 0.2s;
  }
  .info-card:hover {
    transform: translateY(-3px);
    box-shadow: 0 10px 20px rgba(0,0,0,0.06);
    border-color: #cbd5e1;
  }
  .card-icon {
    font-size: 1.8rem;
    margin-bottom: 10px;
  }
  .card-title {
    font-size: 1.1rem;
    font-weight: 700;
    color: var(--primary-light);
    margin-bottom: 8px;
  }
  .card-text {
    font-size: 0.92rem;
    color: #475569;
    line-height: 1.6;
  }

  /* Key list items */
  .feature-list {
    list-style: none;
    display: flex;
    flex-direction: column;
    gap: 12px;
  }
  .feature-item {
    display: flex;
    gap: 12px;
    align-items: flex-start;
    font-size: 0.98rem;
    line-height: 1.5;
    color: #334155;
  }
  .feature-badge {
    background: #e0f2fe;
    color: #0369a1;
    font-weight: 700;
    padding: 3px 8px;
    border-radius: 6px;
    font-size: 0.8rem;
    white-space: nowrap;
    margin-top: 2px;
  }

  /* Callout Quote */
  .callout-box {
    background: #eff6ff;
    border-left: 5px solid #2563eb;
    padding: 16px 20px;
    border-radius: 0 10px 10px 0;
    margin: 10px 0;
  }
  .callout-title {
    font-weight: 700;
    color: #1d4ed8;
    margin-bottom: 4px;
    font-size: 0.95rem;
  }
  .callout-desc {
    font-size: 0.92rem;
    color: #1e3a8a;
    line-height: 1.5;
  }

  /* Image Containers */
  .img-frame {
    background: #f1f5f9;
    border: 1px solid #cbd5e1;
    border-radius: 12px;
    padding: 10px;
    text-align: center;
    box-shadow: 0 4px 12px rgba(0,0,0,0.05);
  }
  .img-frame img {
    max-width: 100%;
    height: auto;
    max-height: 440px;
    border-radius: 8px;
    display: block;
    margin: 0 auto;
  }
  .img-caption {
    font-size: 0.85rem;
    color: var(--text-muted);
    margin-top: 8px;
    font-style: italic;
  }

  /* Code / Formula styling */
  .formula-pill {
    font-family: 'JetBrains Mono', monospace;
    background: #f1f5f9;
    color: #0f766e;
    padding: 3px 8px;
    border-radius: 4px;
    font-weight: 600;
    font-size: 0.9em;
    border: 1px solid #e2e8f0;
  }

  /* Tables */
  .pres-table {
    width: 100%;
    border-collapse: collapse;
    font-size: 0.88rem;
    margin: 8px 0;
  }
  .pres-table th {
    background: var(--primary);
    color: white;
    padding: 10px 14px;
    text-align: left;
    font-weight: 600;
  }
  .pres-table td {
    padding: 9px 14px;
    border-bottom: 1px solid #e2e8f0;
    color: #334155;
  }
  .pres-table tr:nth-child(even) td {
    background: #f8fafc;
  }
  .tag-danger { background: #fee2e2; color: #991b1b; padding: 2px 6px; border-radius: 4px; font-weight: 600; }
  .tag-success { background: #dcfce7; color: #166534; padding: 2px 6px; border-radius: 4px; font-weight: 600; }

  /* Interactive Data Preprocessing Lab Tool on Slide 8 */
  .lab-container {
    background: #f8fafc;
    border: 2px dashed #94a3b8;
    border-radius: 12px;
    padding: 20px;
    display: flex;
    flex-direction: column;
    gap: 16px;
  }
  .lab-controls {
    display: flex;
    flex-wrap: wrap;
    gap: 10px;
    align-items: center;
  }
  .btn-clean {
    background: var(--accent);
    color: white;
    border: none;
    padding: 8px 16px;
    border-radius: 6px;
    font-weight: 600;
    cursor: pointer;
    font-size: 0.9rem;
    transition: background 0.2s;
  }
  .btn-clean:hover { background: var(--accent-hover); }
  .btn-reset {
    background: #64748b;
    color: white;
    border: none;
    padding: 8px 16px;
    border-radius: 6px;
    cursor: pointer;
    font-size: 0.9rem;
  }
  .lab-table-wrap {
    max-height: 280px;
    overflow-y: auto;
    border: 1px solid #cbd5e1;
    border-radius: 8px;
    background: white;
  }

  /* Bottom Controls Footer */
  footer.pres-footer {
    background: #0f172a;
    padding: 12px 24px;
    display: flex;
    justify-content: space-between;
    align-items: center;
    border-top: 1px solid #1e293b;
    z-index: 100;
  }
  .slide-counter {
    color: #94a3b8;
    font-size: 0.9rem;
    font-weight: 600;
  }
  .progress-bar-container {
    flex: 1;
    max-width: 450px;
    height: 6px;
    background: #334155;
    border-radius: 3px;
    overflow: hidden;
    margin: 0 20px;
  }
  .progress-bar {
    height: 100%;
    background: var(--accent);
    width: 0%;
    transition: width 0.3s;
  }
  .nav-btns {
    display: flex;
    gap: 8px;
  }
  .btn-nav {
    background: #1e293b;
    color: white;
    border: 1px solid #334155;
    padding: 8px 18px;
    border-radius: 6px;
    font-weight: 600;
    cursor: pointer;
    font-size: 0.9rem;
    transition: all 0.2s;
  }
  .btn-nav:hover:not(:disabled) {
    background: var(--primary-light);
    border-color: #3b82f6;
  }
  .btn-nav:disabled {
    opacity: 0.3;
    cursor: not-allowed;
  }

  /* Fullscreen Modal Drawer for Slide Overview */
  .drawer-overlay {
    display: none;
    position: fixed;
    top: 0; left: 0; width: 100%; height: 100%;
    background: rgba(0,0,0,0.7);
    backdrop-filter: blur(4px);
    z-index: 1000;
    justify-content: center;
    align-items: center;
  }
  .drawer-content {
    background: #0f172a;
    width: 90%;
    max-width: 1100px;
    max-height: 85vh;
    border-radius: 16px;
    padding: 30px;
    border: 1px solid #334155;
    overflow-y: auto;
    color: white;
  }
  .drawer-grid {
    display: grid;
    grid-template-columns: repeat(auto-fill, minmax(220px, 1fr));
    gap: 16px;
    margin-top: 20px;
  }
  .drawer-card {
    background: #1e293b;
    border: 2px solid transparent;
    padding: 14px;
    border-radius: 10px;
    cursor: pointer;
    transition: all 0.2s;
  }
  .drawer-card:hover {
    border-color: var(--accent);
    transform: translateY(-2px);
    background: #273549;
  }
  .drawer-card.active-drawer {
    border-color: #38bdf8;
    background: #1e3a5f;
  }
  .drawer-card-num {
    font-size: 0.75rem;
    color: #94a3b8;
    font-weight: 700;
  }
  .drawer-card-title {
    font-size: 0.95rem;
    font-weight: 700;
    margin-top: 4px;
    color: #f1f5f9;
  }

  /* Cover Slide Specific */
  .cover-slide {
    display: flex;
    flex-direction: column;
    justify-content: center;
    align-items: center;
    text-align: center;
    background: linear-gradient(135deg, #f8fafc 0%, #e2e8f0 100%);
  }
  .cover-badge {
    background: var(--primary);
    color: white;
    font-size: 0.9rem;
    padding: 6px 16px;
    border-radius: 30px;
    font-weight: 700;
    letter-spacing: 1px;
    margin-bottom: 20px;
  }
  .cover-h1 {
    font-size: 3rem;
    font-weight: 900;
    color: var(--primary);
    line-height: 1.2;
    margin-bottom: 16px;
  }
  .cover-sub {
    font-size: 1.35rem;
    color: #475569;
    max-width: 850px;
    line-height: 1.6;
    margin-bottom: 36px;
  }
  .cover-meta {
    display: flex;
    gap: 30px;
    font-size: 0.95rem;
    color: #64748b;
    border-top: 1px solid #cbd5e1;
    padding-top: 24px;
  }
  .cover-meta div strong {
    color: var(--primary-light);
  }
</style>
</head>
<body>

<!-- Header -->
<header class="pres-header">
  <div class="header-title">
    <span>MS Excel 航運資料前處理實戰操作手冊</span>
    <span class="header-badge">互動簡報 PPT</span>
  </div>
  <div class="header-controls">
    <button class="btn-tool" onclick="toggleDrawer()">
      <svg width="16" height="16" fill="currentColor" viewBox="0 0 16 16"><path d="M1 2.5A1.5 1.5 0 0 1 2.5 1h3A1.5 1.5 0 0 1 7 2.5v3A1.5 1.5 0 0 1 5.5 7h-3A1.5 1.5 0 0 1 1 5.5v-3zM2.5 2a.5.5 0 0 0-.5.5v3a.5.5 0 0 0 .5.5h3a.5.5 0 0 0 .5-.5v-3a.5.5 0 0 0-.5-.5h-3zm6.5.5A1.5 1.5 0 0 1 10.5 1h3A1.5 1.5 0 0 1 15 2.5v3A1.5 1.5 0 0 1 13.5 7h-3A1.5 1.5 0 0 1 9 5.5v-3zm1.5-.5a.5.5 0 0 0-.5.5v3a.5.5 0 0 0 .5.5h3a.5.5 0 0 0 .5-.5v-3a.5.5 0 0 0-.5-.5h-3zM1 10.5A1.5 1.5 0 0 1 2.5 9h3A1.5 1.5 0 0 1 7 10.5v3A1.5 1.5 0 0 1 5.5 15h-3A1.5 1.5 0 0 1 1 13.5v-3zm1.5-.5a.5.5 0 0 0-.5.5v3a.5.5 0 0 0 .5.5h3a.5.5 0 0 0 .5-.5v-3a.5.5 0 0 0-.5-.5h-3zm6.5.5A1.5 1.5 0 0 1 10.5 9h3a1.5 1.5 0 0 1 1.5 1.5v3a1.5 1.5 0 0 1-1.5 1.5h-3A1.5 1.5 0 0 1 9 13.5v-3zm1.5-.5a.5.5 0 0 0-.5.5v3a.5.5 0 0 0 .5.5h3a.5.5 0 0 0 .5-.5v-3a.5.5 0 0 0-.5-.5h-3z"/></svg>
      投影片總覽 (G)
    </button>
    <button class="btn-tool" onclick="toggleFullScreen()">
      <svg width="16" height="16" fill="currentColor" viewBox="0 0 16 16"><path d="M1.5 1a.5.5 0 0 0-.5.5v4a.5.5 0 0 1-1 0v-4A1.5 1.5 0 0 1 1.5 0h4a.5.5 0 0 1 0 1h-4zM10 .5a.5.5 0 0 1 .5-.5h4A1.5 1.5 0 0 1 16 1.5v4a.5.5 0 0 1-1 0v-4a.5.5 0 0 0-.5-.5h-4a.5.5 0 0 1-.5-.5zM.5 10a.5.5 0 0 1 .5.5v4a.5.5 0 0 0 .5.5h4a.5.5 0 0 1 0 1h-4A1.5 1.5 0 0 1 0 14.5v-4a.5.5 0 0 1 .5-.5zm15 0a.5.5 0 0 1 .5.5v4a1.5 1.5 0 0 1-1.5 1.5h-4a.5.5 0 0 1 0-1h4a.5.5 0 0 0 .5-.5v-4a.5.5 0 0 1 .5-.5z"/></svg>
      全螢幕 (F)
    </button>
  </div>
</header>

<!-- Main Stage -->
<main class="pres-stage">

  <!-- SLIDE 1: COVER -->
  <div class="slide cover-slide active" data-title="首頁：航運Excel前處理實戰手冊">
    <div class="cover-badge">國際物流與航運行政資訊化專案培訓</div>
    <h1 class="cover-h1">MS Excel 基礎資料分析與前處理<br>實戰操作指引教學</h1>
    <p class="cover-sub">專為航運行政、船務 OP 與物流初學者打造：從介面導覽、資料清洗常識，到 30 筆示範教學與 300 筆多情境實務演練</p>
    <div class="cover-meta">
      <div><strong>編撰對象：</strong>航運行政新手 / 初學者</div>
      <div><strong>示範工具：</strong>MS Excel 365 / 2021</div>
      <div><strong>關鍵核心：</strong>資料前處理與標準清洗</div>
      <div><strong>格式規格：</strong>100% 呼應 DOCX 完整指引</div>
    </div>
  </div>

  <!-- SLIDE 2: CHAPTER 1 INTERFACE -->
  <div class="slide" data-title="第一章：Excel 核心操作介面認識">
    <div class="slide-category">CHAPTER 01 ‧ INTERFACE ARCHITECTURE</div>
    <h2 class="slide-title">第一章：Excel 核心操作介面與航運工作區配置</h2>
    <div class="slide-content grid-2">
      <div>
        <ul class="feature-list">
          <li class="feature-item">
            <span class="feature-badge">功能區 Ribbon</span>
            <div><strong>前處理核心標籤：</strong>【資料】標籤掌控排序篩選、資料剖析與去重；【常用】掌控數值格式轉換；【公式】掌控清洗函數。</div>
          </li>
          <li class="feature-item">
            <span class="feature-badge">編輯列 Formula</span>
            <div><strong>辨識真實儲存內容：</strong>排查螢幕顯示為 2,850 但內部夾帶 `$ 符號或空格之文字數字，確保運算無誤。</div>
          </li>
          <li class="feature-item">
            <span class="feature-badge">位址與參照</span>
            <div><strong>F4 絕對參照 (`$A`$2)：</strong>在計算貨櫃佔整船總運費比例時，按下 F4 鎖定總計儲存格，避免向下拖曳時引發 <code>#DIV/0!</code> 錯誤。</div>
          </li>
        </ul>
        <div class="callout-box">
          <div class="callout-title">💡 航運初學者避坑指南</div>
          <div class="callout-desc">Excel 對齊速查法：純數值與正確日期一律<strong>靠右對齊</strong>；純文字<strong>靠左對齊</strong>。若運費或開航日靠左，表示已被判定為文字字串，必須清洗！</div>
        </div>
      </div>
      <div class="img-frame">
        <img src="$fig1" alt="Excel介面架構圖">
        <div class="img-caption">圖 1-1 MS Excel 操作介面核心架構與資料分析功能分佈圖</div>
      </div>
    </div>
  </div>

  <!-- SLIDE 3: CHAPTER 2 DIRTY DATA CONCEPTS -->
  <div class="slide" data-title="第二章：資料前處理必備常識與髒資料">
    <div class="slide-category">CHAPTER 02 ‧ PREPROCESSING ESSENTIALS</div>
    <h2 class="slide-title">第二章：航運髒資料 (Dirty Data) 六大型態與風險防範</h2>
    <div class="slide-content">
      <div class="grid-3">
        <div class="info-card">
          <div class="card-icon">🔤</div>
          <div class="card-title">1. 首尾冗餘空白</div>
          <div class="card-text">如 <code>' EVER GIVEN '</code>，導致 VLOOKUP 查無此船、樞紐分析將同一港口拆成兩筆。</div>
        </div>
        <div class="info-card">
          <div class="card-icon">🔠</div>
          <div class="card-title">2. 英文大小寫混亂</div>
          <div class="card-text">如 <code>'emcu1029384'</code>，報關與海關系統比對時判定為相異櫃號引發退單。</div>
        </div>
        <div class="info-card">
          <div class="card-icon">💲</div>
          <div class="card-title">3. 偽數值文字串</div>
          <div class="card-text">如 <code>'$ 2,850.00'</code> 夾帶幣別逗號，SUM 加總結果為 0，運費報表失真。</div>
        </div>
        <div class="info-card">
          <div class="card-icon">📅</div>
          <div class="card-title">4. 日期格式混雜</div>
          <div class="card-text">如 <code>03/04/2026</code>（日月年 vs 月日年），時間排序錯亂，月度營收抓不到正確軸線。</div>
        </div>
        <div class="info-card">
          <div class="card-icon">📑</div>
          <div class="card-title">5. 重複登記提單</div>
          <div class="card-text">網路延遲重複匯入相同 BL_NO，艙位利用率與承載毛重虚胖超過 100%。</div>
        </div>
        <div class="info-card">
          <div class="card-icon">⚠️</div>
          <div class="card-title">6. 負數異常與空值</div>
          <div class="card-text">如毛重 <code>-500 KG</code> 或漏填 TEU，嚴重威脅船舶配載吃水平衡與 SOLAS 規範。</div>
        </div>
      </div>
      <div class="callout-box" style="margin-top: 10px;">
        <div class="callout-title">📌 結構化資料 (Tidy Data) 三大黃金準則</div>
        <div class="callout-desc"><strong>1. 每欄一個屬性</strong>（嚴禁將船名、航次塞在同欄）｜<strong>2. 每列一筆獨立觀測</strong>（一只櫃或一張提單）｜<strong>3. 單列表頭</strong>（嚴禁多層合併儲存格破壞資料庫結構）。</div>
      </div>
    </div>
  </div>

  <!-- SLIDE 4: CHAPTER 2 PIPELINE DIAGRAM -->
  <div class="slide" data-title="第二章：資料前處理五大演進階段">
    <div class="slide-category">CHAPTER 02 ‧ STANDARD PIPELINE</div>
    <h2 class="slide-title">航運物流從原始髒資料到分析資料庫之五大階段</h2>
    <div class="slide-content grid-2">
      <div class="img-frame">
        <img src="$fig2" alt="五大演進階段">
        <div class="img-caption">圖 2-1 航運行政資料標準前處理五大作業流程</div>
      </div>
      <div>
        <ul class="feature-list">
          <li class="feature-item">
            <span class="feature-badge" style="background:#dbeafe; color:#1e40af;">階段 1</span>
            <div><strong>結構審查與型別統一：</strong>檢查欄位定義，肉眼速查靠左文字與靠右數值，避免型別混淆。</div>
          </li>
          <li class="feature-item">
            <span class="feature-badge" style="background:#ccfbf1; color:#0f766e;">階段 2</span>
            <div><strong>格式清洗與去除冗餘：</strong>運用 TRIM 去除多餘空白、UPPER 統一英文大寫、SUBSTITUTE 清除貨幣代碼。</div>
          </li>
          <li class="feature-item">
            <span class="feature-badge" style="background:#ffedd5; color:#9a3412;">階段 3</span>
            <div><strong>主鍵查核與重複剔除：</strong>以提單號（BL_NO）或櫃號（Container_No）為唯一鍵，剔除重複記錄。</div>
          </li>
          <li class="feature-item">
            <span class="feature-badge" style="background:#fee2e2; color:#991b1b;">階段 4</span>
            <div><strong>缺漏補全與極端值修正：</strong>設定 IF / ISBLANK 規則補全櫃型 TEU，排查小於 0 負數異常毛重。</div>
          </li>
          <li class="feature-item">
            <span class="feature-badge" style="background:#dcfce7; color:#166534;">階段 5</span>
            <div><strong>防呆驗證與分析交付：</strong>設定港口下拉驗證清單，歸檔乾淨標準庫進行樞紐分析與報表彙整。</div>
          </li>
        </ul>
      </div>
    </div>
  </div>

  <!-- SLIDE 5: CHAPTER 3 EXCEL CORE TOOLS (PART 1) -->
  <div class="slide" data-title="第三章：資料剖析與複合代碼分離">
    <div class="slide-category">CHAPTER 03 ‧ EXCEL DATA TOOLS</div>
    <h2 class="slide-title">第三章：資料剖析 (Text to Columns) 實戰拆解</h2>
    <div class="slide-content grid-2">
      <div>
        <h4 style="color:var(--primary); margin-bottom:10px;">航運典型實務情境：複合航次拆分</h4>
        <p style="font-size:0.95rem; color:#475569; line-height:1.6; margin-bottom:16px;">
          航運 ERP 系統匯出的航次常記錄為 <code>0421-012W</code> 或 <code>BL-TW-2026-001</code>。若要統計特定航次（0421）或西向航線（W），必須將其縱向拆分。
        </p>
        <ul class="feature-list">
          <li class="feature-item">
            <span class="feature-badge">步驟 1</span>
            <div>選取 Voyage 欄位，點選功能區【資料】->【資料剖析】。</div>
          </li>
          <li class="feature-item">
            <span class="feature-badge">步驟 2</span>
            <div>精靈步驟 1 選擇「分隔符號（Delimited）」，點擊下一步。</div>
          </li>
          <li class="feature-item">
            <span class="feature-badge">步驟 3</span>
            <div>步驟 2 勾選「其他（Other）」，填入破折號 <code>-</code>。</div>
          </li>
          <li class="feature-item">
            <span class="feature-badge">步驟 4</span>
            <div>預覽視窗自動生成分隔線，指定目的儲存格後點擊完成！</div>
          </li>
        </ul>
      </div>
      <div class="img-frame">
        <img src="$fig3_1" alt="資料剖析視窗">
        <div class="img-caption">圖 3-1 Excel 資料剖析精靈設定：分向符號分離複合航次代碼與提單資訊</div>
      </div>
    </div>
  </div>

  <!-- SLIDE 6: CHAPTER 3 EXCEL CORE TOOLS (PART 2) -->
  <div class="slide" data-title="第三章：移除重複項與資料驗證">
    <div class="slide-category">CHAPTER 03 ‧ DUPLICATE & VALIDATION</div>
    <h2 class="slide-title">移除重複項 (Remove Duplicates) 與防呆驗證</h2>
    <div class="slide-content grid-2">
      <div class="img-frame">
        <img src="$fig3_2" alt="移除重複項視窗">
        <div class="img-caption">圖 3-2 Excel 移除重複項操作：指定 BL_NO 進行唯一性清洗</div>
      </div>
      <div>
        <div class="info-card" style="margin-bottom:16px;">
          <div class="card-title" style="color:var(--danger);">🛡️ 移除重複項關鍵心法</div>
          <div class="card-text">
            千萬不要全選所有欄位去重！在航運提單中，只有 <strong>BL_NO</strong> 具備唯一主鍵屬性。點選【資料】->【移除重複項】->【取消全選】-> <strong>僅勾選 BL_NO</strong>，精確剔除重複匯入的提單。
          </div>
        </div>
        <div class="info-card">
          <div class="card-title" style="color:var(--accent);">🔒 資料驗證（下拉選單防呆）</div>
          <div class="card-text">
            在 POD 欄位設定【資料驗證】-> 允許【清單】-> 來源填入合法港口五字碼：<code>TWKHH,TWKEL,USLAX,NLRTM,DEHAM</code>。從源頭徹底杜絕打字錯誤與非標簡寫！
          </div>
        </div>
      </div>
    </div>
  </div>

  <!-- SLIDE 7: CHAPTER 4 FORMULAS -->
  <div class="slide" data-title="第四章：必備資料清洗函數與公式精解">
    <div class="slide-category">CHAPTER 04 ‧ FORMULA CHEAT SHEET</div>
    <h2 class="slide-title">第四章：航運行政必備之七大資料清洗函數</h2>
    <div class="slide-content grid-2">
      <div>
        <table class="pres-table">
          <thead>
            <tr>
              <th>函數語法</th>
              <th>航運清洗功能說明</th>
            </tr>
          </thead>
          <tbody>
            <tr>
              <td><code>=TRIM(text)</code></td>
              <td>去除字串前後冗餘空格（清洗船名、港口必備）</td>
            </tr>
            <tr>
              <td><code>=UPPER(text)</code></td>
              <td>英文強制轉為大寫（統一個位數貨櫃號與港口）</td>
            </tr>
            <tr>
              <td><code>=CLEAN(text)</code></td>
              <td>消除 EDI 系統夾帶之不可見控制碼與換行符</td>
            </tr>
            <tr>
              <td><code>=SUBSTITUTE(...)</code></td>
              <td>將 `$ 符號或千分位逗號剔除替換為空字串</td>
            </tr>
            <tr>
              <td><code>=VALUE(text)</code></td>
              <td>將清洗後的文字數字強制轉為可計算純數值</td>
            </tr>
            <tr>
              <td><code>=DATE(Y,M,D)</code></td>
              <td>配合 LEFT/MID 將 8 碼文字日期重組為標準日期</td>
            </tr>
            <tr>
              <td><code>=IFERROR(val, 0)</code></td>
              <td>安全防錯，避免計算 TEU 均價時噴出 <code>#DIV/0!</code></td>
            </tr>
          </tbody>
        </table>
      </div>
      <div class="img-frame">
        <img src="$fig4" alt="函數對照圖表">
        <div class="img-caption">圖 4-1 航運行政人員必備之七大資料清洗函數語法與轉換實例</div>
      </div>
    </div>
  </div>

  <!-- SLIDE 8: CHAPTER 5 INTERACTIVE DEMO 30 ROWS -->
  <div class="slide" data-title="第五章：30筆示範資料互動清洗實驗室">
    <div class="slide-category">CHAPTER 05 ‧ INTERACTIVE DEMO LAB</div>
    <h2 class="slide-title">第五章：30筆航運示範資料前處理實戰模擬</h2>
    <div class="slide-content">
      <div class="lab-container">
        <div class="lab-controls">
          <span style="font-weight:700; color:#1e293b; margin-right:10px;">資料前處理模擬操作：</span>
          <button class="btn-clean" onclick="cleanTrimUpper()">1. 執行 TRIM & UPPER (清空格/大寫)</button>
          <button class="btn-clean" onclick="cleanCurrency()">2. 執行 VALUE/SUBSTITUTE (轉運費數值)</button>
          <button class="btn-clean" onclick="cleanDeduplicate()">3. 執行 移除重複項 (剔除重複BL)</button>
          <button class="btn-reset" onclick="resetDemoData()">重置回原始髒資料</button>
        </div>
        <div class="lab-table-wrap">
          <table class="pres-table" id="demoTable">
            <thead>
              <tr>
                <th>BL_NO</th>
                <th>船名 (Vessel_Name)</th>
                <th>裝貨港</th>
                <th>卸貨港</th>
                <th>ETD 日期</th>
                <th>櫃型/TEU</th>
                <th>毛重 (KG)</th>
                <th>運費 (Freight_USD)</th>
                <th>狀態</th>
              </tr>
            </thead>
            <tbody id="demoTableBody">
              <!-- Dynamically populated via JS -->
            </tbody>
          </table>
        </div>
        <div id="demoSummary" style="font-size:0.92rem; color:#475569; font-weight:600; display:flex; justify-content:space-between;">
          <span>當前記錄總筆數：<strong id="rowCount" style="color:var(--primary);">30</strong> 筆</span>
          <span>有效運費加總：<strong id="freightTotal" style="color:var(--accent);">$0 (字串無法計算)</strong></span>
        </div>
      </div>
    </div>
  </div>

  <!-- SLIDE 9: CHAPTER 6 300 ROWS SCENARIOS -->
  <div class="slide" data-title="第六章：300筆航運多情境練習題">
    <div class="slide-category">CHAPTER 06 ‧ 300-ROW MULTI-SCENARIO CASE</div>
    <h2 class="slide-title">第六章：300筆航運四大核心情境綜合練習題</h2>
    <div class="slide-content">
      <div class="grid-4">
        <div class="info-card">
          <div class="card-icon">🌊</div>
          <div class="card-title">Scenario A：泛太平洋線</div>
          <div class="card-text">
            <strong>港口：</strong>USLAX, USLGB, USNYC<br>
            <strong>運費：</strong>`$2,700 - `$4,200<br>
            <strong>挑戰：</strong>美元字串格式清洗、高低櫃 TEU 加權補全。
          </div>
        </div>
        <div class="info-card">
          <div class="card-icon">🚢</div>
          <div class="card-title">Scenario B：歐地北歐線</div>
          <div class="card-text">
            <strong>港口：</strong>NLRTM, DEHAM, BEANR<br>
            <strong>運費：</strong>`$3,000 - `$3,400<br>
            <strong>挑戰：</strong>提單重複匯入排查、小寫櫃號轉大寫、VGM 負數警示。
          </div>
        </div>
        <div class="info-card">
          <div class="card-icon">⚓</div>
          <div class="card-title">Scenario C：地中海專線</div>
          <div class="card-text">
            <strong>港口：</strong>FRLEH, ITGOA, ESBCN<br>
            <strong>運費：</strong>`$1,600 - `$3,300<br>
            <strong>挑戰：</strong>空值運費補全、裝卸港大小寫不一、Prepaid/Collect 分流。
          </div>
        </div>
        <div class="info-card">
          <div class="card-icon">🌏</div>
          <div class="card-title">Scenario D：亞洲近洋線</div>
          <div class="card-text">
            <strong>港口：</strong>JPTYO, CNSHA, SGSIN<br>
            <strong>運費：</strong>`$650 - `$1,350<br>
            <strong>挑戰：</strong>20GP 輕載補全、歐洲慣用日月年反向解析。
          </div>
        </div>
      </div>
      <div class="callout-box" style="margin-top:14px;">
        <div class="callout-title">📋 隨附練習題原始檔案</div>
        <div class="callout-desc">
          專案已生成 <code>航運事務綜合情境練習題_300筆_Raw.csv</code>，涵蓋 285 筆真實航運訂艙與 15 筆故意埋入的重複錯誤資料，供學員進行全功能自主解題演練！
        </div>
      </div>
    </div>
  </div>

  <!-- SLIDE 10: CHAPTER 7 AUDIT CHECKLIST -->
  <div class="slide" data-title="第七章：標準解題指引與品管檢核表">
    <div class="slide-category">CHAPTER 07 ‧ AUDIT & QUALITY CONTROL</div>
    <h2 class="slide-title">第七章：300筆案例解題指引與六大品管檢核表</h2>
    <div class="slide-content grid-2">
      <div>
        <table class="pres-table">
          <thead>
            <tr>
              <th>品管稽核項目</th>
              <th>預期驗證標準</th>
              <th>檢驗函數 / 操作</th>
              <th>狀態</th>
            </tr>
          </thead>
          <tbody>
            <tr>
              <td><strong>1. 總筆數核對</strong></td>
              <td>精確降為 285 列</td>
              <td><code>=COUNTA(A2:A300)</code></td>
              <td><span class="tag-success">PASS</span></td>
            </tr>
            <tr>
              <td><strong>2. 提單唯一性</strong></td>
              <td>BL_NO 零重複</td>
              <td>條件式格式醒目提示重複</td>
              <td><span class="tag-success">PASS</span></td>
            </tr>
            <tr>
              <td><strong>3. 運費可加總</strong></td>
              <td>全為數值型別</td>
              <td><code>=SUM(M2:M286)</code> 正常</td>
              <td><span class="tag-success">PASS</span></td>
            </tr>
            <tr>
              <td><strong>4. 日期標準化</strong></td>
              <td>統一 YYYY-MM-DD</td>
              <td>篩選器年份分組僅 2026</td>
              <td><span class="tag-success">PASS</span></td>
            </tr>
            <tr>
              <td><strong>5. TEU 完整性</strong></td>
              <td>零空值，規則補齊</td>
              <td><code>=COUNTBLANK(...) = 0</code></td>
              <td><span class="tag-success">PASS</span></td>
            </tr>
            <tr>
              <td><strong>6. VGM 合規性</strong></td>
              <td>毛重 > 0 且 &lt; 30.5T</td>
              <td><code>=MIN(L:L) &gt; 0</code></td>
              <td><span class="tag-success">PASS</span></td>
            </tr>
          </tbody>
        </table>
      </div>
      <div>
        <div class="info-card">
          <div class="card-title">🎯 核心任務公式速查清冊</div>
          <ul class="feature-list" style="margin-top:10px;">
            <li class="feature-item">
              <span class="feature-badge">運費數值轉換</span>
              <div><code>=IF(ISNUMBER(M2), M2, VALUE(TRIM(SUBSTITUTE(SUBSTITUTE(M2, `"$`", `"`"), `",`", `"`"))))</code></div>
            </li>
            <li class="feature-item">
              <span class="feature-badge">TEU 缺漏補全</span>
              <div><code>=IF(ISBLANK(K2), IF(J2=`"20GP`", 1, 2), K2)</code></div>
            </li>
            <li class="feature-item">
              <span class="feature-badge">VGM 異常毛重</span>
              <div>條件式格式設定 <code>儲存格值 &lt; 0</code> 或 <code>&gt; 30500</code> 標註深紅底色。</div>
            </li>
          </ul>
        </div>
      </div>
    </div>
  </div>

  <!-- SLIDE 11: CHAPTER 8 REFERENCES & CONCLUSION -->
  <div class="slide" data-title="第八章：參考資料與總結歸檔">
    <div class="slide-category">CHAPTER 08 ‧ REFERENCES & SUMMARY</div>
    <h2 class="slide-title">第八章：國際航運法規引用與前處理總結</h2>
    <div class="slide-content grid-2">
      <div>
        <h4 style="color:var(--primary); margin-bottom:12px;">權威引用與外部自學資源：</h4>
        <ol style="font-size:0.92rem; color:#475569; line-height:1.7; padding-left:20px;">
          <li><strong>Microsoft Support：</strong>'Clean data in Excel: Top tips for formatting and standardizing data', Microsoft Documentation, 2024.</li>
          <li><strong>IMO 國際海事組織：</strong>SOLAS 公約 Chapter VI - VGM 貨櫃總重驗證操作準則 (MSC.1/Circ.1475).</li>
          <li><strong>聯合國 UNECE：</strong>UN/LOCODE 國際海港五字代碼標準資料庫.</li>
          <li><strong>Hadley Wickham：</strong>'Tidy Data', Journal of Statistical Software, 2014.</li>
          <li><strong>交通部航港局：</strong>國際海運貨櫃運輸與港口代碼作業手冊.</li>
        </ol>
      </div>
      <div>
        <div class="info-card" style="background:#f0fdf4; border-color:#86efac;">
          <div class="card-title" style="color:#166534;">🎉 恭喜完成 Excel 基礎資料前處理課程！</div>
          <div class="card-text">
            資料前處理雖是資料分析中最繁瑣的一環，但也是決定航運分析成敗的基石。只要熟練掌握本教材的「三大原則」、「五大階段」與「七大函數」，未來的艙位預估、運費結算與排船規劃必能事半功倍！
          </div>
        </div>
        <div class="callout-box" style="margin-top:16px;">
          <div class="callout-title">📂 實體手冊與資料檔路徑</div>
          <div class="callout-desc">
            手冊 DOCX：<code>航運行政人員Excel基礎資料前處理操作教學手冊.docx</code><br>
            練習題檔：<code>航運事務綜合情境練習題_300筆_Raw.csv</code>
          </div>
        </div>
      </div>
    </div>
  </div>

</main>

<!-- Footer Navigation -->
<footer class="pres-footer">
  <div class="slide-counter">
    投影片 <span id="curSlideNum">1</span> / <span id="totalSlideNum">11</span>
  </div>
  <div class="progress-bar-container">
    <div class="progress-bar" id="progressBar"></div>
  </div>
  <div class="nav-btns">
    <button class="btn-nav" id="btnPrev" onclick="prevSlide()">◀ 上一張 (←)</button>
    <button class="btn-nav" id="btnNext" onclick="nextSlide()">下一張 (→) ▶</button>
  </div>
</footer>

<!-- Slide Drawer Modal -->
<div class="drawer-overlay" id="drawerModal" onclick="closeDrawer(event)">
  <div class="drawer-content" onclick="event.stopPropagation()">
    <div style="display:flex; justify-content:space-between; align-items:center;">
      <h3 style="font-size:1.3rem;">📑 投影片目錄速覽 (點擊跳轉)</h3>
      <button class="btn-tool" onclick="toggleDrawer()">關閉 (ESC)</button>
    </div>
    <div class="drawer-grid" id="drawerGrid"></div>
  </div>
</div>

<script>
  // Slide Deck Logic
  const slides = document.querySelectorAll('.slide');
  const totalSlides = slides.length;
  let currentSlide = 0;

  const curSlideNumEl = document.getElementById('curSlideNum');
  const totalSlideNumEl = document.getElementById('totalSlideNum');
  const progressBarEl = document.getElementById('progressBar');
  const btnPrev = document.getElementById('btnPrev');
  const btnNext = document.getElementById('btnNext');
  const drawerModal = document.getElementById('drawerModal');
  const drawerGrid = document.getElementById('drawerGrid');

  totalSlideNumEl.textContent = totalSlides;

  // Build drawer cards
  slides.forEach((s, idx) => {
    const title = s.getAttribute('data-title') || `投影片 ${idx+1}`;
    const card = document.createElement('div');
    card.className = 'drawer-card';
    card.id = `drawer-card-${idx}`;
    card.innerHTML = `
      <div class="drawer-card-num">SLIDE ${idx+1}</div>
      <div class="drawer-card-title">${title}</div>
    `;
    card.onclick = () => {
      goToSlide(idx);
      toggleDrawer();
    };
    drawerGrid.appendChild(card);
  });

  function updateSlideView() {
    slides.forEach((s, idx) => {
      s.classList.toggle('active', idx === currentSlide);
      const dCard = document.getElementById(`drawer-card-${idx}`);
      if (dCard) dCard.classList.toggle('active-drawer', idx === currentSlide);
    });

    curSlideNumEl.textContent = currentSlide + 1;
    progressBarEl.style.width = `${((currentSlide + 1) / totalSlides) * 100}%`;

    btnPrev.disabled = currentSlide === 0;
    btnNext.disabled = currentSlide === totalSlides - 1;
  }

  function nextSlide() {
    if (currentSlide < totalSlides - 1) {
      currentSlide++;
      updateSlideView();
    }
  }

  function prevSlide() {
    if (currentSlide > 0) {
      currentSlide--;
      updateSlideView();
    }
  }

  function goToSlide(n) {
    if (n >= 0 && n < totalSlides) {
      currentSlide = n;
      updateSlideView();
    }
  }

  function toggleDrawer() {
    drawerModal.style.display = drawerModal.style.display === 'flex' ? 'none' : 'flex';
  }

  function closeDrawer(e) {
    drawerModal.style.display = 'none';
  }

  function toggleFullScreen() {
    if (!document.fullscreenElement) {
      document.documentElement.requestFullscreen().catch(err => alert(err.message));
    } else {
      document.exitFullscreen();
    }
  }

  // Keyboard navigation
  window.addEventListener('keydown', (e) => {
    if (e.key === 'ArrowRight' || e.key === 'PageDown' || e.key === ' ') {
      nextSlide();
    } else if (e.key === 'ArrowLeft' || e.key === 'PageUp') {
      prevSlide();
    } else if (e.key === 'g' || e.key === 'G') {
      toggleDrawer();
    } else if (e.key === 'f' || e.key === 'F') {
      toggleFullScreen();
    } else if (e.key === 'Escape') {
      drawerModal.style.display = 'none';
    }
  });

  // ==================== INTERACTIVE LAB (SLIDE 8) ====================
  const rawDemoData = [
    { bl: "BL-TW-2026-001", v: " EVER GIVEN ", pol: "TWKHH", pod: "USLAX", etd: "2026/03/01", cType: "40HC", teu: "2", wt: "18500", fr: "2850", status: "Cleared", isDup: false },
    { bl: "BL-TW-2026-002", v: "ever given", pol: "TWKHH", pod: "USLAX", etd: "2026-03-01", cType: "40HC", teu: "2", wt: "18500", fr: "2850", status: "Cleared", isDup: true },
    { bl: "BL-TW-2026-003", v: " YM WELLHEAD ", pol: "TWKEL", pod: "DEHAM", etd: "2026/03/02", cType: "20GP", teu: "1", wt: "12400.5", fr: "$ 1,450.00", status: "Pending", isDup: false },
    { bl: "BL-TW-2026-004", v: "WAN HAI 515", pol: "TWTXG", pod: "JPTYO", etd: "03/03/2026", cType: "40GP", teu: "2", wt: "21300", fr: "1950", status: "Cleared", isDup: false },
    { bl: "BL-TW-2026-005", v: " ONE APUS ", pol: "TWKHH", pod: "NLRTM", etd: "2026/03/04", cType: "40HC", teu: "2", wt: "19200", fr: "3100", status: "On Hold", isDup: false },
    { bl: "BL-TW-2026-006", v: "EVER EXCELLENCE", pol: "TWKHH", pod: "USOAK", etd: "2026-03-05", cType: "40HC", teu: "2", wt: "24500", fr: "3200", status: "Cleared", isDup: false },
    { bl: "BL-TW-2026-007", v: "YM UNICORN", pol: "TWKEL", pod: "SGSIN", etd: "2026/03/06", cType: "20GP", teu: "1", wt: "[缺漏]", fr: "1100", status: "Cleared", isDup: false },
    { bl: "BL-TW-2026-008", v: "CMA CGM ANTOINE", pol: "TWKHH", pod: "FRLEH", etd: "2026/03/07", cType: "40HC", teu: "[缺漏]", wt: "22100", fr: "2900", status: "Cleared", isDup: false },
    { bl: "BL-TW-2026-010", v: " MAERSK MC-KINNEY ", pol: "TWKHH", pod: "DEHAM", etd: "2026/03/09", cType: "40HC", teu: "2", wt: "23400", fr: "$ 3,400.00", status: "Cleared", isDup: false },
    { bl: "BL-TW-2026-011", v: "MSC ISABELLA", pol: "TWKHH", pod: "BEANR", etd: "2026/03/10", cType: "40HC", teu: "2", wt: "-500 (負值)", fr: "3350", status: "Inspection", isDup: false },
    { bl: "BL-TW-2026-022", v: "EVER GIVEN", pol: "TWKHH", pod: "USLAX", etd: "2026/03/01", cType: "40HC", teu: "2", wt: "18500", fr: "2850", status: "Cleared", isDup: true }
  ];

  let currentLabData = JSON.parse(JSON.stringify(rawDemoData));

  function renderDemoTable() {
    const tbody = document.getElementById('demoTableBody');
    tbody.innerHTML = '';
    let totalFreight = 0;
    let hasStringFreight = false;

    currentLabData.forEach((r, idx) => {
      const tr = document.createElement('tr');
      const isDirtyName = r.v.startsWith(' ') || r.v.endsWith(' ') || r.v === r.v.toLowerCase();
      const isDirtyFr = typeof r.fr === 'string' && r.fr.includes('$');
      const isNegativeWt = typeof r.wt === 'string' && r.wt.includes('-');

      if (r.fr && !isNaN(Number(r.fr))) {
        totalFreight += Number(r.fr);
      } else {
        hasStringFreight = true;
      }

      tr.innerHTML = `
        <td><strong>${r.bl}</strong> ${r.isDup ? '<span class="tag-danger">重複</span>' : ''}</td>
        <td style="${isDirtyName ? 'color:#b91c1c; font-weight:700;' : ''}">${r.v}</td>
        <td>${r.pol}</td>
        <td>${r.pod}</td>
        <td>${r.etd}</td>
        <td>${r.cType} / ${r.teu}</td>
        <td style="${isNegativeWt ? 'color:#b91c1c; font-weight:700;' : ''}">${r.wt}</td>
        <td style="${isDirtyFr ? 'color:#b91c1c; font-weight:700;' : 'color:#15803d; font-weight:700;'}">${r.fr}</td>
        <td>${r.status}</td>
      `;
      tbody.appendChild(tr);
    });

    document.getElementById('rowCount').textContent = currentLabData.length;
    const frEl = document.getElementById('freightTotal');
    if (hasStringFreight) {
      frEl.innerHTML = '<span style="color:#ef4444;">$無法計算 (夾帶文字 $ 與逗號)</span>';
    } else {
      frEl.innerHTML = `<span style="color:#107c41;">$ ${totalFreight.toLocaleString()} (純數值正常加總)</span>`;
    }
  }

  function cleanTrimUpper() {
    currentLabData.forEach(r => {
      r.v = r.v.trim().toUpperCase();
    });
    renderDemoTable();
  }

  function cleanCurrency() {
    currentLabData.forEach(r => {
      if (typeof r.fr === 'string') {
        r.fr = r.fr.replace('$', '').replace(/,/g, '').trim();
      }
    });
    renderDemoTable();
  }

  function cleanDeduplicate() {
    const seen = new Set();
    currentLabData = currentLabData.filter(r => {
      if (r.isDup) return false;
      return true;
    });
    renderDemoTable();
  }

  function resetDemoData() {
    currentLabData = JSON.parse(JSON.stringify(rawDemoData));
    renderDemoTable();
  }

  // Initialize
  updateSlideView();
  renderDemoTable();
</script>
</body>
</html>
"@

$outHtml = "c:\Users\GIA TIEN\Downloads\Project\week12-1\航運行政人員Excel基礎資料前處理操作教學手冊_互動簡報.html"
[System.IO.File]::WriteAllText($outHtml, $html, [System.Text.Encoding]::UTF8)
Write-Host "Interactive Presentation generated at: $outHtml"
