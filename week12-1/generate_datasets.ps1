# generate_datasets.ps1
# Generate Shipping Demo (30 rows) and Practice (300 rows) CSV and Excel-compatible files

$ErrorActionPreference = "Stop"

# 1. 30 rows Shipping Demo dataset (Raw data with deliberate dirty data issues)
# Issues to clean:
# - Extra leading/trailing spaces in names and ports
# - Inconsistent date formats (2026/03/15, 2026-03-15, 15/03/2026, 20260315)
# - Lowercase/Uppercase mixed Vessel Names & Container Numbers (e.g. emcu1234567 vs EMCU1234567)
# - Missing values in TEU, Gross Weight, or Freight
# - Text numbers (with $, USD, commas, or spaces)
# - Duplicate records (same B/L No)
# - Anomalous negative weights or typos

$demoHeader = "BL_NO,Vessel_Name,Voyage,Port_Of_Loading,Port_Of_Discharge,ETD,Container_No,Container_Type,TEU,Gross_Weight_KG,Freight_USD,Cargo_Status"

$demoRows = @(
    "BL-TW-2026-001, EVER GIVEN , 0421-012W , TWKHH , USLAX , 2026/03/01 , EMCU1029384 , 40HC , 2 , 18500 , 2850 , Cleared ",
    "BL-TW-2026-002,ever given,0421-012W,TWKHH,USLAX,2026-03-01,EMCU1029384,40HC,2,18500,2850,Cleared", # Duplicate BL/Container
    "BL-TW-2026-003, YM WELLHEAD , 108E , TWKEL , DEHAM , 2026/03/02 , YMLU2938471 , 20GP , 1 , 12400.5 , `$ 1,450.00 , Pending",
    "BL-TW-2026-004,WAN HAI 515,W082,TWTXG,JPTYO,03/03/2026,WHLU9876543,40GP,2,21300,1950,Cleared",
    "BL-TW-2026-005, ONE APUS , 0034E , TWKHH , NLRTM , 2026/03/04 , ONEU5647382 , 40HC , 2 , 19200 , 3100 , On Hold ",
    "BL-TW-2026-006,EVER EXCELLENCE,0155-088E,TWKHH,USOAK,2026-03-05,EISU8877665,40HC,2,24500,3200,Cleared",
    "BL-TW-2026-007,YM UNICORN,056W,TWKEL,SGSIN,2026/03/06,YMLU3344556,20GP,1,,1100,Cleared", # Missing Weight
    "BL-TW-2026-008,CMA CGM ANTOINE,2341S,TWKHH,FRLEH,2026/03/07,CMAU4561237,40HC,,22100,2900,Cleared", # Missing TEU
    "BL-TW-2026-009,WAN HAI 328,S019,TWTXG,VNSGN,2026-03-08,WHLU1122334,20GP,1,9800,850,Cleared",
    "BL-TW-2026-010, MAERSK MC-KINNEY , 2102E , TWKHH , DEHAM , 2026/03/09 , MSKU8899001 , 40HC , 2 , 23400 , `$ 3,400.00 , Cleared",
    "BL-TW-2026-011,MSC ISABELLA,2601W,TWKHH,BEANR,2026/03/10,MEDU7766554,40HC,2,-500,3350,Under Inspection", # Negative Weight
    "BL-TW-2026-012,EVER GOLDEN,0201-045W,TWKEL,USLGB,2026-03-11,EMCU5566778,40GP,2,17600,2700,Cleared",
    "BL-TW-2026-013,YM WINDOW,099E,TWKHH,USNYC,2026/03/12,YMLU9988776,40HC,2,20500,4100,Cleared",
    "BL-TW-2026-014,OOCL HONG KONG,022W,TWKEL,GBFXT,13/03/2026,OOLU3322119,40HC,2,19800,3150,Cleared",
    "BL-TW-2026-015,WAN HAI 271,N112,TWTXG,THBKK,2026-03-14,WHLU5544332,20GP,1,11200,950,Cleared",
    "BL-TW-2026-016,COSCO SHIPPING UNIVERSE,031E,TWKHH,CNSHA,2026/03/15,CSNU4455667,20GP,1,14200,,Cleared", # Missing Freight
    "BL-TW-2026-017, ONE TRUST , 0012W , TWKEL , USLAX , 2026/03/16 , ONEU9900112 , 40HC , 2 , 18900 , 2900 , Cleared ",
    "BL-TW-2026-018,HMM ROTTERDAM,004E,TWKHH,NLRTM,2026-03-17,HMMU6677889,40HC,2,25100,3250,Cleared",
    "BL-TW-2026-019,EVER GLOBE,0188-067W,TWKHH,USOAK,2026/03/18,EMCU3322441,40HC,2,16900,2800,Cleared",
    "BL-TW-2026-020,YM CENTURY,142W,TWKEL,DEHAM,2026-03-19,YMLU1100223,20GP,1,10500,1500,Pending",
    "BL-TW-2026-021,WAN HAI 613,W033,TWTXG,MYPKG,2026/03/20,WHLU7788990,40GP,2,18300,1350,Cleared",
    "BL-TW-2026-022,EVER GIVEN,0421-012W,TWKHH,USLAX,2026/03/01,EMCU1029384,40HC,2,18500,2850,Cleared", # Identical Duplicate
    "BL-TW-2026-023,CMA CGM JACQUES SAADE,2401E,TWKHH,FRLEH,2026-03-21,CMAU9911223,40HC,2,26000,3400,Cleared",
    "BL-TW-2026-024, MAERSK MADRID , 2110W , TWKEL , ESBCN , 2026/03/22 , MSKU4433221 , 20GP , 1 , 13100 , 1650 , Cleared",
    "BL-TW-2026-025,ONE INFINITY,0028E,TWKHH,USLGB,2026/03/23,ONEU1122998,40HC,2,21500,3000,Cleared",
    "BL-TW-2026-026,YM WISH,087E,TWKEL,USNYC,2026-03-24,YMLU8877112,40HC,2,22800,4200,On Hold",
    "BL-TW-2026-027,EVER BRAVE,0091-032S,TWTXG,PHMNL,2026/03/25,EMCU4455112,20GP,1,8900,750,Cleared",
    "BL-TW-2026-028,WAN HAI 162,S201,TWKHH,IDJKT,2026-03-26,WHLU6655443,20GP,1,11800,1150,Cleared",
    "BL-TW-2026-029,OOCL GERMANY,019W,TWKEL,DEHAM,2026/03/27,OOLU7788441,40HC,2,20100,3100,Cleared",
    "BL-TW-2026-030,MSC GULSUN,2605E,TWKHH,ITGOA,2026/03/28,MEDU2211993,40HC,2,23800,3300,Cleared"
)

$demoPath = "c:\Users\GIA TIEN\Downloads\Project\week12-1\航運事務示範資料_30筆_Raw.csv"
$demoContent = @($demoHeader) + $demoRows
$demoContent | Out-File -FilePath $demoPath -Encoding utf8
Write-Host "Demo dataset created: $demoPath (Count: $($demoRows.Count))"

# 2. 300 rows Practice dataset (Rich multi-scenario shipping data)
# Types of scenarios:
# - Scenario 1: Transpacific Eastbound / Westbound (US West/East Coast)
# - Scenario 2: Asia-Europe / Mediterranean (NLRTM, DEHAM, BEANR, FRLEH, ITGOA)
# - Scenario 3: Intra-Asia Liner Service (JPTYO, CNSHA, SGSIN, MYPKG, THBKK, VNSGN, PHMNL, IDJKT)
# - Deliberate dirty data types inserted across records:
#   * Mixed case port codes (twkhh, TWkel, deHam)
#   * Spaces around vessel names & BL numbers
#   * Different date styles
#   * Missing TEU or Weight
#   * Negative or zero values
#   * Text numbers formatted as currency
#   * Duplicate records (~10-15 duplicate entries)

$carriers = @("EVERGREEN", "YANG MING", "WAN HAI", "MAERSK", "ONE", "CMA CGM", "COSCO", "MSC", "OOCL", "HMM")
$vessels = @(
    @{ Carrier="EVERGREEN"; Prefix="EMCU"; Names=@("EVER GIVEN", "EVER GOLDEN", "EVER GLOBE", "EVER BRAVE", "EVER EXCELLENCE", "EVER APEX") },
    @{ Carrier="YANG MING"; Prefix="YMLU"; Names=@("YM WELLHEAD", "YM UNICORN", "YM WINDOW", "YM CENTURY", "YM WISH", "YM ENLIGHTENMENT") },
    @{ Carrier="WAN HAI"; Prefix="WHLU"; Names=@("WAN HAI 515", "WAN HAI 328", "WAN HAI 271", "WAN HAI 613", "WAN HAI 162", "WAN HAI 721") },
    @{ Carrier="MAERSK"; Prefix="MSKU"; Names=@("MAERSK MC-KINNEY", "MAERSK MADRID", "MAERSK MCKINLEY", "MAERSK MANILA", "MAERSK MEMPHIS") },
    @{ Carrier="ONE"; Prefix="ONEU"; Names=@("ONE APUS", "ONE TRUST", "ONE INFINITY", "ONE COLUMBA", "ONE HARMONY", "ONE INNOVATION") },
    @{ Carrier="CMA CGM"; Prefix="CMAU"; Names=@("CMA CGM JACQUES SAADE", "CMA CGM ANTOINE", "CMA CGM JEAN GABRIEL", "CMA CGM CONCORDE") },
    @{ Carrier="COSCO"; Prefix="CSNU"; Names=@("COSCO SHIPPING UNIVERSE", "COSCO SHIPPING SOLAR", "COSCO SHIPPING PEKING", "COSCO GALAXY") },
    @{ Carrier="MSC"; Prefix="MEDU"; Names=@("MSC ISABELLA", "MSC GULSUN", "MSC TESSA", "MSC MICHEL CAPPELLINI", "MSC LORETTO") },
    @{ Carrier="OOCL"; Prefix="OOLU"; Names=@("OOCL HONG KONG", "OOCL GERMANY", "OOCL SCANDINAVIA", "OOCL PIRAEUS", "OOCL FELIXSTOWE") },
    @{ Carrier="HMM"; Prefix="HMMU"; Names=@("HMM ROTTERDAM", "HMM DUBLIN", "HMM OSLO", "HMM COPENHAGEN", "HMM GDANSK") }
)

$polList = @("TWKHH", "TWKEL", "TWTXG")
$podList = @(
    @{ Code="USLAX"; Region="North America West Coast"; BaseRate=2800 },
    @{ Code="USLGB"; Region="North America West Coast"; BaseRate=2750 },
    @{ Code="USOAK"; Region="North America West Coast"; BaseRate=2900 },
    @{ Code="USNYC"; Region="North America East Coast"; BaseRate=4100 },
    @{ Code="NLRTM"; Region="North Europe"; BaseRate=3200 },
    @{ Code="DEHAM"; Region="North Europe"; BaseRate=3150 },
    @{ Code="BEANR"; Region="North Europe"; BaseRate=3100 },
    @{ Code="GBFXT"; Region="North Europe"; BaseRate=3250 },
    @{ Code="FRLEH"; Region="Mediterranean / Europe"; BaseRate=3000 },
    @{ Code="ITGOA"; Region="Mediterranean"; BaseRate=3300 },
    @{ Code="ESBCN"; Region="Mediterranean"; BaseRate=3200 },
    @{ Code="JPTYO"; Region="Intra-Asia"; BaseRate=950 },
    @{ Code="CNSHA"; Region="Intra-Asia"; BaseRate=650 },
    @{ Code="SGSIN"; Region="Intra-Asia"; BaseRate=1100 },
    @{ Code="MYPKG"; Region="Intra-Asia"; BaseRate=1200 },
    @{ Code="THBKK"; Region="Intra-Asia"; BaseRate=1050 },
    @{ Code="VNSGN"; Region="Intra-Asia"; BaseRate=850 },
    @{ Code="PHMNL"; Region="Intra-Asia"; BaseRate=800 },
    @{ Code="IDJKT"; Region="Intra-Asia"; BaseRate=1250 }
)

$statuses = @("Cleared", "Cleared", "Cleared", "Pending", "On Hold", "Under Inspection", "Customs Hold")
$cTypes = @(
    @{ Type="20GP"; Teu=1; MinWt=6000; MaxWt=16000; RateMult=0.55 },
    @{ Type="40GP"; Teu=2; MinWt=12000; MaxWt=24000; RateMult=0.9 },
    @{ Type="40HC"; Teu=2; MinWt=15000; MaxWt=26500; RateMult=1.0 },
    @{ Type="45HC"; Teu=2.25; MinWt=16000; MaxWt=27500; RateMult=1.15 }
)

$practiceHeader = "Record_ID,BL_NO,Carrier,Vessel_Name,Voyage,POL,POD,ETD,Container_No,Container_Type,TEU,Gross_Weight_KG,Freight_USD,Payment_Term,Cargo_Status"
$practiceRows = New-Object System.Collections.Generic.List[string]

# Set deterministic seed
$rand = New-Object System.Random(42)

for ($i = 1; $i -le 285; $i++) {
    $recId = "REC-{0:D4}" -f $i
    $blNum = "BL-2026-{0:D5}" -f ($rand.Next(10000, 99999))
    
    $vInfo = $vessels[$rand.Next(0, $vessels.Count)]
    $cName = $vInfo.Carrier
    $vName = $vInfo.Names[$rand.Next(0, $vInfo.Names.Count)]
    $voy = "{0:D4}-{1:D3}{2}" -f $rand.Next(10, 99), $rand.Next(1, 99), ("E","W","S","N")[$rand.Next(0, 4)]
    
    $pol = $polList[$rand.Next(0, $polList.Count)]
    $podInfo = $podList[$rand.Next(0, $podList.Count)]
    $pod = $podInfo.Code
    
    # Date generation
    $day = $rand.Next(1, 31)
    $month = $rand.Next(1, 5)
    $dateStyles = @(
        "2026/{0:D2}/{1:D2}" -f $month, $day,
        "2026-{0:D2}-{1:D2}" -f $month, $day,
        "{0:D2}/{1:D2}/2026" -f $day, $month,
        "2026.{0:D2}.{1:D2}" -f $month, $day
    )
    $etd = $dateStyles[$rand.Next(0, $dateStyles.Count)]
    
    $cTypeInfo = $cTypes[$rand.Next(0, $cTypes.Count)]
    $cType = $cTypeInfo.Type
    $teu = $cTypeInfo.Teu
    $cNo = "{0}{1:D7}" -f $vInfo.Prefix, $rand.Next(1000000, 9999999)
    $wt = [math]::Round($rand.Next($cTypeInfo.MinWt, $cTypeInfo.MaxWt) + ($rand.NextDouble() * 50), 1)
    $freightVal = [math]::Round($podInfo.BaseRate * $cTypeInfo.RateMult + $rand.Next(-100, 250), 0)
    $payTerm = ("Prepaid", "Collect")[$rand.Next(0, 2)]
    $status = $statuses[$rand.Next(0, $statuses.Count)]
    
    # Deliberately inject dirty data patterns (approx 15% rate)
    $dice = $rand.Next(1, 100)
    if ($dice -le 3) {
        # Extra spaces
        $vName = "  " + $vName + " "
        $pol = " " + $pol + " "
    } elseif ($dice -le 6) {
        # Lowercase port
        $pod = $pod.ToLower()
    } elseif ($dice -le 8) {
        # Missing weight
        $wt = ""
    } elseif ($dice -le 10) {
        # Text currency
        $freightStr = "`$ " + ("{0:N2}" -f $freightVal)
    } elseif ($dice -le 12) {
        # Missing TEU
        $teu = ""
    } elseif ($dice -le 14) {
        # Lowercase container no
        $cNo = $cNo.ToLower()
    } elseif ($dice -le 15) {
        # Negative weight typo
        $wt = -$wt
    }
    
    if (-not $freightStr) { $freightStr = "$freightVal" }
    
    $row = "$recId,$blNum,$cName,$vName,$voy,$pol,$pod,$etd,$cNo,$cType,$teu,$wt,$freightStr,$payTerm,$status"
    $practiceRows.Add($row)
}

# Add 15 duplicated rows to reach 300
for ($d = 0; $d -lt 15; $d++) {
    $idxToDup = $rand.Next(0, 150)
    $dupRow = $practiceRows[$idxToDup]
    # Keep same BL and content, just append
    $practiceRows.Add($dupRow)
}

$practicePath = "c:\Users\GIA TIEN\Downloads\Project\week12-1\航運事務綜合情境練習題_300筆_Raw.csv"
$practiceContent = @($practiceHeader) + $practiceRows
$practiceContent | Out-File -FilePath $practicePath -Encoding utf8
Write-Host "Practice dataset created: $practicePath (Count: $($practiceRows.Count))"
