<#
.SYNOPSIS
  Extracts Active Electrical Item Codes (13xxx) from KSP Binh Duong ERP Excel (.xlsx)
  and generates:
    1) shared/data/Items_Electrical.csv      (Tab 1 for Google Sheets - includes unit_cost_vnd)
    2) shared/data/Panel_Spec_Mapping.csv    (Tab 2 Template for Google Sheets - pre-matched)
    3) shared/data/default_item_catalog.js   (Offline fallback for web apps - excludes unit_cost_vnd)
#>
param(
    [string]$InputXlsx = "D:\KSP Vietnam\AI (Antigravity)\Item Code\Item code (KSP BINH DUONG)\Item code (KSP BINH DUONG).xlsx",
    [string]$OutputDir = (Join-Path (Split-Path $PSScriptRoot -Parent) "data")
)

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.IO.Compression.FileSystem

if (-not (Test-Path $InputXlsx)) {
    throw "Input Excel file not found: $InputXlsx"
}
if (-not (Test-Path $OutputDir)) {
    New-Item -ItemType Directory -Path $OutputDir -Force | Out-Null
}

function Escape-Csv([object]$v) {
    $s = if ($null -eq $v) { "" } else { [string]$v }
    $s = $s -replace "`r`n", " " -replace "`r", " " -replace "`n", " "
    if ($s.Contains('"') -or $s.Contains(',') -or $s.Contains("`t")) {
        return '"' + ($s -replace '"', '""') + '"'
    }
    return $s
}

function Detect-Brand([string]$desc) {
    if (-not $desc) { return "" }
    $d = $desc.ToUpperInvariant()
    if ($d -match 'SCHNEIDER|GV2|LC1D|LC1-D|IK60|CVS\d|RXM2|REXL') { return "Schneider" }
    if ($d -match 'MITSUBISHI|MITSHUBISHI|BH-D6|NF-CV|MMP-T|S-T10|S-T65|TH-T18|FR-D7') { return "Mitsubishi" }
    if ($d -match '\bLS\b|LS-VINA|MMS-32|GMC-|MC-9|MC 12|MC-12|MC-18|MC- 32|MC- 50|MT-32|LA63|ABE\d|METASOL|SUSOL') { return "LS" }
    if ($d -match 'CHINT|NXB-|NM1|NS2-|NC1-') { return "Chint" }
    if ($d -match 'SELEC|600VPR|900VPR|VPRD2M|SPCT-|MFM384') { return "Selec" }
    if ($d -match 'MEANWELL|MEAN WELL|NDR-|LRS-|MDR-') { return "MeanWell" }
    if ($d -match 'OMRON|LY2N|MY2N|MY4N') { return "Omron" }
    if ($d -match 'HANYOUNG|HYT |CRP-') { return "Hanyoung" }
    if ($d -match 'CADIVI') { return "Cadivi" }
    if ($d -match 'SANGJIN') { return "Sangjin" }
    if ($d -match 'DAPHACO') { return "Daphaco" }
    if ($d -match 'PANASONIC') { return "Panasonic" }
    if ($d -match 'OMEGA') { return "Omega" }
    if ($d -match 'ILEC') { return "ILEC" }
    if ($d -match 'JKN') { return "JKN" }
    if ($d -match 'PHILIP') { return "Philips" }
    if ($d -match 'SINO') { return "Sino" }
    if ($d -match 'LIHAN') { return "Lihan" }
    if ($d -match 'KSP') { return "KSP" }
    return ""
}

Write-Host "Opening Excel archive: $InputXlsx"
$zip = [System.IO.Compression.ZipFile]::OpenRead($InputXlsx)

try {
    # 1. Load Shared Strings
    $ssStream = $zip.GetEntry("xl/sharedStrings.xml").Open()
    $ssReader = New-Object System.IO.StreamReader($ssStream, [System.Text.Encoding]::UTF8)
    [xml]$ssXml = $ssReader.ReadToEnd()
    $ssReader.Close()
    $ss = New-Object System.Collections.Generic.List[string]
    foreach ($si in $ssXml.sst.si) {
        $ss.Add($si.InnerText)
    }
    Write-Host "Loaded $($ss.Count) shared strings."

    # 2. Stream sheet1.xml
    $shStream = $zip.GetEntry("xl/worksheets/sheet1.xml").Open()
    $xr = [System.Xml.XmlReader]::Create($shStream)

    $costCol = "AO"
    $statusCol = "CW"
    $curRow = 0
    $rowData = @{}
    $colRef = ""
    $cellType = ""
    $items = New-Object System.Collections.Generic.List[object]

    while ($xr.Read()) {
        if ($xr.NodeType -eq [System.Xml.XmlNodeType]::Element) {
            if ($xr.LocalName -eq "row") {
                $curRow = [int]$xr.GetAttribute("r")
                $rowData = @{}
            }
            elseif ($xr.LocalName -eq "c") {
                $colRef = $xr.GetAttribute("r") -replace '\d+', ''
                $cellType = $xr.GetAttribute("t")
            }
            elseif ($xr.LocalName -eq "v" -or $xr.LocalName -eq "t") {
                if ($curRow -eq 1 -or $colRef -in @('A','B','D','G','I','V','AI',$costCol,$statusCol)) {
                    $raw = $xr.ReadElementContentAsString()
                    $rowData[$colRef] = if ($cellType -eq "s") { $ss[[int]$raw] } else { $raw }
                }
            }
        }
        elseif ($xr.NodeType -eq [System.Xml.XmlNodeType]::EndElement -and $xr.LocalName -eq "row") {
            if ($curRow -eq 1) {
                foreach ($k in $rowData.Keys) {
                    if ($rowData[$k] -eq "Current Unit Cost") { $costCol = $k }
                    if ($rowData[$k] -eq "Material Status") { $statusCol = $k }
                }
                Write-Host "Header verified: CostCol=$costCol, StatusCol=$statusCol"
            }
            else {
                $code = $rowData['A']
                $st   = $rowData[$statusCol]
                if ($code -and $code.StartsWith("13") -and $st -eq "Active") {
                    $desc = if ($rowData['B']) { $rowData['B'].Trim() } else { "" }
                    $cat  = if ($code.Length -ge 5) { $code.Substring(0,5) } else { $code }
                    $qtyVal = 0
                    if ($rowData['V']) { [double]::TryParse($rowData['V'], [ref]$qtyVal) | Out-Null }
                    $costVal = 0
                    if ($rowData[$costCol]) { [double]::TryParse($rowData[$costCol], [ref]$costVal) | Out-Null }

                    $items.Add([PSCustomObject]@{
                        item_code     = $code.Trim()
                        category_code = $cat
                        description   = $desc
                        brand         = (Detect-Brand $desc)
                        unit          = if ($rowData['D']) { $rowData['D'].Trim() } else { "PCS" }
                        qty_on_hand   = [math]::Round($qtyVal, 2)
                        unit_cost_vnd = [math]::Round($costVal, 2)
                        status        = $st
                        product_code  = if ($rowData['G']) { $rowData['G'].Trim() } else { "" }
                        family_code   = if ($rowData['I']) { $rowData['I'].Trim() } else { "" }
                        erp_alternate = if ($rowData['AI']) { $rowData['AI'].Trim() } else { "" }
                    })
                }
            }
        }
    }
    $xr.Close()
}
finally {
    $zip.Dispose()
}

Write-Host "Extracted $($items.Count) Active 13xxx electrical items."

# 3. Write Items_Electrical.csv (UTF-8 with BOM - INCLUDES unit_cost_vnd)
$itemsCsvPath = Join-Path $OutputDir "Items_Electrical.csv"
$utf8Bom = New-Object System.Text.UTF8Encoding($true)
$sbItems = New-Object System.Text.StringBuilder
[void]$sbItems.AppendLine("item_code,category_code,description,brand,unit,qty_on_hand,unit_cost_vnd,status,product_code,family_code,erp_alternate")
foreach ($it in ($items | Sort-Object item_code)) {
    $line = @(
        (Escape-Csv $it.item_code),
        (Escape-Csv $it.category_code),
        (Escape-Csv $it.description),
        (Escape-Csv $it.brand),
        (Escape-Csv $it.unit),
        (Escape-Csv $it.qty_on_hand),
        (Escape-Csv $it.unit_cost_vnd),
        (Escape-Csv $it.status),
        (Escape-Csv $it.product_code),
        (Escape-Csv $it.family_code),
        (Escape-Csv $it.erp_alternate)
    ) -join ","
    [void]$sbItems.AppendLine($line)
}
[System.IO.File]::WriteAllText($itemsCsvPath, $sbItems.ToString(), $utf8Bom)
Write-Host "Wrote: $itemsCsvPath"

# 4. Helper to auto-find matching codes from extracted Active 13xxx items for Template Tab 2
function Find-Codes([string]$regex, [int]$max = 5) {
    $hits = $items | Where-Object { $_.description -match $regex } | Sort-Object @{Expression={$_.qty_on_hand};Descending=$true}, item_code
    return @($hits | Select-Object -First $max | ForEach-Object { $_.item_code })
}

$specDefs = @(
    # Main Breakers (3P)
    @{ key="MAIN_CB_20A";  grp="BREAKER"; lbl="Main CB 3P 20AT";  src="vn";     rx='(?i)(MCB|CB|LA63).*(20A).*3P|3P.*20A.*LS'; dep=""; note="Auto-matched from BD 13xxx" },
    @{ key="MAIN_CB_25A";  grp="BREAKER"; lbl="Main CB 3P 25AT";  src="vn";     rx='(?i)(MCB|CB|LA63).*(25A).*3P|3P.*25A.*LS'; dep=""; note="Auto-matched from BD 13xxx" },
    @{ key="MAIN_CB_32A";  grp="BREAKER"; lbl="Main CB 3P 32AT";  src="vn";     rx='(?i)(MCB|CB|LA63).*(32A).*3P|3P.*32A.*LS'; dep=""; note="Auto-matched from BD 13xxx" },
    @{ key="MAIN_CB_40A";  grp="BREAKER"; lbl="Main CB 3P 40AT";  src="vn";     rx='(?i)(MCB|CB|LA63).*(40A).*3P|3P.*40A.*LS'; dep=""; note="Auto-matched from BD 13xxx" },
    @{ key="MAIN_CB_50A";  grp="BREAKER"; lbl="Main MCCB 3P 50AT";src="common"; rx='(?i)(MCCB|CB|ABE|NF|CVS).*(50A).*3P|3P.*50A'; dep=""; note="Verify MCCB 50A" },
    @{ key="MAIN_CB_63A";  grp="BREAKER"; lbl="Main MCCB 3P 63AT";src="common"; rx='(?i)(MCCB|CB|MCB).*(63A).*3P|3P.*63A'; dep=""; note="Verify MCCB 63A" },
    @{ key="MAIN_CB_80A";  grp="BREAKER"; lbl="Main MCCB 3P 80AT";src="common"; rx='(?i)(MCCB|CB).*(80A).*3P|3P.*80A'; dep=""; note="Verify MCCB 80A" },
    @{ key="MAIN_CB_100A"; grp="BREAKER"; lbl="Main MCCB 3P 100AT";src="common";rx='(?i)(MCCB|CB|ABE).*(100A).*3P|3P.*100A'; dep=""; note="Verify MCCB 100A" },
    @{ key="MAIN_CB_125A"; grp="BREAKER"; lbl="Main MCCB 3P 125AT";src="common";rx='(?i)(MCCB|CB).*(125A).*3P|3P.*125A'; dep=""; note="Verify MCCB 125A" },
    @{ key="MAIN_CB_160A"; grp="BREAKER"; lbl="Main MCCB 3P 160AT";src="common";rx='(?i)(MCCB|CB).*(160A).*3P|3P.*160A'; dep=""; note="Verify MCCB 160A" },
    @{ key="MAIN_CB_200A"; grp="BREAKER"; lbl="Main MCCB 3P 200AT";src="common";rx='(?i)(MCCB|CB).*(200A).*3P|3P.*200A'; dep=""; note="Verify MCCB 200A" },
    @{ key="MAIN_CB_250A"; grp="BREAKER"; lbl="Main MCCB 3P 250AT";src="common";rx='(?i)(MCCB|CB).*(250A).*3P|3P.*250A'; dep=""; note="Verify MCCB 250A" },

    # Branch MCBs (per 4-fan group)
    @{ key="SUB_MCB_20A";  grp="BREAKER"; lbl="Branch MCB 3P 20AT"; src="master"; rx='(?i)SCHNEIDER.*20A.*3P|SCHNEIDER.*CB 20A 3PHA'; dep=""; note="Schneider 3P 20A" },
    @{ key="SUB_MCB_20A";  grp="BREAKER"; lbl="Branch MCB 3P 20AT"; src="th";     rx='(?i)(MITSUBISHI|BH-D6).*(20A).*3P|(BH-D6).*3P.*20A'; dep=""; note="Mitsubishi BH-D6 3P 20A" },
    @{ key="SUB_MCB_20A";  grp="BREAKER"; lbl="Branch MCB 3P 20AT"; src="vn";     rx='(?i)(LS|LA63).*(20A).*3P|3P.*20A.*LS|20A.*3PHA.*LS'; dep=""; note="LS 3P 20A" },
    @{ key="SUB_MCB_25A";  grp="BREAKER"; lbl="Branch MCB 3P 25AT"; src="common"; rx='(?i)(MCB|CB).*(25A).*3P|3P.*25A|25A.*3PHA'; dep=""; note="Branch 3P 25A (AC/Hybrid)" },

    # Control Breaker 2P 6A
    @{ key="CTRL_MCB_2P_6A"; grp="BREAKER"; lbl="Control MCB 2P 6AT"; src="vn";     rx='(?i)LA63N 6A 2P|MCB.*6A.*2P.*LS'; dep=""; note="LS 2P 6A" },
    @{ key="CTRL_MCB_2P_6A"; grp="BREAKER"; lbl="Control MCB 2P 6AT"; src="th";     rx='(?i)(BH-D6|MITSUBISHI).*(6A).*(2P|1P)'; dep=""; note="Mitsubishi 6A" },
    @{ key="CTRL_MCB_2P_6A"; grp="BREAKER"; lbl="Control MCB 2P 6AT"; src="master"; rx='(?i)SCHNEIDER.*6A.*(2P|3PHA)'; dep=""; note="Schneider 6A" },

    # Motor Protection (MPCB or Overload Relay equivalent in BD warehouse)
    @{ key="MPCB_EC"; grp="CONTROL"; lbl="EC Motor Protection (2.5-4.0A)"; src="vn";     rx='(?i)(MMS-32|MT-32).*(2\.5-4|4A)'; dep="LS_STARTER"; note="Includes LS MT-32 equivalent in BD stock" },
    @{ key="MPCB_EC"; grp="CONTROL"; lbl="EC Motor Protection (2.5-4.0A)"; src="th";     rx='(?i)(MMP-T32|TH-T18).*(2\.8|3\.6|4A)'; dep="MIT_STARTER"; note="Includes Mitsubishi TH-T18 equivalent" },
    @{ key="MPCB_EC"; grp="CONTROL"; lbl="EC Motor Protection (2.5-4.0A)"; src="master"; rx='(?i)(GV2-ME08|LRD08|SCHNEIDER.*2\.5-4)'; dep="SCH_STARTER"; note="Add Schneider GV2-ME08 if created in ERP" },
    @{ key="MPCB_AC"; grp="CONTROL"; lbl="AC Motor Protection (4.0-6.3A)"; src="vn";     rx='(?i)(MMS-32|MT-32).*(4-6|5-8|6\.3A)'; dep="LS_STARTER"; note="Includes LS MT-32 equivalent" },
    @{ key="MPCB_AC"; grp="CONTROL"; lbl="AC Motor Protection (4.0-6.3A)"; src="th";     rx='(?i)(MMP-T32|TH-T18).*(4-6|5A|6\.3A)'; dep="MIT_STARTER"; note="Includes Mitsubishi TH-T18 equivalent" },
    @{ key="MPCB_AC"; grp="CONTROL"; lbl="AC Motor Protection (4.0-6.3A)"; src="master"; rx='(?i)(GV2-ME10|LRD10|SCHNEIDER.*4-6)'; dep="SCH_STARTER"; note="Add Schneider GV2-ME10 if created in ERP" },

    # Contactors
    @{ key="CONT_220V"; grp="CONTROL"; lbl="Contactor 9A 220VAC"; src="master"; rx='(?i)LC1D09M7|LC1-D09'; dep="SCH_STARTER"; note="Schneider LC1D09M7" },
    @{ key="CONT_220V"; grp="CONTROL"; lbl="Contactor 9A 220VAC"; src="th";     rx='(?i)S-T10|KHỞI ĐỘNG TỪ 9A.*MITSUBISHI'; dep="MIT_STARTER"; note="Mitsubishi S-T10 9A" },
    @{ key="CONT_220V"; grp="CONTROL"; lbl="Contactor 9A 220VAC"; src="vn";     rx='(?i)KHỞI ĐỘNG TỪ 9A.*LS|MC-9|MC 12.*LS'; dep="LS_STARTER"; note="LS MC-9b / MC-12b" },
    @{ key="CONT_24V";  grp="CONTROL"; lbl="Contactor 9A 24VDC";  src="common"; rx='(?i)(LC1D09BD|S-T10.*24V|GMC-9|KHỞI ĐỘNG TỪ.*9A.*24V)'; dep=""; note="Verify 24VDC coil code in ERP" },

    # Metering & Protection
    @{ key="PPR_SELEC"; grp="METERING"; lbl="Phase Protection Relay (Selec)"; src="common"; rx='(?i)SELEC.*(900VPR|600VPR|VPRD2M)'; dep=""; note="BD stocks 600VPR & VPRD2M-BL as equivalents" },
    @{ key="PPR_WIP";   grp="METERING"; lbl="Phase Protection Relay (WIP/JKN)"; src="common"; rx='(?i)W-OP4|BÁO MẤT PHA|JVM-2'; dep=""; note="Includes JKN JVM-2 equivalent" },
    @{ key="PM_METER";  grp="METERING"; lbl="Digital Power Meter (PM1)"; src="common"; rx='(?i)PM2120|ME96|MFM384|DTSU666|ĐỒNG HỒ ĐO.*ĐA NĂNG|CÔNG TƠ ĐIỆN'; dep=""; note="Verify PM1 model" },
    @{ key="CT_50_5";   grp="METERING"; lbl="CT 50/5A (or 75/5A eq)"; src="common"; rx='(?i)BIẾN DÒNG.*(50/5|75/5)'; dep=""; note="Includes 75/5A if 50/5A unavailable" },
    @{ key="CT_100_5";  grp="METERING"; lbl="CT 100/5A"; src="common"; rx='(?i)BIẾN DÒNG.*100/5'; dep=""; note="Selec SPCT / Omega / ILEC 100/5A" },
    @{ key="CT_150_5";  grp="METERING"; lbl="CT 150/5A"; src="common"; rx='(?i)BIẾN DÒNG.*150/5'; dep=""; note="CT 150/5A" },
    @{ key="CT_250_5";  grp="METERING"; lbl="CT 250/5A (or 200/5A eq)"; src="common"; rx='(?i)BIẾN DÒNG.*(250/5|200/5)'; dep=""; note="CT 200-250/5A" },

    # Control Aux, 24VDC, 0-10V, Lamps, Relays, Terminals, Cabinets
    @{ key="SPS_24V";      grp="CONTROL";  lbl="24VDC Power Supply (SPS1)"; src="common"; rx='(?i)MEANWELL.*24|NDR-120-24|NDR-240-24|NGUỒN 24V'; dep=""; note="BD has MeanWell NDR-240-24" },
    @{ key="ISO_0_10V";    grp="CONTROL";  lbl="0-10V Signal Isolator (ISO)"; src="common"; rx='(?i)(ISOLATOR|MÔ ĐUN.*0-10V|CÁCH LY TÍN HIỆU)'; dep=""; note="Verify 4-Ch 0-10V Isolator" },
    @{ key="CTRL_RELAY";   grp="CONTROL";  lbl="Control Relay + Socket (RY)"; src="common"; rx='(?i)RELAY KIẾNG|ROLE KIẾNG|RXM2|LY2N|MY2N'; dep=""; note="Omron LY2N / Schneider RXM2" },
    @{ key="PILOT_LAMP";   grp="METERING"; lbl="Pilot Lamp 22mm (HLR)"; src="common"; rx='(?i)ĐÈN BÁO.*(220V|24V|XANH|ĐỎ|VÀNG)'; dep=""; note="Pilot Lamps 22mm" },
    @{ key="SELECTOR_M0A"; grp="CONTROL";  lbl="Selector Switch M-0-A (SAR)"; src="common"; rx='(?i)CÔNG TẮC XOAY|SELECTOR|3 VỊ TRÍ'; dep=""; note="3-Pos Selector M-0-A" },
    @{ key="FUSE_CTRL";    grp="METERING"; lbl="Control Fuse 6A + Base (FUR)"; src="common"; rx='(?i)CẦU CHÌ|FUSE'; dep=""; note="Control Fuse + Holder" },
    @{ key="TERMINAL_XR";  grp="CONTROL";  lbl="Terminal Block (XR1-XR4)"; src="common"; rx='(?i)DOMINO|HYT |CẦU ĐẤU'; dep=""; note="Hanyoung Domino Terminal" },
    @{ key="BUSBAR_CU";    grp="CONTROL";  lbl="Copper Busbar (N-BAR / PE-BAR)"; src="common"; rx='(?i)THANH ĐỒNG'; dep=""; note="Neutral / Earth Copper Bar" },
    @{ key="WIREDUCT";     grp="METERING"; lbl="Wireduct Slotted 40x60"; src="common"; rx='(?i)MÁNG NHỰA|MÁNG ĐIỆN.*40|WIREDUCT'; dep=""; note="Slotted PVC Wireduct" },
    @{ key="EXHAUST_FAN";  grp="CONTROL";  lbl="Cabinet Exhaust Fan 4in + TS1"; src="common"; rx='(?i)QUẠT TỦ ĐIỆN|QUẠT HÚT.*TỦ|THERMOSTAT'; dep=""; note="Cabinet Cooling Fan + Thermostat" },

    # Cabinets
    @{ key="CAB_570x690x250";   grp="METERING"; lbl="Cabinet 570x690x250 IP55";   src="common"; rx='(?i)VỎ TỦ.*(500X600|570X690|600X700)'; dep=""; note="Closest BD cabinet sizes" },
    @{ key="CAB_800x1200x250";  grp="METERING"; lbl="Cabinet 800x1200x250 IP55";  src="common"; rx='(?i)VỎ TỦ.*(600X800|700X1000|800X1200|900X1000)'; dep=""; note="Closest BD cabinet sizes" },
    @{ key="CAB_800x1500x400";  grp="METERING"; lbl="Cabinet 800x1500x400 IP55";  src="common"; rx='(?i)VỎ TỦ.*(800X1500|800X1400|900X1000)'; dep=""; note="Verify exact enclosure code" },
    @{ key="CAB_1000x1800x450"; grp="METERING"; lbl="Cabinet 1000x1800x450 IP55"; src="common"; rx='(?i)VỎ TỦ.*(1000X1800|1000X1600)'; dep=""; note="Verify exact enclosure code" },
    @{ key="CAB_1200x1800x450"; grp="METERING"; lbl="Cabinet 1200x1800x450 IP55"; src="common"; rx='(?i)VỎ TỦ.*(1200X1800)'; dep=""; note="Verify exact enclosure code" },
    @{ key="CAB_1200x2000x500"; grp="METERING"; lbl="Cabinet 1200x2000x500 IP55"; src="common"; rx='(?i)VỎ TỦ.*(1200X2000)'; dep=""; note="Verify exact enclosure code" }
)

$mappings = New-Object System.Collections.Generic.List[object]
$sbMap = New-Object System.Text.StringBuilder
[void]$sbMap.AppendLine("spec_key,component_group,spec_label,source_brand,primary_item_code,alt_item_codes,dep_group,note")

foreach ($sd in $specDefs) {
    $found = @(Find-Codes $sd.rx 5)
    $primary = if ($found.Count -ge 1) { [string]$found[0] } else { "" }
    $alts = if ($found.Count -ge 2) { ($found[1..($found.Count-1)] -join ";") } else { "" }
    $mObj = [PSCustomObject]@{
        spec_key          = $sd.key
        component_group   = $sd.grp
        spec_label        = $sd.lbl
        source_brand      = $sd.src
        primary_item_code = $primary
        alt_item_codes    = $alts
        dep_group         = $sd.dep
        note              = $sd.note
    }
    $mappings.Add($mObj)
    $mLine = @(
        (Escape-Csv $mObj.spec_key),
        (Escape-Csv $mObj.component_group),
        (Escape-Csv $mObj.spec_label),
        (Escape-Csv $mObj.source_brand),
        (Escape-Csv $mObj.primary_item_code),
        (Escape-Csv $mObj.alt_item_codes),
        (Escape-Csv $mObj.dep_group),
        (Escape-Csv $mObj.note)
    ) -join ","
    [void]$sbMap.AppendLine($mLine)
}

$mapCsvPath = Join-Path $OutputDir "Panel_Spec_Mapping.csv"
[System.IO.File]::WriteAllText($mapCsvPath, $sbMap.ToString(), $utf8Bom)
Write-Host "Wrote: $mapCsvPath ($($mappings.Count) mapping rows)"

# 5. Write default_item_catalog.js (Offline Fallback - EXPLICITLY EXCLUDES unit_cost_vnd!)
$jsPath = Join-Path $OutputDir "default_item_catalog.js"
$safeItems = $items | Sort-Object item_code | ForEach-Object {
    [ordered]@{
        code  = $_.item_code
        cat   = $_.category_code
        desc  = $_.description
        brand = $_.brand
        unit  = $_.unit
        qty   = $_.qty_on_hand
        alt   = $_.erp_alternate
    }
}
$safeMaps = $mappings | ForEach-Object {
    [ordered]@{
        spec_key          = $_.spec_key
        component_group   = $_.component_group
        spec_label        = $_.spec_label
        source_brand      = $_.source_brand
        primary_item_code = $_.primary_item_code
        alt_item_codes    = $_.alt_item_codes
        dep_group         = $_.dep_group
        note              = $_.note
    }
}
$payload = [ordered]@{
    generatedAt = (Get-Date).ToString("yyyy-MM-dd HH:mm")
    sourceFile  = (Split-Path $InputXlsx -Leaf)
    items       = @($safeItems)
    mappings    = @($safeMaps)
}
$jsonText = $payload | ConvertTo-Json -Depth 5 -Compress
$jsContent = "// Auto-generated by extract_item_code_bd.ps1 (Offline Fallback - No Unit Cost)`r`nwindow.KSP_DEFAULT_CATALOG = $jsonText;`r`n"
[System.IO.File]::WriteAllText($jsPath, $jsContent, (New-Object System.Text.UTF8Encoding($false)))
Write-Host "Wrote: $jsPath"

$matchedCnt = ($mappings | Where-Object { $_.primary_item_code -ne "" }).Count
Write-Host "Summary: $($items.Count) Active 13xxx items | $matchedCnt / $($mappings.Count) spec_keys pre-matched."
