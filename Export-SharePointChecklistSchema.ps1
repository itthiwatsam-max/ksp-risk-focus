<#
.SYNOPSIS
    ดึงโครงสร้าง (Schema), ชื่อคอลัมน์ (InternalName, Title, Type, Choices) และหัวข้อเช็คลิสต์ของอุปกรณ์ทั้ง 12 รายการ
    รวมถึง List อื่นๆ ใน SharePoint Site ออกมาเป็นไฟล์ JSON สำหรับสร้าง Web App "Risk Focus & Pre-Use Inspection"

.EXAMPLE
    .\Export-SharePointChecklistSchema.ps1 -SiteUrl "https://kpsugar.sharepoint.com/sites/SafetySection" -ClientId "YOUR-CLIENT-ID"
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $false)]
    [string]$SiteUrl = "https://kpsugar.sharepoint.com/sites/SafetySection",

    [Parameter(Mandatory = $false)]
    [string]$ClientId = "",

    [Parameter(Mandatory = $false)]
    [string]$OutputPath = "D:\WebApp\Risk Focus\Equipment_Checklist_Schema.json"
)

$ErrorActionPreference = "Stop"

# 1. ตรวจสอบโมดูล PnP.PowerShell
if (-not (Get-Module -ListAvailable -Name "PnP.PowerShell")) {
    Write-Host "ไม่พบโมดูล PnP.PowerShell ใน PowerShell เวอร์ชันนี้ กรุณารันใน PowerShell 7 (pwsh) หรือติดตั้งด้วย:" -ForegroundColor Yellow
    Write-Host "  Install-Module PnP.PowerShell -Scope CurrentUser" -ForegroundColor Cyan
    exit 1
}

Import-Module PnP.PowerShell

# ขอ Client ID หากไม่ได้ระบุมาในพารามิเตอร์
if ([string]::IsNullOrWhiteSpace($ClientId)) {
    $ClientId = Read-Host "กรุณาวาง Client ID ของคุณ (หรือกด Enter เพื่อลองเชื่อมต่อแบบ Interactive)"
}

Write-Host "============================================================" -ForegroundColor Cyan
Write-Host " กำลังเชื่อมต่อ SharePoint Online: $SiteUrl" -ForegroundColor Cyan
Write-Host "============================================================" -ForegroundColor Cyan

if ([string]::IsNullOrWhiteSpace($ClientId)) {
    Connect-PnPOnline -Url $SiteUrl -Interactive
} else {
    Connect-PnPOnline -Url $SiteUrl -Interactive -ClientId $ClientId
}

Write-Host "✅ เชื่อมต่อ SharePoint สำเร็จ!" -ForegroundColor Green

# 2. ดึงรายชื่อ List ทั้งหมดในไซต์ที่ไม่ถูกซ่อน
$AllVisibleLists = Get-PnPList | Where-Object { -not $_.Hidden -and $_.BaseTemplate -eq 100 }
Write-Host "`nพบ SharePoint Lists ในไซต์ทั้งหมด $($AllVisibleLists.Count) รายการ:" -ForegroundColor Cyan
$AllVisibleLists | ForEach-Object { Write-Host "  - $($_.Title) (จำนวน $($_.ItemCount) รายการ)" -ForegroundColor Gray }

# 3. รายชื่อ 12 List อุปกรณ์เป้าหมาย (หากมี List อื่นในไซต์จะดึงมาให้ด้วยทั้งหมด)
$TargetEquipmentLists = @(
    "รายการตรวจสลิงลวด",
    "รายการตรวจสลิงผ้า",
    "รายการตรวจสเก็น",
    "รายการตรวจรอกโยก",
    "รายการตรวจรอกสาว",
    "รายการตรวจแคลมป์ยก",
    "รายการตรวจตู้เชื่อม",
    "รายการตรวจสว่าน",
    "รายการตรวจหินเจียร",
    "รายการตรวจไฟเบอร์",
    "รายการตรวจเครื่องแยงจุ๊บ",
    "รายการตรวจชุดตัดแก๊ส",
    "RiskFocus_Checklist"
)

# คอลัมน์ระบบที่ไม่ต้องดึงมาเป็นคำถามเช็คลิสต์
$SystemFields = @(
    "ContentTypeId", "_ModerationComments", "File_x0020_Type", "ComplianceAssetId",
    "_HasCopyDestinations", "_CopySource", "owshiddenversion", "WorkflowVersion",
    "_UIVersion", "_UIVersionString", "Attachments", "_ModerationStatus", "Edit",
    "LinkTitleNoMenu", "LinkTitle", "LinkTitle2", "SelectTitle", "InstanceID",
    "Order", "GUID", "WorkflowInstanceID", "FileRef", "FileDirRef", "Last_x0020_Modified",
    "Created_x0020_Date", "FSObjType", "SortBehavior", "PermMask", "PrincipalCount",
    "FileLeafRef", "UniqueId", "SyncClientId", "ProgId", "ScopeId", "HTML_x0020_File_x0020_Type",
    "_EditMenuTableStart", "_EditMenuTableStart2", "_EditMenuTableEnd", "LinkFilenameNoMenu",
    "LinkFilename", "LinkFilename2", "DocIcon", "ServerUrl", "EncodedAbsUrl", "BaseName",
    "MetaInfo", "_Level", "_IsCurrentVersion", "ItemChildCount", "FolderChildCount",
    "Restricted", "OriginatorId", "NoExecute", "ContentVersion", "_ComplianceFlags",
    "_ComplianceTag", "_ComplianceTagWrittenTime", "_ComplianceTagUserId", "_IsRecord",
    "AccessPolicy", "_VirusStatus", "_VirusVendorID", "_VirusInfo", "AppAuthor", "AppEditor",
    "SMTotalSize", "SMLastModifiedDate", "SMTotalFileStreamSize", "SMTotalFileCount",
    "ParentVersionString", "ParentLeafName", "dcDateCreated", "TimeCreated", "Modified",
    "Created", "Author", "Editor"
)

$ExportResult = [PSCustomObject]@{
    SiteUrl      = $SiteUrl
    ExportedAt   = (Get-Date).ToString("yyyy-MM-ddTHH:mm:ssK")
    AllListsInfo = $AllVisibleLists | Select-Object Title, Id, ItemCount, DefaultViewUrl
    ListsSchema  = @()
}

foreach ($ListObj in $AllVisibleLists) {
    $ListName = $ListObj.Title
    $IsTargetEquipment = $TargetEquipmentLists -contains $ListName
    Write-Host "`n[+] กำลังดึงโครงสร้างคอลัมน์จาก List: $ListName ..." -ForegroundColor Yellow

    $Fields = Get-PnPField -List $ListName | Where-Object {
        -not $_.Hidden -and
        -not $_.ReadOnlyField -and
        ($SystemFields -notcontains $_.InternalName)
    }

    $ColumnsData = foreach ($Field in $Fields) {
        $choices = $null
        if ($Field.PSObject.Properties.Match('Choices').Count -gt 0 -and $null -ne $Field.Choices) {
            $choices = @($Field.Choices)
        }
        [PSCustomObject]@{
            Title        = $Field.Title
            InternalName = $Field.InternalName
            StaticName   = $Field.StaticName
            TypeAsString = $Field.TypeAsString
            Required     = $Field.Required
            DefaultValue = $Field.DefaultValue
            Choices      = $choices
        }
    }

    # ดึงข้อมูลตัวอย่าง 1 รายการล่าสุด (ถ้ามี) เพื่อดูรูปแบบค่าข้อมูลจริง
    $SampleItem = $null
    if ($ListObj.ItemCount -gt 0) {
        $rawItem = Get-PnPListItem -List $ListName -PageSize 1 | Select-Object -First 1
        if ($null -ne $rawItem) {
            $sampleHash = @{ ID = $rawItem.Id }
            foreach ($col in $ColumnsData) {
                $val = $rawItem[$col.InternalName]
                if ($null -ne $val) {
                    $sampleHash[$col.InternalName] = $val.ToString()
                }
            }
            $SampleItem = [PSCustomObject]$sampleHash
        }
    }

    $ExportResult.ListsSchema += [PSCustomObject]@{
        ListName          = $ListName
        ListId            = $ListObj.Id.ToString()
        ItemCount         = $ListObj.ItemCount
        IsTargetEquipment = $IsTargetEquipment
        ColumnCount       = @($ColumnsData).Count
        Columns           = @($ColumnsData)
        SampleItem        = $SampleItem
    }
    Write-Host "    ✅ ดึงสำเร็จ (@($ColumnsData).Count คอลัมน์)" -ForegroundColor Green
}

# 4. บันทึกไฟล์ JSON ลงในโฟลเดอร์โปรเจกต์
$OutputDir = Split-Path -Parent $OutputPath
if (-not (Test-Path $OutputDir)) {
    New-Item -ItemType Directory -Path $OutputDir -Force | Out-Null
}

$ExportResult | ConvertTo-Json -Depth 8 | Set-Content -Path $OutputPath -Encoding UTF8

Write-Host "`n============================================================" -ForegroundColor Green
Write-Host " ✅ ส่งออกโครงสร้างทุก List และหัวข้อเช็คลิสต์เรียบร้อยแล้ว!" -ForegroundColor Green
Write-Host " 📄 ไฟล์ถูกบันทึกไว้ที่: $OutputPath" -ForegroundColor White
Write-Host " 👉 แจ้งในแชทได้เลยว่า 'รันเสร็จแล้ว' เดี๋ยวผมอ่านไฟล์จากโฟลเดอร์โปรเจกต์ต่อให้ทันทีครับ!" -ForegroundColor Cyan
Write-Host "============================================================" -ForegroundColor Green
