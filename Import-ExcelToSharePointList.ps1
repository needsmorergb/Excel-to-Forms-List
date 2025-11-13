<#
.SYNOPSIS
    Import Excel data to SharePoint List using PnP PowerShell

.DESCRIPTION
    Reads data from an Excel file and imports it into a SharePoint List.
    Uses PnP PowerShell module for SharePoint connectivity.
    No Azure or Graph API registration required.

.PARAMETER ExcelPath
    Path to the Excel file to import

.PARAMETER SiteUrl
    SharePoint site URL (e.g., https://yourtenant.sharepoint.com/sites/yoursite)

.PARAMETER ListName
    Name of the SharePoint List

.PARAMETER SheetName
    Name of the Excel sheet to import (default: first sheet)

.PARAMETER ColumnMapping
    Hashtable mapping Excel columns to SharePoint fields
    Example: @{"Excel Column" = "SharePointField"}

.PARAMETER ConfigFile
    Path to configuration file (JSON format)

.EXAMPLE
    .\Import-ExcelToSharePointList.ps1 -ExcelPath "data.xlsx" -ConfigFile "config.json"

.EXAMPLE
    .\Import-ExcelToSharePointList.ps1 -ExcelPath "data.xlsx" -SiteUrl "https://tenant.sharepoint.com/sites/mysite" -ListName "MyList"

.EXAMPLE
    $mapping = @{"Name" = "Title"; "Email" = "EmailAddress"}
    .\Import-ExcelToSharePointList.ps1 -ExcelPath "data.xlsx" -SiteUrl "https://tenant.sharepoint.com/sites/mysite" -ListName "MyList" -ColumnMapping $mapping

.NOTES
    Requirements:
    - PnP PowerShell module: Install-Module PnP.PowerShell -Scope CurrentUser
    - ImportExcel module: Install-Module ImportExcel -Scope CurrentUser
    - SharePoint Online credentials
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory=$true)]
    [string]$ExcelPath,

    [Parameter(Mandatory=$false)]
    [string]$SiteUrl,

    [Parameter(Mandatory=$false)]
    [string]$ListName,

    [Parameter(Mandatory=$false)]
    [string]$SheetName,

    [Parameter(Mandatory=$false)]
    [hashtable]$ColumnMapping,

    [Parameter(Mandatory=$false)]
    [string]$ConfigFile = "config.json"
)

# Check for required modules
function Test-RequiredModules {
    $requiredModules = @('PnP.PowerShell', 'ImportExcel')
    $missingModules = @()

    foreach ($module in $requiredModules) {
        if (-not (Get-Module -ListAvailable -Name $module)) {
            $missingModules += $module
        }
    }

    if ($missingModules.Count -gt 0) {
        Write-Host "Missing required modules:" -ForegroundColor Red
        foreach ($module in $missingModules) {
            Write-Host "  - $module" -ForegroundColor Yellow
        }
        Write-Host "`nInstall with:" -ForegroundColor Cyan
        Write-Host "  Install-Module -Name $($missingModules -join ', ') -Scope CurrentUser" -ForegroundColor White
        return $false
    }

    return $true
}

# Load configuration from JSON file
function Get-Configuration {
    param([string]$ConfigPath)

    if (Test-Path $ConfigPath) {
        try {
            $config = Get-Content $ConfigPath -Raw | ConvertFrom-Json
            Write-Host "✓ Configuration loaded from $ConfigPath" -ForegroundColor Green
            return $config
        }
        catch {
            Write-Warning "Error loading configuration file: $_"
            return $null
        }
    }
    return $null
}

# Main script
Write-Host "=" * 60 -ForegroundColor Cyan
Write-Host "Excel to SharePoint List Importer (PowerShell)" -ForegroundColor Cyan
Write-Host "=" * 60 -ForegroundColor Cyan

# Check required modules
if (-not (Test-RequiredModules)) {
    exit 1
}

# Import modules
Import-Module PnP.PowerShell -ErrorAction Stop
Import-Module ImportExcel -ErrorAction Stop

# Load configuration
$config = Get-Configuration -ConfigPath $ConfigFile

# Get parameters (command line overrides config file)
if (-not $SiteUrl -and $config) { $SiteUrl = $config.sharepoint_site_url }
if (-not $ListName -and $config) { $ListName = $config.list_name }

# Validate required parameters
if (-not $SiteUrl -or -not $ListName) {
    Write-Host "✗ Missing required parameters" -ForegroundColor Red
    Write-Host "  Provide via command line or config.json file" -ForegroundColor Yellow
    Write-Host "  Required: -SiteUrl, -ListName" -ForegroundColor Yellow
    exit 1
}

# Verify Excel file exists
if (-not (Test-Path $ExcelPath)) {
    Write-Host "✗ Excel file not found: $ExcelPath" -ForegroundColor Red
    exit 1
}

Write-Host "Site: $SiteUrl" -ForegroundColor White
Write-Host "List: $ListName" -ForegroundColor White
Write-Host "Excel: $ExcelPath" -ForegroundColor White
Write-Host "=" * 60 -ForegroundColor Cyan

try {
    # Connect to SharePoint
    Write-Host "`n🔐 Connecting to SharePoint..." -ForegroundColor Cyan
    Connect-PnPOnline -Url $SiteUrl -Interactive
    Write-Host "✓ Connected to SharePoint" -ForegroundColor Green

    # Read Excel file
    Write-Host "`n📊 Reading Excel file..." -ForegroundColor Cyan
    if ($SheetName) {
        $excelData = Import-Excel -Path $ExcelPath -WorksheetName $SheetName
    }
    else {
        $excelData = Import-Excel -Path $ExcelPath
    }

    $rowCount = $excelData.Count
    Write-Host "✓ Found $rowCount rows to import" -ForegroundColor Green

    # Get list field information
    Write-Host "`n🔍 Checking SharePoint List: $ListName" -ForegroundColor Cyan
    $list = Get-PnPList -Identity $ListName
    if (-not $list) {
        throw "List '$ListName' not found"
    }

    $listFields = Get-PnPField -List $ListName | Where-Object {
        -not $_.Hidden -and -not $_.ReadOnlyField
    } | Select-Object Title, InternalName, TypeAsString

    Write-Host "✓ List found with $($listFields.Count) editable fields" -ForegroundColor Green

    # Import data
    Write-Host "`n📤 Starting import..." -ForegroundColor Cyan
    $successCount = 0
    $errorCount = 0
    $currentRow = 0

    foreach ($row in $excelData) {
        $currentRow++

        try {
            # Prepare item values
            $itemValues = @{}

            # Get all properties from the row
            $properties = $row.PSObject.Properties

            foreach ($prop in $properties) {
                $excelColumn = $prop.Name
                $value = $prop.Value

                # Skip empty values
                if ([string]::IsNullOrWhiteSpace($value)) {
                    continue
                }

                # Determine SharePoint field name
                if ($ColumnMapping -and $ColumnMapping.ContainsKey($excelColumn)) {
                    $spField = $ColumnMapping[$excelColumn]
                }
                else {
                    $spField = $excelColumn
                }

                # Add to item values
                $itemValues[$spField] = $value
            }

            # Create list item
            Add-PnPListItem -List $ListName -Values $itemValues -ErrorAction Stop | Out-Null
            $successCount++
            Write-Host "  ✓ Row $currentRow/$rowCount imported" -ForegroundColor Green
        }
        catch {
            $errorCount++
            Write-Host "  ✗ Row $currentRow/$rowCount failed: $_" -ForegroundColor Red
        }
    }

    # Summary
    Write-Host "`n" + "=" * 60 -ForegroundColor Cyan
    Write-Host "Import Summary:" -ForegroundColor Cyan
    Write-Host "  Total rows: $rowCount" -ForegroundColor White
    Write-Host "  Successful: $successCount" -ForegroundColor Green
    Write-Host "  Failed: $errorCount" -ForegroundColor $(if ($errorCount -gt 0) { "Red" } else { "White" })
    Write-Host "=" * 60 -ForegroundColor Cyan
}
catch {
    Write-Host "`n✗ Import failed: $_" -ForegroundColor Red
    exit 1
}
finally {
    # Disconnect
    Write-Host "`n🔓 Disconnecting from SharePoint..." -ForegroundColor Cyan
    Disconnect-PnPOnline
    Write-Host "✓ Disconnected" -ForegroundColor Green
}
