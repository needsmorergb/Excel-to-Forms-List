# Excel to Forms List - SharePoint Integration

This repository provides tools to integrate Microsoft Forms and Excel data with SharePoint Lists, without requiring Azure or Graph API registration.

## Overview

This solution provides three main components:

1. **Power Automate Flow** - Automatically capture Microsoft Forms responses into SharePoint List
2. **Python Script** - Import Excel data into SharePoint List using REST API
3. **PowerShell Script** - Import Excel data into SharePoint List using PnP PowerShell

## Features

- No Azure or Graph API registration required
- Automatic Forms response capture
- Bulk Excel data import
- Column mapping support
- Flexible configuration options
- Detailed import reporting

## Prerequisites

### For Power Automate (Forms to List)
- Microsoft 365 account with Power Automate license
- Microsoft Forms
- SharePoint Online site with List permissions

### For Python Script
- Python 3.7 or higher
- pip (Python package installer)
- SharePoint Online credentials

### For PowerShell Script
- PowerShell 5.1 or PowerShell 7+
- SharePoint Online credentials
- PnP PowerShell module
- ImportExcel module

## Installation

### Python Setup

1. Clone this repository:
```bash
git clone https://github.com/needsmorergb/Excel-to-Forms-List.git
cd Excel-to-Forms-List
```

2. Install Python dependencies:
```bash
pip install -r requirements.txt
```

3. Create configuration file:
```bash
cp config.json.template config.json
```

4. Edit `config.json` with your SharePoint details:
```json
{
  "sharepoint_site_url": "https://yourtenant.sharepoint.com/sites/yoursite",
  "list_name": "YourListName",
  "username": "user@yourtenant.onmicrosoft.com",
  "password": "YourPassword"
}
```

### PowerShell Setup

1. Install required PowerShell modules:
```powershell
Install-Module -Name PnP.PowerShell -Scope CurrentUser
Install-Module -Name ImportExcel -Scope CurrentUser
```

2. Create configuration file (same as Python setup above)

## Usage

### 1. Power Automate Flow (Forms to SharePoint List)

#### Setup Instructions:

1. **Open Power Automate**
   - Go to https://make.powerautomate.com
   - Sign in with your Microsoft 365 account

2. **Create New Flow**
   - Click "Create" → "Automated cloud flow"
   - Name your flow (e.g., "Forms to SharePoint List")
   - Search for "Microsoft Forms" and select "When a new response is submitted"
   - Click "Create"

3. **Configure Trigger**
   - Select your Microsoft Form from the dropdown

4. **Add Get Response Details Action**
   - Click "+ New step"
   - Search for "Microsoft Forms - Get response details"
   - Select the same form
   - Response Id: Use dynamic content from trigger

5. **Add SharePoint Create Item Action**
   - Click "+ New step"
   - Search for "SharePoint - Create item"
   - Enter your SharePoint site URL
   - Select your list name
   - Map form fields to list columns using dynamic content

6. **Field Mapping Example**
   ```
   SharePoint Column → Forms Field
   Title             → Responder email
   Question1         → [Your question dynamic content]
   Question2         → [Your question dynamic content]
   SubmissionDate    → Submit time
   ```

7. **Save and Test**
   - Click "Save"
   - Submit a test form response
   - Check your SharePoint List for the new item

For more details, see `power-automate-flow.json`.

### 2. Python Script (Excel to SharePoint List)

#### Basic Usage:

```bash
# Using configuration file
python excel_to_sharepoint_list.py -e data.xlsx

# Specifying parameters directly
python excel_to_sharepoint_list.py \
  -e data.xlsx \
  -s https://yourtenant.sharepoint.com/sites/yoursite \
  -l YourListName \
  -u user@yourtenant.com \
  -p password
```

#### Advanced Options:

```bash
# Import specific sheet
python excel_to_sharepoint_list.py -e data.xlsx --sheet "Sheet2"

# Use column mapping
python excel_to_sharepoint_list.py -e data.xlsx -m column-mapping.json

# Use environment variables for credentials
export SP_USERNAME="user@yourtenant.com"
export SP_PASSWORD="password"
python excel_to_sharepoint_list.py -e data.xlsx
```

#### Column Mapping:

Create a `column-mapping.json` file to map Excel columns to SharePoint fields:

```json
{
  "Employee Name": "Title",
  "Email Address": "Email",
  "Department": "Department",
  "Start Date": "StartDate"
}
```

### 3. PowerShell Script (Excel to SharePoint List)

#### Basic Usage:

```powershell
# Using configuration file
.\Import-ExcelToSharePointList.ps1 -ExcelPath "data.xlsx"

# Specifying parameters directly
.\Import-ExcelToSharePointList.ps1 `
  -ExcelPath "data.xlsx" `
  -SiteUrl "https://yourtenant.sharepoint.com/sites/yoursite" `
  -ListName "YourListName"
```

#### Advanced Options:

```powershell
# Import specific sheet
.\Import-ExcelToSharePointList.ps1 `
  -ExcelPath "data.xlsx" `
  -SheetName "Sheet2"

# Use column mapping
$mapping = @{
  "Employee Name" = "Title"
  "Email Address" = "Email"
  "Department" = "Department"
}

.\Import-ExcelToSharePointList.ps1 `
  -ExcelPath "data.xlsx" `
  -ColumnMapping $mapping
```

## Creating Sample Excel File

Generate a sample Excel file for testing:

```bash
python create_sample_excel.py
```

This creates `sample_data.xlsx` with two sheets:
- **EmployeeData**: Sample employee records
- **SurveyResponses**: Sample survey data

## Configuration Files

### config.json

Main configuration file for SharePoint connection:

```json
{
  "sharepoint_site_url": "https://yourtenant.sharepoint.com/sites/yoursite",
  "list_name": "YourListName",
  "username": "user@yourtenant.onmicrosoft.com",
  "password": "YourPassword"
}
```

**Security Note**: Never commit `config.json` with actual credentials to version control. Use the template instead.

### column-mapping.json

Maps Excel columns to SharePoint field internal names:

```json
{
  "Excel Column Name": "SharePointInternalFieldName"
}
```

To find SharePoint internal field names:
1. Go to List Settings
2. Click on a column name
3. Look at the URL for `Field=InternalFieldName`

## SharePoint List Setup

### Create Your SharePoint List:

1. Go to your SharePoint site
2. Click "New" → "List"
3. Name your list (e.g., "Form Responses" or "Employee Data")
4. Add columns matching your Excel/Form fields:
   - Click "+ Add column"
   - Choose appropriate column types (Text, Date, Number, etc.)
   - Name columns to match your data

### Common Column Types:

| Data Type | SharePoint Column Type |
|-----------|------------------------|
| Name/Text | Single line of text |
| Email | Single line of text |
| Date | Date and time |
| Number | Number |
| Yes/No | Yes/No |
| Long text | Multiple lines of text |
| Choice | Choice |

## Troubleshooting

### Python Script Issues

**Error: "Authentication failed"**
- Verify your username and password
- Check if MFA is enabled (may need app password)
- Ensure you have access to the SharePoint site

**Error: "List not found"**
- Verify the list name matches exactly (case-sensitive)
- Check site URL is correct
- Ensure you have permissions to the list

**Error: "Column not found"**
- Check column internal names in SharePoint
- Verify column mapping is correct
- Ensure columns exist in the list

### PowerShell Script Issues

**Error: "Module not found"**
```powershell
Install-Module -Name PnP.PowerShell -Scope CurrentUser -Force
Install-Module -Name ImportExcel -Scope CurrentUser -Force
```

**Error: "Access denied"**
- Run PowerShell as Administrator (if needed)
- Check SharePoint permissions
- Try interactive authentication: `-Interactive`

### Power Automate Issues

**Flow not triggering**
- Verify the form is selected correctly
- Check if flow is turned on
- Review flow run history for errors

**Fields not mapping**
- Submit a test response first
- Use the dynamic content picker
- Check field types match (text to text, date to date)

## Security Best Practices

1. **Never commit credentials** to version control
2. **Use environment variables** for sensitive data
3. **Enable MFA** on SharePoint accounts
4. **Use app passwords** if MFA is enabled
5. **Regularly rotate passwords**
6. **Limit SharePoint permissions** to only what's needed
7. **Review audit logs** regularly

## Examples

### Example 1: Simple Form to List

1. Create SharePoint List with columns:
   - Title (Single line of text)
   - Email (Single line of text)
   - Department (Choice)
   - Comments (Multiple lines of text)

2. Create Microsoft Form with matching questions

3. Set up Power Automate flow to connect them

### Example 2: Excel Import with Mapping

Excel file has:
```
Full Name | Email Address | Dept | Join Date
John Doe  | john@test.com | IT   | 2024-01-15
```

SharePoint list has:
```
Title | Email | Department | StartDate
```

Create mapping:
```json
{
  "Full Name": "Title",
  "Email Address": "Email",
  "Dept": "Department",
  "Join Date": "StartDate"
}
```

Run import:
```bash
python excel_to_sharepoint_list.py -e employees.xlsx -m column-mapping.json
```

## Support

For issues, questions, or contributions:
- Open an issue on GitHub
- Review existing documentation
- Check Microsoft's Power Automate documentation

## License

MIT License - see LICENSE file for details

## Contributing

Contributions are welcome! Please:
1. Fork the repository
2. Create a feature branch
3. Submit a pull request

## Acknowledgments

- Uses PnP PowerShell for SharePoint connectivity
- Uses pandas and openpyxl for Excel processing
- Power Automate for Forms integration
