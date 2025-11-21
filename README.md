# Azure Dashboard Rebrander

Transform Microsoft's Azure Resource Inventory (ARI) reports into professional, branded dashboards with dark theme.

## Overview

Microsoft's ARI tool generates comprehensive Azure inventory reports, but the output is generic and light-themed. This script automates the transformation into a professional, dark-themed dashboard with your custom branding.

## Features

- 🎨 Dark theme application
- 🏷️ Custom branding (logo + text)
- 📊 Chart styling with vibrant colors
- 📋 Professional table formatting
- ⚡ One-command automation

## Prerequisites

- Windows with PowerShell 5.1+
- Excel installed (for COM automation)
- Azure PowerShell module
- Microsoft ARI tool installed

## Quick Start

### 1. Install Microsoft ARI

```powershell
git clone https://github.com/microsoft/ARI.git C:\AzureResourceInventory
```

### 2. Run ARI Against Your Tenant

```powershell
cd C:\AzureResourceInventory
.\AzureResourceInventory.ps1 -TenantID "your-tenant-id-here"
```

### 3. Run the Rebranding Script

```powershell
cd path\to\azure-dashboard-rebrander
.\Rebrand-AzureDashboard.ps1
```

## Configuration

Edit the script parameters at the top:

```powershell
param(
    [string]$AriDir = "C:\AzureResourceInventory",
    [string]$LogoFileName = "logo.png"
)
```

Place your logo.png (recommended: 512x512px) in the same directory as the script.

## Output

The script generates: `ARI_FullDark_YYYY-MM-DD_HHMMSS.xlsx`

## Examples

See the `/examples` folder for before/after screenshots.

## License

MIT License - see LICENSE file

## Author

Created by [azure-noob.com](https://azure-noob.com)

## Contributing

Issues and pull requests welcome!
