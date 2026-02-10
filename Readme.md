# EZTools Hybrid Downloader

A modern, production‑grade PowerShell downloader for Eric Zimmerman's forensic tools.  
This script improves on the traditional Get-ZimmermanTools.ps1 by adding:

- Parallel downloads (PowerShell 7+)
- Hybrid manifest system (JSON + CSV)
- Update‑only mode using ETag comparison
- Dry‑run mode
- Logging to console and/or file
- Quiet mode for automation
- Automatic directory handling for .NET 9 tools
- ZIP extraction and cleanup
- Robust error handling

## Requirements

- PowerShell 7.0 or later (parallel mode)
- Windows 10/11 or Windows Server 2016+
- Internet access to `download.ericzimmermanstools.com`

## Usage

### Download all tools
.\Get-EZTools.ps1

### Dry Run (no downloads)
.\Get-EZTools.ps1 -DryRun

### Only download updated tools
.\Get-EZTools.ps1 -OnlyUpdated

### Quiet mode + log file
.\Get-EZTools.ps1 -Quiet -LogFile ".\EZTools.log"

### Force .NET 9 tools only
.\Get-EZTools.ps1 -NetVersion 9


## Features

| Feature | Description |
|--------|-------------|
| Parallel Downloads | Uses PowerShell 7 runspaces for high-speed downloads |
| Hybrid Manifest | JSON (primary) + CSV (compatibility) |
| Update Detection | Uses ETag comparison to skip unchanged files |
| Dry Run | Shows what would be downloaded |
| Quiet Mode | Suppresses console output |
| Log File | Writes all events to a timestamped log |
| ZIP Extraction | Automatically extracts and removes archives |
| Error Handling | Clean, timestamped error messages |

## Roadmap

- Self-update mode  
- TestMode switch  
- SHA256 verification  
- PowerShell module version  
- GUI wrapper  
- Scheduled task support  

## License

This project is licensed under the MIT License. See `LICENSE` for details.
# EZTools-Downloader
