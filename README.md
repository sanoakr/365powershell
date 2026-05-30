# 365powershell

[日本語](./README.ja.md) | English

PowerShell utility functions for managing Office 365 / Microsoft Teams at Ryukoku University.

## Usage

```powershell
. ./o365.ps1

# Initialize Teams environment
ruInit
ruSetup -TeamsPreview
```

## Requirements

- PowerShell 5.1+
- MicrosoftTeams module
- Microsoft365DSC (optional)
