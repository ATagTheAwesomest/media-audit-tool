# Media Audit Tool

PowerShell media library auditor for recursive scan + multithreaded ffprobe metadata extraction.

## Features

- Recursive media scan
- Multithreaded probing with runspaces
- Rich metadata (container, codec, bitrate, channels, HDR, languages)
- Detects external subtitles next to media and in `subs` folder
- CSV + JSON outputs
- Excel workbook output with:
  - ordered primary columns for quick review
  - codec/container/boolean coloring
  - dashboard charts
  - optional grouped sheet by folder (`-GroupByFolder`)

## Requirements

- Windows PowerShell or PowerShell 7
- FFmpeg `ffprobe` available in PATH
- Microsoft Excel installed (for `.xlsx` generation)

## Usage

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\media_audit.ps1 `
  -RootPath "D:\Media" `
  -OutputDirectory "D:\Media\audit" `
  -GroupByFolder
```

## Main parameters

- `-RootPath` scan root
- `-OutputDirectory` output location
- `-ThreadCount` worker count
- `-GroupByFolder` add grouped worksheet
- `-SkipExcel` skip Excel generation
- `-ComputeHashes` include SHA256
- `-IncludeHidden` include hidden files

## Output files

- `media_audit_summary_*.csv`
- `media_audit_full_*.json`
- `media_audit_errors_*.csv` (if failures)
- `media_audit_*.xlsx` (unless `-SkipExcel`)

## Notes

- Excel output uses COM automation and requires desktop Excel.
- If Excel generation fails, CSV/JSON outputs still succeed.
