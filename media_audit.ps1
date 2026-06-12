[CmdletBinding()]
param(
    [Parameter(Position = 0)]
    [string]$RootPath = ".",
    [string]$FfprobePath = "ffprobe",
    [string]$OutputDirectory = ".",
    [int]$ThreadCount = [Math]::Max(2, [Environment]::ProcessorCount),
    [string[]]$IncludeExtensions = @(
        ".mp4", ".mkv", ".avi", ".mov", ".wmv", ".flv", ".webm", ".m4v", ".mpg", ".mpeg", ".ts", ".m2ts", ".mts", ".3gp",
        ".mp3", ".m4a", ".aac", ".flac", ".wav", ".ogg", ".opus", ".wma", ".aiff", ".alac",
        ".vob", ".iso"
    ),
    [switch]$IncludeHidden,
    [switch]$ComputeHashes,
    [switch]$IncludeRawFFprobe,
    [switch]$SkipExcel,
    [switch]$GroupByFolder,
    [switch]$Force
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

function Convert-RateToDouble {
    param([string]$Rate)
    if ([string]::IsNullOrWhiteSpace($Rate)) { return $null }
    if ($Rate -match "^\s*(?<n>-?\d+(?:\.\d+)?)\s*/\s*(?<d>-?\d+(?:\.\d+)?)\s*$") {
        $n = [double]$matches["n"]
        $d = [double]$matches["d"]
        if ($d -ne 0) { return [Math]::Round(($n / $d), 6) }
        return $null
    }
    try { return [double]$Rate } catch { return $null }
}

function Get-MediaColorDepth {
    param([object]$VideoStream)
    if (-not $VideoStream) { return $null }
    if ($VideoStream.bits_per_raw_sample) { return [int]$VideoStream.bits_per_raw_sample }
    if ($VideoStream.bits_per_sample) { return [int]$VideoStream.bits_per_sample }
    if ($VideoStream.pix_fmt -and $VideoStream.pix_fmt -match "(\d{2})(?:le|be)$") { return [int]$matches[1] }
    return $null
}

function Get-TagLanguage {
    param([object]$Stream)
    if (-not $Stream -or -not $Stream.tags) { return $null }
    if ($Stream.tags.language) { return [string]$Stream.tags.language }
    if ($Stream.tags.LANGUAGE) { return [string]$Stream.tags.LANGUAGE }
    return $null
}

function Format-BytesPretty {
    param([Nullable[Int64]]$Bytes)

    if ($null -eq $Bytes) { return $null }

    if ($Bytes -ge 1GB) {
        return ("{0:N2} GB" -f ($Bytes / 1GB))
    }
    if ($Bytes -ge 1MB) {
        return ("{0:N2} MB" -f ($Bytes / 1MB))
    }
    if ($Bytes -ge 1KB) {
        return ("{0:N2} KB" -f ($Bytes / 1KB))
    }
    return ("{0} B" -f $Bytes)
}

function Convert-BpsToMbps {
    param([object]$Bps)

    if ($null -eq $Bps) { return $null }
    try {
        return [Math]::Round(([double]$Bps / 1000000.0), 3)
    }
    catch {
        return $null
    }
}

function Convert-BpsToKbps {
    param([object]$Bps)

    if ($null -eq $Bps) { return $null }
    try {
        return [Math]::Round(([double]$Bps / 1000.0), 2)
    }
    catch {
        return $null
    }
}

function New-ExcelMediaAuditReport {
    param(
        [Parameter(Mandatory = $true)]
        [object[]]$Rows,
        [Parameter(Mandatory = $true)]
        [string]$ExcelPath,
        [bool]$CreateGroupedSheet = $false
    )

    $excel = $null
    $workbook = $null
    $wsData = $null
    $wsDash = $null
    $wsGroup = $null

    try {
        $excel = New-Object -ComObject Excel.Application
        $excel.Visible = $false
        $excel.DisplayAlerts = $false

        $workbook = $excel.Workbooks.Add()
        $wsData = $workbook.Worksheets.Item(1)
        $wsData.Name = "Media Audit"

        $headers = @(
            "Path", "Size", "Container Type", "Video Codec", "Resolution", "Bit Depth", "HDR",
            "Audio Codec", "Audio Channels", "Languages",
            "Status", "File Name", "Extension", "Size MB", "Size GB", "Duration (min)",
            "Container", "FPS", "Overall Mbps", "Max Audio Ch", "Has 5.1+", "Has 7.1+", "Dolby Digital Plus",
            "IMAX", "Quality Score", "Audio Languages", "Subtitle Languages", "External Sub Count",
            "External Sub Languages", "External Sub Files", "Folder Group"
        )

        for ($i = 0; $i -lt $headers.Count; $i++) {
            $wsData.Cells.Item(1, $i + 1) = $headers[$i]
        }

        $rowIndex = 2
        foreach ($row in $Rows) {
            $wsData.Cells.Item($rowIndex, 1) = $row.FilePath
            $wsData.Cells.Item($rowIndex, 2) = $row.SizePretty
            $wsData.Cells.Item($rowIndex, 3) = $row.ContainerType
            $wsData.Cells.Item($rowIndex, 4) = $row.PrimaryVideoCodec
            $wsData.Cells.Item($rowIndex, 5) = $row.Resolution
            $wsData.Cells.Item($rowIndex, 6) = $row.ColorDepthBits
            $wsData.Cells.Item($rowIndex, 7) = $row.IsHDR
            $wsData.Cells.Item($rowIndex, 8) = $row.AudioCodecs
            $wsData.Cells.Item($rowIndex, 9) = $row.AudioChannels
            $wsData.Cells.Item($rowIndex, 10) = $row.Languages

            $wsData.Cells.Item($rowIndex, 11) = $row.Status
            $wsData.Cells.Item($rowIndex, 12) = $row.FileName
            $wsData.Cells.Item($rowIndex, 13) = $row.Extension
            $wsData.Cells.Item($rowIndex, 14) = $row.SizeMB
            $wsData.Cells.Item($rowIndex, 15) = $row.SizeGB
            $wsData.Cells.Item($rowIndex, 16) = $row.DurationMinutes
            $wsData.Cells.Item($rowIndex, 17) = $row.ContainerFormat
            $wsData.Cells.Item($rowIndex, 18) = $row.FrameRateFps
            $wsData.Cells.Item($rowIndex, 19) = $row.OverallMbps
            $wsData.Cells.Item($rowIndex, 20) = $row.MaxAudioChannels
            $wsData.Cells.Item($rowIndex, 21) = $row.HasFivePointOne
            $wsData.Cells.Item($rowIndex, 22) = $row.HasSevenPointOne
            $wsData.Cells.Item($rowIndex, 23) = $row.HasDolbyDigitalPlus
            $wsData.Cells.Item($rowIndex, 24) = $row.HasIMAX
            $wsData.Cells.Item($rowIndex, 25) = $row.QualityScore
            $wsData.Cells.Item($rowIndex, 26) = $row.AudioLanguages
            $wsData.Cells.Item($rowIndex, 27) = $row.SubtitleLanguages
            $wsData.Cells.Item($rowIndex, 28) = $row.ExternalSubtitleCount
            $wsData.Cells.Item($rowIndex, 29) = $row.ExternalSubtitleLanguages
            $wsData.Cells.Item($rowIndex, 30) = $row.ExternalSubtitleFiles
            $wsData.Cells.Item($rowIndex, 31) = $row.FolderGroup
            $rowIndex++
        }

        $lastDataRow = [Math]::Max(2, $Rows.Count + 1)
        $dataRange = $wsData.Range("A1", "AE$lastDataRow")
        $dataRange.HorizontalAlignment = -4131
        $dataRange.VerticalAlignment = -4108

        $headerRange = $wsData.Range("A1", "AE1")
        $headerRange.Font.Bold = $true
        $headerRange.Interior.Color = 15773696

        $wsData.Range("D2", "F$lastDataRow").NumberFormat = "General"
        $wsData.Range("N2", "P$lastDataRow").NumberFormat = "0.00"
        $wsData.Range("R2", "R$lastDataRow").NumberFormat = "0.00"
        $wsData.Range("S2", "S$lastDataRow").NumberFormat = "0.000"
        $wsData.Range("Y2", "Y$lastDataRow").NumberFormat = "0"
        $wsData.Range("AB2", "AB$lastDataRow").NumberFormat = "0"

        function Get-CodecFillColor {
            param([string]$CodecText)

            if ([string]::IsNullOrWhiteSpace($CodecText)) { return $null }
            $t = $CodecText.ToLowerInvariant()

            if ($t -match 'eac3|ec-3|dd\+') { return 5296274 }
            if ($t -match 'hevc|hvec|h265|x265') { return 5296274 }
            if ($t -match 'truehd|atmos') { return 5880731 }
            if ($t -match 'flac|dts') { return 8711167 }
            if ($t -match 'av1|vp9') { return 10092543 }
            if ($t -match 'h264|avc|x264') { return 13431551 }
            if ($t -match 'aac|mp3') { return 14540253 }

            return 15198183
        }

        function Get-ContainerFillColor {
            param([string]$ContainerText)

            if ([string]::IsNullOrWhiteSpace($ContainerText)) { return $null }
            $t = $ContainerText.ToLowerInvariant()

            if ($t -match '\bmkv\b|matroska') { return 5296274 }
            if ($t -match 'mp4|mov') { return 13431551 }
            if ($t -match 'avi|mpeg|mpg|wmv|flv') { return 14540253 }

            return 15198183
        }

        for ($statusRow = 2; $statusRow -le $lastDataRow; $statusRow++) {
            $statusValue = [string]$wsData.Cells.Item($statusRow, 11).Value2
            if ($statusValue -eq "OK") {
                $wsData.Cells.Item($statusRow, 11).Interior.Color = 13434828
            }
            elseif ($statusValue -eq "Failed") {
                $wsData.Cells.Item($statusRow, 11).Interior.Color = 13551615
            }

            foreach ($boolCol in @(7, 21, 22, 23, 24)) {
                $boolValue = [string]$wsData.Cells.Item($statusRow, $boolCol).Value2
                if ($boolValue -match '^(?i:true)$') {
                    $wsData.Cells.Item($statusRow, $boolCol).Interior.Color = 13434828
                    $wsData.Cells.Item($statusRow, $boolCol).Font.Color = 32946
                }
                elseif ($boolValue -match '^(?i:false)$') {
                    $wsData.Cells.Item($statusRow, $boolCol).Interior.Color = 13551615
                    $wsData.Cells.Item($statusRow, $boolCol).Font.Color = 255
                }
            }

            $videoCodecColor = Get-CodecFillColor -CodecText ([string]$wsData.Cells.Item($statusRow, 4).Value2)
            if ($videoCodecColor -ne $null) {
                $wsData.Cells.Item($statusRow, 4).Interior.Color = $videoCodecColor
            }

            $containerColor = Get-ContainerFillColor -ContainerText ([string]$wsData.Cells.Item($statusRow, 3).Value2)
            if ($containerColor -ne $null) {
                $wsData.Cells.Item($statusRow, 3).Interior.Color = $containerColor
            }

            $audioCodecColor = Get-CodecFillColor -CodecText ([string]$wsData.Cells.Item($statusRow, 8).Value2)
            if ($audioCodecColor -ne $null) {
                $wsData.Cells.Item($statusRow, 8).Interior.Color = $audioCodecColor
            }
        }

        $wsData.Rows.Item(1).AutoFilter() | Out-Null
        $excel.ActiveWindow.SplitRow = 1
        $excel.ActiveWindow.FreezePanes = $true
        $wsData.Columns.AutoFit() | Out-Null
        $wsData.Columns.Item("A").ColumnWidth = 22
        $wsData.Columns.Item("L").ColumnWidth = 32
        $wsData.Columns.Item("AD").ColumnWidth = 45
        $wsData.Columns.Item("AE").ColumnWidth = 24

        $wsDash = $workbook.Worksheets.Add()
        $wsDash.Name = "Quality Dashboard"

        $totalCount = $Rows.Count
        $okRows = @($Rows | Where-Object { $_.Status -eq "OK" })
        $okCount = $okRows.Count
        $failedCount = $totalCount - $okCount
        $count51 = @($okRows | Where-Object { $_.HasFivePointOne }).Count
        $count71 = @($okRows | Where-Object { $_.HasSevenPointOne }).Count
        $countDDP = @($okRows | Where-Object { $_.HasDolbyDigitalPlus }).Count
        $countHDR = @($okRows | Where-Object { $_.IsHDR }).Count
        $countIMAX = @($okRows | Where-Object { $_.HasIMAX }).Count

        $avgScore = $null
        if ($okCount -gt 0) {
            $avgScore = [Math]::Round((($okRows | Measure-Object -Property QualityScore -Average).Average), 2)
        }

        $dashHeaders = @("Metric", "Count", "Percent")
        for ($i = 0; $i -lt $dashHeaders.Count; $i++) {
            $wsDash.Cells.Item(1, $i + 1) = $dashHeaders[$i]
        }

        $summaryRows = @(
            @{ Metric = "Total Media"; Count = $totalCount },
            @{ Metric = "Successfully Probed"; Count = $okCount },
            @{ Metric = "Probe Failures"; Count = $failedCount },
            @{ Metric = "Has 5.1+"; Count = $count51 },
            @{ Metric = "Has 7.1+"; Count = $count71 },
            @{ Metric = "Has Dolby Digital Plus"; Count = $countDDP },
            @{ Metric = "Has HDR"; Count = $countHDR },
            @{ Metric = "Has IMAX"; Count = $countIMAX }
        )

        $r = 2
        foreach ($entry in $summaryRows) {
            $wsDash.Cells.Item($r, 1) = $entry.Metric
            $wsDash.Cells.Item($r, 2) = $entry.Count
            if ($totalCount -gt 0) {
                $wsDash.Cells.Item($r, 3) = [Math]::Round((100.0 * $entry.Count / $totalCount), 2)
            }
            $r++
        }

        $wsDash.Cells.Item(12, 1) = "Average Quality Score"
        $wsDash.Cells.Item(12, 2) = $avgScore
        $wsDash.Cells.Item(12, 3) = ""

        $wsDash.Range("A1", "C1").Font.Bold = $true
        $wsDash.Range("A1", "C1").Interior.Color = 15773696
        $wsDash.Range("C2", "C9").NumberFormat = "0.00\%"
        $wsDash.Range("A1", "C12").Columns.AutoFit() | Out-Null

        $chartObj = $wsDash.ChartObjects().Add(300, 20, 640, 360)
        $chart = $chartObj.Chart
        $chart.SetSourceData($wsDash.Range("A4", "B9")) | Out-Null
        $chart.ChartType = 51
        $chart.HasTitle = $true
        $chart.ChartTitle.Text = "Media Quality Feature Coverage"
        $chart.HasLegend = $false

        $coverageSeries = $chart.SeriesCollection(1)
        for ($pointIndex = 1; $pointIndex -le $coverageSeries.Points().Count; $pointIndex++) {
            $countCellValue = [double]$wsDash.Cells.Item($pointIndex + 3, 2).Value2
            $coveragePct = 0.0
            if ($totalCount -gt 0) {
                $coveragePct = $countCellValue / $totalCount
            }

            if ($coveragePct -ge 0.8) {
                $coverageSeries.Points($pointIndex).Format.Fill.ForeColor.RGB = 5287936
            }
            elseif ($coveragePct -ge 0.5) {
                $coverageSeries.Points($pointIndex).Format.Fill.ForeColor.RGB = 49407
            }
            else {
                $coverageSeries.Points($pointIndex).Format.Fill.ForeColor.RGB = 255
            }
        }

        $pieObj = $wsDash.ChartObjects().Add(300, 390, 380, 260)
        $pie = $pieObj.Chart
        $pie.SetSourceData($wsDash.Range("A2", "B3")) | Out-Null
        $pie.ChartType = 5
        $pie.HasTitle = $true
        $pie.ChartTitle.Text = "Probe Success Ratio"
        $pie.HasLegend = $true

        if ($CreateGroupedSheet) {
            $wsGroup = $workbook.Worksheets.Add()
            $wsGroup.Name = "Grouped"

            $groupHeaders = @("Folder Group", "Files", "Avg Score", "Has 5.1+ %", "Has 7.1+ %", "HDR %", "DD+ %", "External Subs %")
            for ($gh = 0; $gh -lt $groupHeaders.Count; $gh++) {
                $wsGroup.Cells.Item(1, $gh + 1) = $groupHeaders[$gh]
            }

            $grouped = $Rows | Group-Object -Property FolderGroup | Sort-Object Name
            $groupRow = 2
            foreach ($g in $grouped) {
                $items = @($g.Group)
                $count = $items.Count
                $avgGroupScore = if ($count -gt 0) { [Math]::Round((($items | Measure-Object -Property QualityScore -Average).Average), 2) } else { 0 }
                $pct51 = if ($count -gt 0) { [Math]::Round((100.0 * (@($items | Where-Object { $_.HasFivePointOne }).Count) / $count), 2) } else { 0 }
                $pct71 = if ($count -gt 0) { [Math]::Round((100.0 * (@($items | Where-Object { $_.HasSevenPointOne }).Count) / $count), 2) } else { 0 }
                $pctHDR = if ($count -gt 0) { [Math]::Round((100.0 * (@($items | Where-Object { $_.IsHDR }).Count) / $count), 2) } else { 0 }
                $pctDDP = if ($count -gt 0) { [Math]::Round((100.0 * (@($items | Where-Object { $_.HasDolbyDigitalPlus }).Count) / $count), 2) } else { 0 }
                $pctExt = if ($count -gt 0) { [Math]::Round((100.0 * (@($items | Where-Object { $_.ExternalSubtitleCount -gt 0 }).Count) / $count), 2) } else { 0 }

                $wsGroup.Cells.Item($groupRow, 1) = [string]$g.Name
                $wsGroup.Cells.Item($groupRow, 2) = $count
                $wsGroup.Cells.Item($groupRow, 3) = $avgGroupScore
                $wsGroup.Cells.Item($groupRow, 4) = $pct51
                $wsGroup.Cells.Item($groupRow, 5) = $pct71
                $wsGroup.Cells.Item($groupRow, 6) = $pctHDR
                $wsGroup.Cells.Item($groupRow, 7) = $pctDDP
                $wsGroup.Cells.Item($groupRow, 8) = $pctExt
                $groupRow++
            }

            $lastGroupRow = [Math]::Max(2, $groupRow - 1)
            $wsGroup.Range("A1", "H1").Font.Bold = $true
            $wsGroup.Range("A1", "H1").Interior.Color = 15773696
            $wsGroup.Range("D2", "H$lastGroupRow").NumberFormat = "0.00\%"
            $wsGroup.Rows.Item(1).AutoFilter() | Out-Null
            $wsGroup.Columns.AutoFit() | Out-Null
        }

        $workbook.SaveAs($ExcelPath, 51)
    }
    finally {
        if ($workbook) { $workbook.Close($true) | Out-Null }
        if ($excel) {
            $excel.Quit()
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
        }
        if ($wsData) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wsData) }
        if ($wsDash) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wsDash) }
        if ($wsGroup) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wsGroup) }
        if ($workbook) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($workbook) }
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
    }
}

if (-not (Test-Path -LiteralPath $RootPath -PathType Container)) {
    throw "Root path does not exist or is not a directory: $RootPath"
}

$ffprobeCmd = Get-Command -Name $FfprobePath -ErrorAction SilentlyContinue
if (-not $ffprobeCmd -and -not (Test-Path -LiteralPath $FfprobePath -PathType Leaf)) {
    throw "ffprobe was not found. Install FFmpeg and ensure ffprobe is in PATH, or pass -FfprobePath with full path."
}

$resolvedRoot = (Resolve-Path -LiteralPath $RootPath).Path
if (-not (Test-Path -LiteralPath $OutputDirectory)) {
    New-Item -Path $OutputDirectory -ItemType Directory -Force | Out-Null
}
$resolvedOutputDirectory = (Resolve-Path -LiteralPath $OutputDirectory).Path

$extensionSet = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
foreach ($ext in $IncludeExtensions) {
    if ([string]::IsNullOrWhiteSpace($ext)) { continue }
    $normalized = $ext.Trim()
    if (-not $normalized.StartsWith(".")) { $normalized = "." + $normalized }
    [void]$extensionSet.Add($normalized)
}

$childItemParams = @{
    LiteralPath = $resolvedRoot
    Recurse     = $true
    File        = $true
    ErrorAction = "SilentlyContinue"
}
if ($IncludeHidden) { $childItemParams["Force"] = $true }

Write-Host "Scanning recursively under: $resolvedRoot"
$files = @(Get-ChildItem @childItemParams | Where-Object { $extensionSet.Contains($_.Extension) })
if ($files.Count -eq 0) {
    Write-Warning "No files matched the specified media extensions."
    return
}

Write-Host ("Found {0} files. Auditing with {1} threads..." -f $files.Count, $ThreadCount)

$worker = {
    param([string]$FilePath, [string]$ProbePath, [bool]$NeedHash, [bool]$NeedRaw)
    Set-StrictMode -Off

    function Convert-RateToDouble {
        param([string]$Rate)
        if ([string]::IsNullOrWhiteSpace($Rate)) { return $null }
        if ($Rate -match "^\s*(?<n>-?\d+(?:\.\d+)?)\s*/\s*(?<d>-?\d+(?:\.\d+)?)\s*$") {
            $n = [double]$matches["n"]
            $d = [double]$matches["d"]
            if ($d -ne 0) { return [Math]::Round(($n / $d), 6) }
            return $null
        }
        try { return [double]$Rate } catch { return $null }
    }

    function Get-MediaColorDepth {
        param([object]$VideoStream)
        if (-not $VideoStream) { return $null }
        if ($VideoStream.bits_per_raw_sample) { return [int]$VideoStream.bits_per_raw_sample }
        if ($VideoStream.bits_per_sample) { return [int]$VideoStream.bits_per_sample }
        if ($VideoStream.pix_fmt -and $VideoStream.pix_fmt -match "(\d{2})(?:le|be)$") { return [int]$matches[1] }
        return $null
    }

    function Get-TagLanguage {
        param([object]$Stream)
        if (-not $Stream -or -not $Stream.tags) { return $null }
        if ($Stream.tags.language) { return [string]$Stream.tags.language }
        if ($Stream.tags.LANGUAGE) { return [string]$Stream.tags.LANGUAGE }
        return $null
    }

    function Get-ExternalSubtitleLanguage {
        param([string]$MediaBaseName, [string]$SubtitleBaseName)

        if ([string]::IsNullOrWhiteSpace($SubtitleBaseName)) { return $null }
        $escaped = [regex]::Escape($MediaBaseName)
        $pattern = "^$escaped[\._\-\s](?<lang>[a-z]{2,3}(?:-[a-z]{2})?)(?:[\._\-\s].*)?$"
        $m = [regex]::Match($SubtitleBaseName.ToLowerInvariant(), $pattern)
        if ($m.Success) {
            return $m.Groups['lang'].Value
        }
        return "external"
    }

    try {
        $item = Get-Item -LiteralPath $FilePath -ErrorAction Stop

        $subtitleExtSet = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
        foreach ($sExt in @('.srt', '.ass', '.ssa', '.vtt', '.sub', '.idx', '.sup')) {
            [void]$subtitleExtSet.Add($sExt)
        }

        $mediaBaseName = [System.IO.Path]::GetFileNameWithoutExtension($item.Name)
        $candidateSubtitleFiles = [System.Collections.Generic.List[object]]::new()

        foreach ($f in (Get-ChildItem -LiteralPath $item.DirectoryName -File -ErrorAction SilentlyContinue)) {
            if ($subtitleExtSet.Contains($f.Extension)) {
                [void]$candidateSubtitleFiles.Add($f)
            }
        }

        $subsDirectory = Join-Path -Path $item.DirectoryName -ChildPath "subs"
        if (Test-Path -LiteralPath $subsDirectory -PathType Container) {
            foreach ($f in (Get-ChildItem -LiteralPath $subsDirectory -File -ErrorAction SilentlyContinue)) {
                if ($subtitleExtSet.Contains($f.Extension)) {
                    [void]$candidateSubtitleFiles.Add($f)
                }
            }
        }

        $externalSubtitleObjects = @(
            foreach ($subFile in $candidateSubtitleFiles) {
                $subBase = [System.IO.Path]::GetFileNameWithoutExtension($subFile.Name)
                if (($subBase -eq $mediaBaseName) -or ($subBase -like "$mediaBaseName.*") -or ($subBase -like "$mediaBaseName *") -or ($subBase -like "$mediaBaseName-*") -or ($subBase -like "$mediaBaseName_*") ) {
                    [pscustomobject]@{
                        FileName = $subFile.Name
                        FullPath = $subFile.FullName
                        Extension = $subFile.Extension
                        Language = Get-ExternalSubtitleLanguage -MediaBaseName $mediaBaseName -SubtitleBaseName $subBase
                    }
                }
            }
        )

        $externalSubtitleObjects = @($externalSubtitleObjects | Sort-Object FullPath -Unique)
        $probeJson = & $ProbePath -v quiet -print_format json -show_format -show_streams -show_chapters -- "$FilePath" 2>$null
        if (-not $probeJson) { throw "ffprobe returned no output" }

        $probe = $probeJson | ConvertFrom-Json
        $format = $probe.format
        $streams = @($probe.streams)
        $chapters = @($probe.chapters)

        $videoStreams = @($streams | Where-Object { $_.codec_type -eq "video" })
        $audioStreams = @($streams | Where-Object { $_.codec_type -eq "audio" })
        $subtitleStreams = @($streams | Where-Object { $_.codec_type -eq "subtitle" })
        $dataStreams = @($streams | Where-Object { $_.codec_type -eq "data" })
        $primaryVideo = $videoStreams | Select-Object -First 1

        $audioTrackObjects = @($audioStreams | ForEach-Object {
            [pscustomobject]@{
                Index = $_.index
                Codec = $_.codec_name
                CodecLong = $_.codec_long_name
                Channels = $_.channels
                Layout = $_.channel_layout
                SampleRate = $_.sample_rate
                BitRate = $_.bit_rate
                Language = (Get-TagLanguage -Stream $_)
                Title = if ($_.tags) { $_.tags.title } else { $null }
                Default = if ($_.disposition) { $_.disposition.default } else { $null }
                Forced = if ($_.disposition) { $_.disposition.forced } else { $null }
            }
        })

        $subtitleTrackObjects = @($subtitleStreams | ForEach-Object {
            [pscustomobject]@{
                Index = $_.index
                Codec = $_.codec_name
                CodecLong = $_.codec_long_name
                Language = (Get-TagLanguage -Stream $_)
                Title = if ($_.tags) { $_.tags.title } else { $null }
                Default = if ($_.disposition) { $_.disposition.default } else { $null }
                Forced = if ($_.disposition) { $_.disposition.forced } else { $null }
            }
        })

        $videoTrackObjects = @($videoStreams | ForEach-Object {
            [pscustomobject]@{
                Index = $_.index
                Codec = $_.codec_name
                CodecLong = $_.codec_long_name
                Width = $_.width
                Height = $_.height
                PixelFormat = $_.pix_fmt
                FrameRate = Convert-RateToDouble -Rate $_.avg_frame_rate
                FrameRateRaw = $_.r_frame_rate
                ColorDepthBits = Get-MediaColorDepth -VideoStream $_
                ColorRange = $_.color_range
                ColorSpace = $_.color_space
                ColorTransfer = $_.color_transfer
                ColorPrimaries = $_.color_primaries
                DisplayAspect = $_.display_aspect_ratio
                BitRate = $_.bit_rate
            }
        })

        $audioLanguages = @($audioTrackObjects | ForEach-Object { $_.Language } | Where-Object { $_ } | Sort-Object -Unique)
        $subtitleLanguages = @($subtitleTrackObjects | ForEach-Object { $_.Language } | Where-Object { $_ } | Sort-Object -Unique)
        $externalSubtitleLanguages = @($externalSubtitleObjects | ForEach-Object { $_.Language } | Where-Object { $_ } | Sort-Object -Unique)
        $allLanguages = @($streams | ForEach-Object { Get-TagLanguage -Stream $_ } | Where-Object { $_ } | Sort-Object -Unique)
        $combinedSubtitleLanguages = @($subtitleLanguages + $externalSubtitleLanguages | Where-Object { $_ } | Sort-Object -Unique)

        $primaryFrameRate = $null
        if ($primaryVideo) {
            $primaryFrameRate = Convert-RateToDouble -Rate $primaryVideo.avg_frame_rate
            if (-not $primaryFrameRate) { $primaryFrameRate = Convert-RateToDouble -Rate $primaryVideo.r_frame_rate }
        }

        $hash = $null
        if ($NeedHash) { $hash = (Get-FileHash -LiteralPath $FilePath -Algorithm SHA256).Hash }

        $isHdr = $false
        if ($primaryVideo -and $primaryVideo.color_transfer) {
            $isHdr = ($primaryVideo.color_transfer -match "smpte2084|arib-std-b67")
        }

        [pscustomobject]@{
            Status = "OK"
            Error = $null
            ScanTimestampUtc = (Get-Date).ToUniversalTime().ToString("o")
            FilePath = $item.FullName
            Directory = $item.DirectoryName
            FileName = $item.Name
            Extension = $item.Extension
            SizeBytes = [int64]$item.Length
            CreatedUtc = $item.CreationTimeUtc
            LastWriteUtc = $item.LastWriteTimeUtc
            SHA256 = $hash

            ContainerFormat = if ($format) { $format.format_name } else { $null }
            ContainerLongName = if ($format) { $format.format_long_name } else { $null }
            DurationSeconds = if ($format -and $format.duration) { [double]$format.duration } else { $null }
            OverallBitRate = if ($format -and $format.bit_rate) { [int64]$format.bit_rate } else { $null }
            ProbeScore = if ($format -and $format.probe_score) { [int]$format.probe_score } else { $null }

            StreamCount = $streams.Count
            VideoTrackCount = $videoStreams.Count
            AudioTrackCount = $audioStreams.Count
            SubtitleTrackCount = $subtitleStreams.Count
            DataTrackCount = $dataStreams.Count
            ChapterCount = $chapters.Count

            PrimaryVideoCodec = if ($primaryVideo) { $primaryVideo.codec_name } else { $null }
            Width = if ($primaryVideo) { $primaryVideo.width } else { $null }
            Height = if ($primaryVideo) { $primaryVideo.height } else { $null }
            DisplayAspectRatio = if ($primaryVideo) { $primaryVideo.display_aspect_ratio } else { $null }
            FrameRateFps = $primaryFrameRate
            PixelFormat = if ($primaryVideo) { $primaryVideo.pix_fmt } else { $null }
            ColorDepthBits = Get-MediaColorDepth -VideoStream $primaryVideo
            ColorRange = if ($primaryVideo) { $primaryVideo.color_range } else { $null }
            ColorSpace = if ($primaryVideo) { $primaryVideo.color_space } else { $null }
            ColorTransfer = if ($primaryVideo) { $primaryVideo.color_transfer } else { $null }
            ColorPrimaries = if ($primaryVideo) { $primaryVideo.color_primaries } else { $null }
            FieldOrder = if ($primaryVideo) { $primaryVideo.field_order } else { $null }
            IsHDR = $isHdr

            AudioCodecs = ($audioTrackObjects | ForEach-Object { $_.Codec } | Where-Object { $_ } | Sort-Object -Unique) -join ";"
            AudioChannels = ($audioTrackObjects | ForEach-Object { $_.Channels } | Where-Object { $_ }) -join ";"
            MaxAudioChannels = ($audioTrackObjects | ForEach-Object { if ($_.Channels) { [int]$_.Channels } } | Measure-Object -Maximum).Maximum
            AudioLayouts = ($audioTrackObjects | ForEach-Object { $_.Layout } | Where-Object { $_ } | Sort-Object -Unique) -join ";"
            AudioSampleRates = ($audioTrackObjects | ForEach-Object { $_.SampleRate } | Where-Object { $_ } | Sort-Object -Unique) -join ";"
            AudioBitRates = ($audioTrackObjects | ForEach-Object { $_.BitRate } | Where-Object { $_ } | Sort-Object -Unique) -join ";"
            AudioLanguages = $audioLanguages -join ";"

            SubtitleCodecs = ($subtitleTrackObjects | ForEach-Object { $_.Codec } | Where-Object { $_ } | Sort-Object -Unique) -join ";"
            SubtitleLanguages = $combinedSubtitleLanguages -join ";"
            ExternalSubtitleCount = $externalSubtitleObjects.Count
            ExternalSubtitleFiles = ($externalSubtitleObjects | ForEach-Object { $_.FileName }) -join ";"
            ExternalSubtitleLanguages = $externalSubtitleLanguages -join ";"
            HasSubtitles = (($subtitleTrackObjects.Count -gt 0) -or ($externalSubtitleObjects.Count -gt 0))
            AllLanguages = $allLanguages -join ";"

            VideoTracks = $videoTrackObjects
            AudioTracks = $audioTrackObjects
            SubtitleTracks = $subtitleTrackObjects
            Chapters = $chapters
            Format = $format
            Streams = $streams
            RawFFprobe = if ($NeedRaw) { $probe } else { $null }
        }
    }
    catch {
        [pscustomobject]@{ Status = "Failed"; Error = $_.Exception.Message; FilePath = $FilePath }
    }
}

$runspacePool = [RunspaceFactory]::CreateRunspacePool(1, $ThreadCount)
$runspacePool.ApartmentState = "MTA"
$runspacePool.ThreadOptions = "ReuseThread"
$runspacePool.Open()

$pending = [System.Collections.Generic.List[object]]::new()
foreach ($file in $files) {
    $ps = [PowerShell]::Create()
    $ps.RunspacePool = $runspacePool
    [void]$ps.AddScript($worker).AddArgument($file.FullName).AddArgument($FfprobePath).AddArgument([bool]$ComputeHashes).AddArgument([bool]$IncludeRawFFprobe)
    $handle = $ps.BeginInvoke()
    [void]$pending.Add([pscustomobject]@{ PowerShell = $ps; Handle = $handle })
}

$results = [System.Collections.Generic.List[object]]::new()
$completed = 0
$total = $pending.Count

while ($pending.Count -gt 0) {
    for ($i = $pending.Count - 1; $i -ge 0; $i--) {
        $job = $pending[$i]
        if ($job.Handle.IsCompleted) {
            try {
                $outputItems = $job.PowerShell.EndInvoke($job.Handle)
                foreach ($o in $outputItems) { [void]$results.Add($o) }
            }
            finally {
                $job.PowerShell.Dispose()
                $pending.RemoveAt($i)
                $completed++
            }
        }
    }

    if ($total -gt 0) {
        $pct = [Math]::Round(($completed / $total) * 100, 1)
        Write-Progress -Activity "Auditing media files" -Status ("{0}/{1} complete" -f $completed, $total) -PercentComplete $pct
    }
}

Write-Progress -Activity "Auditing media files" -Completed
$runspacePool.Close()
$runspacePool.Dispose()

$timestamp = Get-Date -Format "yyyyMMdd_HHmmss"
$summaryCsvPath = Join-Path -Path $resolvedOutputDirectory -ChildPath ("media_audit_summary_{0}.csv" -f $timestamp)
$fullJsonPath = Join-Path -Path $resolvedOutputDirectory -ChildPath ("media_audit_full_{0}.json" -f $timestamp)
$errorsCsvPath = Join-Path -Path $resolvedOutputDirectory -ChildPath ("media_audit_errors_{0}.csv" -f $timestamp)
$excelPath = Join-Path -Path $resolvedOutputDirectory -ChildPath ("media_audit_{0}.xlsx" -f $timestamp)

$sorted = $results | Sort-Object FilePath
$summaryProperties = @(
    "Status", "Error", "ScanTimestampUtc", "FilePath", "Directory", "FileName", "Extension", "SizeBytes", "CreatedUtc", "LastWriteUtc", "SHA256",
    "ContainerFormat", "ContainerLongName", "DurationSeconds", "OverallBitRate", "ProbeScore",
    "StreamCount", "VideoTrackCount", "AudioTrackCount", "SubtitleTrackCount", "DataTrackCount", "ChapterCount",
    "PrimaryVideoCodec", "Width", "Height", "DisplayAspectRatio", "FrameRateFps", "PixelFormat", "ColorDepthBits", "ColorRange", "ColorSpace", "ColorTransfer", "ColorPrimaries", "FieldOrder", "IsHDR",
    "AudioCodecs", "AudioChannels", "MaxAudioChannels", "AudioLayouts", "AudioSampleRates", "AudioBitRates", "AudioLanguages",
    "SubtitleCodecs", "SubtitleLanguages", "ExternalSubtitleCount", "ExternalSubtitleLanguages", "ExternalSubtitleFiles", "HasSubtitles", "AllLanguages"
)

$sorted | Select-Object -Property $summaryProperties | Export-Csv -LiteralPath $summaryCsvPath -NoTypeInformation -Encoding UTF8
$sorted | ConvertTo-Json -Depth 100 | Out-File -LiteralPath $fullJsonPath -Encoding UTF8

$failed = @($sorted | Where-Object { $_.Status -ne "OK" })
if ($failed.Count -gt 0) {
    $failed | Select-Object -Property FilePath, Error | Export-Csv -LiteralPath $errorsCsvPath -NoTypeInformation -Encoding UTF8
}

$excelRows = @(
    foreach ($item in $sorted) {
        $sizeBytes = $null
        if ($item.SizeBytes -ne $null) {
            try { $sizeBytes = [int64]$item.SizeBytes } catch { $sizeBytes = $null }
        }

        $durationMinutes = $null
        if ($item.DurationSeconds -ne $null) {
            try { $durationMinutes = [Math]::Round(([double]$item.DurationSeconds / 60.0), 2) } catch { $durationMinutes = $null }
        }

        $maxAudioChannels = 0
        if ($item.MaxAudioChannels -ne $null) {
            try { $maxAudioChannels = [int]$item.MaxAudioChannels } catch { $maxAudioChannels = 0 }
        }

        $fileNameText = [string]$item.FileName
        $filePathText = [string]$item.FilePath
        $codecText = [string]$item.AudioCodecs
        $directoryText = [string]$item.Directory
        $folderGroupName = if ([string]::IsNullOrWhiteSpace($directoryText)) { "(unknown)" } else { [System.IO.Path]::GetFileName($directoryText) }
        $extensionLower = ([string]$item.Extension).ToLowerInvariant()
        $containerType = if ([string]::IsNullOrWhiteSpace($extensionLower)) { [string]$item.ContainerFormat } else { $extensionLower.TrimStart('.') }
        $combinedLanguages = @([string]$item.AudioLanguages, [string]$item.SubtitleLanguages, [string]$item.ExternalSubtitleLanguages) -join ';'
        $combinedLanguages = ($combinedLanguages -split ';' | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Sort-Object -Unique) -join ';'

        $hasFivePointOne = $maxAudioChannels -ge 6
        $hasSevenPointOne = $maxAudioChannels -ge 8
        $hasDolbyDigitalPlus = $codecText -match '(?i)(eac3|ec-3|dolby\s*digital\s*plus|dd\+)'
        $hasIMAX = (("$fileNameText $filePathText") -match '(?i)\bimax\b')
        $isHdr = [bool]$item.IsHDR

        $qualityScore = 0
        if ($hasFivePointOne) { $qualityScore += 100 }
        if ($hasDolbyDigitalPlus) { $qualityScore += 20 }
        if ($isHdr) { $qualityScore += 15 }
        if ($hasSevenPointOne) { $qualityScore += 10 }
        if ($hasIMAX) { $qualityScore += 5 }

        [pscustomobject]@{
            Status = $item.Status
            FileName = $fileNameText
            FilePath = $filePathText
            ContainerType = $containerType
            Extension = $item.Extension
            SizePretty = Format-BytesPretty -Bytes $sizeBytes
            SizeMB = if ($sizeBytes -ne $null) { [Math]::Round(($sizeBytes / 1MB), 2) } else { $null }
            SizeGB = if ($sizeBytes -ne $null) { [Math]::Round(($sizeBytes / 1GB), 3) } else { $null }
            DurationMinutes = $durationMinutes
            ContainerFormat = $item.ContainerFormat
            PrimaryVideoCodec = $item.PrimaryVideoCodec
            Resolution = if ($item.Width -and $item.Height) { ("{0}x{1}" -f $item.Width, $item.Height) } else { $null }
            FrameRateFps = $item.FrameRateFps
            ColorDepthBits = $item.ColorDepthBits
            IsHDR = $isHdr
            OverallMbps = Convert-BpsToMbps -Bps $item.OverallBitRate
            OverallKbps = Convert-BpsToKbps -Bps $item.OverallBitRate
            AudioCodecs = $item.AudioCodecs
            AudioChannels = $item.AudioChannels
            Languages = $combinedLanguages
            MaxAudioChannels = $maxAudioChannels
            HasFivePointOne = $hasFivePointOne
            HasSevenPointOne = $hasSevenPointOne
            HasDolbyDigitalPlus = $hasDolbyDigitalPlus
            HasIMAX = $hasIMAX
            QualityScore = $qualityScore
            AudioLanguages = $item.AudioLanguages
            SubtitleLanguages = $item.SubtitleLanguages
            ExternalSubtitleCount = if ($item.ExternalSubtitleCount -ne $null) { [int]$item.ExternalSubtitleCount } else { 0 }
            ExternalSubtitleLanguages = $item.ExternalSubtitleLanguages
            ExternalSubtitleFiles = $item.ExternalSubtitleFiles
            FolderGroup = $folderGroupName
        }
    }
)

if (-not $SkipExcel) {
    try {
        New-ExcelMediaAuditReport -Rows $excelRows -ExcelPath $excelPath -CreateGroupedSheet:([bool]$GroupByFolder)
    }
    catch {
        Write-Warning ("Excel report generation failed: {0}" -f $_.Exception.Message)
        Write-Warning "CSV/JSON outputs were still generated successfully."
    }
}

Write-Host ""
Write-Host "Audit complete"
Write-Host ("  Files scanned  : {0}" -f $sorted.Count)
Write-Host ("  Success        : {0}" -f (@($sorted | Where-Object { $_.Status -eq "OK" }).Count))
Write-Host ("  Failed         : {0}" -f $failed.Count)
Write-Host ("  Summary CSV    : {0}" -f $summaryCsvPath)
Write-Host ("  Full JSON      : {0}" -f $fullJsonPath)
if ($failed.Count -gt 0) { Write-Host ("  Error CSV      : {0}" -f $errorsCsvPath) }
if ((-not $SkipExcel) -and (Test-Path -LiteralPath $excelPath -PathType Leaf)) {
    Write-Host ("  Excel Workbook : {0}" -f $excelPath)
}
