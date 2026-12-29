#requires -Version 5.1
[CmdletBinding(DefaultParameterSetName = 'Run')]
param(
    [Parameter(Mandatory)][string]$Data,
    [string]$Sheet,
    [string]$Encoding = 'utf-8',
    [string]$Mapping,
    [string]$Key,
    [switch]$GroupByTable,
    [string]$TableField,
    [Parameter(Mandatory, ParameterSetName = 'Validate')][switch]$ValidateOnly,
    [Parameter(Mandatory, ParameterSetName = 'Run')][string]$Source,
    [Parameter(Mandatory, ParameterSetName = 'Run')][string]$Output,
    [Parameter(ParameterSetName = 'Run')][ValidateRange(0, 999)][int]$Artboard,
    [ValidateRange(1, 999)][int]$Columns = 5,
    [Parameter(ParameterSetName = 'Run')][ValidateRange(0.0, 1000.0)][double]$GapXmm = 10,
    [Parameter(ParameterSetName = 'Run')][ValidateRange(0.0, 1000.0)][double]$GapYmm = 10
)

$ErrorActionPreference = 'Stop'
. "$PSScriptRoot/validate_data.ps1"

function Get-TableLayout($DataTable,[int]$Capacity) {
    $valueIndex = [array]::IndexOf($DataTable.columns, $DataTable.tableColumn)
    $groups = [Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
    foreach ($row in $DataTable.rows) {
        $value = $row.values[$valueIndex]
        $label = $value
        $number = ''
        $kind = 1
        if (!$value) {
            $key = 'missing'
            $label = '待确认'
            $kind = 2
        } elseif ($value.Trim() -match '^(?:Table[ ]+)?([1-9][0-9]*|0)$|^([1-9][0-9]*|0)[ ]*号桌$') {
            $number = $Matches[1]
            if (!$number) { $number = $Matches[2] }
            $key = "number:$number"
            $label = $number
            $kind = 0
        } else {
            $key = "literal:$value"
        }

        if (!$groups.ContainsKey($key)) {
            $groups.Add($key, @{
                table = $label; kind = $kind; number = $number; firstRow = $row.row
                records = [Collections.Generic.List[object]]::new()
            })
        }
        $groups[$key].records.Add($row)
    }

    $ordered = [Collections.Generic.List[object]]::new()
    $summary = [Collections.Generic.List[object]]::new()
    $firstLine = 0
    $sorted = $groups.Values | Sort-Object -Property { $_.kind }, { $_.number.Length }, { $_.number }, { $_.firstRow }
    foreach ($group in $sorted) {
        $count = $group.records.Count
        $lineCount = [int][Math]::Ceiling($count / $Capacity)
        for ($i = 0; $i -lt $count; $i++) {
            $row = $group.records[$i]
            $row.gridSlot = ($firstLine * $Capacity) + $i
            $ordered.Add($row)
        }
        $summary.Add([ordered]@{
            table = $group.table
            needsConfirmation = $group.kind -eq 2
            people = $count
            rows = $lineCount
            artboards = $count
            sourceRows = @($group.records | ForEach-Object { $_.row })
        })
        $firstLine += $lineCount
    }
    @{ rows = $ordered.ToArray(); groups = $summary.ToArray(); valueIndex = $valueIndex }
}

try {
    if ($TableField -and !$GroupByTable) { throw '-TableField requires -GroupByTable.' }
    $dataPath = (Get-Item -LiteralPath $Data).FullName
    $table = Get-LayoutData -Path $dataPath -Sheet $Sheet -Encoding $Encoding -Mapping $Mapping -Key $Key -GroupByTable:$GroupByTable -TableField $TableField
    $report = [ordered]@{
        schemaVersion = 1
        ok = $true
        data = $dataPath
        sheet = $Sheet
        inputRecords = $table.rows.Count
        duplicateRecords = 0
        duplicateKeys = 0
        keyTarget = $table.keyTarget
        mapping = @($table.columns | Select-Object @{n='header';e={$_.header}}, @{n='target';e={$_.target}})
        blankRows = $table.blankRows
        ignoredHeaders = $table.ignoredHeaders
    }
    $missingTableValueIndex = -1
    if ($GroupByTable) {
        $grouped = Get-TableLayout $table $Columns
        $table.rows = $grouped.rows
        $missingTableValueIndex = $grouped.valueIndex
        $report.tableField = $table.tableColumn.header
        $report.tableGroups = $grouped.groups
    }
    if ($ValidateOnly) {
        $report | ConvertTo-Json -Depth 12
        return
    }

    $sourceFile = Get-Item -LiteralPath $Source
    $destination = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Output)
    $outputFolder = [IO.Path]::GetDirectoryName($destination)
    $reportPath = [IO.Path]::ChangeExtension($destination, '.layout-report.json')
    if ($sourceFile.PSIsContainer -or $sourceFile.Extension -ine '.ai' -or
        [IO.Path]::GetExtension($destination) -ine '.ai') { throw 'Source and output must be .ai files.' }
    if (![IO.Directory]::Exists($outputFolder)) { throw 'Create the requested output folder first.' }
    if ((Test-Path -LiteralPath $destination) -or (Test-Path -LiteralPath $reportPath)) {
        throw 'Choose an unused output path. The AI and report destinations must both be free.'
    }
    if (!(Get-Process -Name Illustrator -ErrorAction SilentlyContinue)) {
        throw 'Illustrator is not running. Open Illustrator and the saved template first.'
    }

    $sourceHash = (Get-FileHash -LiteralPath $sourceFile.FullName -Algorithm SHA256).Hash
    $stagePrefix = Join-Path $outputFolder ('.illustrator-layout-' + [Guid]::NewGuid().ToString('N'))
    $stageAi = $stagePrefix + '.ai'
    $stageReport = $stagePrefix + '.json'
    $aiPublished = $false
    $reportPublished = $false
    try {
        [IO.File]::Copy($sourceFile.FullName, $stageAi, $false)
        if ((Get-FileHash -LiteralPath $stageAi -Algorithm SHA256).Hash -cne $sourceHash) {
            throw 'The source file changed while making the working copy.'
        }
        $plan = @{
            source = $sourceFile.FullName
            stage = $stageAi
            artboardIndex = if ($PSBoundParameters.ContainsKey('Artboard')) { $Artboard } else { $null }
            columnsPerRow = $Columns
            gapX = $GapXmm * 72 / 25.4
            gapY = $GapYmm * 72 / 25.4
            missingTableValueIndex = $missingTableValueIndex
            columns = $table.columns
            rows = $table.rows
        }
        $payload = ConvertTo-Json -InputObject $plan -Depth 12 -Compress
        $payload = [regex]::Replace($payload, '[^\x00-\x7F]', {
            param($match)
            '\u{0:x4}' -f [int][char]$match.Value
        })
        $body = [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'batch_layout.jsx'))
        $script = "(function () {" + [Environment]::NewLine + $body +
            [Environment]::NewLine + 'return layoutJson(runBatchLayout(' + $payload + '));' + [Environment]::NewLine + '}());'
        $encoded = [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($script))
        # Windows PowerShell runs the .NET Framework COM attach API without launching Illustrator.
        $comCommand = @'
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)
$script = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String([Console]::In.ReadToEnd()))
$app = [Runtime.InteropServices.Marshal]::GetActiveObject('Illustrator.Application')
try {
    [Console]::WriteLine([string]$app.DoJavaScript($script, [Type]::Missing, 1))
} finally {
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
}
'@
        $command = [Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($comCommand))
        $previousEncoding = [Console]::OutputEncoding
        try {
            [Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)
            $raw = $encoded | & "$env:SystemRoot/System32/WindowsPowerShell/v1.0/powershell.exe" -NoLogo -NoProfile -NonInteractive -EncodedCommand $command
            if ($LASTEXITCODE -ne 0 -or !$raw) { throw 'Illustrator COM did not return a verified result.' }
        } finally { [Console]::OutputEncoding = $previousEncoding }
        $result = ConvertFrom-Json -InputObject ($raw -join [Environment]::NewLine)
        if (!$result.ok) { throw "Illustrator stopped: $($result.error) (JSX line $($result.line))." }
        $produced = @($result.records | ForEach-Object { $_.sourceRow })
        if ($produced.Count -ne $table.rows.Count -or
            ($produced -join ',') -cne (($table.rows | ForEach-Object { $_.row }) -join ',') -or
            $result.finalArtboards -ne ($result.originalArtboards + $table.rows.Count)) {
            throw 'Illustrator results do not match the input rows and expected artboard count.'
        }
        if ($sourceHash -cne (Get-FileHash -LiteralPath $sourceFile.FullName -Algorithm SHA256).Hash) {
            throw 'The source on disk changed during execution.'
        }
        $report.source = $sourceFile.FullName
        $report.output = $destination
        $report.report = $reportPath
        $report.sourceHashUnchanged = $true
        $report.missingRecords = 0
        $report.generatedArtboards = $produced.Count
        $report.layout = @{ columns = $Columns; gapXmm = $GapXmm; gapYmm = $GapYmm }
        $report.illustrator = $result
        $json = $report | ConvertTo-Json -Depth 12
        $stream = [IO.File]::Open($stageReport, [IO.FileMode]::CreateNew)
        try {
            $bytes = [Text.UTF8Encoding]::new($false).GetBytes($json)
            $stream.Write($bytes, 0, $bytes.Length)
        } finally { $stream.Dispose() }
        [IO.File]::Move($stageAi, $destination)
        $aiPublished = $true
        [IO.File]::Move($stageReport, $reportPath)
        $reportPublished = $true
    } finally {
        if ($aiPublished -and !$reportPublished) { [IO.File]::Delete($destination) }
        [IO.File]::Delete($stageAi)
        [IO.File]::Delete($stageReport)
    }
    $json
} catch {
    [Console]::Error.WriteLine((@{ ok = $false; error = $_.Exception.Message } | ConvertTo-Json -Compress))
    exit 1
}
