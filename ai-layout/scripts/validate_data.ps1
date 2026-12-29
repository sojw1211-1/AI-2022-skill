#requires -Version 5.1
function Read-LayoutCsv($Path, $Encoding) {
    if ($PSVersionTable.PSEdition -eq 'Desktop') {
        Add-Type -AssemblyName Microsoft.VisualBasic
    } else {
        Add-Type -AssemblyName Microsoft.VisualBasic.Core
        [Text.Encoding]::RegisterProvider([Text.CodePagesEncodingProvider]::Instance)
    }
    $decoder = [Text.Encoding]::GetEncoding($Encoding,
        [Text.EncoderFallback]::ExceptionFallback, [Text.DecoderFallback]::ExceptionFallback)
    $reader = [Microsoft.VisualBasic.FileIO.TextFieldParser]::new($Path, $decoder, $true)
    try {
        $reader.SetDelimiters(',')
        $reader.HasFieldsEnclosedInQuotes = $true
        $reader.TrimWhiteSpace = $false
        $record = 0
        while (!$reader.EndOfData) {
            $cells = $reader.ReadFields()
            $record++
            @{ row = $record; cells = $cells }
        }
    } finally { $reader.Dispose() }
}

function Read-LayoutXml($Archive, $Part) {
    $entry = $Archive.GetEntry($Part)
    if (!$entry -or $entry.Length -gt 32MB) { throw "Missing or oversized XLSX part '$Part'." }
    $stream = $entry.Open()
    try {
        $settings = [Xml.XmlReaderSettings]::new()
        $settings.DtdProcessing = [Xml.DtdProcessing]::Prohibit
        $settings.XmlResolver = $null
        $reader = [Xml.XmlReader]::Create($stream, $settings)
        try {
            $xml = [Xml.XmlDocument]::new()
            $xml.XmlResolver = $null
            $xml.Load($reader)
            return $xml
        } finally { $reader.Dispose() }
    } finally { $stream.Dispose() }
}

function Join-LayoutXmlText($Node) {
    if (!$Node) { return '' }
    $segments = $Node.SelectNodes("./*[local-name()='t'] | ./*[local-name()='r']/*[local-name()='t']")
    $text = ($segments | ForEach-Object { $_.InnerText }) -join ''
    [regex]::Replace($text, '_x([0-9A-Fa-f]{4})_', {
        param($match)
        [string][char][Convert]::ToInt32($match.Groups[1].Value, 16)
    })
}

function Read-LayoutExcel($Path, $Sheet) {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $workbook = Read-LayoutXml $zip 'xl/workbook.xml'
        $sheets = @($workbook.SelectNodes("/*[local-name()='workbook']/*[local-name()='sheets']/*[local-name()='sheet']"))
        if ($Sheet) { $sheets = @($sheets | Where-Object { $_.GetAttribute('name') -ceq $Sheet }) }
        if ($sheets.Count -ne 1) { throw 'Specify -Sheet with the exact worksheet name for a workbook with multiple sheets.' }
        $id = ($sheets[0].Attributes | Where-Object { $_.LocalName -eq 'id' }).Value
        $rels = Read-LayoutXml $zip 'xl/_rels/workbook.xml.rels'
        $rel = @($rels.DocumentElement.ChildNodes | Where-Object {
            $_ -is [Xml.XmlElement] -and $_.GetAttribute('Id') -ceq $id -and
            $_.GetAttribute('Type').EndsWith('/worksheet') -and $_.GetAttribute('TargetMode') -ne 'External'
        })
        if ($rel.Count -ne 1) { throw 'The selected sheet is not an internal worksheet.' }
        $target = $rel[0].GetAttribute('Target')
        $part = [Uri]::new([Uri]'https://workbook.invalid/xl/workbook.xml', $target)
        if ($part.Host -ne 'workbook.invalid' -or $part.AbsolutePath -notlike '/xl/*') {
            throw 'Unexpected XLSX worksheet path.'
        }
        $worksheet = Read-LayoutXml $zip ([Uri]::UnescapeDataString($part.AbsolutePath.TrimStart('/')))
        $strings = [Collections.Generic.List[string]]::new()
        if ($zip.GetEntry('xl/sharedStrings.xml')) {
            $shared = Read-LayoutXml $zip 'xl/sharedStrings.xml'
            foreach ($item in $shared.DocumentElement.SelectNodes("./*[local-name()='si']")) {
                $strings.Add((Join-LayoutXmlText $item))
            }
        }
        $styles = @()
        if ($zip.GetEntry('xl/styles.xml')) {
            $styleXml = Read-LayoutXml $zip 'xl/styles.xml'
            $styles = @($styleXml.DocumentElement.SelectNodes("./*[local-name()='cellXfs']/*[local-name()='xf']"))
        }

        $previousLine = 0
        foreach ($row in $worksheet.DocumentElement.SelectNodes("./*[local-name()='sheetData']/*[local-name()='row']")) {
            $line = [int]$row.GetAttribute('r')
            if ($line -le $previousLine) { throw 'XLSX rows are missing coordinates, duplicated or out of order.' }
            $previousLine = $line
            $indexed = @{}
            $width = 0
            foreach ($cell in $row.SelectNodes("./*[local-name()='c']")) {
                if ($cell.GetAttribute('r') -cnotmatch '^([A-Z]{1,3})([1-9][0-9]*)$' -or [int]$Matches[2] -ne $line) {
                    throw "Invalid XLSX cell coordinate on row $line."
                }
                $column = 0
                foreach ($letter in $Matches[1].ToCharArray()) { $column = 26 * $column + [int]$letter - 64 }
                if ($column -gt 16384 -or $indexed.ContainsKey($column)) { throw "Invalid XLSX column on row $line." }
                $type = $cell.GetAttribute('t')
                $value = $cell.SelectSingleNode("./*[local-name()='v']").InnerText
                if ($cell.SelectSingleNode("./*[local-name()='f']") -or $type -eq 'e') {
                    $value = @{ error = 'formula or Excel error' }
                } elseif ($type -eq 'inlineStr') {
                    $value = Join-LayoutXmlText ($cell.SelectSingleNode("./*[local-name()='is']"))
                } elseif ($type -eq 's') {
                    $index = 0
                    if (![int]::TryParse($value, [ref]$index) -or $index -lt 0 -or $index -ge $strings.Count) {
                        throw "Invalid shared string on row $line."
                    }
                    $value = $strings[$index]
                } elseif ($value -and $type -in '', 'n') {
                    $styleIndex = 0
                    $style = $cell.GetAttribute('s')
                    if ($style -and (![int]::TryParse($style, [ref]$styleIndex) -or $styleIndex -lt 0 -or $styleIndex -ge $styles.Count)) {
                        throw "Invalid Excel style on row $line."
                    }
                    if ($styles.Count -and $styles[$styleIndex].GetAttribute('numFmtId') -notin '0', '49') {
                        $value = @{ error = 'formatted number; convert the displayed value to Excel text' }
                    }
                } elseif ($value -and $type -notin 'str', '', 'n') {
                    $value = @{ error = 'unsupported Excel cell type; convert the value to Excel text' }
                }
                if ($null -ne $value -and $value -cne '') {
                    $indexed[$column] = $value
                    $width = [Math]::Max($width, $column)
                }
            }
            $cells = [object[]]::new($width)
            foreach ($column in $indexed.Keys) { $cells[$column - 1] = $indexed[$column] }
            @{ row = $line; cells = $cells }
        }
    } finally { $zip.Dispose() }
}

function Get-LayoutHeaderKey([string]$Value) {
    $Value.Trim().Normalize([Text.NormalizationForm]::FormKC).ToLowerInvariant()
}

function Get-LayoutData {
    param(
        [Parameter(Mandatory)][string]$Path,
        [string]$Sheet,
        [string]$Encoding = 'utf-8',
        [string]$Mapping,
        [string]$Key,
        [switch]$GroupByTable,
        [string]$TableField
    )
    $file = Get-Item -LiteralPath $Path -ErrorAction Stop
    if ($file.PSIsContainer) { throw 'The data path must be a file.' }
    $aliases = @{
        name_zh = @('中文名','中文姓名','姓名','name_zh','chinese name','chinese_name')
        name_en = @('英文名','英文姓名','name_en','english name','english_name')
        table_no = @('桌号','台号','table_no','table number','table')
        id = @('编号','序号','id','no.')
        title = @('职位','职务','岗位','title','job title','position')
    }
    $manual = if ($Mapping) {
        $mappingText = Get-Content -Raw -LiteralPath $Mapping -Encoding utf8
        if (!$mappingText -or !$mappingText.TrimStart().StartsWith('{')) {
            throw 'Mapping JSON must be a nonempty object of header-to-target strings.'
        }
        ConvertFrom-Json -InputObject $mappingText
    }
    if ($Mapping -and ($manual -isnot [pscustomobject] -or !@($manual.PSObject.Properties).Count)) {
        throw 'Mapping JSON must be a nonempty object of header-to-target strings.'
    }
    $inputRows = switch ($file.Extension.ToLowerInvariant()) {
        '.csv' {
            if ($Sheet) { throw '-Sheet only applies to XLSX.' }
            Read-LayoutCsv $file.FullName $Encoding
        }
        '.xlsx' { Read-LayoutExcel $file.FullName $Sheet }
        default { throw 'Supported data formats are .xlsx and comma-separated .csv.' }
    }
    $headers = [ordered]@{}
    $columns = [Collections.Generic.List[object]]::new()
    $keys = [Collections.Generic.Dictionary[string,int]]::new([StringComparer]::OrdinalIgnoreCase)
    $seen = [Collections.Generic.Dictionary[string,int]]::new([StringComparer]::OrdinalIgnoreCase)
    $rows = [Collections.Generic.List[object]]::new()
    $blankRows = [Collections.Generic.List[int]]::new()
    $errors = [Collections.Generic.List[string]]::new()
    $headerFound = $false
    $keyTarget = ''
    $tableColumn = $null
    foreach ($row in $inputRows) {
        $cells = $row.cells
        if (!$headerFound) {
            if (!$cells.Count) { throw 'The first data record must contain headers.' }
            for ($i = 0; $i -lt $cells.Count; $i++) {
                if ($cells[$i] -isnot [string] -or [string]::IsNullOrWhiteSpace($cells[$i])) {
                    throw "Missing or invalid header in column $($i + 1)."
                }
                $header = Get-LayoutHeaderKey $cells[$i]
                if ($headers.Contains($header)) { throw "Duplicate header '$($cells[$i])'." }
                $headers[$header] = @{ index = $i; header = $cells[$i] }
            }
            $selected = [ordered]@{}
            if ($manual) {
                foreach ($property in $manual.PSObject.Properties) {
                    $name = $property.Name
                    $header = Get-LayoutHeaderKey $name
                    if (!$headers.Contains($header) -or $selected.Contains($header) -or
                        $property.Value -isnot [string] -or [string]::IsNullOrWhiteSpace($property.Value)) {
                        throw "Unknown/duplicate mapping header or empty target for '$name'."
                    }
                    $selected[$header] = $property.Value
                }
            } else {
                foreach ($header in $headers.Keys) {
                    foreach ($canonical in $aliases.Keys) {
                        if ($header -in $aliases[$canonical]) { $selected[$header] = $canonical }
                    }
                }
            }
            $targets = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
            foreach ($header in $selected.Keys) {
                $target = $selected[$header]
                if (!$targets.Add($target) -or $target -match '[\p{Cc}\p{Zl}\p{Zp}]') {
                    throw "Duplicate or invalid target '$target'. Supply an explicit mapping to resolve it."
                }
                $columns.Add(@{ header = $headers[$header].header; index = $headers[$header].index; target = $target })
            }
            if (!$columns.Count) { throw 'No headers mapped. Supply a mapping JSON file.' }
            if ($Key) {
                $keyHeader = Get-LayoutHeaderKey $Key
                if (!$selected.Contains($keyHeader)) { throw '-Key must identify a mapped header.' }
                $keyTarget = $selected[$keyHeader]
            } elseif (!$manual -and $targets.Contains('id')) { $keyTarget = 'id' }
            if ($GroupByTable) {
                $tableMatches = if ($TableField) {
                    $columns | Where-Object { (Get-LayoutHeaderKey $_.header) -ceq (Get-LayoutHeaderKey $TableField) }
                } else {
                    $columns | Where-Object { $_.target -ieq 'table_no' -or (Get-LayoutHeaderKey $_.header) -in $aliases.table_no }
                }
                if (@($tableMatches).Count -ne 1) {
                    throw 'Table grouping requires one mapped table column. Use -TableField with its worksheet header.'
                }
                $tableColumn = @($tableMatches)[0]
            }
            $headerFound = $true
            continue
        }
        if (!@($cells | Where-Object { ![string]::IsNullOrWhiteSpace([string]$_) }).Count) {
            $blankRows.Add($row.row)
            continue
        }
        if ($cells.Count -gt $headers.Count) {
            $extra = @($cells[$headers.Count..($cells.Count - 1)] | Where-Object { ![string]::IsNullOrWhiteSpace([string]$_) })
            if ($extra.Count) { $errors.Add("Row $($row.row) has data beyond the header columns.") }
        }
        $values = [Collections.Generic.List[string]]::new()
        $identifier = ''
        foreach ($column in $columns) {
            $value = $cells[$column.index]
            if ($value -is [Collections.IDictionary]) {
                $errors.Add("Row $($row.row), '$($column.header)': $($value.error).")
            } elseif ($tableColumn -and $column.index -eq $tableColumn.index -and [string]::IsNullOrWhiteSpace($value)) {
                $value = ''
            } elseif ([string]::IsNullOrWhiteSpace($value) -or $value -match '[\p{Cc}\p{Zl}\p{Zp}]') {
                $errors.Add("Row $($row.row), '$($column.header)': empty or contains a control or line-break character.")
            }
            $values.Add([string]$value)
            if ($column.target -ceq $keyTarget) { $identifier = Get-LayoutHeaderKey ([string]$value) }
        }
        $signature = ConvertTo-Json -Compress -InputObject @($values | ForEach-Object { Get-LayoutHeaderKey $_ })
        if ($seen.ContainsKey($signature)) {
            $errors.Add("Duplicate records at rows $($seen[$signature]) and $($row.row).")
        } else { $seen[$signature] = $row.row }
        if ($identifier) {
            if ($keys.ContainsKey($identifier)) {
                $errors.Add("Duplicate key at rows $($keys[$identifier]) and $($row.row).")
            } else { $keys[$identifier] = $row.row }
        }
        $rows.Add(@{ row = $row.row; values = $values.ToArray() })
    }
    if (!$rows.Count) { $errors.Add('No data rows found.') }
    if ($rows.Count -gt 999) { $errors.Add('At most 999 records fit with the required original artboard.') }
    if ($errors.Count) { throw ($errors -join [Environment]::NewLine) }
    return @{
        columns = $columns.ToArray()
        rows = $rows.ToArray()
        blankRows = $blankRows.ToArray()
        ignoredHeaders = @($headers.Values | Where-Object { $_.index -notin $columns.index } | ForEach-Object { $_.header })
        keyTarget = $keyTarget
        tableColumn = $tableColumn
    }
}
