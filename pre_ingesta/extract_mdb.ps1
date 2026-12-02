param([Parameter(Mandatory=$true)][string]$RequestPath)
$ErrorActionPreference = 'Stop'
$conn = $null
$command = $null
$adapter = $null
$data = $null
$utf8 = New-Object System.Text.UTF8Encoding($false)
[Console]::OutputEncoding = $utf8

function Export-TableCsv([System.Data.DataTable]$data, [string]$path) {
    if ($data.Rows.Count -eq 0) {
        $data.NewRow() | ConvertTo-Csv -Delimiter ',' -NoTypeInformation |
            Select-Object -First 1 | Set-Content -LiteralPath $path -Encoding UTF8
        return
    }
    $culture = [System.Globalization.CultureInfo]::InvariantCulture
    $data | ForEach-Object {
        $row = $_
        $fields = [ordered]@{}
        foreach ($column in $data.Columns) {
            $value = $row[$column]
            if ($value -is [datetime]) { $value = $value.ToString('o', $culture) }
            elseif ($value -is [bool]) { $value = $value.ToString().ToLowerInvariant() }
            elseif ($value -is [System.IFormattable]) { $value = $value.ToString($null, $culture) }
            $fields[$column.ColumnName] = $value
        }
        [pscustomobject]$fields
    } | Export-Csv -LiteralPath $path -Delimiter ',' -NoTypeInformation -Encoding UTF8
}

try {
    $request = Get-Content -LiteralPath $RequestPath -Raw -Encoding UTF8 | ConvertFrom-Json
    $actual = if ([IntPtr]::Size -eq 4) { 'x86' } else { 'x64' }
    if ($actual -ne $request.architecture) { throw "PowerShell architecture is $actual; expected $($request.architecture)." }
    $failures = @()
    foreach ($provider in $request.providers) {
        try {
            $builder = New-Object System.Data.OleDb.OleDbConnectionStringBuilder
            $builder['Provider'] = [string]$provider
            $builder['Data Source'] = [string]$request.source
            $builder['Mode'] = 'Read'
            $conn = New-Object System.Data.OleDb.OleDbConnection($builder.ConnectionString)
            $conn.Open()
            break
        } catch {
            $failures += "$provider ($actual): $($_.Exception.Message)"
            if ($conn) { $conn.Dispose(); $conn = $null }
        }
    }
    if (-not $conn) { throw "No usable provider. Install Jet/ACE matching $actual or change mdb_architecture. $($failures -join ' | ')" }
    $schema = $conn.GetSchema('Tables')
    $tables = @($schema.Rows | Where-Object {
        $_.TABLE_TYPE -eq 'TABLE' -and $_.TABLE_NAME -notmatch '^(MSys|USys|~)'
    } | ForEach-Object { [string]$_.TABLE_NAME } | Sort-Object -CaseSensitive)
    $outputs = @()
    if ($request.operation -in @('extract', 'headers')) {
        $index = 0
        foreach ($table in $request.tables) {
            if (-not ($tables -ccontains $table)) { throw "Requested table does not exist: $table" }
            $command = $conn.CreateCommand()
            $escaped = $table.Replace(']', ']]')
            $command.CommandText = "SELECT * FROM [$escaped]"
            if ($request.operation -eq 'headers') { $command.CommandText += ' WHERE 1 = 0' }
            $adapter = New-Object System.Data.OleDb.OleDbDataAdapter($command)
            $data = New-Object System.Data.DataTable
            [void]$adapter.Fill($data)
            $filename = "raw-$index.csv"
            Export-TableCsv $data (Join-Path $request.directory $filename)
            $data.Dispose(); $data = $null
            $adapter.Dispose(); $adapter = $null
            $command.Dispose(); $command = $null
            $outputs += @{ table = $table; file = $filename }
            $index++
        }
    } elseif ($request.operation -ne 'inspect') { throw 'Unknown operation' }
    $manifest = @{ tables = @($tables); outputs = @($outputs); architecture = $actual }
    [System.IO.File]::WriteAllText($request.manifest, ($manifest | ConvertTo-Json -Depth 8), $utf8)
    exit 0
} catch {
    [Console]::Error.WriteLine($_.Exception.Message)
    exit 1
} finally {
    if ($null -ne $data) { $data.Dispose() }
    if ($adapter) { $adapter.Dispose() }
    if ($command) { $command.Dispose() }
    if ($conn) { $conn.Close(); $conn.Dispose() }
}
