$ErrorActionPreference = "Stop"
$payload = [Convert]::FromBase64String([Console]::In.ReadToEnd())
$request = [Text.Encoding]::UTF8.GetString($payload) | ConvertFrom-Json
$excel = $null
$book = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $excel.AutomationSecurity = 3
    $book = $excel.Workbooks.Open($request.Path, 0, $false)
    $model = $book.Model
    $model.Initialize()
    foreach ($name in $request.Plan.Tables) {
        $found = $false
        foreach ($sheet in $book.Worksheets) {
            foreach ($table in $sheet.ListObjects) {
                if ($table.Name -eq $name) { $found = $true }
            }
        }
        if (-not $found) { throw "Unknown workbook table $name" }
        $null = $book.Connections.Add2("WorksheetConnection_$name", "", "WORKSHEET;" + $book.FullName, $name, 7, $true, $false)
    }
    $excel.CalculateUntilAsyncQueriesDone()
    foreach ($rel in $request.Plan.Relationships) {
        $foreign = $model.ModelTables.Item($rel.ForeignTable).ModelTableColumns.Item($rel.ForeignColumn)
        $primary = $model.ModelTables.Item($rel.PrimaryTable).ModelTableColumns.Item($rel.PrimaryColumn)
        $null = $model.ModelRelationships.Add($foreign, $primary)
    }
    foreach ($spec in $request.Plan.Measures) {
        $target = $model.ModelTables.Item($spec.Table)
        $existing = $null
        foreach ($measure in $model.ModelMeasures) {
            if ($measure.Name -eq $spec.Name) { $existing = $measure }
        }
        if ($null -eq $existing) {
            $null = $model.ModelMeasures.Add($spec.Name, $target, $spec.Formula, $model.ModelFormatGeneral, "")
        } else {
            if ($existing.AssociatedTable.Name -ne $spec.Table) { throw "Measure belongs to another table" }
            $existing.Formula = $spec.Formula
        }
    }
    $book.Save()
} finally {
    try {
        if ($null -ne $book) { $book.Close($false) }
    } finally {
        if ($null -ne $excel) { $excel.Quit() }
    }
}
