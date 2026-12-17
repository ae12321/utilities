# DataTableを行単位のPSCustomObjectに変換。DBNullは$nullに変換
function ConvertFrom-DataTable {
    param([Parameter(Mandatory)][System.Data.DataTable]$Table)

    foreach ($row in $Table.Rows) {
        # 列の順序を維持
        $properties = [ordered]@{}
        foreach ($column in $Table.Columns) {
            $value = $row[$column]
            if ($value -is [System.DBNull]) {
                $value = $null
            }
            $properties[$column.ColumnName] = $value
        }
        # 行単位でオブジェクトを出力
        [PSCustomObject]$properties
    }
}

# $records = @(ConvertFrom-DataTable -Table $table)
# foreach ($record in $records) {
#     Write-Host $record.Id
#     Write-Host $record.Name
# }
