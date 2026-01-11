function Get-CsvData([string]$csvPath)
{
    $delimiter = Get-CSVDelimiter($csvPath)
    if (Test-Path -Path $csvPath -PathType Leaf) {
        $data = Import-Csv -Path $csvPath -Delimiter $delimiter
        return $data
    }
    else {
        Write-Host "CSV file not found: $csvPath"
        return $null
    }
}

function Get-CsvHeaders($data)
{
    return $data | Get-Member -MemberType Properties | Select-Object -ExpandProperty Name
}

function Get-CSVDelimiter([string]$filePath) 
{
    $delimiters = @(',', ';', "\t")  # Common CSV delimiters

    # Read the first line from the file
    $firstLine = Get-Content -Path $filePath -TotalCount 1

    foreach ($delimiter in $delimiters) {
        $delimiterCount = ($firstLine -split $delimiter).Count - 1
        if ($delimiterCount -ge 2) {
            return $delimiter
        }
    }

    # If no delimiter is detected, return $null or raise an error
    return $null
}