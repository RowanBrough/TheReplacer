param([string]$root)

$mod_directoryFunctions = Join-Path -Path $root -ChildPath "modules\directoryFunctions.psm1"
$mod_csvFunctions = Join-Path -Path $root -ChildPath "modules\csvFunctions.psm1"
$mod_wordFunctions = Join-Path -Path $root -ChildPath "modules\wordFunctions.psm1"
$mod_menuFunctions = Join-Path -Path $root -ChildPath "modules\menuFunctions.psm1"

Import-Module -Name $mod_directoryFunctions
Import-Module -Name $mod_csvFunctions
Import-Module -Name $mod_wordFunctions
Import-Module -Name $mod_menuFunctions

# Construct the full path to the template directory
$templatePath = Join-Path -Path $root -ChildPath "templates"
# Search for .docx files
$docxFiles = Get-ChildItem -Path $templatePath -Recurse -Filter "*.docx"
# Check if any .docx files were found
if ($docxFiles.Count -eq 0) {
    Write-Host "Error: No .docx template files were found." -ForegroundColor Red
    return
}

$items = @()
# Display the list of .docx files and ask the user to select one
Write-Host "Select a template file:"
for ($i = 0; $i -lt $docxFiles.Count; $i++) {
    $filenameWithoutExtension = [System.IO.Path]::GetFileNameWithoutExtension($docxFiles[$i].Name)
    $items += $filenameWithoutExtension
}
$templateName = Menu $items "Please select a template?"
$templateFile = $templatePath + "\" + $templateName + ".docx"

Write-Host "Running Word Replacement Application :)" -BackgroundColor Blue

# Define output directory
$outputDirectory = Join-Path -Path $root -ChildPath "output\$templateName\"
Add-DirectoryPath $outputDirectory

# Get data from the CSV file
$csvPath = Join-Path -Path $root -ChildPath "data.csv"
$data = Get-CsvData $csvPath

if ($null -eq $data) {
    Write-Host "Error: Unable to load CSV data." -ForegroundColor Red
    return
}

$placeholders = Get-CsvHeaders $data

# Create a new instance/object of MS Word
$MSWord = New-Object -ComObject Word.Application

foreach ($row in $data) {
    try {
        $cloneFile = Copy-Template $templateFile $row.Name.Trim() $outputDirectory $templateName

        $MSWordDoc = $MSWord.Documents.Open($cloneFile)

        if ($null -eq $MSWordDoc) {
            Write-Host "Error: Unable to load the Word document." -ForegroundColor Red
            return
        }

        $replacedItems = @()
        foreach ($placeholder in $placeholders) {
            $findText = $placeholder.Trim()
            $replace = $row.$placeholder.Trim()
            $replaceSuccessful = Update-WordDocument $MSWordDoc $findText $replace
            if($replaceSuccessful) {
                $replacedItems += "$findText to $replace"
            }
        }
    } catch {
        Write-Host "Error: An error occurred while processing the document - $_" -ForegroundColor Red
        Close-Document $MSWordDoc
        Close-Word $MSWord
    } finally {
        $delimiter = ","
        $joinedString = $replacedItems -join $delimiter

        Write-Host "Success: Created $cloneFile and replaced the following words: $joinedString." -ForegroundColor Green
        Save-Document $MSWordDoc
        Close-Document $MSWordDoc
    }
}

try {
    $count = 0
    $createdPdfs = @()
    Get-ChildItem -Path $outputDirectory -Filter *.doc? | ForEach-Object {
        $MSWordDoc = $MSWord.Documents.Open($_.FullName)
        $pdf_filename = "$($_.DirectoryName)\$($_.BaseName).pdf"
        Write-Host "Processing: " + $pdf_filename  -ForegroundColor Blue

        $MSWordDoc.SaveAs([ref] $pdf_filename, [ref] 17)
        Close-Document $MSWordDoc
        $count++
        $createdPdfs += $pdf_filename
    }
} catch {
    Write-Host "Error: An error occurred while processing the PDF - $_"  -ForegroundColor Red
    Close-Document $MSWordDoc
    Close-Word $MSWord
} finally {
    $delimiter = "`n"
    $joinedString = $createdPdfs -join $delimiter

    Write-Host "Success: Converted $count files to PDF: $joinedString" -ForegroundColor Green
    Close-Word $MSWord
}