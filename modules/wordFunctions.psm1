$matchCase = $false 
$matchWholeWord = $true 
$matchWildCards = $false 
$matchSoundsLike = $false 
$matchAllWordForms = $false
$forward = $true 
$wrap = 1 
$format = $false 
$replace = 2
$replaceSuccessful = $false

function Copy-Template([string]$templatePath, [string]$name, [string] $outputDirectory, [string] $suffix) {
    try {
        $fileName = $name -replace '\s',' '
        $cloneFile = Join-Path -Path $outputDirectory -ChildPath ($fileName + " " + $suffix + ".docx")
        Copy-Item -Path $templatePath -Destination $cloneFile -Force
     } catch {
        Write-Host "Error: Failed to clone the document - $_" -ForegroundColor Red
    }
    
    return $cloneFile
}

function Update-WordDocument([System.__ComObject]$MSWordDoc, [string]$findText, [string] $replaceWith) {
    $textToReplace = "{{$findText}}"
    $mainReplaceSuccessful = Update-MainContent $MSWordDoc $textToReplace $replaceWith
    $headerReplaceSuccessful = Update-HeaderContent  $MSWordDoc $textToReplace $replaceWith
    $footerReplaceSuccessful = Update-FooterContent  $MSWordDoc $textToReplace $replaceWith
    $textboxesSuccessful = Update-TextboxesContent  $MSWordDoc $textToReplace $replaceWith

    if ($mainReplaceSuccessful -or $headerReplaceSuccessful -or $footerReplaceSuccessful -or $textboxesSuccessful) {
        return $true
    }
}

function Update-MainContent([System.__ComObject]$MSWordDoc, [string]$findText, [string] $replaceWith) {
    try {
        return $MSWordDoc.Content.Find.Execute($findText, $matchCase, $matchWholeWord, $matchWildCards, $matchSoundsLike, $matchAllWordForms, $forward, $wrap, $format, $replaceWith, $replace)
    }
    catch {
        Write-Host "Error: Failed to replace in main content - $_" -ForegroundColor Red
        return $false
    }
}

function Update-HeaderContent([System.__ComObject]$MSWordDoc, [string]$findText, [string] $replaceWith) {
        try {
            $replaceSuccessful = $false
            $headerIndex = 1

            foreach ($section in $MSWordDoc.Sections) {
                for ($headerIndex = 1; $headerIndex -le $section.headers.Count; $headerIndex++) {
                    $header = $section.Headers.Item($headerIndex)
                    if ($header.Range.Text -ne "" -and $header.Range.Text -match $findText) {
                        $replaced = $header.Range.Find.Execute($findText, $matchCase, $matchWholeWord, $matchWildCards, $matchSoundsLike, $matchAllWordForms, $forward, $wrap, $format, $replaceWith, $replace)
                        if($replaced) {
                            $replaceSuccessful = $replaced
                        }
                    }
                }
            }
        } catch {
            $replaceSuccessful = $false
                Write-Host "Error: Failed to replace in header content - $_" -ForegroundColor Red
        }
        return $replaceSuccessful
}

function Update-FooterContent([System.__ComObject]$MSWordDoc, [string]$findText, [string] $replaceWith) {
        try {
            $replaceSuccessful = $false
            $footerIndex = 1

            foreach ($section in $MSWordDoc.Sections) {
                for ($footerIndex = 1; $footerIndex -le $section.Footers.Count; $footerIndex++) {
                    $footer = $section.Footers.Item($footerIndex)
                    if ($footer.Range.Text -ne "" -and $footer.Range.Text -match $findText) {
                        $replaced = $footer.Range.Find.Execute($findText, $matchCase, $matchWholeWord, $matchWildCards, $matchSoundsLike, $matchAllWordForms, $forward, $wrap, $format, $replaceWith, $replace)
                        if($replaced) {
                            $replaceSuccessful = $replaced
                        }
                    }
                }
            }
        } catch {
            $replaceSuccessful = $false
                Write-Host "Error: Failed to replace in footer content - $_" -ForegroundColor Red
        }
        return $replaceSuccessful
}

function Update-TextboxesContent([System.__ComObject]$MSWordDoc, [string]$findText, [string] $replaceWith) {
    $replaceSuccessful = $false
    try {
        foreach ($shape in $MSWordDoc.Content.Shapes) {
            if ($shape.Type -eq [Microsoft.Office.Core.MsoShapeType]::msoTextBox) {
                $textBox = $shape.TextFrame.TextRange
                $replaced = $textBox.Text.Find.Execute($findText, $matchCase, $matchWholeWord, $matchWildCards, $matchSoundsLike, $matchAllWordForms, $forward, $wrap, $format, $replaceWith, $replace)
                if($replaced) {
                    $replaceSuccessful = $replaced
                }
            }
        }
     }
    catch {
        Write-Host "Error: Failed to replace in textbox content - $_" -ForegroundColor Red
    }
    return $replaceSuccessful
}

function Save-Document([System.__ComObject]$MSWordDoc) {
    try {
        $MSWordDoc.Save()
    } catch {
        Write-Host "Error: Failed to save the document - $_" -ForegroundColor Red
    }
}

function Save-DocumentsAsPDF([System.__ComObject]$MSPdfDoc, [string] $pdfFile) {
    try {
        $MSPdfDoc.SaveAs([ref]$pdfFile, [ref]17)  # 17 is the PDF format
    } catch {
        Write-Host "Error: Failed to save the PDF - $_" -ForegroundColor Red
    }
}

function Close-Document($doc) {
    try {
        $doc.Close($false)
    } catch {
        Write-Host "Error: An error occurred while closing the document - $_" -ForegroundColor Red
    }
}

function Close-Word($word) {
    try {
        # CleanUp
        $word.Quit()
        $null = [System.Runtime.InteropServices.Marshal]::ReleaseComObject([System.__ComObject]$word)
        [gc]::Collect()
        [gc]::WaitForPendingFinalizers()
        Remove-Variable word
    } catch {
        Write-Host "Error: An error occurred while closing the Word application - $_" -ForegroundColor Red
    }
}