$excelPath = Join-Path $PSScriptRoot "info.xlsx"
$templatePath = Join-Path $PSScriptRoot "pHII1SC.plantilla.docx"
$resultDirectoryPath = Join-Path $PSScriptRoot "results"
$excel = $null
$workbook = $null
$sheet = $null
$dataList = @()
$dateTag = "{{FECHA}}"
$dateFormated = $null
$word = $null

Function Set-DateFormated(){
    <#
    .DESCRIPTION
        This function returns the current date in the format "yyyy-MMM-dd" using the Spanish culture.
    .EXAMPLE
        PS> Set-DateFormated
        Output: "2024-Sep-30"
    #>
    $culture = [System.Globalization.CultureInfo]::GetCultureInfo("es-ES")
    $date = Get-Date
    $year = $date.ToString("yyyy", $culture)
    $month = $date.ToString("MMM", $culture)
    $day = $date.ToString("dd", $culture)
    $dateFormated = "$year-$($month.Substring(0,1).ToUpper() + $month.Substring(1))-$day"
    return $dateFormated
}

Function Open-ExcelFile($path) {
    <#    
    .DESCRIPTION
        This function opens an Excel file and returns the Excel application, workbook, and first sheet as COM objects.
    
    .PARAMETER path
        Path to the Excel file to open.
    #>

    # ===== Open Excel =====
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $workbook = $excel.Workbooks.Open($path)
    $sheet = $workbook.Sheets.Item(1)
    return @($excel, $workbook, $sheet)
}
Function Open-WordFile() {
    <#
    .DESCRIPTION
    This function creates and returns a new instance of the Word application COM object, with visibility set to false.
    #>
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    return $word
}
Function Close-ExcelFile($excel, $workbook) {
    <#    
    .DESCRIPTION
        This function closes the Excel workbook and application, releasing the COM objects to free up resources.
    
    .PARAMETER excel
        The Excel application COM object to close.
    
    .PARAMETER workbook
        The Excel workbook COM object to close.
    #>
    if ($null -ne $workbook) {
        $workbook.Close($false)
    }
    if ($null -ne $excel) {
        $excel.Quit()
    }
}
Function Close-WordFile($word) {
    <#    
    .DESCRIPTION
        This function quits the Word application, releasing the COM object to free up resources.
    
    .PARAMETER word
        The Word application COM object to quit.
    #>
    if ($null -ne $word) {
        $word.Quit()
    }
}
Function Get-Dimensions($usedRange) {
    <#    
    .DESCRIPTION
        This function takes an Excel range object and returns the number of rows and columns in that range.
    
    .PARAMETER usedRange
        Range object representing the used range in the Excel sheet.
    #>
    $rows = $usedRange.Rows.Count
    $cols = $usedRange.Columns.Count
    return @($rows, $cols)
}
Function Set-DataList($usedRange, $rows, $cols) {
    <#    
    .DESCRIPTION
    This function takes an Excel range object and its dimensions, and returns a list of hashtables where each hashtable represents a row of data with column headers as keys.
    
    .PARAMETER usedRange
    Range object representing the used range in the Excel sheet.
    
    .PARAMETER rows
    Number of rows in the used range.
    
    .PARAMETER cols
    Number of columns in the used range.
    #>

    $tags = @()
    for ($c = 1; $c -le $cols; $c++) {
        if ($usedRange.Cells.Item(1, $c).Text -ne "OutputFile") {
            $tags += ("{{"  + $usedRange.Cells.Item(1, $c).Text + "}}" )
        } else {
            $tags += "OutputFile"
        }
    }

    $dataList = @()
    for ($r = 2; $r -le $rows; $r++) {
        $data = @{}
        for ($c = 1; $c -le $cols; $c++) {
            $tag = $tags[$c - 1]
            $value = $usedRange.Cells.Item($r, $c).Text
            $data[$tag] = $value
        }
        $dataList += $data
    }
    return $dataList
}

function Remove-ComObjects {
    <#    
    .DESCRIPTION
    This function takes an array of COM objects, releases them, and forces garbage collection to clean up resources.
    #>

    param (
        [object[]]$Objects
    )

    foreach ($obj in $Objects) {
        if ($null -ne $obj) {
            try {
                [System.Runtime.InteropServices.Marshal]::ReleaseComObject($obj) | Out-Null
            } catch {}
        }
    }

    [gc]::Collect()
    [gc]::WaitForPendingFinalizers()
}

Function findAndReplace($Text, $Find, $ReplaceWith) {
    <#    
    .DESCRIPTION
    This function performs a find and replace operation on a given text object using specified parameters for matching and replacement.
    
    .PARAMETER Text
    The text object on which to perform the find and replace operation.
    
    .PARAMETER Find
    The text to find in the text object.
    
    .PARAMETER ReplaceWith
    The text to replace the found text with in the text object.
    #>

    # Set find and replace parameters
    $matchCase = $true
    $matchWholeWord = $true
    $matchWildcards = $false
    $matchSoundsLike = $false
    $matchAllWordForms = $false
    $forward = $true
    $findWrap = 1
    $format = $false
    $replace = 2

    $Text.Execute($Find, $matchCase, $matchWholeWord, $matchWildCards, `
                  $matchSoundsLike, $matchAllWordForms, $forward, $findWrap, `
                  $format, $ReplaceWith, $replace) > $null
}

Function findAndReplaceWholeDoc($Document, $Find, $ReplaceWith) {
    <#    
    .DESCRIPTION
    This function performs a find and replace operation across the entire document, including headers, footers, and text boxes, using specified parameters for matching and replacement.
    
    .PARAMETER Document
    The Word document object on which to perform the find and replace operation.
    
    .PARAMETER Find
    The text to find in the document.
    
    .PARAMETER ReplaceWith
    The text to replace the found text with in the document.
    #>

    # Find and replace in main document
    $findReplace = $Document.Content.Find
    findAndReplace -Text $findReplace -Find $Find -ReplaceWith $ReplaceWith

    # Find and replace in headers, footers, and text boxes
    ForEach ($section in $Document.Sections) {
        ForEach ($header in $section.Headers) {
            $findReplace = $header.Range.Find
            findAndReplace -Text $findReplace -Find $Find -ReplaceWith $ReplaceWith
            $header.Shapes | ForEach-Object {
                if ($_.Type -eq [Microsoft.Office.Core.msoShapeType]::msoTextBox) {
                    $findReplace = $_.TextFrame.TextRange.Find
                    findAndReplace -Text $findReplace -Find $Find -ReplaceWith $ReplaceWith
                }
            }
        }
        ForEach ($footer in $section.Footers) {
            $findReplace = $footer.Range.Find
            findAndReplace -Text $findReplace -Find $Find -ReplaceWith $ReplaceWith
        }
    }
}



Function Start-Process($dataList, $templatePath, $word, $dateFormated, $dateTag, $outputDirPath) {
    <#    
    .DESCRIPTION
    This function processes a list of data hashtables, opens a Word document template for each entry, performs find and replace operations based on the data, adds the current date, and saves the modified document to a specified output path.
    
    .PARAMETER dataList
    A list of hashtables, where each hashtable contains key-value pairs representing the data to be replaced in the Word document template.
    
    .PARAMETER templatePath
    The file path to the Word document template that will be used for processing.
    
    .PARAMETER word
    The Word application COM object used to open and manipulate the Word documents.
    
    .PARAMETER dateFormated
    The current date formatted as a string, which will be inserted into the Word document.
    
    .PARAMETER dateTag
    The placeholder tag in the Word document template that will be replaced with the current date.

    .PARAMETER outputDirPath
    The directory path where the processed Word documents will be saved.
    #>
    foreach ($data in $dataList) { 
        $doc = $word.Documents.Open($templatePath)
        foreach ($key in $data.Keys) {
            if ($key -ne "OutputFile") {
                findAndReplaceWholeDoc -Document $doc -Find $key -ReplaceWith $data[$key]
            }
        }
        # Add current date to copied document
        $currentDate = $dateFormated
        findAndReplaceWholeDoc -Document $doc -Find $dateTag -ReplaceWith $currentDate
        $outputPath = Join-Path $outputDirPath $data["OutputFile"]

        try {
            $doc.SaveAs([ref]$outputPath.ToString())
        } catch {
            Write-Host "Error processing $outputPath : $_"
        }
        finally {
            if($null -ne $doc) {
                $doc.Close([ref]$false)
                Remove-ComObjects -Objects @($doc)
                $doc = $null
            }
        }
    }
}

Function createResultsDirectory($Path) {
    <#
    .DESCRIPTION
    This function checks if a directory exists at the specified path, and if not, it creates the directory.
    
    .PARAMETER Path
    The path of the directory to check and create if it does not exist.
    #>
    if (-not (Test-Path -Path $path)) {
        New-Item -ItemType Directory -Path $path | Out-Null
    }
} 
# Create results directory if it doesn't exist
createResultsDirectory -Path $resultDirectoryPath
# Call Open-ExcelFile
$excel, $workbook, $sheet = Open-ExcelFile -path $excelPath
$usedRange = $sheet.UsedRange
# Get used range
$rows, $cols = Get-Dimensions -usedRange $usedRange
# Set data list
$dataList = Set-DataList -usedRange $usedRange -rows $rows -cols $cols
# Set date formated
$dateFormated = Set-DateFormated
# Create Word COM object
$word = Open-WordFile

$sw = [Diagnostics.Stopwatch]::StartNew()
# Start processing
$count = $dataList.Count
Start-Process -dataList $dataList -templatePath $templatePath -word $word -dateFormated $dateFormated -dateTag $dateTag -outputDirPath $resultDirectoryPath
$sw.Stop()
$elapsed = $sw.Elapsed.toString()
Write-Host "`nDone. $count files processed in $elapsed" 

# Clean up
Close-WordFile -word $word
Close-ExcelFile -excel $excel -workbook $workbook
Remove-ComObjects @($usedRange, $sheet, $workbook, $excel, $word)