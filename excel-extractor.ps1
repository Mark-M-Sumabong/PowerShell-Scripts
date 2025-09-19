# Function to check if a file exists
function CheckFileExistence {
    param ([string]$filePath)
    if (-not (Test-Path $filePath)) {
        throw "Error: The file '$filePath' does not exist."
    }
}

# Function to handle cleanup in case of an error
function CleanupExcel {
    param ($excel, $workbook, $newWorkbook)
    if ($newWorkbook) {
        try {
            $newWorkbook.Close($true) # Save the new temporary file
        } catch {
            Write-Warning "Failed to close the new workbook."
        }
    }
    if ($workbook) {
        try {
            $workbook.Close($false) # Don't save the original file
        } catch {
            Write-Warning "Failed to close the original workbook."
        }
    }
    try {
        $excel.Quit()
    } catch {
        Write-Warning "Failed to quit the Excel application."
    }
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
}

# Main script
try {
    # Initialize Excel COM object
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $true # Set to $false if you don't want the Excel GUI to show

    # Specify the path to the existing file
    $existingFilePath = "C:\Users\mark.m.s.sumabong\Desktop\PowerShell\Google Chrome Data - Sample.xlsx"
    CheckFileExistence -filePath $existingFilePath

    # Open the existing Excel file
    $workbook = $excel.Workbooks.Open($existingFilePath)

    # Check if the workbook has at least one sheet
    if ($workbook.Sheets.Count -eq 0) {
        throw "Error: The workbook '$existingFilePath' contains no sheets."
    }

    # Get the active sheet
    $activeSheet = $workbook.ActiveSheet

    # Create a new workbook for the temporary file
    $newWorkbook = $excel.Workbooks.Add()

    # Clone the active sheet to the new workbook
    $activeSheet.Copy($newWorkbook.Sheets(1))

    # Specify the path to save the cloned workbook, including the file name
    $tempFilePath = "C:\Users\mark.m.s.sumabong\Desktop\PowerShell\ClonedSample.xlsx"

    # Check if the destination file already exists and remove it if so
    if (Test-Path $tempFilePath) {
        Remove-Item $tempFilePath -Force
        Write-Warning "The file '$tempFilePath' already exists. It has been replaced."
    }

    # Save the new temporary workbook
    $newWorkbook.SaveAs($tempFilePath)

    Write-Host "Cloned sheet saved to: $tempFilePath"

} catch {
    # Catch any errors and display them
    Write-Error "An error occurred: $_"
} finally {
    # Ensure Excel is properly cleaned up
    CleanupExcel -excel $excel -workbook $workbook -newWorkbook $newWorkbook
}
