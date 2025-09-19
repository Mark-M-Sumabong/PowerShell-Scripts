# Main Function to Call Multiple Scripts
function Main {
    try {
        Write-Host "Starting the main function..."

        # Call the first script
        CallScript1

        # Call the second script
        CallScript2

        # Call the third script
        CallScript3

        Write-Host "All scripts executed successfully."
    } catch {
        Write-Host "Error in main function: $_"
    }
}

# Function to call Script1
function CallScript1 {
    try {
        Write-Host "Running Script 1..."
        # Path to the first script
        $script1Path = "C:\Path\To\Your\FirstScript.ps1"
        if (Test-Path $script1Path) {
            . $script1Path
        } else {
            Write-Host "Script1 not found at path: $script1Path"
        }
    } catch {
        Write-Host "Error running Script 1: $_"
    }
}

# Function to call Script2
function CallScript2 {
    try {
        Write-Host "Running Script 2..."
        # Path to the second script
        $script2Path = "C:\Path\To\Your\SecondScript.ps1"
        if (Test-Path $script2Path) {
            . $script2Path
        } else {
            Write-Host "Script2 not found at path: $script2Path"
        }
    } catch {
        Write-Host "Error running Script 2: $_"
    }
}

# Function to call Script3
function CallScript3 {
    try {
        Write-Host "Running Script 3..."
        # Path to the third script
        $script3Path = "C:\Path\To\Your\ThirdScript.ps1"
        if (Test-Path $script3Path) {
            . $script3Path
        } else {
            Write-Host "Script3 not found at path: $script3Path"
        }
    } catch {
        Write-Host "Error running Script 3: $_"
    }
}

# Call the Main function to execute everything
Main
