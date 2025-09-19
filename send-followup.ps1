# PowerShell Script for Sending Emails with Excel Data Attached

# Load environment variables from .env file
$envPath = ".env"  # Adjust this path if your .env file is located elsewhere
if (Test-Path $envPath) {
    try {
        Get-Content $envPath | ForEach-Object {
            $key, $value = $_ -split "="
            [System.Environment]::SetEnvironmentVariable($key, $value, "User")
        }
    } catch {
        Write-Host "Error loading .env file: $_"
        exit
    }
} else {
    Write-Host "Error: .env file not found!"
    exit
}

# === Configuration ===
$excelPath     = [System.Environment]::GetEnvironmentVariable('EXCEL_PATH')
$logFile       = [System.Environment]::GetEnvironmentVariable('LOG_FILE')
$defaultSender = [System.Environment]::GetEnvironmentVariable('DEFAULT_SENDER')

# Debugging Output (optional)
Write-Host "EXCEL_PATH: $excelPath"
Write-Host "LOG_FILE: $logFile"
Write-Host "DEFAULT_SENDER: $defaultSender"

# Validate if necessary environment variables are set
if (-not $excelPath -or -not $logFile -or -not $defaultSender) {
    Write-Host "Error: One or more environment variables are not set."
    exit
}

# Trim quotes from paths, if any
$excelPath = $excelPath.Trim('"')
$logFile = $logFile.Trim('"')

# === Prepare Log File ===
try {
    if (!(Test-Path $logFile)) {
        "Timestamp,Email,Computers,Status,ErrorMessage" |
          Out-File -FilePath $logFile -Encoding UTF8
    }
} catch {
    Write-Host "Error initializing log file: $_"
    exit
}

# Function to Write Logs
function Write-Log {
    param(
        [string] $Email,
        [string] $Computers,
        [string] $Status,
        [string] $ErrorMessage = ""
    )
    try {
        $timestamp = (Get-Date).ToString("s")
        $line = "$timestamp,$Email,""$Computers"",$Status,""$ErrorMessage"""
        $line | Out-File -FilePath $logFile -Append -Encoding UTF8
        Write-Host "[$timestamp] [$Status] – $Email – ($Computers) $ErrorMessage"
    } catch {
        Write-Host "Error writing to log file: $_"
    }
}

# === Launch Excel ===
$excel = $null
$workbook = $null
$sheet = $null
try {
    $excel    = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $workbook = $excel.Workbooks.Open($excelPath)
    $sheet    = $workbook.Sheets.Item("Data")
    $lastRow  = $sheet.UsedRange.Rows.Count
} catch {
    Write-Host "Error opening Excel file: $_"
    exit
}

# === Build email → [computers] map ===
$emailMap = @{}
for ($row = 2; $row -le $lastRow; $row++) {
    try {
        $email    = $sheet.Cells.Item($row, 20).Text   # Column T
        $computer = $sheet.Cells.Item($row, 1).Text    # Column A

        if (-not [string]::IsNullOrWhiteSpace($email)) {
            if (-not $emailMap.ContainsKey($email)) {
                $emailMap[$email] = New-Object System.Collections.ArrayList
            }
            [void]$emailMap[$email].Add($computer)
        }
    } catch {
        Write-Host "Error processing row $row in Excel: $_"
    }
}

# === Launch Outlook & Pick Sender Account ===
$outlook = $null
$namespace = $null
$account = $null
try {
    $outlook   = New-Object -ComObject Outlook.Application
    $namespace = $outlook.GetNamespace("MAPI")
    $account   = $namespace.Accounts | Where-Object { $_.SmtpAddress -ieq $defaultSender }
    if (-not $account) {
        Throw "Default sender account '$defaultSender' not found in your Outlook profile."
    }
} catch {
    Write-Host "Error initializing Outlook: $_"
    exit
}

# === Send one email per recipient ===
foreach ($entry in $emailMap.GetEnumerator()) {
    $email     = $entry.Key
    $computers = $entry.Value | Sort-Object | Get-Unique
    $compList  = $computers -join "; "

    try {
        # Correctly build each <tr>…</tr> row, then join them
        $rowsHtml = (
            $computers | ForEach-Object { "<tr><td>$_</td></tr>" }
        ) -join "`n"

        # Full HTML body
        $htmlBody = @"
<html>
  <body style='font-family:Calibri, sans-serif; font-size:11pt;'>
    <p>Hi All,</p>
    <p>We are from the <strong>Cloud App Patching Team</strong>. You are receiving this email because you have been identified as a potential POC, business owner or technical owner of the servers in the table below.</p>
    <p>As part of our ongoing third-party application review, we are assessing the need for <strong>Google Chrome</strong> on servers. Our goal is to minimize unnecessary browsers installed on servers and recommend using the default browser <strong>Microsoft Edge</strong>.</p>
    <p>Please review the server(s) listed:</p>
    <table border='1' cellpadding='5' cellspacing='0' style='border-collapse:collapse;'>
      <tr style='background-color:#f2f2f2;'><th>Server Name</th></tr>
      $rowsHtml
    </table>
    <p>Please confirm if Google Chrome is still required for any applications or processes on these servers. If yes, please let us know the reason why Google Chrome is still required, and whether Microsoft Edge is not a suitable alternative for your needs.</p>
    <p>If we do not receive a response by <strong>June 25, 2025</strong>, we will assume Chrome is no longer needed and proceed with its removal from the listed servers.</p>
    <p>If you have any questions or would like us to manage the removal on your behalf, please let us know.</p>
    <p>Thank you,</p>
    <p>Regards,<br>
       Cloud App Patching Team<br>
       IT Foundation Platform<br>
       Chevron U.S.A Inc.<br>
       6/F 6750 Office Tower, Ayala Avenue<br>
       1226 Makati City, Philippines
    </p>
  </body>
</html>
"@

        # Create and send
        $mail = $outlook.CreateItem(0)
        $mail.SendUsingAccount = $account
        $mail.Attachments.Add($excelPath)
        $mail.To       = $email
        $mail.Subject  = "Follow-Up: Google Chrome Assessment on Your Server(s)"
        $mail.HTMLBody = $htmlBody
        $mail.Send()   # or .Display()

        Write-Log -Email $email -Computers $compList -Status "Sent"
        Start-Sleep -Seconds 2

    } catch {
        $err = $_.Exception.Message
        Write-Log -Email $email -Computers $compList -Status "Failed" -ErrorMessage $err
    }
}

# === Cleanup ===
try {
    $workbook.Close($false)
    $excel.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($sheet)    | Out-Null
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($workbook) | Out-Null
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel)    | Out-Null
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
} catch {
    Write-Host "Error during cleanup: $_"
}

Write-Host "`n✅ All done! Log saved to $logFile"
