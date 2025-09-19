# === Function to Write Logs ===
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
        Write-Host "Error writing to log file: $($_.Exception.Message)"
    }
}

# === Function to check if a file exists ===
function CheckFileExistence {
    param ([string]$filePath)
    if (-not (Test-Path -LiteralPath $filePath)) {
        throw "Error: The file '$filePath' does not exist."
    }
}

# === Function to handle cleanup in case of an error ===
function CleanupAccess {
    param ($connection)
    try {
        if ($connection) { $connection.Close() }
    } catch {
        Write-Warning "Failed to close the database connection."
    }
}

# === Function to track email follow-ups in Access Database ===
function TrackEmailFollowUp {
    param (
        [string]$emailAddress,
        [string]$subject
    )

    # Define the Access database file path (adjust as needed)
    $accessDbPath = "C:\Users\mark.m.s.sumabong\Desktop\PowerShell\email_tracking.accdb"

    # Optional: validate DB path (won't stop email sending if missing)
    if (-not (Test-Path -LiteralPath $accessDbPath)) {
        Write-Warning "Access DB not found: $accessDbPath. Skipping follow-up tracking for $emailAddress."
        return
    }

    try {
        # Connect to the Access database using ADO.NET
        $connectionString = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=$accessDbPath;"
        $connection = New-Object -TypeName System.Data.OleDb.OleDbConnection -ArgumentList $connectionString
        $connection.Open()

        # Check if the email address and subject already exist in the table
        $query = "SELECT * FROM EmailTracking WHERE EmailAddress = ? AND Subject = ?"
        $command = $connection.CreateCommand()
        $command.CommandText = $query
        $null = $command.Parameters.Add((New-Object Data.OleDb.OleDbParameter('EmailAddress', [System.Data.OleDb.OleDbType]::VarWChar)))
        $command.Parameters['EmailAddress'].Value = $emailAddress
        $null = $command.Parameters.Add((New-Object Data.OleDb.OleDbParameter('Subject', [System.Data.OleDb.OleDbType]::VarWChar)))
        $command.Parameters['Subject'].Value = $subject

        $reader = $command.ExecuteReader()

        if ($reader.HasRows) {
            # If email exists, update follow-up count and date
            $reader.Read() | Out-Null
            $followUpCount = [int]$reader["FollowUpCount"]
            $newFollowUpCount = $followUpCount + 1
            $lastFollowUpDate = Get-Date  # [datetime] for Date param

            # Update follow-up count and last follow-up date
            $updateQuery = "UPDATE EmailTracking SET FollowUpCount = ?, LastFollowUpDate = ? WHERE ID = ?"
            $updateCommand = $connection.CreateCommand()
            $updateCommand.CommandText = $updateQuery
            $null = $updateCommand.Parameters.Add((New-Object Data.OleDb.OleDbParameter('FollowUpCount', [System.Data.OleDb.OleDbType]::Integer)))
            $updateCommand.Parameters['FollowUpCount'].Value = $newFollowUpCount
            $null = $updateCommand.Parameters.Add((New-Object Data.OleDb.OleDbParameter('LastFollowUpDate', [System.Data.OleDb.OleDbType]::Date)))
            $updateCommand.Parameters['LastFollowUpDate'].Value = $lastFollowUpDate
            $null = $updateCommand.Parameters.Add((New-Object Data.OleDb.OleDbParameter('ID', [System.Data.OleDb.OleDbType]::Integer)))
            $updateCommand.Parameters['ID'].Value = [int]$reader["ID"]

            $null = $updateCommand.ExecuteNonQuery()
            Write-Host "Follow-up #$newFollowUpCount updated for $emailAddress"
        } else {
            # If email doesn't exist, insert a new record
            $createdAt = Get-Date
            $insertQuery = "INSERT INTO EmailTracking (EmailAddress, Subject, Status, FollowUpCount, LastFollowUpDate, CreatedAt) VALUES (?, ?, 'Sent', 1, ?, ?)"
            $insertCommand = $connection.CreateCommand()
            $insertCommand.CommandText = $insertQuery
            $null = $insertCommand.Parameters.Add((New-Object Data.OleDb.OleDbParameter('EmailAddress', [System.Data.OleDb.OleDbType]::VarWChar)))
            $insertCommand.Parameters['EmailAddress'].Value = $emailAddress
            $null = $insertCommand.Parameters.Add((New-Object Data.OleDb.OleDbParameter('Subject', [System.Data.OleDb.OleDbType]::VarWChar)))
            $insertCommand.Parameters['Subject'].Value = $subject
            $null = $insertCommand.Parameters.Add((New-Object Data.OleDb.OleDbParameter('LastFollowUpDate', [System.Data.OleDb.OleDbType]::Date)))
            $insertCommand.Parameters['LastFollowUpDate'].Value = $createdAt
            $null = $insertCommand.Parameters.Add((New-Object Data.OleDb.OleDbParameter('CreatedAt', [System.Data.OleDb.OleDbType]::Date)))
            $insertCommand.Parameters['CreatedAt'].Value = $createdAt

            $null = $insertCommand.ExecuteNonQuery()
            Write-Host "New email entry added for $emailAddress"
        }
    } catch {
        Write-Warning "Access tracking failed for $emailAddress $($_.Exception.Message)"
    } finally {
        CleanupAccess -connection $connection
    }
}

# === Configuration ===
$excelPath     = [System.Environment]::GetEnvironmentVariable('EXCEL_PATH')
$logFile       = [System.Environment]::GetEnvironmentVariable('LOG_FILE')
$defaultSender = [System.Environment]::GetEnvironmentVariable('DEFAULT_SENDER')

# Validate if necessary environment variables are set
if (-not $excelPath -or -not $logFile -or -not $defaultSender) {
    Write-Host "Error: One or more environment variables are not set."
    Write-Host "  EXCEL_PATH=`"$excelPath`""
    Write-Host "  LOG_FILE=`"$logFile`""
    Write-Host "  DEFAULT_SENDER=`"$defaultSender`""
    exit
}

# === Prepare Log File ===
try {
    if (!(Test-Path -LiteralPath $logFile)) {
        "Timestamp,Email,Computers,Status,ErrorMessage" |
          Out-File -FilePath $logFile -Encoding UTF8
    }
} catch {
    Write-Host "Error initializing log file: $($_.Exception.Message)"
    exit
}

# === Launch Excel ===
$excel = $null
$workbook = $null
$sheet = $null
try {
    CheckFileExistence -filePath $excelPath
    $excel    = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $workbook = $excel.Workbooks.Open($excelPath)
    $sheet    = $workbook.Sheets.Item("Data")
    $lastRow  = $sheet.UsedRange.Rows.Count
} catch {
    Write-Host "Error opening Excel file: $($_.Exception.Message)"
    exit
}

# === Build email → [computers] map ===
$emailMap = @{ }
for ($row = 2; $row -le $lastRow; $row++) {
    try {
        $email    = $sheet.Cells.Item($row, 20).Text   # Column T (Email)
        $computer = $sheet.Cells.Item($row, 1).Text    # Column A (Server)

        if (-not [string]::IsNullOrWhiteSpace($email)) {
            if (-not $emailMap.ContainsKey($email)) {
                $emailMap[$email] = New-Object System.Collections.ArrayList
            }
            [void]$emailMap[$email].Add($computer)
        }
    } catch {
        Write-Host "Error processing row $row in Excel: $($_.Exception.Message)"
    }
}

# === Launch Outlook & Pick Sender Account ===
$outlook = $null
$namespace = $null
$account = $null
try {
    $outlook   = New-Object -ComObject Outlook.Application
    $namespace = $outlook.GetNamespace("MAPI")
    # Strip accidental whitespace in env var
    $senderTarget = $defaultSender.Trim()
    $account   = $namespace.Accounts | Where-Object { $_.SmtpAddress -ieq $senderTarget }
    if (-not $account) {
        Throw "Default sender account '$senderTarget' not found in your Outlook profile."
    }
} catch {
    Write-Host "Error initializing Outlook: $($_.Exception.Message)"
    exit
}

# === Counters & Collections for Summary ===
$sentCount      = 0
$failedCount    = 0
$failedEmails   = @()
$summaryDetails = @()  # holds PSCustomObjects: Email, Servers, Status

# === Send one email per recipient ===
foreach ($entry in $emailMap.GetEnumerator()) {
    $email     = $entry.Key
    $computers = $entry.Value | Sort-Object | Get-Unique
    $compList  = $computers -join "; "

    # default assumptions for this iteration
    $status = "Sent"
    $errMsg = ""

    try {
        # Build each <tr> row, then join them
        $rowsHtml = (
            $computers | ForEach-Object { "<tr><td>$_</td></tr>" }
        ) -join "`n"

        # Full HTML body for recipient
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
        # Optional fallback for some profiles (SendAs/SendOnBehalf permissions)
        try { $mail.SentOnBehalfOfName = $account.SmtpAddress } catch {}
        $mail.Attachments.Add($excelPath) | Out-Null
        $mail.To       = $email
        $mail.Subject  = "Follow-Up: Google Chrome Assessment on Your Server(s)"
        $mail.HTMLBody = $htmlBody
        $mail.BodyFormat = 2  # olFormatHTML
        $mail.Send()   # or .Display() for review

        # Track email sent status in Access
        TrackEmailFollowUp -emailAddress $email -subject "Follow-Up: Google Chrome Assessment on Your Server(s)"
        Write-Log -Email $email -Computers $compList -Status "Sent"
        $sentCount++
        Start-Sleep -Seconds 2  # simple throttling

    } catch {
        $errMsg = $_.Exception.Message
        $status = "Failed"
        Write-Log -Email $email -Computers $compList -Status "Failed" -ErrorMessage $errMsg
        $failedCount++
        $failedEmails += $email
    } finally {
        # Record per-recipient detail for the receipt summary
        $summaryDetails += [PSCustomObject]@{
            Email   = $email
            Servers = $compList
            Status  = $status
        }
    }
}

# === Build Details Table for Summary ===
$detailRows = $summaryDetails | ForEach-Object {
    "<tr><td>$($_.Email)</td><td>$($_.Servers)</td><td>$($_.Status)</td></tr>"
} -join "`n"

$detailsTable = @"
<table border='1' cellpadding='5' cellspacing='0' style='border-collapse:collapse;'>
  <tr style='background-color:#f2f2f2;'>
    <th>Recipient</th><th>Servers</th><th>Status</th>
  </tr>
  $detailRows
</table>
"@

# === Send Summary Report to the Sender (Receipt) ===
Write-Host "== Building & sending summary report =="
try {
    $reportRecipient = $account.SmtpAddress  # safer than using the env var
    $summaryBody = @"
<html>
  <body style='font-family:Calibri, sans-serif; font-size:11pt;'>
    <p><strong>Email Summary Report (Receipt)</strong></p>
    <p>Total Recipients: $($sentCount + $failedCount)</p>
    <p>Sent: $sentCount</p>
    <p>Failed: $failedCount</p>
    <p>Log File: $logFile</p>
    <p>&nbsp;</p>
    $detailsTable
  </body>
</html>
"@

    Write-Host "Preparing summary email to $reportRecipient ..."
    $summaryMail = $outlook.CreateItem(0)
    $summaryMail.SendUsingAccount = $account
    # Fallback in case SendUsingAccount isn't honored in your profile
    try { $summaryMail.SentOnBehalfOfName = $account.SmtpAddress } catch {}

    # Add recipient and resolve
    $null = $summaryMail.Recipients.Add($reportRecipient)
    $null = $summaryMail.Recipients.ResolveAll()

    # Ensure HTML format (2 = olFormatHTML)
    $summaryMail.BodyFormat = 2
    $summaryMail.Subject = "Summary Report: Chrome Assessment Emails"
    $summaryMail.HTMLBody = $summaryBody

    # Attach log file if it exists; otherwise continue without it
    if (Test-Path -LiteralPath $logFile) {
        try {
            $null = $summaryMail.Attachments.Add($logFile)
        } catch {
            Write-Warning "Could not attach log file ($logFile). Proceeding without attachment. Error: $($_.Exception.Message)"
        }
    } else {
        Write-Warning "Log file not found at $logFile. Sending summary without attachment."
    }

    $summaryMail.Send()
    Write-Host "Summary report sent to $reportRecipient"
} catch {
    Write-Host "Failed to send summary report: $($_.Exception.Message)"
}

# === Cleanup ===
try {
    if ($workbook) { $workbook.Close($false) }
    if ($excel)    { $excel.Quit() }
    if ($sheet)    { [System.Runtime.Interopservices.Marshal]::ReleaseComObject($sheet)    | Out-Null }
    if ($workbook) { [System.Runtime.Interopservices.Marshal]::ReleaseComObject($workbook) | Out-Null }
    if ($excel)    { [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel)    | Out-Null }
    if ($namespace){ [System.Runtime.Interopservices.Marshal]::ReleaseComObject($namespace)| Out-Null }
    if ($outlook)  { [System.Runtime.Interopservices.Marshal]::ReleaseComObject($outlook)  | Out-Null }
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
} catch {
    Write-Host "Error during cleanup: $($_.Exception.Message)"
}

Write-Host "`n✅ All done! Log saved to $logFile"