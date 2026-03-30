# Requires Excel COM and Outlook COM available (Outlook Classic desktop installed)

# Input Excel file path
$inputFile = "C:\Script\rmg\WeekRep\Email_Input.xlsx"

# Load Excel COM object
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$workbook = $excel.Workbooks.Open($inputFile)
$worksheet = $workbook.Sheets.Item(1)

# Get used range and values
$usedRange = $worksheet.UsedRange
$values = $usedRange.Value2

# Create Outlook COM object
$outlook = New-Object -ComObject Outlook.Application

# Assuming first row is header: find column indexes
$headers = @{}
for ($col = 1; $col -le $values.GetLength(1); $col++) {
    $headers[$values[1, $col]] = $col
}

# Helper to get cell value by row and header name
function Get-CellValue($row, $header) {
    $col = $headers[$header]
    if ($col) { return $values[$row, $col] }
    else { return $null }
}

# Process each data row starting from 2
for ($row = 2; $row -le $values.GetLength(0); $row++) {
    $attachmentPath = Get-CellValue $row "AttachmentPath"
    $toEmails = Get-CellValue $row "ToEmail"
    $ccEmails = Get-CellValue $row "CcEmail"

    if (-not $attachmentPath -or -not $toEmails) {
        Write-Host "Skipping row $row due to missing required data."
        continue
    }

    # Check attachment file exists
    if (-not (Test-Path $attachmentPath)) {
        Write-Host "Attachment file not found: $attachmentPath"
        continue
    }

    # Create new mail item
    $mail = $outlook.CreateItem(0)  # olMailItem

    $fileName = Split-Path $attachmentPath -Leaf
    $mail.Subject = "Weekly Report: $fileName"
    $mail.Body = "Please find the Attached Weekly Report with Filename $fileName"

    # Add To recipients
    $toEmails.Split(";") | ForEach-Object {
        $recipient = $_.Trim()
        if ($recipient) {
            $mail.Recipients.Add($recipient) | Out-Null
        }
    }

    # Add CC recipients if present
    if ($ccEmails) {
        $ccEmails.Split(";") | ForEach-Object {
            $recipient = $_.Trim()
            if ($recipient) {
                $recip = $mail.Recipients.Add($recipient)
                $recip.Type = 2  # olCC
            }
        }
    }

    # Resolve recipients
    if (-not $mail.Recipients.ResolveAll()) {
        Write-Host "One or more recipients could not be resolved for row $row."
        continue
    }

    # Attach file
    $mail.Attachments.Add($attachmentPath) | Out-Null

    # Send email
    try {
        $mail.Send()
        Write-Host "Email sent successfully for row $row to $toEmails"
    }
    catch {
        Write-Host "Failed to send email for row $row: $_"
    }
}

# Cleanup
$workbook.Close($false)
$excel.Quit()
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($worksheet) | Out-Null
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($workbook) | Out-Null
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($outlook) | Out-Null

Write-Host "Script complete."
