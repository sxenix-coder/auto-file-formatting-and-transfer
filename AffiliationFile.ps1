#This script automates the entire process of formatting an excel file and uploading it to the SFTP server

# Define the variable with the PEM content using a here-string
$PemContent = @"
-----BEGIN RSA PRIVATE KEY-----

-----END RSA PRIVATE KEY-----
"@

# Get the current year and month in YYMM format
$currentYearShort = (Get-Date).ToString("yy")
$currentYear = (Get-Date).ToString("yyyy")
$currentMonth = (Get-Date).ToString("MM")

# Get the current user's name without the domain part
$User = whoami
$OUser = $User.Replace('domain\', 'USERNAME_PLACEHOLDER')

# Create a directory for the PEM file
$PemDirectory = "C:\Users\$OUser\OneDrive - COMPANY_NAME\Documents\PemFile"
if (-Not (Test-Path -Path $PemDirectory)) {
    New-Item -Path $PemDirectory -ItemType Directory -Force
}

# Save the PEM content to a file with ASCII encoding
$PemFilePath = "$PemDirectory\privatekey.pem"
$PemContent | Out-File -FilePath $PemFilePath -Encoding ASCII

# Set the file permissions
icacls.exe $PemFilePath /setowner "$env:USERNAME"
icacls.exe $PemFilePath /inheritance:r
icacls.exe $PemFilePath /grant:r "$($env:USERNAME):(F)"

# -------------------------------
# File processing paths
# -------------------------------
$sourceDir = "C:\Users\$OUser\Downloads"
$destinationDir = "C:\Users\$OUser\COMPANY_NAME\Documents\IT\S-Numbers\$currentYear\$currentYearShort$currentMonth"

$dateSuffix = (Get-Date -Format "yyyyMMdd")
$fileName = "TestFile$dateSuffix.xlsx"
$csvfileName = "File$dateSuffix.csv"
$sourcePath = Join-Path -Path $sourceDir -ChildPath $fileName
$outputFilePath = Join-Path -Path $destinationDir -ChildPath $csvfileName

# -------------------------------
# CSV processing
# -------------------------------
if (Test-Path -Path $sourcePath) {
    Copy-Item -Path $sourcePath -Destination $outputFilePath -Force -Confirm:$false
    Start-Sleep -Seconds 5

    # Convert XLSX to CSV
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $workbook = $excel.Workbooks.Open($outputFilePath)
    $workbook.SaveAs($outputFilePath, 6) # CSV format
    $workbook.Close($false)
    $excel.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($workbook) | Out-Null
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()

    # Update CSV headers
    $newHeaders = "Title,First Name,MiddleNames,Last Name,Date of Birth,Gender,Mailing Address1,Mailing Address2,Mailing Address3,Mailing Address4,City,State,Postcode,Country,Home Phone Country Code,Home Phone Number,Mobile Phone Country Code,Mobile Phone Number,Email Address,End Date,QIBTID,GUID"
    $fileContent = Get-Content -Path $outputFilePath
    $fileContent[0] = $newHeaders
    $fileContent | Set-Content -Path $outputFilePath -Encoding UTF8
}

# -------------------------------
# Remove duplicates based on QIBT IDs
# -------------------------------
$File1 = "$destinationDir\$csvfileName"
$File2 = "$destinationDir\FileCheck.csv"

$File1Data = Import-Csv -Path $File1
$File2Data = Import-Csv -Path $File2
$File2IDs = $File2Data | ForEach-Object { $_."Number ID" }
$FilteredData = $File1Data | Where-Object { $File2IDs -notcontains $_."Number_ID" }
$FilteredData | Export-Csv -Path $File1 -NoTypeInformation -Encoding UTF8

# -------------------------------
# Clean phone numbers
# -------------------------------
$data = Import-Csv -Path $File1
foreach ($row in $data) {
    if ($row.'Home Phone Number' -match "`t") {
        $row.'Home Phone Number' = ($row.'Home Phone Number' -split "`t")[0]
    }
    if ($row.'Mobile Phone Number' -match "`t") {
        $row.'Mobile Phone Number' = ($row.'Mobile Phone Number' -split "`t")[0]
    }
}
$data | Export-Csv -Path $File1 -NoTypeInformation -Encoding UTF8

# -------------------------------
# Standardize addresses and titles
# -------------------------------
$endDate = (Get-Date).AddYears(1).ToString("dd/MM/yyyy")
foreach ($row in $data) {
    # Fill missing emails
    if ([string]::IsNullOrEmpty($row."Email Address") -and $row."QIBTID" -ne "") {
        $row."Email Address" = "$($row."QIBTID")@example.com"
    }

    # Fill missing titles
    if ([string]::IsNullOrEmpty($row."Title")) {
        switch ($row."Gender") {
            "M" { $row."Title" = "Mr" }
            "F" { $row."Title" = "Miss" }
            "X" { $row."Title" = "Mx" }
        }
    }

    # Standardize addresses for non-standard states
    if ([string]::IsNullOrEmpty($row."State") -or $row."State" -ne "QLD") {
        $row."Mailing Address1" = "C/- COMPANY_NAME"
        $row."Mailing Address2" = "LEVEL_X ADDRESS"
        $row."Mailing Address3" = "STREET_ADDRESS"
        $row."Mailing Address4" = ""
        $row."City" = "CityName"
        $row."State" = "QLD"
        $row."Postcode" = "XXXX"
        $row."Country" = "CountryName"
    }

    if ([string]::IsNullOrEmpty($row."End Date")) {
        $row."End Date" = $endDate
    }
}
$data | Export-Csv -Path $File1 -NoTypeInformation -Force

# -------------------------------
# SCP and SSH placeholders
# -------------------------------
$FAdd1 = "/remote/path/QIBT"
$scriptfilepath = "/home/ubuntu/Scripts/putAffiliationFile.sh"
$Username = "SSH_USER"
$IPAdd = "SERVER_IP"

# -------------------------------
# Uploading the .csv file from local machine to the remote server
# -------------------------------

$SCPCommand = "scp -i `"$PemFilePath`" `"$File1`" $Username@${IPAdd}:`"$FAdd1`""
Invoke-Expression $SCPCommand

# -------------------------------
# Executing the bash script on the remote server to transfer the file from unix media controller to the SFTP server
# -------------------------------

$SSHCommand = "ssh -i `"$PemFilePath`" $Username@${IPAdd} $scriptfilepath"
Invoke-Expression $SSHCommand

# -------------------------------
# Email placeholders
# -------------------------------
$to = "recipient@example.com"
$subject = "Affiliation File " + (Get-Date).ToString("yyyyMMdd")
$sender = "sender@example.com"
$body = "<html><body><p>Email body placeholder for $($data.Count) entries</p></body></html>"

$outlook = New-Object -ComObject Outlook.Application
$mail = $outlook.CreateItem(0)
$mail.To = $to
$mail.Subject = $subject
$mail.HTMLBody = $body
$mail.SentOnBehalfOfName = $sender
$mail.Display()
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($outlook) | Out-Null

# -------------------------------
# Remove the PEM file after use
# -------------------------------
Remove-Item -Path $PemFilePath -Force
