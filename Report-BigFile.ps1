#Requires -Version 7.0
#Requires -Modules ImportExcel
#Requires -Modules PnP.PowerShell

Clear-History
Clear-Host

Try
{
    #Parameters
    $BatchNumCSV = 'XX' #01 02 03
    $TenantPrefix = 'PUTYOURDATAHERE' #contoso
    $AdminCenterURL = "https://$TenantPrefix-admin.sharepoint.com"
    $ThrottleDelayMs = 0
    $PageSize = 500

    #Load Environment Variables
    $hostname = $env:computername
    $PnPClientId = (Get-Item -Path Env:\$($TenantPrefix):PnPClientId).Value
    $PnPCertPFXPath = (Get-Item -Path Env:\Common:M365CertPFXPath).Value
    $PnPCertPFXPwd = (Get-Item -Path Env:\Common:M365Cert).Value

    #Logs
    $dateTime = (Get-Date).toString('dd-MM-yyyy_hh-mm-ss')
    $directoryPath = Split-Path -Parent $PSCommandPath
    $scriptName = [io.path]::GetFileNameWithoutExtension($PSCommandPath)
    $TranscriptOutput = Join-Path -Path $directoryPath -ChildPath "01.Transcript\$TenantPrefix`_$BatchNumCSV`_$scriptName`_$hostname`_$dateTime.log"
    $CSVReportOutput = Join-Path -Path $directoryPath -ChildPath "00.CSV\$TenantPrefix`_$dateTime.csv"

    $siteCSV = Import-Csv "$directoryPath\$TenantPrefix-Sites$($BatchNumCSV).csv" -Encoding utf8 -Delimiter ';'

    function Format-Size
    {
        param (

        [long]$Bytes

        )

        switch ($Bytes) {

        { $_ -ge 1TB } { "{0:N2} TB" -f ($Bytes / 1TB); break }
        { $_ -ge 1GB } { "{0:N2} GB" -f ($Bytes / 1GB); break }
        { $_ -ge 1MB } { "{0:N2} MB" -f ($Bytes / 1MB); break }
        { $_ -ge 1KB } { "{0:N2} KB" -f ($Bytes / 1KB); break }
        default { "$Bytes Bytes" }
        }
    }

    If (!(Test-Path "$directoryPath\00.CSV"))
    {
        $null = New-Item -ItemType Directory -Force -Path "$directoryPath\00.CSV"
    }

    If (!(Test-Path "$directoryPath\01.Transcript"))
    {
        $null = New-Item -ItemType Directory -Force -Path "$directoryPath\01.Transcript"
    }

    #Start Transctipt
    Start-Transcript -Path $TranscriptOutput -NoClobber -UseMinimalHeader -IncludeInvocationHeader

    #Performance Counter
    $stopwatch = [System.Diagnostics.Stopwatch]::StartNew()

    #Connect to Admin Center   
    $connection = Connect-PnPOnline $AdminCenterURL -ClientId $PnPClientId -Tenant "$TenantPrefix.onmicrosoft.com" -CertificatePath $PnPCertPFXPath -CertificatePassword (ConvertTo-SecureString -AsPlainText "$PnPCertPFXPwd" -Force) -WarningAction Ignore -ReturnConnection -ErrorAction Stop
    Write-Host "[INF] Tenant Connection Established: $TenantPrefix"  -Foregroundcolor 'DarkMagenta'

    Write-Host "[INF] Enumerating Site Collections..." -ForegroundColor Cyan

    #Exclude certain libraries
    $ExcludedLists = @('Access Requests', 'App Packages', 'appdata', "appfiles", "Apps in Testing", "Cache Profiles", "Composed Looks", "Content and Structure Reports", "Content type publishing error log", "Converted Forms",
    "Device Channels", "Form Templates", "fpdatasources", "Get started with Apps for Office and SharePoint", "List Template Gallery", "Long Running Operation Status", "Maintenance Log Library", "Images", "site collection images"
    , "Master Docs", "Master Page Gallery", "MicroFeed", "NintexFormXml", "Quick Deploy Items", "Relationships List", "Reusable Content", "Reporting Metadata", "Reporting Templates", "Search Config List", "Site Assets", "Preservation Hold Library", "Solution Gallery", "Style Library", "Suggested Content Browser Locations", "Theme Gallery", "TaxonomyHiddenList", "User Information List", "Web Part Gallery", "wfpub", "wfsvc", "Workflow History", "Workflow Tasks", "Pages")

    $Results = New-Object System.Collections.Generic.List[Object]
    $Export = New-Object System.Collections.Generic.List[Object]
    $SiteCounter = 0

    ForEach ($site in $siteCSV)
    {
        $siteCounter++
        Write-Host "[$siteCounter/$($SiteCSV.Count)] Scanning site: $($site.Url)" -ForegroundColor Yellow

        Try
        {
            $connection = Connect-PnPOnline $site.Url -ClientId $PnPClientId -Tenant "$TenantPrefix.onmicrosoft.com" -CertificatePath $PnPCertPFXPath -CertificatePassword (ConvertTo-SecureString -AsPlainText "$PnPCertPFXPwd" -Force) -WarningAction Ignore -ReturnConnection
        }
        Catch
        {
            Write-Warning "  Could not connect to $($site.Url): $($_.Exception.Message)"
            continue
        }

        Try
        {
            $libraries = Get-PnPList -Connection $connection -Includes BaseType, Hidden, Title, HasUniqueRoleAssignments, RootFolder | Where-Object {
                $_.BaseTemplate -eq 101 -and
                -not $_.Hidden -and
                ($ExcludedLists -notcontains $_.Title)
            }
        }
        Catch 
        {
            Write-Warning "  [WRN] Could not enumerate libraries on $($site.Url): $($_.Exception.Message)"
            continue
        }

        ForEach ($lib in $libraries)
        {

            Write-Host "  [INF] Library: $($lib.Title)" -ForegroundColor DarkGray

            Try 
            {
                $items = Get-PnPListItem -Connection $connection -List $lib -PageSize $PageSize -Fields "FileLeafRef", "FileRef", "File_x0020_Size", "FSObjType"
            }
            Catch
            {
                Write-Warning "    Could not enumerate items in '$($lib.Title)': $($_.Exception.Message)"
                continue
            }

            ForEach ($item in $items)
            {

                # Skip folders
                If ($item.FieldValues["FSObjType"] -eq 1) { continue }

                $fileRef = $item.FieldValues["FileRef"]
                $fileName = $item.FieldValues["FileLeafRef"]

                Try
                {
                    # Pull the File object with its Versions collection expanded
                    $file = Get-PnPProperty -ClientObject $item -Property File -Connection $connection
                    Get-PnPProperty -ClientObject $file -Property Versions -Connection $connection | Out-Null

                    $versionCount = $file.Versions.Count + 1   # +1 for the current/published version
                    $sizeBytes = $file.Length

                    $results.Add([PSCustomObject]@{
                        Filename    = $fileName
                        FileLink    = "$($site.Url.TrimEnd('/'))" + $fileRef.Substring($fileRef.IndexOf("/", 8))
                        Site        = $site.Url
                        VersionCount = $versionCount
                        SizeBytes   = $sizeBytes
                        SizeFormatted = Format-Size $sizeBytes
                    })

                    $export.Add([PSCustomObject]@{
                        Filename    = $fileName
                        FileLink    = "$($site.Url.TrimEnd('/'))" + $fileRef.Substring($fileRef.IndexOf("/", 8))
                        Site        = $site.Url
                        VersionCount = $versionCount
                        SizeBytes   = $sizeBytes
                        SizeFormatted = Format-Size $sizeBytes
                    })
                }
                Catch 
                {
                    Write-Warning "    Failed to read versions for '$fileRef': $($_.Exception.Message)"
                }

                Finally
                {
                    $export | Export-Csv -Path $CSVReportOutput -Append -NoTypeInformation -Encoding utf8 -Delimiter ";"
                    $export.Clear()
                    Write-Host "        [LOG] Processed Item: $($file.Name)" -ForegroundColor Blue
                }

                If ($ThrottleDelayMs -gt 0)
                {
                    Start-Sleep -Milliseconds $ThrottleDelayMs
                }
            }
        }
    }

    Write-Host "[INF] Scan Complete. Total files processed: $($results.Count)" -ForegroundColor Cyan
}

Catch
{
  Write-Host "[ERR] Encountered Error: " $_ -ForegroundColor 'Red'
}

Finally
{
  #Performance Counter
  $stopwatch.Stop()
  $executionTime = $stopwatch.Elapsed
  Write-Host "[END] Script Execution Time: $executionTime" -ForegroundColor 'DarkGreen'

  #Stop Transcript
  Stop-Transcript
}