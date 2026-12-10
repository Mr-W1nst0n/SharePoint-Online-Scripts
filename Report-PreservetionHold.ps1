#Requires -Version 7.0
#Requires -Modules PnP.PowerShell

Clear-History
Clear-Host

Try
{
  #Parameters
  $TenantPrefix = 'PUTYOURDATAHERE' #contoso
  $AdminCenterURL = "https://$TenantPrefix-admin.sharepoint.com"
  $LibraryName ="Preservation Hold Library"

  #Load Dynamic Variables
  $hostname = $env:computername
  $PnPClientId = (Get-Item -Path Env:\$($TenantPrefix):PnPClientId).Value
  $PnPCertPFXPath = (Get-Item -Path Env:\Common:M365CertPFXPath).Value
  $PnPCertPFXPwd = (Get-Item -Path Env:\Common:M365Cert).Value

  #Logs
  $dateTime = (Get-Date).toString('dd-MM-yyyy_hh-mm-ss')
  $directoryPath = Split-Path -Parent $PSCommandPath
  $scriptName = [io.path]::GetFileNameWithoutExtension($PSCommandPath)
  $TranscriptOutput = Join-Path -Path $directoryPath -ChildPath "01.Transcript\$TenantPrefix`_$scriptName`_$hostname`_$dateTime.log"
  $CSVReportOutput = Join-Path -Path $directoryPath -ChildPath "00.CSV\$TenantPrefix`_SitesReport_$dateTime.csv"

  If (!(Test-Path "$directoryPath\00.CSV"))
  {
    $null = New-Item -ItemType Directory -Force -Path "$directoryPath\00.CSV"
  }

  If (!(Test-Path "$directoryPath\01.Transcript"))
  {
    $null = New-Item -ItemType Directory -Force -Path "$directoryPath\01.Transcript"
  }

  #Start Transctipt
  Start-Transcript -Path $TranscriptOutput

  #Performance Counter
  $stopwatch = [System.Diagnostics.Stopwatch]::StartNew()

  #Connect to Admin Center   
  $connection = Connect-PnPOnline $AdminCenterURL -ClientId $PnPClientId -Tenant "$TenantPrefix.onmicrosoft.com" -CertificatePath $PnPCertPFXPath -CertificatePassword (ConvertTo-SecureString -AsPlainText "$PnPCertPFXPwd" -Force) -WarningAction Ignore -ReturnConnection -ErrorAction Stop
  Write-Host "[INF] Tenant Connection Established: $TenantPrefix"  -Foregroundcolor 'DarkMagenta'
  
  #Get all sites
  #$Sites = Get-PnPTenantSite -Connection $connection -Detailed -Filter "Template -ne 'SPSMSITEHOST#0' -and Template -ne 'SRCHCEN#0' -ne 'APPCATALOG#0' -ne 'PWA#0' -ne 'POINTPUBLISHINGHUB#0'"
  #$Sites = Get-PnPTenantSite -Connection $connection -Detailed
  $Sites = Get-PnPTenantSite -IncludeOneDriveSites -Connection $connection -Detailed

  $TotalSites = $Sites.Count
  Write-Host "[INF] Total Sites To Process: $TotalSites" -ForegroundColor 'DarkCyan'
 
  $LibraryStatistics = @()
  $SiteCounter = 0

  ForEach ($Site in $Sites)
  {
    $siteCounter++
    Write-Progress -Activity "Processing Site: $($Site.Title)" -Status "Processing site $SiteCounter of $TotalSites" -PercentComplete (($SiteCounter / $TotalSites) * 100)

    Try
    {
      $connection = Connect-PnPOnline $site.Url -ClientId $PnPClientId -Tenant "$TenantPrefix.onmicrosoft.com" -CertificatePath $PnPCertPFXPath -CertificatePassword (ConvertTo-SecureString -AsPlainText "$PnPCertPFXPwd" -Force) -WarningAction Ignore -ReturnConnection
      Write-Host "[INF] Site Connection Established: $($site.URL)" -Foregroundcolor 'DarkGray'   
    }
    
    Catch
    {
      Write-Warning "Could not connect to $($site.Url): $($_.Exception.Message)"
      continue    
    }

    Try
    {
      #Get the Library
      $Library = Get-PnPList -Identity $LibraryName -Connection $connection
       
      #Check if document Library exist
      If($null -ne $Library)
      {
        #Get all files from the library for statistics
        $items = @(Get-PnPListItem -List $Library -PageSize 100 -Fields "FileLeafRef", "File_x0020_Size", "FSObjType" -Connection $connection)

        # Count files only
        $Files = @($items | Where-Object {
        $_.FieldValues.FSObjType -eq 0
        })

        $TotalItems = $Files.Count

        # Calculate total size in bytes
        $TotalSizeBytes = ($Files | Measure-Object -Property { [long]$_.FieldValues.File_x0020_Size } -Sum).Sum

        If ($null -eq $TotalSizeBytes)
        {
          $TotalSizeBytes = 0
        }

        #Collect site data
        $LibraryStatistics = New-Object -TypeName PSObject -Property ([ordered]@{               
          'URL'                               = $Site.Url
          'Total Files'                       = $TotalItems
          'Total Size Bytes'                  = $TotalSizeBytes
            })
      
        #Export Site Usage Data to CSV
        $LibraryStatistics | Export-Csv $CSVReportOutput -Append -NoTypeInformation -Encoding utf8 -Delimiter ";"

        # Convert size to a readable format
        If ($TotalSizeBytes -ge 1TB)
        {
          $TotalSize = "{0:N2} TB" -f ($TotalSizeBytes / 1TB)
        }
        ElseIf ($TotalSizeBytes -ge 1GB)
        {
          $TotalSize = "{0:N2} GB" -f ($TotalSizeBytes / 1GB)
        }
        ElseIf ($TotalSizeBytes -ge 1MB)
        {
          $TotalSize = "{0:N2} MB" -f ($TotalSizeBytes / 1MB)
        }
        ElseIf ($TotalSizeBytes -ge 1KB)
        {
          $TotalSize = "{0:N2} KB" -f ($TotalSizeBytes / 1KB)
        }
        Else
        {
          $TotalSize = "$TotalSizeBytes Bytes"
        }

        Write-Host "------------------------------" -ForegroundColor 'Yellow'
        #Write-Host "SiteURL:    $($site.URL)" -ForegroundColor 'Yellow'
        #Write-Host "Library:    $LibraryName" -ForegroundColor 'Yellow'
        #Write-Host "Total files: $TotalItems" -ForegroundColor 'Yellow'
        #Write-Host "Total size:  $TotalSize" -ForegroundColor 'Yellow'
        Write-Host "[STS] SiteURL $($site.URL) - Total files: $($TotalItems) - Total size: $($TotalSize)" -ForegroundColor 'Yellow'
        Write-Host "------------------------------" -ForegroundColor 'Yellow'
      }
    }

    Catch
    {
      Write-Host "[ERR] Library processing failed: $($_.Exception.Message)" -ForegroundColor 'Red'
    }
  }
  
  Write-Host "[END] Execution Completed" -Foregroundcolor 'Green'
}

Catch
{
    Write-Host "[ERR] Encountered Error: " $_.Exception.Message -ForegroundColor 'Red'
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