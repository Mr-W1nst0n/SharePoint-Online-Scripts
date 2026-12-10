#Requires -Version 7.0
#Requires -Modules ImportExcel
#Requires -Modules PnP.PowerShell

Clear-History
Clear-Host

Try
{
  #Parameters
  $TenantPrefix = 'wipoprod' #wipodevops #wipotst #wipoprod
  $AdminCenterURL = "https://$TenantPrefix-admin.sharepoint.com"

  #Load Dynamic Variables
  $hostname = $env:computername
  $PnPClientId = (Get-Item -Path Env:\$($TenantPrefix):PnPClientId).Value ##22deb327-9a1c-424c-aa16-871311db7938 ##96a1b51b-5e7f-477a-9491-25749a179062 ##975bf4b2-3965-428b-a95a-e69fb1962295
  $PnPCertPFXPath = (Get-Item -Path Env:\Common:WIPOM365CertPFXPath).Value #C:\CODE\m365-coc_wipo_int.pfx
  $PnPCertPFXPwd = (Get-Item -Path Env:\Common:WIPOM365Cert).Value

  #Logs
  $dateTime = (Get-Date).toString('dd-MM-yyyy_hh-mm-ss')
  $directoryPath = Split-Path -Parent $PSCommandPath
  $scriptName = [io.path]::GetFileNameWithoutExtension($PSCommandPath)
  $TranscriptOutput = Join-Path -Path $directoryPath -ChildPath "01.Transcript\$TenantPrefix`_$scriptName`_$hostname`_$dateTime.log"
  $CSVReportOutput = Join-Path -Path $directoryPath -ChildPath "00.CSV\$TenantPrefix`_SitesReport_$dateTime.csv"
  $XLSXReportOutput = Join-Path -Path $directoryPath -ChildPath "02.Output\$TenantPrefix`_SitesReport_$dateTime.xlsx"

  If (!(Test-Path "$directoryPath\00.CSV"))
  {
    $null = New-Item -ItemType Directory -Force -Path "$directoryPath\00.CSV"
  }

  If (!(Test-Path "$directoryPath\01.Transcript"))
  {
    $null = New-Item -ItemType Directory -Force -Path "$directoryPath\01.Transcript"
  }

  If (!(Test-Path "$directoryPath\02.Output"))
  {
    $null = New-Item -ItemType Directory -Force -Path "$directoryPath\02.Output"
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
  $Sites = Get-PnPTenantSite -Connection $connection -Detailed

  $TotalSites = $Sites.Count
  Write-Host "[INF] Total Sites To Process: $TotalSites" -ForegroundColor 'DarkCyan'
 
  $SiteUsageData = @()
  $counter = 0

  ForEach ($Site in $Sites)
  {
    $counter++
    Write-Progress -Activity "Processing Site: $($Site.Title)" -Status "Processing site $counter of $TotalSites" -PercentComplete (($counter / $TotalSites) * 100)

    #Collect site data
    $SiteUsageData = New-Object -TypeName PSObject -Property ([ordered]@{               
      'Title'                             = $Site.Title
      'URL'                               = $Site.Url
      'Lock Status'                       = $Site.LockState
      'Subsites Count'                    = $Site.WebsCount
      'Is Teams Channel Connected'        = $Site.IsTeamsChannelConnected
      'Is Teams Connected'                = $Site.IsTeamsConnected
      'Teams Channel Type'                = $Site.TeamsChannelType
      'Template'                          = $Site.Template        
      'Storage Used (GB)'                 = ($Site.StorageUsageCurrent / 1024)
        })
  
    #Export Site Usage Data to CSV
    $SiteUsageData | Export-Csv $CSVReportOutput -Append -NoTypeInformation -Encoding utf8 -Delimiter ";"
    Write-Host "[LOG] Processed Site: $($SiteUsageData.Title)" -ForegroundColor 'DarkGray'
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

  If (Test-Path $CSVReportOutput)
  {
    #Coverting CSV to Excel File
    Import-Csv -Path $CSVReportOutput -Encoding utf8 -Delimiter ";" | Export-Excel -Path $XLSXReportOutput -AutoSize -FreezeTopRow -Show
    Remove-Item -Path $CSVReportOutput -Force
    Write-Host "[END] CSV to XLSX ready at: $XLSXReportOutput" -ForegroundColor 'Blue'
  }

  Else
  {
    Write-Host "[!!!] No CSV File Generated" -ForegroundColor 'Blue'
  }

  #Stop Transcript
  Stop-Transcript
}