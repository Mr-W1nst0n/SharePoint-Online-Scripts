#Requires -Version 7.0
#Requires -Modules PnP.PowerShell

Clear-History
Clear-Host

Try
{
  #Parameters
  $TenantPrefix = 'PUTYOURDATAHERE' #contoso
  $AdminCenterURL = "https://$TenantPrefix-admin.sharepoint.com"
  $IncludeHiddenLibraries = $false
  $ExcludedLibraries = @(
    "Form Templates",
    "Site Assets",
    "Style Library"
  )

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
  $CSVReportOutput = Join-Path -Path $directoryPath -ChildPath "03.Exec\$TenantPrefix`_ReIndexManual.csv"

  $ErrorActionPreference = "Stop"

  If (!(Test-Path "$directoryPath\00.CSV"))
  {
    $null = New-Item -ItemType Directory -Force -Path "$directoryPath\00.CSV"
  }

  If (!(Test-Path "$directoryPath\01.Transcript"))
  {
    $null = New-Item -ItemType Directory -Force -Path "$directoryPath\01.Transcript"
  }

  If (!(Test-Path "$directoryPath\03.Exec"))
  {
    $null = New-Item -ItemType Directory -Force -Path "$directoryPath\03.Exec"
  }

  #Start Transctipt
  Start-Transcript -Path $TranscriptOutput

  #Object to store all results for ExportCSV
  $Results = [System.Collections.Generic.List[PSObject]]::New()

  #Performance Counter
  $stopwatch = [System.Diagnostics.Stopwatch]::StartNew()

  #Check Import XLSX
  $CSVFiles = @(Get-ChildItem -Path "$directoryPath\00.CSV\*.csv" -File)

  If ($CSVFiles.Count -eq 0)
  {
    Write-Warning "No CSV files Found"
    Break
  }

  Else
  {
    $HubCSV = Import-Csv $CSVFiles -Encoding 'UTF8' -Delimiter ';'
  }

  #Connect to Admin Center   
  $connection = Connect-PnPOnline $AdminCenterURL -ClientId $PnPClientId -Tenant "$TenantPrefix.onmicrosoft.com" -CertificatePath $PnPCertPFXPath -CertificatePassword (ConvertTo-SecureString -AsPlainText "$PnPCertPFXPwd" -Force) -WarningAction Ignore -ReturnConnection -ErrorAction Stop
  Write-Host "[INF] Tenant Connection Established: $TenantPrefix"  -Foregroundcolor 'DarkMagenta'
  
  ForEach ($Hub in $HubCSV)
  {
    $HubUrl = [string]$Hub.Url
    If ([string]::IsNullOrWhiteSpace($HubUrl))
    {
      Write-Warning "Empty Hub URL found. Skipping"
      continue
    }

    Try
    {
      #ConnectToHub
      $connection = Connect-PnPOnline $Hub.Url -ClientId $PnPClientId -Tenant "$TenantPrefix.onmicrosoft.com" -CertificatePath $PnPCertPFXPath -CertificatePassword (ConvertTo-SecureString -AsPlainText "$PnPCertPFXPwd" -Force) -WarningAction Ignore -ReturnConnection -ErrorAction Stop
      Write-Host "[INF] Hub Connection Established: $($Hub.URL)" -Foregroundcolor 'DarkGray'

      #Get all sites registered into HubSite
      $AssociatedSites = @(Get-PnPHubSiteChild -Identity $Hub.Url -Connection $Connection -ErrorAction Stop)
      Write-Host "[INF] $($AssociatedSites.Count) Associated Sites Found" -ForegroundColor 'DarkGray'
    }
    
    Catch
    {
      $ErrorMessage = $_.Exception.Message
      Write-Warning "Failed Process Hub $($Hub.Url): $ErrorMessage"

      $Results.Add([PSCustomObject]@{
        HubUrl        = $HubUrl
        SiteUrl       = ""
        LibraryTitle  = ""
        ReindexStatus = "HubFailed"
        ErrorMessage  = $ErrorMessage
        ExecutionDate = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
      })

      $Results | Export-Csv -Path $CSVReportOutput -NoTypeInformation -Encoding 'UTF8'
      continue    
    }

    #Process Associated Sites
    $siteCounter = 0
    ForEach ($site in $AssociatedSites)
    {
      $SiteUrl = [string]$site
      If ([string]::IsNullOrWhiteSpace($SiteUrl))
      {
        Write-Warning 'Empty site URL returned. Skipping'
        continue
      }

      $siteCounter++
      Try
      {
        $connection = Connect-PnPOnline $site -ClientId $PnPClientId -Tenant "$TenantPrefix.onmicrosoft.com" -CertificatePath $PnPCertPFXPath -CertificatePassword (ConvertTo-SecureString -AsPlainText "$PnPCertPFXPwd" -Force) -WarningAction Ignore -ReturnConnection -ErrorAction Stop
        Write-Host "[INF] Processing Site [$siteCounter/$($AssociatedSites.Count)]: $SiteUrl" -Foregroundcolor 'DarkYellow'

        $Libraries = @(Get-PnPList -Connection $connection -ErrorAction Stop | Where-Object {$_.BaseTemplate -eq 101 -and ($IncludeHiddenLibraries -or -not $_.Hidden) -and $_.Title -notin $ExcludedLibraries})
        Write-Host "[INF] Total Document Libraries: $($Libraries.Count)" -ForegroundColor 'DarkGreen'

        ForEach ($Library in $Libraries)
        {
          $Status = "Success"
          $ErrorMessage = ""
          
          Try
          {
            #Request-PnPReIndexList -Identity $($Library.Id) -Connection $connection -ErrorAction Stop
            Write-Host "[INF] Reindex requested: $($Library.Title)" -ForegroundColor 'Cyan'
          }
          Catch
          {
            $Status = "Failed"
            $ErrorMessage = $_.Exception.Message
            Write-Warning "Reindex failed for library $($Library.Title): $ErrorMessage"
          }

          #Store execution results
          $Results.Add([PSCustomObject]@{
            HubUrl        = $HubUrl
            SiteUrl       = $SiteUrl
            LibraryTitle  = $Library.Title
            ReindexStatus = $Status
            ErrorMessage  = $ErrorMessage
            ExecutionDate = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
          })
        }
      }

      Catch
      {
        $ErrorMessage = $_.Exception.Message
        Write-Warning "Failed processing site $Site : $ErrorMessage"

        $Results.Add([PSCustomObject]@{
          HubUrl  = $HubUrl
          SiteUrl = $SiteUrl
          LibraryTitle  = ""
          ReindexStatus = "SiteFailed"
          ErrorMessage = $ErrorMessage
          ExecutionDate = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
        })
      }
    }
  }
  
  $Results | Export-Csv -Path $CSVReportOutput -NoTypeInformation -Encoding 'UTF8' -ErrorAction Stop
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
  Write-Host "[END] Script Execution Time: $executionTime" -ForegroundColor 'Green'

  #Stop Transcript
  Stop-Transcript
}