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

    #Load Environment Variables
    $hostname = $env:computername
    $PnPClientId = (Get-Item -Path Env:\$($TenantPrefix):PnPClientId).Value
    $PnPCertPFXPath = (Get-Item -Path Env:\Common:M365CertPFXPath).Value
    $PnPCertPFXPwd = (Get-Item -Path Env:\Common:M365Cert).Value

    #Logs
    $dateTime = (Get-Date).toString('dd-MM-yyyy_hh-mm-ss')
    $directoryPath = Split-Path -Parent $PSCommandPath
    $scriptName = [io.path]::GetFileNameWithoutExtension($PSCommandPath)
    $TranscriptOutput = Join-Path -Path $directoryPath -ChildPath "01.Transcript\$TenantPrefix`_$scriptName`_$hostname`_$dateTime.log"

    If (!(Test-Path "$directoryPath\00.CSV"))
    {
        $null = New-Item -ItemType Directory -Force -Path "$directoryPath\00.CSV"
    }

    If (!(Test-Path "$directoryPath\03.Exec"))
    {
        $null = New-Item -ItemType Directory -Force -Path "$directoryPath\03.Exec"
    }

    If (!(Test-Path "$directoryPath\01.Transcript"))
    {
        $null = New-Item -ItemType Directory -Force -Path "$directoryPath\01.Transcript"
    }

    #Performance Counter
    $stopwatch = [System.Diagnostics.Stopwatch]::StartNew()

    #Start Transctipt
    Start-Transcript -Path $TranscriptOutput -NoClobber -UseMinimalHeader -IncludeInvocationHeader

    #Check Import XLSX
    $CSVFiles = Get-ChildItem -Path "$directoryPath\03.Exec\*.csv" -ErrorAction 'Stop'

    If(([string]::IsNullOrWhitespace($CSVFiles)))
    {
        Write-Warning "No CSV files Found"
        Break
    }

    Else
    {
        $siteCSV = Import-Csv $CSVFiles -Encoding utf8 -Delimiter ';'
    }
    
    #Connect to Admin Center   
    $connection = Connect-PnPOnline $AdminCenterURL -ClientId $PnPClientId -Tenant "$TenantPrefix.onmicrosoft.com" -CertificatePath $PnPCertPFXPath -CertificatePassword (ConvertTo-SecureString -AsPlainText "$PnPCertPFXPwd" -Force) -WarningAction Ignore -ReturnConnection -ErrorAction Stop
    Write-Host "[INF] Tenant Connection Established: $TenantPrefix"  -Foregroundcolor 'DarkMagenta'

    $SiteCounter = 0
    ForEach ($site in $siteCSV)
    {
        $siteCounter++
        Try
        {
            $connection = Connect-PnPOnline $site.Url -ClientId $PnPClientId -Tenant "$TenantPrefix.onmicrosoft.com" -CertificatePath $PnPCertPFXPath -CertificatePassword (ConvertTo-SecureString -AsPlainText "$PnPCertPFXPwd" -Force) -WarningAction Ignore -ReturnConnection
            Write-Host " [INF] Site Connection Established: $($site.URL)" -Foregroundcolor 'DarkGray'         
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

                If ($TotalItems -ne 0)
                {
                    Write-Host ""
                    Write-Host "------------------------------" -ForegroundColor 'Yellow'
                    Write-Host "Library:    $LibraryName" -ForegroundColor 'Yellow'
                    Write-Host "Total files: $TotalItems" -ForegroundColor 'Yellow'
                    Write-Host "Total size:  $TotalSize" -ForegroundColor 'Yellow'
                    Write-Host "------------------------------" -ForegroundColor 'Yellow'
                    Write-Host ""

                    # Counters
                    $Deleted = 0
                    $Failed  = 0

                    # Delete each file
                    $Files | ForEach-Object { 
                        $Filename = $_.FieldValues.FileLeafRef
                        $item   = $_.Id

                        Try
                        {
                            Write-Host "   [INF] Removing $Filename (ID: $item)" -ForegroundColor 'Cyan'
                            #Remove-PnPListItem -List $LibraryName -Identity $item -Force -Recycle -Connection $connection -ErrorAction Stop | Out-Null
                            Remove-PnPListItem -List $LibraryName -Identity $item -Force -Connection $connection -ErrorAction Stop | Out-Null
                            $Deleted++
                            Write-Host "   [OK] Removed $Filename (ID: $item)" -ForegroundColor 'Green'
                        }

                        Catch
                        {
                            $Failed++
                            Write-Host "   [ERR] Failed to remove $Filename (ID: $item)" -ForegroundColor Red
                            Write-Host "         $($_.Exception.Message)" -ForegroundColor 'Red'
                        }
                    }
                
                    Write-Host ""
                    Write-Host "------------------------------" -ForegroundColor 'Yellow'
                    Write-Host "Deletion summary" -ForegroundColor 'Yellow'
                    Write-Host "------------------------------" -ForegroundColor 'Yellow'
                    Write-Host "Total files : $TotalItems"
                    Write-Host "Total size  : $TotalSize"
                    Write-Host "Deleted     : $Deleted" -ForegroundColor 'Green'
                    Write-Host "Failed      : $Failed" -ForegroundColor $(if ($Failed -gt 0) { "Red" } else { "Green" })
                    Write-Host "------------------------------" -ForegroundColor Yellow
                }

                Else
                {
                    Write-Host "    [INF] Library Found but TotalItems $($TotalItems)" -ForegroundColor 'Cyan'
                }
            }
        }
        Catch
        {
            Write-Host "[ERR] Library processing failed: $($_.Exception.Message)" -ForegroundColor 'Red'
        }

    }
}

Catch
{
  Write-Host "[ERR] Encountered Error: " $_ -ForegroundColor 'Red' -ErrorAction Continue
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