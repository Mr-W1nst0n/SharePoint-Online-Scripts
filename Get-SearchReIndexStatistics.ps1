#Requires -Version 7.0
#Requires -Modules PnP.PowerShell

Clear-Host

Try
{
    # ============================================================
    # PARAMETERS
    # ============================================================

    $TenantPrefix = 'PUTYOURDATAHERE'
    $AdminCenterURL = "https://$TenantPrefix-admin.sharepoint.com"
    $CSVReportStatistics = "SearchStatistics.csv"
    $SearchDayToRetrieve = -5
    $IncludeHiddenLibraries = $false
    $CrawlRowLimit = 100000
    $ExcludedLibraries = @(
        "Form Templates",
        "Site Assets",
        "Style Library"
    )

    $ErrorActionPreference = "Stop"

    # ============================================================
    # DYNAMIC VARIABLES
    # ============================================================

    $hostname               = $env:COMPUTERNAME
    $PnPClientId            = (Get-Item -Path "Env:${TenantPrefix}:PnPClientId").Value
    $PnPClientIdInteractive = (Get-Item -Path "Env:${TenantPrefix}:PnPClientIdInteractive").Value
    $PnPCertPFXPath         = (Get-Item -Path "Env:Common:M365CertPFXPath").Value
    $PnPCertPFXPwd          = (Get-Item -Path "Env:Common:M365Cert").Value

    # ============================================================
    # LOG PATHS
    # ============================================================

    $dateTime           = (Get-Date).ToString("dd-MM-yyyy_HH-mm-ss")
    $directoryPath      = Split-Path -Parent $PSCommandPath
    $scriptName         = [IO.Path]::GetFileNameWithoutExtension($PSCommandPath)
    $TranscriptOutput   = Join-Path $directoryPath ("01.Transcript\${TenantPrefix}_${scriptName}_${hostname}_${dateTime}.log")
    $CSVReportOutput    = Join-Path $directoryPath ("03.Exec\${TenantPrefix}_SearchCrawlDetails.csv")
    $CSVSummaryOutput   = Join-Path $directoryPath ("03.Exec\${TenantPrefix}_SearchCrawlSummary.csv")
    $CSVInputPath       = Join-Path $directoryPath ("00.CSV\${TenantPrefix}-${CSVReportStatistics}")

    Start-Transcript -Path $TranscriptOutput -Force
    $stopwatch      = [System.Diagnostics.Stopwatch]::StartNew()
    $Results        = [System.Collections.Generic.List[PSObject]]::New()
    $SummaryResults = [System.Collections.Generic.List[PSObject]]::New()

    If (!(Test-Path -LiteralPath $CSVInputPath -PathType Leaf))
    {
        throw "Input CSV file not found: $CSVInputPath"
    }

    $HubCSV = @(Import-Csv -LiteralPath $CSVInputPath -Encoding 'UTF8' -Delimiter ';')

    If ($HubCSV.Count -eq 0)
    {
        throw "Input CSV contains no records."
    }

    # ============================================================
    # CERT BASED AUTHENTICATION
    # ============================================================
    $CertPassword = ConvertTo-SecureString -String $PnPCertPFXPwd -AsPlainText -Force
    $AdminConnection = Connect-PnPOnline -Url $AdminCenterURL -ClientId $PnPClientId -Tenant "$TenantPrefix.onmicrosoft.com" -CertificatePath $PnPCertPFXPath -CertificatePassword $CertPassword -WarningAction Ignore -ReturnConnection -ErrorAction Stop
    Write-Host "[INF] Tenant connection established: $TenantPrefix" -ForegroundColor 'DarkMagenta'

    # ------------------------------------------------------------
    # DELEGATED AUTHENTICATION ONCE for Search Crawl Logs
    # ------------------------------------------------------------
    $SearchConnection = Connect-PnPOnline -Url $AdminCenterURL -ClientId $PnPClientIdInteractive -Tenant "$TenantPrefix.onmicrosoft.com" -Interactive -ReturnConnection -ErrorAction Stop
    Write-Host "[INF] Delegated Search Crawl connection established." -ForegroundColor 'DarkMagenta'

    # ============================================================
    # SEARCH DATE RANGE
    # ============================================================
    $StartDate = (Get-Date).AddDays($SearchDayToRetrieve)
    $EndDate = Get-Date
    Write-Host "[INF] Crawl Start Date: $StartDate"
    Write-Host "[INF] Crawl End Date: $EndDate"

    # ============================================================
    # PROCESS HUBS
    # ============================================================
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
            Write-Host "[INF] Processing Hub: $HubUrl" -ForegroundColor 'Cyan'
            $AssociatedSites = @(Get-PnPHubSiteChild -Identity $HubUrl -Connection $AdminConnection -ErrorAction Stop)
            Write-Host "[INF] Associated Sites: $($AssociatedSites.Count)" -ForegroundColor 'DarkGray'
        }
        Catch
        {
            Write-Warning "Failed processing Hub ${HubUrl}: $($_.Exception.Message)"
            continue
        }

        # ========================================================
        # PROCESS ASSOCIATED SITES
        # ========================================================
        $siteCounter = 0
        ForEach ($site in $AssociatedSites)
        {
            $SiteUrl = [string]$site
            if ([string]::IsNullOrWhiteSpace($SiteUrl))
            {
                continue
            }

            $siteCounter++
            Try
            {
                Write-Host "[INF] Processing Site [$siteCounter/$($AssociatedSites.Count)]: $SiteUrl" -ForegroundColor 'DarkYellow'

                # Interactive authentication is retained because # Get-PnPSearchCrawlLog requires delegated access
                $SiteConnection = Connect-PnPOnline -Url $SiteUrl -ClientId $PnPClientId -Tenant "$TenantPrefix.onmicrosoft.com" -CertificatePath $PnPCertPFXPath -CertificatePassword $CertPassword -WarningAction Ignore -ReturnConnection -ErrorAction Stop

                # ====================================================
                # DOCUMENT LIBRARIES
                # ====================================================

                $Libraries = @(Get-PnPList -Connection $SiteConnection -Includes RootFolder,ItemCount,NoCrawl -ErrorAction Stop | Where-Object {$_.BaseTemplate -eq 101 -and ($IncludeHiddenLibraries -or -not $_.Hidden) -and $_.Title -notin $ExcludedLibraries})
                Write-Host "[INF] Total Document Libraries: $($Libraries.Count)" -ForegroundColor 'DarkGreen'

                ForEach ($Library in $Libraries)
                {
                    Try
                    {
                        $LibraryTitle = $Library.Title
                        $LibraryServerRelativeUrl = ($Library.RootFolder.ServerRelativeUrl)
                        $SiteUri = [Uri]$SiteUrl
                        $LibraryAbsoluteUrl = ($SiteUri.GetLeftPart([System.UriPartial]::Authority) + $LibraryServerRelativeUrl)

                        Write-Host "[INF] Processing Library: $LibraryTitle" -ForegroundColor 'Gray'
                        Write-Host "[INF] Library URL: $LibraryAbsoluteUrl" -ForegroundColor 'DarkGray'

                        $CrawlResults = @(Get-PnPSearchCrawlLog -LogLevel 'All' -ContentSource 'Sites' -Filter $LibraryAbsoluteUrl -RowLimit $CrawlRowLimit -StartDate $StartDate -EndDate $EndDate -RawFormat -Connection $SearchConnection -ErrorAction Stop)

                        # ============================================
                        # SEARCH CRAWL STATISTICS
                        # ============================================

                        $TotalCrawlEntries = 0
                        $SuccessfulEntries = 0
                        $ErrorEntries = 0
                        $DeletedEntries = 0
                        $NoIndexEntries = 0

                        $LatestCrawlTime = $null

                        ForEach ($log in $CrawlResults)
                        {
                            $LogUrl = [string]$log.FullUrl
                            If ([string]::IsNullOrWhiteSpace($LogUrl))
                            {
                                continue
                            }

                            # Prevent matching similarly named libraries.
                            # Accept the library root and its descendants.

                            $LibraryPrefix = $LibraryAbsoluteUrl.TrimEnd('/')

                            $IsMatchingLibrary = ($LogUrl.Equals($LibraryPrefix,[System.StringComparison]::OrdinalIgnoreCase) -or $LogUrl.StartsWith("$LibraryPrefix/",[System.StringComparison]::OrdinalIgnoreCase))

                            If (-not $IsMatchingLibrary)
                            {
                                continue
                            }

                            $TotalCrawlEntries++

                            # ----------------------------------------
                            # ERROR EVALUATION
                            # ----------------------------------------

                            $HasError = (
                                ($null -ne $log.ErrorCode -and
                                 [string]$log.ErrorCode -notin @("", "0")) -or

                                ($null -ne $log.ErrorCount -and
                                 [string]$log.ErrorCount -notin @("", "0")) -or

                                ($null -ne $log.ErrorCode_AddModify -and
                                 [string]$log.ErrorCode_AddModify -notin @("", "0")) -or

                                ($null -ne $log.ErrorCode_SecurityOnly -and
                                 [string]$log.ErrorCode_SecurityOnly -notin @("", "0")) -or

                                ($null -ne $log.ErrorCode_EnumerateChildren -and
                                 [string]$log.ErrorCode_EnumerateChildren -notin @("", "0")) -or

                                ($null -ne $log.ErrorCode_EnumerateVersions -and
                                 [string]$log.ErrorCode_EnumerateVersions -notin @("", "0"))
                            )

                            If ($HasError)
                            {
                                $CrawlStatus = "Error"
                                $ErrorEntries++
                            }
                            ElseIf ($log.IsDeleted -eq $true)
                            {
                                $CrawlStatus = "Deleted"
                                $DeletedEntries++
                            }
                            Else
                            {
                                $CrawlStatus = "NoErrorReported"
                                $SuccessfulEntries++
                            }

                            If ($log.NoIndex -eq $true)
                            {
                                $NoIndexEntries++
                            }

                            # ----------------------------------------
                            # LATEST CRAWL TIME
                            # ----------------------------------------

                            $CurrentCrawlTime = $null

                            if ($log.TimeStamp)
                            {
                                $CurrentCrawlTime = [datetime]$log.TimeStamp

                                if ($null -eq $LatestCrawlTime -or $CurrentCrawlTime -gt $LatestCrawlTime)
                                {
                                    $LatestCrawlTime = $CurrentCrawlTime
                                }
                            }

                            # ----------------------------------------
                            # DETAILED REPORT
                            # ----------------------------------------

                            $Results.Add(
                                [PSCustomObject]@{
                                    HubUrl = $HubUrl
                                    SiteUrl = $SiteUrl
                                    LibraryTitle = $LibraryTitle
                                    LibraryUrl = $LibraryAbsoluteUrl
                                    LibraryNoCrawl = $Library.NoCrawl
                                    FullUrl = $log.FullUrl
                                    IsDeleted = $log.IsDeleted
                                    DeleteReason = $log.DeleteReason
                                    DeletePending = $log.DeletePending
                                    NoIndex = $log.NoIndex
                                    CrawlStatus = $CrawlStatus
                                    ErrorCode = $log.ErrorCode
                                    ErrorDesc = $log.ErrorDesc
                                    ErrorCount = $log.ErrorCount
                                    ErrorCode_AddModify = $log.ErrorCode_AddModify
                                    ErrorCode_SecurityOnly = $log.ErrorCode_SecurityOnly
                                    ErrorCount_SecurityOnly = $log.ErrorCount_SecurityOnly
                                    ErrorCode_EnumerateVersions = $log.ErrorCode_EnumerateVersions
                                    ErrorCount_EnumerateVersions = $log.ErrorCount_EnumerateVersions
                                    ErrorCode_EnumerateChildren = $log.ErrorCode_EnumerateChildren
                                    SPItemModifiedTime = $log.SPItemModifiedTime
                                    TimeStamp = $log.TimeStamp
                                    TimeStamp_AddModify = $log.TimeStamp_AddModify
                                    TimeStamp_SecurityOnly = $log.TimeStamp_SecurityOnly
                                    TimeStamp_EnumerateVersions = $log.TimeStamp_EnumerateVersions
                                    TimeStamp_EnumerateChildren = $log.TimeStamp_EnumerateChildren
                                    TimeStamp_MetadataOnly = $log.TimeStamp_MetadataOnly
                                    LastTouchedTime = $log.LastTouchedTime
                                    LastModifiedTime = $log.LastModifiedTime
                                    LastRepositoryModifiedTime = $log.LastRepositoryModifiedTime
                                    TimeStampUtc = $log.TimeStampUtc
                                    #SiteID = $log.SiteID
                                    #WebID = $log.WebID
                                    #ListID = $log.ListID
                                    #UniqueID = $log.UniqueID
                                    #ObjectID = $log.ObjectID
                                    #AccessData = $log.AccessData
                                    ChildrenCount = $log.ChildrenCount
                                    ContentSourceID = $log.ContentSourceID
                                    PartitionID = $log.PartitionID
                                    HostID = $log.HostID
                                    ExclusionReason = $log.ExclusionReason
                                    ErrorLevel = $log.ErrorLevel
                                    StatusMessage = $log.StatusMessage
                                }
                            )
                        }

                        # ============================================
                        # SUMMARY REPORT
                        # ============================================

                        $SummaryResults.Add(
                            [PSCustomObject]@{
                                HubUrl = $HubUrl
                                SiteUrl = $SiteUrl
                                LibraryTitle = $LibraryTitle
                                LibraryUrl = $LibraryAbsoluteUrl
                                LibraryItemCount = $Library.ItemCount
                                LibraryNoCrawl = $Library.NoCrawl
                                TotalCrawlEntries = $TotalCrawlEntries
                                SuccessfulEntries = $SuccessfulEntries
                                ErrorEntries = $ErrorEntries
                                DeletedEntries = $DeletedEntries
                                NoIndexEntries = $NoIndexEntries
                                LatestCrawlTime = $LatestCrawlTime
                                #SearchStartDate = $StartDate
                                #SearchEndDate = $EndDate
                                CollectionStatus = "Completed"
                                CollectionError = ""
                            }
                        )

                        Write-Host ("[INF] Library: {0} | Total: {1} | No Error: {2} | Errors: {3}" -f $LibraryTitle,$TotalCrawlEntries,$SuccessfulEntries,$ErrorEntries) -ForegroundColor 'DarkMagenta'

                    }
                    Catch
                    {
                        $ErrorMessage = $_.Exception.Message

                        Write-Warning (
                            "Collect Search Statistics failed for library ${LibraryTitle}: $ErrorMessage"
                        )

                        $SummaryResults.Add(
                            [PSCustomObject]@{

                                HubUrl = $HubUrl
                                SiteUrl = $SiteUrl
                                LibraryTitle = $LibraryTitle
                                LibraryUrl = $LibraryAbsoluteUrl
                                LibraryId = $Library.Id
                                LibraryItemCount = $Library.ItemCount
                                LibraryNoCrawl = $Library.NoCrawl
                                TotalCrawlEntries = $null
                                SuccessfulEntries = $null
                                ErrorEntries = $null
                                DeletedEntries = $null
                                NoIndexEntries = $null
                                LatestCrawlTime = $null
                                SearchStartDate = $StartDate
                                SearchEndDate = $EndDate
                                CollectionStatus = "Failed"
                                CollectionError = $ErrorMessage
                            }
                        )
                    }
                }
            }
            Catch
            {
                Write-Warning ("Failed processing Site ${SiteUrl}: $($_.Exception.Message)")
            }
        }
    }

    # ============================================================
    # EXPORT DETAILED REPORT
    # ============================================================

    If ($Results.Count -gt 0)
    {
        $Results | Export-Csv -Path $CSVReportOutput -NoTypeInformation -Encoding 'UTF8' -Delimiter ';' -Append -ErrorAction Stop
    }
    Else
    {
        Write-Warning "No crawl entries collected"
    }

    # ============================================================
    # EXPORT SUMMARY REPORT
    # ============================================================

    If ($SummaryResults.Count -gt 0)
    {
        $SummaryResults | Export-Csv -Path $CSVSummaryOutput -NoTypeInformation -Encoding 'UTF8' -Delimiter ';' -Append -ErrorAction Stop
    }

    Write-Host "[END] Execution Completed" -ForegroundColor 'DarkGreen'
    Write-Host "[END] Detailed Report: $CSVReportOutput" -ForegroundColor 'DarkGreen'
    Write-Host "[END] Summary Report: $CSVSummaryOutput" -ForegroundColor 'DarkGreen'
}
Catch
{
    Write-Host "[ERR] Encountered Error: $($_.Exception.Message)" -ForegroundColor 'Red'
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