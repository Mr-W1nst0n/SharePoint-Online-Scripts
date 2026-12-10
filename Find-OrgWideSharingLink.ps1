#Requires -Version 7.0
#Requires -Modules ImportExcel
#Requires -Modules PnP.PowerShell

Clear-History
Clear-Host

Try
{
  #Parameters
  $TenantPrefix = 'PUTYOURDATAHERE' #contoso
  $CompareDate = [DateTime]::Parse("September 1, 2024") #September 1, 2024
  $BatchNumCSV = 'XX' #01 02 03

  #Load Environment Variables
  $hostname = $env:computername
  $PnPClientId = (Get-Item -Path Env:\$($TenantPrefix):PnPClientId).Value
  $PnPCertPFXPath = (Get-Item -Path Env:\Common:M365CertPFXPath).Value
  $PnPCertPFXPwd = (Get-Item -Path Env:\Common:M365Cert).Value

  #Logs
  $dateTime = (Get-Date).toString('dd-MM-yyyy_hh-mm-ss')
  $directoryPath = Split-Path -Parent $PSCommandPath
  $scriptName = [io.path]::GetFileNameWithoutExtension($PSCommandPath)
  $TranscriptOutput = Join-Path -Path $directoryPath -ChildPath "01.Transcript\$TenantPrefix`_BatchNum$BatchNumCSV`_$scriptName`_$hostname`_$dateTime.log"
  $CSVReportOutput = Join-Path -Path $directoryPath -ChildPath "00.CSV\$TenantPrefix`_DeletionReport_BatchNum$BatchNumCSV`_$dateTime.csv"
  $XLSXReportOutput = Join-Path -Path $directoryPath -ChildPath "02.Output\$TenantPrefix`_DeletionReport_BatchNum$BatchNumCSV`_$dateTime.xlsx"

  $siteCSV = Import-Csv "$directoryPath\$TenantPrefix-Sites$($BatchNumCSV).csv" -Encoding 'UTF8' -Delimiter ';'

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
  Start-Transcript -Path $TranscriptOutput -NoClobber -UseMinimalHeader -IncludeInvocationHeader

  #Exclude certain libraries
  $ExcludedLists = @('Access Requests', 'App Packages', 'appdata', "appfiles", "Apps in Testing", "Cache Profiles", "Composed Looks", "Content and Structure Reports", "Content type publishing error log", "Converted Forms",
    "Device Channels", "Form Templates", "fpdatasources", "Get started with Apps for Office and SharePoint", "List Template Gallery", "Long Running Operation Status", "Maintenance Log Library", "Images", "site collection images"
    , "Master Docs", "Master Page Gallery", "MicroFeed", "NintexFormXml", "Quick Deploy Items", "Relationships List", "Reusable Content", "Reporting Metadata", "Reporting Templates", "Search Config List", "Site Assets", "Preservation Hold Library", "Solution Gallery", "Style Library", "Suggested Content Browser Locations", "Theme Gallery", "TaxonomyHiddenList", "User Information List", "Web Part Gallery", "wfpub", "wfsvc", "Workflow History", "Workflow Tasks", "Pages")

  Function QueryDeleteOrgWideSharingLink($_object, $_type, $_siteUrl, $_listUrl, $_listTitle)
  {

    #Retrieve the LastModified DateTime #Created
    $SharingInfo = [Microsoft.SharePoint.Client.ObjectSharingInformation]::GetObjectSharingInformation($_object.Context, $Item, $false, $false, $false, $true, $true, $true, $true)
    $_object.Context.Load($SharingInfo)
    $_object.Context.ExecuteQuery()
    $FilteredLastModified = $SharingInfo.SharingLinks.LastModified | Where-Object { $_ -ne "" }
    $ShareLinkLastModified = ([DateTime]$FilteredLastModified).ToLocalTime()

    $relativeUrl = $_object.FieldValues["FileRef"]
    $SharingLinks = If ($_type -eq "File" -or $_type -eq "Item") {
      Get-PnPFileSharingLink -Connection $connection -Identity $relativeUrl
    }
    ElseIf ($_type -eq "Folder") {
      Get-PnPFolderSharingLink -Connection $connection -Folder $relativeUrl
    }
  
    ForEach ($ShareLink in $SharingLinks)
    {
      If ($null -ne $SharingLinks)
      {
        If ($ShareLink.Link.Scope -eq "Organization" -and $ShareLinkLastModified -gt $CompareDate) #-lt
        {
          $result = New-Object -TypeName PSObject -Property ([ordered]@{
              SiteUrl               = $_SiteURL
              listTitle             = $_listTitle
              listUrl               = $_listUrl
              Name                  = $_type -eq 'Item' ? $_object.FieldValues["Title"] : $_object.FieldValues["FileLeafRef"]          
              RelativeURL           = $_object.FieldValues["FileRef"] 
              ObjectType            = $_Type
              ShareId               = $ShareLink.Id
              RoleList              = $ShareLink.Roles -join "|"
              Users                 = $ShareLink.GrantedToIdentitiesV2.User.Email -join "|"
              ShareLinkLastModified = $ShareLinkLastModified
              ShareLinkUrl          = $ShareLink.Link.WebUrl
              ShareLinkType         = $ShareLink.Link.Type
              ShareLinkScope        = $ShareLink.Link.Scope
              Expiration            = $ShareLink.ExpirationDateTime
              BlocksDownload        = $ShareLink.Link.PreventsDowload
              RequiresPassword      = $ShareLink.HasPassword
            })

          $result | Export-CSV $CSVReportOutput -Append -NoTypeInformation -Encoding utf8 -Delimiter ";"
          If ($result.ObjectType -eq 'File' -or $result.ObjectType -eq 'Item')
          {
            #Remove-PnPFileSharingLink -Connection $connection -FileUrl $result.RelativeURL -Identity $result.ShareId -Force
          }
          ElseIf ($result.ObjectType -eq 'Folder')
          {
            #Remove-PnPFolderSharingLink -Connection $connection -Folder $result.RelativeURL -Identity $result.ShareId -Force
          }

          Write-Host "[LOG] Processed SharedLinks: $($result.Name) in $($result.listTitle) " -ForegroundColor 'DarkGray'
        }
        ElseIf ($ShareLink.Link.Scope -eq "Organization" -and $ShareLinkLastModified -lt $CompareDate) #-gt
        {
          $Name = $_type -eq 'Item' ? $_object.FieldValues["Title"] : $_object.FieldValues["FileLeafRef"]
          Write-Host "[WNG] Skipped SharedLink for: $Name in $listTitle because LastModified Date: $ShareLinkLastModified" -ForegroundColor 'DarkYellow'
        }
        Else
        {
          $Name = $_type -eq 'Item' ? $_object.FieldValues["Title"] : $_object.FieldValues["FileLeafRef"]  
          $listTitle = $_listTitle
          $ShareLinkScope = $ShareLink.Link.Scope
          Write-Host "[WNG] Skipped: $Name in $listTitle because SharedLink Scope: $ShareLinkScope" -ForegroundColor 'DarkYellow'
        }
      }
      Else
      {
        Write-Warning '[!] GENERIC WARNING CHECK LOGS'
      }          
    }
  }

  #Performance Counter
  $stopwatch = [System.Diagnostics.Stopwatch]::StartNew()

  ForEach ($site in $siteCSV)
  {
    $siteUrl = $site.Url
    $connection = Connect-PnPOnline $siteUrl -ClientId $PnPClientId -Tenant "$TenantPrefix.onmicrosoft.com" -CertificatePath $PnPCertPFXPath -CertificatePassword (ConvertTo-SecureString -AsPlainText "$PnPCertPFXPwd" -Force) -WarningAction Ignore -ReturnConnection
    Write-Host "[INF] Processing Site: $siteUrl"  -Foregroundcolor 'DarkMagenta'

    $lists = Get-PnPList -Connection $connection -Includes BaseType, Hidden, Title, HasUniqueRoleAssignments, RootFolder | Where-Object { $_.Hidden -eq $False -and $_.Title -notin $ExcludedLists } #$_.BaseType -eq "DocumentLibrary"
    Write-Host "[INF] Total Lists To Process: $($lists.Count)" -ForegroundColor 'DarkCyan'

    ForEach ($list in $lists)
    {
      $counter = 0
      $listUrl = $list.RootFolder.ServerRelativeUrl
      $listTitle = $list.Title

      #Get all list items in batches
      $ListItems = Get-PnPListItem -Connection $connection -List $list -PageSize 2000
      $TotalItems = $ListItems.Count

      Write-Host "[INF] --- Scanning List: $listTitle / Total Items: $TotalItems" -ForegroundColor 'DarkCyan'

      #Iterate through each list item
      ForEach ($Item in $ListItems)
      {
        $counter++
        Write-Progress -Activity "Processing Items" -Status "Processing item $counter of $TotalItems" -PercentComplete (($counter / $TotalItems) * 100)

        #Check if the Item has unique permissions
        $HasUniquePermissions = Get-PnPProperty -ClientObject $Item -Property "HasUniqueRoleAssignments" -Connection $connection
        If ($HasUniquePermissions)
        {
          #Get Shared Links
          If ($list.BaseType -eq "DocumentLibrary")
          {
            $type = $item.FileSystemObjectType
          }
          Else
          {
            $type = "Item"
          }
          #Report Org-Wide SharingLinks
          QueryDeleteOrgWideSharingLink $item $type $siteUrl $listUrl $listTitle
        }
      } 
    }
  }

  Write-Host "[END] Execution Completed" -Foregroundcolor 'Green'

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