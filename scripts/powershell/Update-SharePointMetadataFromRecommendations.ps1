<#
.SYNOPSIS
    Applies approved SharePoint metadata recommendations to SharePoint Online items.

.DESCRIPTION
    Reads a recommendations CSV emitted by the sharepoint-metadata-analyzer skill,
    filters to approved rows, and applies field updates to SharePoint files and
    folders in controlled batches. Supports dry-run, per-item change logging,
    and rollback. Uses PnP.PowerShell with app-only certificate authentication
    and Microsoft Graph for supplementary lookups.

.PARAMETER RecommendationsCsv
    Path to the recommendations CSV produced by sharepoint-metadata-analyzer.

.PARAMETER TenantId
    Microsoft Entra tenant ID (GUID) used for app-only authentication.

.PARAMETER ClientId
    Application (client) ID of the Entra app registration.

.PARAMETER CertificatePath
    Path to a PFX certificate file. Mutually exclusive with CertificateThumbprint.

.PARAMETER CertificatePassword
    SecureString password for the PFX certificate. Optional.

.PARAMETER CertificateThumbprint
    Thumbprint of a certificate installed in CurrentUser\My or LocalMachine\My.

.PARAMETER AdminUrl
    SharePoint admin site URL (e.g. https://contoso-admin.sharepoint.com). Used
    for tenant-wide operations.

.PARAMETER LogDirectory
    Directory where change log and rollback CSV files will be written.
    Default: ./logs.

.PARAMETER BatchSize
    Number of recommendations to process per batch. Default: 50.

.PARAMETER DelaySecondsBetweenBatches
    Seconds to pause between batches to reduce throttling pressure. Default: 2.

.PARAMETER MaxRows
    Cap on total rows to process. 0 = unlimited. Default: 0.

.PARAMETER SiteUrlFilter
    Optional wildcard filter (-like) applied to SiteUrl, to scope a run to a
    subset of sites.

.PARAMETER ConfidenceThreshold
    Minimum Confidence value (0..1) required to apply a row. Default: 0.75.

.PARAMETER IncludeLowConfidence
    Apply rows below ConfidenceThreshold.

.PARAMETER AllowOverwrite
    Apply rows even when the live CurrentValue does not match the value
    recorded in the recommendation.

.PARAMETER AllowedFields
    Optional list of field internal names. When set, only these fields can be
    updated.

.PARAMETER BlockedFields
    Field internal names that must never be updated. Defaults include system
    fields such as ID, Created, Modified, Author, Editor, ContentTypeId.

.PARAMETER RequireApproval
    When true (default) only rows whose Approved column resolves to a truthy
    value are applied. Disable to ignore the Approved column (not recommended).

.PARAMETER DryRun
    Plan changes without applying. Default behaviour.

.PARAMETER Apply
    Explicitly opts in to mutating SharePoint. Without -Apply the script runs
    in dry-run mode regardless of -DryRun.

.PARAMETER Rollback
    Switches to rollback mode. RecommendationsCsv must be a rollback CSV
    previously produced by an apply run.

.EXAMPLE
    ./Update-SharePointMetadataFromRecommendations.ps1 `
        -RecommendationsCsv ./recs.csv `
        -TenantId 00000000-0000-0000-0000-000000000000 `
        -ClientId 11111111-1111-1111-1111-111111111111 `
        -CertificateThumbprint ABCDEF0123456789 `
        -AdminUrl https://contoso-admin.sharepoint.com

    Dry run that prints planned updates.

.EXAMPLE
    ./Update-SharePointMetadataFromRecommendations.ps1 `
        -RecommendationsCsv ./recs.csv -Apply -BatchSize 25 `
        -TenantId $tid -ClientId $cid -CertificatePath ./app.pfx

    Applies updates in batches of 25.

.EXAMPLE
    ./Update-SharePointMetadataFromRecommendations.ps1 `
        -RecommendationsCsv ./logs/rollback-20260523-120000.csv `
        -Rollback -Apply -TenantId $tid -ClientId $cid `
        -CertificateThumbprint $thumb

    Rolls back a previous apply run.

.NOTES
    Requires PnP.PowerShell 2.x and Microsoft.Graph (Authentication + Files)
    modules. Tested with PowerShell 7.4 on Windows and Linux.
#>

[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'High',
    DefaultParameterSetName = 'Thumbprint')]
param(
    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$RecommendationsCsv,

    [Parameter(Mandatory = $true)]
    [ValidatePattern('^[0-9a-fA-F-]{32,36}$')]
    [string]$TenantId,

    [Parameter(Mandatory = $true)]
    [ValidatePattern('^[0-9a-fA-F-]{32,36}$')]
    [string]$ClientId,

    [Parameter(ParameterSetName = 'Pfx', Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$CertificatePath,

    [Parameter(ParameterSetName = 'Pfx')]
    [System.Security.SecureString]$CertificatePassword,

    [Parameter(ParameterSetName = 'Thumbprint', Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$CertificateThumbprint,

    [Parameter()]
    [string]$AdminUrl,

    [Parameter()]
    [string]$LogDirectory = (Join-Path -Path (Get-Location) -ChildPath 'logs'),

    [Parameter()]
    [ValidateRange(1, 500)]
    [int]$BatchSize = 50,

    [Parameter()]
    [ValidateRange(0, 600)]
    [int]$DelaySecondsBetweenBatches = 2,

    [Parameter()]
    [ValidateRange(0, [int]::MaxValue)]
    [int]$MaxRows = 0,

    [Parameter()]
    [string]$SiteUrlFilter,

    [Parameter()]
    [ValidateRange(0.0, 1.0)]
    [double]$ConfidenceThreshold = 0.75,

    [switch]$IncludeLowConfidence,
    [switch]$AllowOverwrite,

    [Parameter()]
    [string[]]$AllowedFields,

    [Parameter()]
    [string[]]$BlockedFields = @(
        'ID', 'Created', 'Modified', 'Author', 'Editor',
        'ContentTypeId', 'GUID', '_UIVersionString', '_UIVersion',
        'owshiddenversion', 'FileLeafRef', 'FileRef', 'FileDirRef',
        'UniqueId', 'ParentUniqueId'
    ),

    [Parameter()]
    [bool]$RequireApproval = $true,

    [switch]$DryRun,
    [switch]$Apply,
    [switch]$Rollback
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

#region Helpers

function Write-Info {
    param([string]$Message)
    Write-Host "[$(Get-Date -Format 'HH:mm:ss')] $Message" -ForegroundColor Cyan
}

function Write-WarnMsg {
    param([string]$Message)
    Write-Warning $Message
}

function Test-RequiredModule {
    param([string]$Name, [string]$MinimumVersion)
    $mod = Get-Module -ListAvailable -Name $Name |
        Sort-Object Version -Descending | Select-Object -First 1
    if (-not $mod) {
        throw "Required module '$Name' is not installed. Install with: Install-Module $Name -Scope CurrentUser"
    }
    if ($MinimumVersion -and ($mod.Version -lt [version]$MinimumVersion)) {
        throw "Module '$Name' version $($mod.Version) is below required $MinimumVersion."
    }
    Import-Module $Name -ErrorAction Stop | Out-Null
}

function ConvertTo-Bool {
    param($Value)
    if ($null -eq $Value) { return $false }
    $s = ([string]$Value).Trim().ToLowerInvariant()
    return $s -in @('1', 'true', 'yes', 'y', 'approved', 'approve', 'ok')
}

function Resolve-Column {
    param(
        [Parameter(Mandatory)] $Row,
        [Parameter(Mandatory)] [string[]]$Candidates
    )
    foreach ($c in $Candidates) {
        if ($Row.PSObject.Properties.Name -contains $c) {
            $v = $Row.$c
            if ($null -ne $v -and "$v".Trim() -ne '') { return [string]$v }
        }
    }
    return $null
}

function Get-LogPaths {
    param([string]$Directory, [string]$Mode)
    if (-not (Test-Path -Path $Directory)) {
        New-Item -ItemType Directory -Path $Directory -Force | Out-Null
    }
    $stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
    [pscustomobject]@{
        ChangeLog = Join-Path $Directory "changelog-$Mode-$stamp.csv"
        Rollback  = Join-Path $Directory "rollback-$Mode-$stamp.csv"
        Summary   = Join-Path $Directory "summary-$Mode-$stamp.txt"
    }
}

function Add-LogRow {
    param(
        [Parameter(Mandatory)] [string]$Path,
        [Parameter(Mandatory)] [pscustomobject]$Row
    )
    $exists = Test-Path -Path $Path
    $Row | Export-Csv -Path $Path -Append:$exists -NoTypeInformation -Encoding UTF8
}

function Get-RequiredColumns {
    @('SiteUrl', 'FieldInternalName', 'RecommendedValue')
}

function Test-CsvSchema {
    param([Parameter(Mandatory)] $FirstRow, [bool]$RequireApprovalColumn = $true)
    if ($null -eq $FirstRow) {
        throw "Input CSV is empty."
    }
    $cols = $FirstRow.PSObject.Properties.Name
    $missing = @()
    foreach ($r in (Get-RequiredColumns)) {
        $alts = switch ($r) {
            'FieldInternalName' { @('FieldInternalName', 'FieldName', 'Field') }
            'RecommendedValue'  { @('RecommendedValue', 'NewValue', 'ProposedValue') }
            default             { @($r) }
        }
        if (-not ($alts | Where-Object { $cols -contains $_ })) {
            $missing += "$r (any of: $($alts -join ', '))"
        }
    }

    # Validate Approved column presence when RequireApproval is enabled
    if ($RequireApprovalColumn) {
        $approvalAlts = @('Approved', 'Approval', 'Status')
        if (-not ($approvalAlts | Where-Object { $cols -contains $_ })) {
            $missing += "Approved (any of: $($approvalAlts -join ', ')) - required when -RequireApproval is true"
        }
    }

    if ($missing.Count -gt 0) {
        throw "Recommendations CSV is missing required column(s): $($missing -join '; ')"
    }
}

function Get-ItemUrl {
    param($Row)
    Resolve-Column -Row $Row -Candidates @(
        'ItemUrl', 'FileUrl', 'FolderUrl', 'Url', 'ServerRelativeUrl'
    )
}

function Get-ItemId {
    param($Row)
    $v = Resolve-Column -Row $Row -Candidates @('ItemId', 'ListItemId', 'Id')
    if ($null -ne $v) {
        $n = 0
        if ([int]::TryParse($v, [ref]$n)) { return $n }
    }
    return $null
}

function Get-ListTitle {
    param($Row)
    Resolve-Column -Row $Row -Candidates @('ListTitle', 'Library', 'List', 'ListName')
}

function Get-FieldName {
    param($Row)
    Resolve-Column -Row $Row -Candidates @('FieldInternalName', 'FieldName', 'Field')
}

function Get-NewValue {
    param($Row)
    Resolve-Column -Row $Row -Candidates @('RecommendedValue', 'NewValue', 'ProposedValue')
}

function Get-OldValue {
    param($Row)
    Resolve-Column -Row $Row -Candidates @('CurrentValue', 'OldValue', 'PreviousValue')
}

function Get-RecommendationId {
    param($Row)
    Resolve-Column -Row $Row -Candidates @('RecommendationId', 'Id', 'BatchId')
}

function Get-Confidence {
    param($Row)
    $v = Resolve-Column -Row $Row -Candidates @('Confidence', 'Score')
    if ($null -eq $v) { return $null }
    $d = 0.0
    if ([double]::TryParse($v, [ref]$d)) { return $d }
    return $null
}

function Connect-Site {
    param([string]$SiteUrl)
    $params = @{
        Url      = $SiteUrl
        ClientId = $ClientId
        Tenant   = $TenantId
    }
    if ($PSCmdlet.ParameterSetName -eq 'Pfx') {
        $params['CertificatePath'] = $CertificatePath
        if ($CertificatePassword) {
            $params['CertificatePassword'] = $CertificatePassword
        }
    }
    else {
        $params['Thumbprint'] = $CertificateThumbprint
    }
    Connect-PnPOnline @params -ErrorAction Stop
}

function Resolve-ListItem {
    param(
        [Parameter(Mandatory)] [string]$SiteUrl,
        [string]$ListTitle,
        [Nullable[int]]$ItemId,
        [string]$ItemUrl
    )

    if ($ListTitle -and $ItemId) {
        try {
            return Get-PnPListItem -List $ListTitle -Id $ItemId -ErrorAction Stop
        }
        catch {
            Write-WarnMsg "Direct lookup by ListTitle+ItemId failed: $($_.Exception.Message). Falling back to URL."
        }
    }

    if (-not $ItemUrl) {
        throw "Cannot resolve item: neither (ListTitle, ItemId) nor ItemUrl is available."
    }

    try {
        $uri = [System.Uri]$ItemUrl
        $serverRel = $uri.AbsolutePath
    }
    catch {
        $serverRel = $ItemUrl
    }

    try {
        $file = Get-PnPFile -Url $serverRel -AsListItem -ErrorAction Stop
        return $file
    }
    catch {
        $folder = Get-PnPFolder -Url $serverRel -ErrorAction Stop
        return Get-PnPProperty -ClientObject $folder -Property ListItemAllFields
    }
}

#endregion Helpers

#region Pre-flight

if ($Apply -and $DryRun) {
    throw "-Apply and -DryRun cannot both be specified."
}
$EffectiveApply = [bool]$Apply
$Mode = if ($EffectiveApply) { 'apply' } else { 'dryrun' }
if ($Rollback) { $Mode = if ($EffectiveApply) { 'rollback-apply' } else { 'rollback-dryrun' } }

if (-not (Test-Path -Path $RecommendationsCsv)) {
    throw "Recommendations CSV not found: $RecommendationsCsv"
}

Write-Info "Loading PnP.PowerShell and Microsoft.Graph modules..."
Test-RequiredModule -Name PnP.PowerShell -MinimumVersion '2.2.0'
try { Test-RequiredModule -Name Microsoft.Graph.Authentication } catch { Write-WarnMsg $_.Exception.Message }

Write-Info "Importing CSV: $RecommendationsCsv"
$rows = Import-Csv -Path $RecommendationsCsv
if (-not $rows -or $rows.Count -eq 0) {
    throw "Recommendations CSV contains no rows."
}
Test-CsvSchema -FirstRow $rows[0] -RequireApprovalColumn ($RequireApproval -and -not $Rollback)
Write-Info "Loaded $($rows.Count) row(s). Mode: $Mode."

$logs = Get-LogPaths -Directory $LogDirectory -Mode $Mode
Write-Info "Change log: $($logs.ChangeLog)"
if (-not $Rollback) { Write-Info "Rollback CSV: $($logs.Rollback)" }

#endregion Pre-flight

#region Filtering

$filtered = New-Object System.Collections.Generic.List[object]
$skipReasons = @{}

function Add-Skip {
    param([string]$Reason, $Row)
    $skipReasons[$Reason] = (($skipReasons[$Reason] | ForEach-Object { $_ }) + 1) | Select-Object -Last 1
    Add-LogRow -Path $logs.ChangeLog -Row ([pscustomobject]@{
        Timestamp        = (Get-Date).ToString('o')
        RecommendationId = Get-RecommendationId $Row
        SiteUrl          = Resolve-Column $Row @('SiteUrl')
        ItemUrl          = Get-ItemUrl $Row
        ListTitle        = Get-ListTitle $Row
        ItemId           = Get-ItemId $Row
        Field            = Get-FieldName $Row
        OldValue         = Get-OldValue $Row
        NewValue         = Get-NewValue $Row
        Status           = 'Skipped'
        Error            = $Reason
        BatchId          = Resolve-Column $Row @('BatchId')
        Mode             = $Mode
        ActorClientId    = $ClientId
    })
}

foreach ($r in $rows) {
    $siteUrl = Resolve-Column $r @('SiteUrl')
    if (-not $siteUrl) { Add-Skip 'Missing SiteUrl' $r; continue }
    if ($SiteUrlFilter -and ($siteUrl -notlike $SiteUrlFilter)) {
        Add-Skip "SiteUrl does not match filter $SiteUrlFilter" $r; continue
    }

    $field = Get-FieldName $r
    if (-not $field) { Add-Skip 'Missing FieldInternalName/FieldName' $r; continue }
    if ($BlockedFields -contains $field) { Add-Skip "Field '$field' is blocked" $r; continue }
    if ($AllowedFields -and ($AllowedFields -notcontains $field)) {
        Add-Skip "Field '$field' not in AllowedFields" $r; continue
    }

    if (-not $Rollback -and $RequireApproval) {
        $approved = ConvertTo-Bool (Resolve-Column $r @('Approved', 'Approval', 'Status'))
        if (-not $approved) { Add-Skip 'Not approved' $r; continue }
    }

    if (-not $Rollback -and -not $IncludeLowConfidence) {
        $conf = Get-Confidence $r
        if ($null -ne $conf -and $conf -lt $ConfidenceThreshold) {
            Add-Skip "Confidence $conf below threshold $ConfidenceThreshold" $r; continue
        }
    }

    $filtered.Add($r)
    if ($MaxRows -gt 0 -and $filtered.Count -ge $MaxRows) {
        Write-Info "Reached MaxRows=$MaxRows; stopping intake."
        break
    }
}

Write-Info "After filtering: $($filtered.Count) row(s) eligible; $($rows.Count - $filtered.Count) skipped pre-flight."

if ($filtered.Count -eq 0) {
    Write-Info "Nothing to do. Exiting."
    Set-Content -Path $logs.Summary -Value @(
        "Mode: $Mode",
        "Input: $RecommendationsCsv",
        "Eligible: 0",
        "Skipped: $($rows.Count)"
    ) -Encoding UTF8
    return
}

#endregion Filtering

#region Execute

$grouped = $filtered | Group-Object {
    Resolve-Column $_ @('SiteUrl')
}

$totalApplied = 0
$totalFailed = 0
$totalSkipped = 0
$batchIndex = 0

foreach ($g in $grouped) {
    $siteUrl = $g.Name
    Write-Info "Connecting to site: $siteUrl"
    try {
        Connect-Site -SiteUrl $siteUrl
    }
    catch {
        Write-WarnMsg "Failed to connect to ${siteUrl}: $($_.Exception.Message). Skipping all rows for this site."
        foreach ($r in $g.Group) {
            $totalFailed++
            Add-LogRow -Path $logs.ChangeLog -Row ([pscustomobject]@{
                Timestamp        = (Get-Date).ToString('o')
                RecommendationId = Get-RecommendationId $r
                SiteUrl          = $siteUrl
                ItemUrl          = Get-ItemUrl $r
                ListTitle        = Get-ListTitle $r
                ItemId           = Get-ItemId $r
                Field            = Get-FieldName $r
                OldValue         = Get-OldValue $r
                NewValue         = Get-NewValue $r
                Status           = 'Failed'
                Error            = "Site connect failed: $($_.Exception.Message)"
                BatchId          = Resolve-Column $r @('BatchId')
                Mode             = $Mode
                ActorClientId    = $ClientId
            })
        }
        continue
    }

    $siteRows = @($g.Group)
    for ($i = 0; $i -lt $siteRows.Count; $i += $BatchSize) {
        $batchIndex++
        $batch = $siteRows[$i..([Math]::Min($i + $BatchSize - 1, $siteRows.Count - 1))]
        Write-Info "Batch #$batchIndex on $siteUrl - $($batch.Count) item(s)."

        foreach ($r in $batch) {
            $rid       = Get-RecommendationId $r
            $itemUrl   = Get-ItemUrl $r
            $listTitle = Get-ListTitle $r
            $itemId    = Get-ItemId $r
            $field     = Get-FieldName $r
            $newValue  = Get-NewValue $r
            $expected  = Get-OldValue $r
            $batchId   = Resolve-Column $r @('BatchId')

            $status = 'Planned'
            $errorMsg = ''
            $actualOld = $null
            $item = $null

            try {
                $item = Resolve-ListItem -SiteUrl $siteUrl -ListTitle $listTitle `
                    -ItemId $itemId -ItemUrl $itemUrl
                if ($null -eq $item) { throw "Item could not be resolved." }

                $actualOld = $item[$field]

                $isEmpty = ($null -eq $actualOld -or "$actualOld".Trim() -eq '')
                if (-not $isEmpty -and -not $AllowOverwrite) {
                    if ($null -ne $expected -and "$actualOld" -ne "$expected") {
                        throw "Live CurrentValue '$actualOld' does not match expected '$expected'; pass -AllowOverwrite to force."
                    }
                }

                if (-not $Rollback) {
                    Add-LogRow -Path $logs.Rollback -Row ([pscustomobject]@{
                        Timestamp        = (Get-Date).ToString('o')
                        RecommendationId = $rid
                        SiteUrl          = $siteUrl
                        ItemUrl          = $itemUrl
                        ListTitle        = $listTitle
                        ItemId           = $item.Id
                        FieldInternalName = $field
                        CurrentValue     = "$newValue"
                        RecommendedValue = "$actualOld"
                        Approved         = 'true'
                        BatchId          = $batchId
                        Note             = "Rollback to value present before $Mode at $(Get-Date -Format 'o')"
                    })
                }

                if ($EffectiveApply) {
                    if ($PSCmdlet.ShouldProcess(
                        "$siteUrl :: $($item.Id) [$field]",
                        "Set '$actualOld' -> '$newValue'")) {
                        if ($listTitle) {
                            Set-PnPListItem -List $listTitle -Identity $item.Id `
                                -Values @{ $field = $newValue } -ErrorAction Stop | Out-Null
                        } else {
                            Set-PnPListItem -Identity $item.Id `
                                -Values @{ $field = $newValue } -ErrorAction Stop | Out-Null
                        }
                        $status = 'Applied'
                        $totalApplied++
                    }
                    else {
                        $status = 'SkippedByConfirm'
                        $totalSkipped++
                    }
                }
                else {
                    $status = 'DryRun'
                }
            }
            catch {
                $status = 'Failed'
                $errorMsg = $_.Exception.Message
                $totalFailed++
            }

            Add-LogRow -Path $logs.ChangeLog -Row ([pscustomobject]@{
                Timestamp        = (Get-Date).ToString('o')
                RecommendationId = $rid
                SiteUrl          = $siteUrl
                ItemUrl          = $itemUrl
                ListTitle        = $listTitle
                ItemId           = if ($item) { $item.Id } else { $itemId }
                Field            = $field
                OldValue         = "$actualOld"
                NewValue         = "$newValue"
                Status           = $status
                Error            = $errorMsg
                BatchId          = $batchId
                Mode             = $Mode
                ActorClientId    = $ClientId
            })
        }

        if ($DelaySecondsBetweenBatches -gt 0 -and ($i + $BatchSize) -lt $siteRows.Count) {
            Write-Info "Sleeping $DelaySecondsBetweenBatches s before next batch..."
            Start-Sleep -Seconds $DelaySecondsBetweenBatches
        }
    }

    try { Disconnect-PnPOnline -ErrorAction SilentlyContinue } catch { }
}

#endregion Execute

#region Summary

$summary = @(
    "Mode:             $Mode",
    "Input:            $RecommendationsCsv",
    "Total rows:       $($rows.Count)",
    "Eligible:         $($filtered.Count)",
    "Applied:          $totalApplied",
    "Failed:           $totalFailed",
    "Skipped:          $totalSkipped (plus $($rows.Count - $filtered.Count) pre-filtered)",
    "Batch size:       $BatchSize",
    "Batches run:      $batchIndex",
    "Change log:       $($logs.ChangeLog)"
)

if (-not $Rollback) {
    $summary += "Rollback CSV:     $($logs.Rollback)"
}

Set-Content -Path $logs.Summary -Value $summary -Encoding UTF8
$summary | ForEach-Object { Write-Info $_ }

#endregion Summary
