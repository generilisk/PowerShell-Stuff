<#
.SYNOPSIS
Adds a target user to the Active Directory groups of a source user.

.DESCRIPTION
Preserves existing target memberships. Reports added, existing, and failed groups.
-WhatIf previews additions without modifying AD or installing RSAT.
Detailed reporting and a final pause are enabled by default.

.EXAMPLE
.\Copy-UsersGroupMembership-Reviewed.ps1 -SourceUser bruwayne -TargetUser diprince

.EXAMPLE
.\Copy-UsersGroupMembership-Reviewed.ps1 -SourceUser bruwayne -TargetUser diprince -WhatIf -NoPause

.EXAMPLE
.\Copy-UsersGroupMembership-Reviewed.ps1 -SourceUser bruwayne -TargetUser diprince -SummaryOnly -NoPause
#>

[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
param(
    [ValidateNotNullOrEmpty()]
    [string]$SourceUser,

    [ValidateNotNullOrEmpty()]
    [string]$TargetUser,

    [switch]$NoPause,

    [switch]$SummaryOnly
)

function Write-ReportSection {
    param(
        [string]$Title,
        [object[]]$Items,
        [ConsoleColor]$Color
    )

    Write-Host "`n$Title ($($Items.Count))" -ForegroundColor $Color
    Write-Host ('-' * 40)

    foreach ($item in $Items) {
        Write-Host "  $($item.Name)" -ForegroundColor $Color

        if ($item.Reason) {
            Write-Host "    Reason: $($item.Reason)" -ForegroundColor Red
        }
    }
}

function Write-GroupReport {
    param(
        [string]$Source,
        [string]$Target,
        [bool]$Preview,
        [object[]]$Added,
        [object[]]$WouldAdd,
        [object[]]$Already,
        [object[]]$Failed,
        [int]$Total,
        [bool]$Compact
    )

    Write-Host ''
    Write-Host ('=' * 40)
    Write-Host '       GROUP MEMBERSHIP COPY REPORT'
    Write-Host ('=' * 40)
    Write-Host "Source User: $Source"
    Write-Host "Target User: $Target"
    Write-Host "Mode: $(if ($Preview) { 'PREVIEW (-WhatIf)' } else { 'LIVE EXECUTION' })"

    if ($Preview) {
        Write-Host "`n*** NO GROUP MEMBERSHIPS WERE CHANGED ***" -ForegroundColor Cyan
    }

    if (-not $Compact) {
        if ($Preview) {
            Write-ReportSection -Title 'WOULD ADD' -Items $WouldAdd -Color Cyan
        }
        else {
            Write-ReportSection -Title 'ADDED' -Items $Added -Color Green
        }

        Write-ReportSection -Title 'ALREADY MEMBER' -Items $Already -Color Yellow

        if ($Failed.Count -gt 0) {
            Write-ReportSection -Title 'FAILED' -Items $Failed -Color Red
        }
    }

    Write-Host ''
    Write-Host ('=' * 40)

    if (-not $Compact) {
        Write-Host 'SUMMARY'
        Write-Host ('=' * 40)
    }

    if ($Preview) {
        Write-Host "  Would Add:       $($WouldAdd.Count)" -ForegroundColor Cyan
    }
    else {
        Write-Host "  Added:           $($Added.Count)" -ForegroundColor Green
    }

    Write-Host "  Already Member:  $($Already.Count)" -ForegroundColor Yellow
    Write-Host "  Failed:          $($Failed.Count)" -ForegroundColor $(if ($Failed.Count) { 'Red' } else { 'Gray' })
    Write-Host "  Total Groups:    $Total"

    if ($Preview) {
        Write-Host "`n  No changes were made." -ForegroundColor Cyan
    }

    Write-Host ('=' * 40)
}

function Test-DirectGroupMembership {
    param(
        [string]$GroupDN,
        [string]$UserDN
    )

    $currentGroup = Get-ADGroup -Identity $GroupDN -Properties Member -ErrorAction Stop
    return $UserDN -in $currentGroup.Member
}

try {
    # Installing RSAT changes the local computer, so never do it during a preview.
    if (-not (Get-Module -ListAvailable -Name ActiveDirectory)) {
        if ($WhatIfPreference) {
            throw 'The ActiveDirectory module is missing. Install RSAT before running -WhatIf.'
        }

        $isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole(
            [Security.Principal.WindowsBuiltInRole]::Administrator
        )

        if (-not $isAdmin) {
            throw "ActiveDirectory (RSAT) is missing. Run once as administrator, or install with: Add-WindowsCapability -Online -Name 'Rsat.ActiveDirectory.DS-LDS.Tools~~~~0.0.1.0'"
        }

        Write-Host 'Installing RSAT Active Directory tools...' -ForegroundColor Cyan

        Add-WindowsCapability -Online -Name 'Rsat.ActiveDirectory.DS-LDS.Tools~~~~0.0.1.0' `
            -WhatIf:$false -Confirm:$false -ErrorAction Stop | Out-Null

        if (-not (Get-Module -ListAvailable -Name ActiveDirectory)) {
            throw 'RSAT installation completed, but the ActiveDirectory module is unavailable.'
        }
    }

    Import-Module ActiveDirectory -ErrorAction Stop

    if ([string]::IsNullOrWhiteSpace($SourceUser)) {
        $SourceUser = Read-Host 'Enter the source username (copy FROM)'
    }

    if ([string]::IsNullOrWhiteSpace($TargetUser)) {
        $TargetUser = Read-Host 'Enter the target username (copy TO)'
    }

    if ([string]::IsNullOrWhiteSpace($SourceUser) -or [string]::IsNullOrWhiteSpace($TargetUser)) {
        throw 'Both a source and a target username are required.'
    }

    $source = Get-ADUser -Identity $SourceUser -ErrorAction Stop
    $target = Get-ADUser -Identity $TargetUser -ErrorAction Stop

    if ($source.SID.Value -eq $target.SID.Value) {
        throw 'Source and target resolve to the same AD user. No changes were made.'
    }

    $sourceGroups = @(Get-ADPrincipalGroupMembership -Identity $source -ErrorAction Stop)
    $targetGroups = @(Get-ADPrincipalGroupMembership -Identity $target -ErrorAction Stop)

    $targetGroupDNs = [System.Collections.Generic.HashSet[string]]::new(
        [System.StringComparer]::OrdinalIgnoreCase
    )

    foreach ($group in $targetGroups) {
        [void]$targetGroupDNs.Add($group.DistinguishedName)
    }

    $addedGroups = @()
    $previewGroups = @()
    $existingGroups = @()
    $failedGroups = @()
    $isPreview = [bool]$WhatIfPreference

    foreach ($group in $sourceGroups) {
        if ($targetGroupDNs.Contains($group.DistinguishedName)) {
            $existingGroups += [pscustomobject]@{ Name = $group.Name; Reason = $null }
            continue
        }

        if ($isPreview) {
            $previewGroups += [pscustomobject]@{ Name = $group.Name; Reason = $null }
        }

        try {
            if ($PSCmdlet.ShouldProcess($target.SamAccountName, "Add to group $($group.Name)")) {
                Add-ADGroupMember -Identity $group.DistinguishedName -Members $target -ErrorAction Stop
                $addedGroups += [pscustomobject]@{ Name = $group.Name; Reason = $null }
            }
        }
        catch {
            $originalError = $_

            # Verify actual direct membership; do not rely on localized error text.
            try {
                $isMember = Test-DirectGroupMembership `
                    -GroupDN $group.DistinguishedName -UserDN $target.DistinguishedName

                if ($isMember) {
                    $existingGroups += [pscustomobject]@{ Name = $group.Name; Reason = $null }
                    [void]$targetGroupDNs.Add($group.DistinguishedName)
                }
                else {
                    $failedGroups += [pscustomobject]@{
                        Name = $group.Name
                        Reason = $originalError.Exception.Message
                    }
                }
            }
            catch {
                $failedGroups += [pscustomobject]@{
                    Name = $group.Name
                    Reason = $originalError.Exception.Message
                }
            }
        }
    }

    $reportParams = @{
        Source   = $source.SamAccountName
        Target   = $target.SamAccountName
        Preview  = $isPreview
        Added    = $addedGroups
        WouldAdd = $previewGroups
        Already  = $existingGroups
        Failed   = $failedGroups
        Total    = $sourceGroups.Count
        Compact  = [bool]$SummaryOnly
    }

    Write-GroupReport @reportParams
}
catch {
    Write-Error "Group membership copy could not complete: $($_.Exception.Message)"
}
finally {
    if (-not $NoPause -and [Environment]::UserInteractive) {
        Read-Host -Prompt 'Press Enter to exit' | Out-Null
    }
}