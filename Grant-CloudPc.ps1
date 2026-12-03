#Requires -Version 7.2
#Requires -Modules Microsoft.Graph.Authentication

[CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'High')]
param(
    [string]$ConfigPath = (Join-Path $PSScriptRoot 'cloudpc.config.json'),
    [string[]]$Upn,
    [ValidateSet('Standard', 'StaticIP')]
    [string]$Pool,
    [switch]$CheckOnly
)

$ErrorActionPreference = 'Stop'
$graph = 'https://graph.microsoft.com/v1.0'

$config = Get-Content -LiteralPath $ConfigPath -Raw | ConvertFrom-Json -AsHashtable
$requiredKeys = 'tenantId', 'standardGroupId', 'staticIpGroupId', 'requiredBaseSkuIds', 'cloudPcSkuIds'
foreach ($key in $requiredKeys) {
    $values = @($config[$key])
    if (-not $values.Count -or ($key -notlike '*SkuIds' -and $values.Count -ne 1)) {
        throw "Invalid configuration value: $key. See cloudpc.config.example.json."
    }
    foreach ($value in $values) {
        $id = [guid]::Empty
        if (-not [guid]::TryParseExact($value, 'D', [ref]$id) -or $id -eq [guid]::Empty) {
            throw "Set $key to a valid object or SKU ID."
        }
    }
}
if ($config.standardGroupId -eq $config.staticIpGroupId) {
    throw 'The provisioning pools must use different groups.'
}

if (-not $Upn) {
    $Upn = Read-Host 'Enter one or more full UPNs, separated by commas'
}
$users = @($Upn -split '[,\s]+' | Where-Object { $_ } | Select-Object -Unique)
if (-not $users.Count) {
    throw 'At least one UPN is required.'
}
foreach ($userUpn in $users) {
    if ($userUpn -notmatch '^[^@\s]+@[^@\s]+$') {
        throw "Enter a full UPN: $userUpn"
    }
}
if (-not $Pool) {
    $Pool = Read-Host 'Enter Standard or StaticIP'
    if ($Pool -notin 'Standard', 'StaticIP') {
        throw 'Choose Standard or StaticIP.'
    }
}

$targetGroupId = $config.standardGroupId
$otherGroupId = $config.staticIpGroupId
if ($Pool -eq 'StaticIP') {
    $targetGroupId, $otherGroupId = $otherGroupId, $targetGroupId
}

function Get-GraphObject([string]$Uri) {
    Invoke-MgGraphRequest -Method GET -Uri $Uri -OutputType PSObject
}

function Get-DirectMembershipId([string]$UserId) {
    $uri = "$graph/users/$UserId/memberOf?`$select=id"
    while ($uri) {
        $page = Get-GraphObject $uri
        $page.value | ForEach-Object { $_.id }
        $uri = $page.'@odata.nextLink'
    }
}

$scopes = @('User.Read.All', 'Group.Read.All')
if (-not ($CheckOnly -or $WhatIfPreference)) {
    $scopes += 'GroupMember.ReadWrite.All'
}
Connect-MgGraph -TenantId $config.tenantId -Scopes $scopes -ContextScope Process -NoWelcome
$context = Get-MgContext
if ($context.TenantId -ne $config.tenantId -or $context.AuthType -ne 'Delegated') {
    throw 'Sign in interactively to the configured tenant.'
}

foreach ($groupId in $targetGroupId, $otherGroupId) {
    $group = Get-GraphObject "$graph/groups/${groupId}?`$select=id,securityEnabled,mailEnabled,groupTypes,onPremisesSyncEnabled,isAssignableToRole,visibility,assignedLicenses"
    if (-not $group.securityEnabled -or $group.mailEnabled -or
        $group.groupTypes -contains 'DynamicMembership' -or $group.onPremisesSyncEnabled -or
        $group.isAssignableToRole -or $group.visibility -eq 'HiddenMembership') {
        throw "Use a cloud-managed, assigned-membership security group for $groupId."
    }
    if (-not ($group.assignedLicenses | Where-Object { $_.skuId -in $config.cloudPcSkuIds })) {
        throw "Group $groupId has no assigned license listed in cloudPcSkuIds."
    }
}

$results = foreach ($userUpn in $users) {
    $result = [pscustomobject]@{ Upn = $userUpn; Pool = $Pool; Status = 'Error'; Detail = ''; UserId = $null }
    $encodedUpn = [uri]::EscapeDataString($userUpn)
    $userPath = "/users/$encodedUpn"
    if ($userUpn.StartsWith('$')) {
        $escapedUpn = [uri]::EscapeDataString($userUpn.Replace("'", "''"))
        $userPath = "/users('$escapedUpn')"
    }
    try {
        $user = Get-GraphObject "$graph${userPath}?`$select=id,accountEnabled,usageLocation,assignedLicenses,licenseAssignmentStates"
    }
    catch {
        $statusCode = $_.Exception.Response.StatusCode ?? $_.Exception.StatusCode
        if ($statusCode -eq 404) {
            $result.Status = 'NotFound'
            $result.Detail = 'User lookup returned HTTP 404.'
        }
        else {
            $result.Detail = "User lookup failed: $($_.Exception.Message)"
        }
        $result
        continue
    }

    try {
        $memberships = @(Get-DirectMembershipId $user.id)
        $otherCloudPcAssignment = $user.licenseAssignmentStates | Where-Object {
            $_.skuId -in $config.cloudPcSkuIds -and $_.assignedByGroup -ne $targetGroupId
        }
        $assignmentSkuIds = @($user.licenseAssignmentStates | ForEach-Object { $_.skuId })
        $unattributedCloudPcLicense = $user.assignedLicenses | Where-Object {
            $_.skuId -in $config.cloudPcSkuIds -and $_.skuId -notin $assignmentSkuIds
        }
        $baseLicense = $user.licenseAssignmentStates | Where-Object {
            $_.skuId -in $config.requiredBaseSkuIds -and $_.state -eq 'Active' -and $_.error -eq 'None'
        }

        if ($otherGroupId -in $memberships -or $otherCloudPcAssignment -or $unattributedCloudPcLicense) {
            $result.Status = 'Blocked'
            $result.Detail = 'The user has another pool membership or an existing Cloud PC license outside the selected group.'
        }
        elseif ($targetGroupId -in $memberships) {
            $result.Status = 'AlreadyMember'
            $result.Detail = 'The user is already a direct member of the selected group.'
        }
        elseif (-not $user.accountEnabled -or -not $user.usageLocation -or -not $baseLicense) {
            $result.Status = 'Blocked'
            $result.Detail = 'The user needs an enabled account, a usage location, and an active qualifying base license.'
        }
        else {
            $result.Status = 'Ready'
            $result.Detail = 'Eligible for group enrollment.'
            $result.UserId = $user.id
        }
    }
    catch {
        $result.Detail = "Preflight failed: $($_.Exception.Message)"
    }
    $result
}

foreach ($result in $results) {
    if ($result.Status -eq 'Ready' -and -not $CheckOnly) {
        if ($PSCmdlet.ShouldProcess("$($result.Upn) in $Pool", 'Add Cloud PC group membership')) {
            $body = @{ '@odata.id' = "$graph/directoryObjects/$($result.UserId)" } | ConvertTo-Json -Compress
            try {
                Invoke-MgGraphRequest -Method POST -Uri "$graph/groups/$targetGroupId/members/`$ref" `
                    -Body $body -ContentType 'application/json' -OutputType PSObject | Out-Null
                $result.Status = 'Added'
                $result.Detail = 'Group membership added. Check provisioning status in Intune.'
            }
            catch {
                $result.Status = 'Error'
                $result.Detail = "Group membership write failed: $($_.Exception.Message)"
            }
        }
        elseif (-not $WhatIfPreference) {
            $result.Status = 'Declined'
            $result.Detail = 'Confirmation declined.'
        }
    }
    $result | Select-Object Upn, Pool, Status, Detail
}
