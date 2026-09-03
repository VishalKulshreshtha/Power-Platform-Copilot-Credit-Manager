<#
.SYNOPSIS
Windows Forms admin UI to get and set Microsoft Copilot Studio Copilot Credits allocation for Power Platform environments.

.DESCRIPTION
This sample opens a desktop dashboard for Power Platform administrators. The dashboard uses an
interactive admin sign-in through Connect-AzAccount and calls Microsoft Power Platform licensing APIs
for the MCSMessages currency type used by Copilot Studio Copilot Credits.

IMPORTANT:
- Click Get Data first.
- Review and edit only the intended columns before clicking Set Data.
- Use this script in a limited scope or non-production tenant first to validate behavior.
- API behavior, schema, and availability can change.

PRIVACY AND DATA HANDLING:
- This script runs locally on the administrator machine.
- Tokens are held in memory by the PowerShell/Az.Accounts session.
- Data is shown locally in the form and is only written to disk if the admin clicks Export CSV.
- Data is sent only to Microsoft Power Platform APIs.

DISCLAIMER:
This is a sample automation utility. Microsoft does not guarantee suitability for every tenant,
environment, licensing configuration, or future API version. Use at your own discretion and validate
results in the Power Platform admin center.

REQUIRED ROLE:
Run with an account that has Power Platform Administrator or equivalent permissions.

SAMPLE USAGE:
.\PowerPlatformCopilotCreditManager.ps1
#>

[CmdletBinding()]
param()

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$ApiBaseUrl = "https://api.powerplatform.com"
$ApiVersion = "2024-10-01"
$CurrencyType = "MCSMessages"
$AllocationUri = "$ApiBaseUrl/licensing/allocationsByEnvironment?api-version=$ApiVersion"
$script:AccessToken = $null
$script:LicensingAccessToken = $null
$script:GridTable = $null
$script:TenantCreditOverview = $null

function Ensure-RequiredModules {
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

    if (-not (Get-PackageProvider -Name NuGet -ErrorAction SilentlyContinue)) {
        Install-PackageProvider -Name NuGet -MinimumVersion 2.8.5.201 -Force | Out-Null
    }

    $repository = Get-PSRepository -Name PSGallery -ErrorAction SilentlyContinue
    if ($repository -and $repository.InstallationPolicy -ne "Trusted") {
        Set-PSRepository -Name PSGallery -InstallationPolicy Trusted
    }

    if (-not (Get-Module -ListAvailable -Name "Az.Accounts")) {
        Install-Module -Name "Az.Accounts" -Scope CurrentUser -Force -AllowClobber
    }

    Import-Module Az.Accounts -Force
}

function Convert-TokenToPlainText {
    param([Parameter(Mandatory = $true)][object] $Token)

    if ($Token -is [securestring]) {
        $ptr = [System.Runtime.InteropServices.Marshal]::SecureStringToBSTR($Token)
        try {
            return [System.Runtime.InteropServices.Marshal]::PtrToStringBSTR($ptr)
        }
        finally {
            [System.Runtime.InteropServices.Marshal]::ZeroFreeBSTR($ptr)
        }
    }

    return [string] $Token
}

function Get-PowerPlatformAccessToken {
    $context = Get-AzContext -ErrorAction SilentlyContinue
    if ($null -eq $context) {
        Connect-AzAccount | Out-Null
    }

    $tokenResponse = Get-AzAccessToken -ResourceUrl "https://api.powerplatform.com"
    $script:AccessToken = Convert-TokenToPlainText -Token $tokenResponse.Token
    return $script:AccessToken
}

function Get-LicensingAccessToken {
    $context = Get-AzContext -ErrorAction SilentlyContinue
    if ($null -eq $context) {
        Connect-AzAccount | Out-Null
    }

    $tokenResponse = Get-AzAccessToken -ResourceUrl "https://licensing.powerplatform.microsoft.com"
    $script:LicensingAccessToken = Convert-TokenToPlainText -Token $tokenResponse.Token
    return $script:LicensingAccessToken
}

function Invoke-PowerPlatformApi {
    param(
        [Parameter(Mandatory = $true)]
        [ValidateSet("GET", "POST", "PATCH", "PUT")]
        [string] $Method,

        [Parameter(Mandatory = $true)]
        [string] $Uri,

        [Parameter(Mandatory = $false)]
        [object] $Body
    )

    if ([string]::IsNullOrWhiteSpace($script:AccessToken)) {
        [void](Get-PowerPlatformAccessToken)
    }

    $headers = @{
        Authorization = "Bearer $script:AccessToken"
        Accept        = "application/json"
    }

    try {
        if ($PSBoundParameters.ContainsKey("Body")) {
            $json = $Body | ConvertTo-Json -Depth 20
            return Invoke-RestMethod -Method $Method -Uri $Uri -Headers $headers -Body $json -ContentType "application/json"
        }

        return Invoke-RestMethod -Method $Method -Uri $Uri -Headers $headers
    }
    catch {
        $statusCode = $null
        $responseText = ""

        if ($_.Exception.Response) {
            $statusCode = [int] $_.Exception.Response.StatusCode
            try {
                $stream = $_.Exception.Response.GetResponseStream()
                if ($stream) {
                    $reader = [System.IO.StreamReader]::new($stream)
                    $responseText = $reader.ReadToEnd()
                }
            }
            catch {
                $responseText = $_.Exception.Message
            }
        }

        if ($statusCode -eq 401 -or $statusCode -eq 403) {
            $script:AccessToken = $null
        }

        if ($statusCode) {
            throw "Power Platform API call failed. Status=$statusCode Method=$Method Uri=$Uri Response=$responseText"
        }

        throw
    }
}

function Invoke-LicensingApi {
    param(
        [Parameter(Mandatory = $true)]
        [string] $Uri
    )

    if ([string]::IsNullOrWhiteSpace($script:LicensingAccessToken)) {
        [void](Get-LicensingAccessToken)
    }

    $headers = @{
        Authorization = "Bearer $script:LicensingAccessToken"
        Accept        = "application/json"
    }

    try {
        return Invoke-RestMethod -Method GET -Uri $Uri -Headers $headers
    }
    catch {
        $script:LicensingAccessToken = $null
        throw
    }
}

function Get-PropertyValue {
    param(
        [Parameter(Mandatory = $false)][object] $InputObject,
        [Parameter(Mandatory = $true)][string] $PropertyName,
        [Parameter(Mandatory = $false)][object] $DefaultValue = ""
    )

    if ($null -eq $InputObject) {
        return $DefaultValue
    }

    foreach ($property in @($InputObject.PSObject.Properties)) {
        if ($property.Name -eq $PropertyName) {
            if ($null -ne $property.Value) {
                return $property.Value
            }
        }
    }

    return $DefaultValue
}

function Get-FirstPropertyValue {
    param(
        [Parameter(Mandatory = $false)][object] $InputObject,
        [Parameter(Mandatory = $true)][string[]] $PropertyNames,
        [Parameter(Mandatory = $false)][object] $DefaultValue = ""
    )

    foreach ($propertyName in $PropertyNames) {
        $value = Get-PropertyValue -InputObject $InputObject -PropertyName $propertyName -DefaultValue $null
        if ($null -ne $value -and "$value" -ne "") {
            return $value
        }
    }

    return $DefaultValue
}

function Get-Collection {
    param([Parameter(Mandatory = $false)][object] $Response)

    if ($null -eq $Response) {
        return @()
    }

    foreach ($name in @("value", "data", "items", "resources", "results")) {
        $collection = Get-PropertyValue -InputObject $Response -PropertyName $name -DefaultValue $null
        if ($null -ne $collection) {
            return @($collection)
        }
    }

    if ($Response -is [array]) {
        return @($Response)
    }

    return @($Response)
}

function ConvertTo-Number {
    param([Parameter(Mandatory = $false)][object] $Value)

    if ($null -eq $Value -or "$Value" -eq "") {
        return 0
    }

    if ($Value -is [int] -or $Value -is [long] -or $Value -is [double] -or $Value -is [decimal]) {
        return [double] $Value
    }

    $number = 0.0
    if ([double]::TryParse("$Value", [System.Globalization.NumberStyles]::Float -bor [System.Globalization.NumberStyles]::AllowThousands, [System.Globalization.CultureInfo]::InvariantCulture, [ref] $number)) {
        return $number
    }

    return 0
}

function Get-Rule {
    param(
        [Parameter(Mandatory = $false)][object[]] $Rules,
        [Parameter(Mandatory = $true)][string] $RuleType
    )

    $rule = @($Rules | Where-Object { (Get-PropertyValue -InputObject $_ -PropertyName "ruleType") -eq $RuleType } | Select-Object -First 1)
    if (-not $rule -or $rule.Count -eq 0) {
        return [pscustomobject]@{ Set = $false; Enabled = ""; Data = "" }
    }

    $ruleData = Get-PropertyValue -InputObject $rule[0] -PropertyName "ruleData" -DefaultValue $null
    return [pscustomobject]@{
        Set     = $true
        Enabled = Get-PropertyValue -InputObject $rule[0] -PropertyName "enabled"
        Data    = Get-PropertyValue -InputObject $ruleData -PropertyName "value"
    }
}

function Get-NestedNumericValue {
    param(
        [Parameter(Mandatory = $false)]
        [object] $InputObject,

        [Parameter(Mandatory = $true)]
        [string[]] $PropertyNames,

        [Parameter(Mandatory = $false)]
        [int] $Depth = 0
    )

    if ($null -eq $InputObject -or $InputObject -is [string] -or $Depth -gt 8) {
        return $null
    }

    foreach ($property in @($InputObject.PSObject.Properties)) {
        if ($property.Name -in $PropertyNames -and $null -ne $property.Value -and "$($property.Value)" -ne "") {
            return [double](ConvertTo-Number $property.Value)
        }
    }

    foreach ($property in @($InputObject.PSObject.Properties)) {
        if ($null -eq $property.Value -or $property.Value -is [string]) {
            continue
        }

        if ($property.Value -is [array]) {
            foreach ($item in @($property.Value)) {
                $nestedArrayValue = Get-NestedNumericValue -InputObject $item -PropertyNames $PropertyNames -Depth ($Depth + 1)
                if ($null -ne $nestedArrayValue) {
                    return $nestedArrayValue
                }
            }
            continue
        }

        $nestedValue = Get-NestedNumericValue -InputObject $property.Value -PropertyNames $PropertyNames -Depth ($Depth + 1)
        if ($null -ne $nestedValue) {
            return $nestedValue
        }
    }

    return $null
}

function Get-TenantCopilotCreditOverview {
    param([scriptblock] $ProgressCallback)

    $context = Get-AzContext -ErrorAction SilentlyContinue
    if ($null -eq $context -or $null -eq $context.Tenant -or [string]::IsNullOrWhiteSpace($context.Tenant.Id)) {
        return $null
    }

    $tenantId = $context.Tenant.Id
    $uri = "https://licensing.powerplatform.microsoft.com/v2.0/tenants/$tenantId/entitlements/$CurrencyType"

    try {
        & $ProgressCallback "Reading tenant Copilot Credits overview..."
        $response = Invoke-LicensingApi -Uri $uri

        $purchased = Get-NestedNumericValue -InputObject $response -PropertyNames @("purchased", "purchasedQuantity", "prepaid", "total", "totalQuantity", "quantity")
        $assigned = Get-NestedNumericValue -InputObject $response -PropertyNames @("assigned", "assignedQuantity", "allocated", "allocatedQuantity")
        $consumed = Get-NestedNumericValue -InputObject $response -PropertyNames @("consumed", "consumedQuantity", "used", "usage")

        $available = $null
        $reportedAvailable = Get-NestedNumericValue -InputObject $response -PropertyNames @("available", "availableQuantity", "availableToAllocate", "availableToBeAllocated", "unallocated", "remaining")
        if ($null -ne $reportedAvailable) {
            $available = $reportedAvailable
        }
        elseif ($null -ne $purchased -and $null -ne $assigned) {
            $available = $purchased - $assigned
        }

        return [pscustomobject]@{
            Purchased = $purchased
            Assigned  = $assigned
            Consumed  = $consumed
            Available = $available
            Source    = $uri
        }
    }
    catch {
        & $ProgressCallback "Tenant Copilot Credits overview unavailable: $($_.Exception.Message)"
        return $null
    }
}

function Get-EnvironmentList {
    $queryUri = "$ApiBaseUrl/resourcequery/resources/query?api-version=$ApiVersion"
    $body = [ordered]@{
        TableName = "PowerPlatformResources"
        Clauses   = @(
            [ordered]@{ '$type' = "where"; FieldName = "type"; Operator = "=="; Values = @("'microsoft.powerplatform/environments'") },
            [ordered]@{ '$type' = "project"; FieldList = @("name", "properties.displayName", "properties.environmentType", "location") }
        )
        Options   = [ordered]@{ Top = 1000; Skip = 0 }
    }

    $response = Invoke-PowerPlatformApi -Method POST -Uri $queryUri -Body $body

    foreach ($environment in @(Get-Collection $response)) {
        $environmentId = Get-PropertyValue -InputObject $environment -PropertyName "name"
        if ([string]::IsNullOrWhiteSpace($environmentId)) {
            continue
        }

        [pscustomobject]@{
            EnvironmentId   = $environmentId
            EnvironmentName = Get-FirstPropertyValue -InputObject $environment -PropertyNames @("properties_displayName", "properties.displayName")
            EnvironmentType = Get-FirstPropertyValue -InputObject $environment -PropertyNames @("properties_environmentType", "properties.environmentType")
            Region          = Get-PropertyValue -InputObject $environment -PropertyName "location"
        }
    }
}

function Get-CopilotCreditRows {
    param([scriptblock] $ProgressCallback)

    & $ProgressCallback "Reading environment list..."
    $environments = @(Get-EnvironmentList)
    $script:TenantCreditOverview = Get-TenantCopilotCreditOverview -ProgressCallback $ProgressCallback

    & $ProgressCallback "Reading Copilot Credit allocations..."
    $allocationResponse = Invoke-PowerPlatformApi -Method GET -Uri $AllocationUri
    $allocationByEnv = @{}

    foreach ($environmentAllocation in @(Get-Collection $allocationResponse)) {
        $environmentId = Get-PropertyValue -InputObject $environmentAllocation -PropertyName "environmentId"
        if ([string]::IsNullOrWhiteSpace($environmentId)) {
            continue
        }

        $currencyAllocations = @(Get-PropertyValue -InputObject $environmentAllocation -PropertyName "currencyAllocations" -DefaultValue @())
        foreach ($currencyAllocation in $currencyAllocations) {
            $currency = Get-PropertyValue -InputObject $currencyAllocation -PropertyName "currencyType"
            if ($currency -ne $CurrencyType) {
                continue
            }

            $rules = @(Get-PropertyValue -InputObject $currencyAllocation -PropertyName "enforcementRules" -DefaultValue @())
            $allocationByEnv[$environmentId.ToLower()] = [pscustomobject]@{
                Allocated    = Get-PropertyValue -InputObject $currencyAllocation -PropertyName "allocated"
                TenantPool   = Get-Rule -Rules $rules -RuleType "TenantPool"
                Alert        = Get-Rule -Rules $rules -RuleType "Alert"
                PayGo        = Get-Rule -Rules $rules -RuleType "PayGo"
                Deny         = Get-Rule -Rules $rules -RuleType "Deny"
            }
        }
    }

    $entitlementByEnv = @{}
    $index = 0

    foreach ($environment in $environments) {
        $index++
        & $ProgressCallback "Reading entitlement consumption ($index/$($environments.Count)): $($environment.EnvironmentName)"

        try {
            $uri = "$ApiBaseUrl/licensing/environments/$($environment.EnvironmentId)/entitlements?api-version=$ApiVersion"
            $entitlementResponse = Invoke-PowerPlatformApi -Method GET -Uri $uri
        }
        catch {
            continue
        }

        foreach ($entitlement in @(Get-Collection $entitlementResponse)) {
            $entitlementId = Get-PropertyValue -InputObject $entitlement -PropertyName "entitlementId"
            if ($entitlementId -ne $CurrencyType) {
                continue
            }

            $entitlementObject = Get-PropertyValue -InputObject $entitlement -PropertyName "entitlement" -DefaultValue $null
            $capacity = Get-PropertyValue -InputObject $entitlementObject -PropertyName "capacity" -DefaultValue $null
            $allocated = Get-PropertyValue -InputObject $capacity -PropertyName "allocated" -DefaultValue $null
            $consumed = Get-PropertyValue -InputObject $capacity -PropertyName "consumed" -DefaultValue $null
            $payGo = Get-PropertyValue -InputObject $entitlementObject -PropertyName "payGo" -DefaultValue $null
            $payGoConsumed = Get-PropertyValue -InputObject $payGo -PropertyName "consumed" -DefaultValue $null

            $entitlementByEnv[$environment.EnvironmentId.ToLower()] = [pscustomobject]@{
                Allocated         = Get-PropertyValue -InputObject $allocated -PropertyName "value"
                Consumed          = Get-PropertyValue -InputObject $consumed -PropertyName "value"
                AvailableQuantity = Get-PropertyValue -InputObject $capacity -PropertyName "availableQuantity"
                PayGoConsumed     = Get-PropertyValue -InputObject $payGoConsumed -PropertyName "value"
                LastUpdatedOn     = Get-PropertyValue -InputObject $consumed -PropertyName "lastUpdatedOn"
            }
        }
    }

    foreach ($environment in $environments) {
        $key = $environment.EnvironmentId.ToLower()
        $allocation = $allocationByEnv[$key]
        $entitlement = $entitlementByEnv[$key]

        $currentAllocated = if ($entitlement -and "$($entitlement.Allocated)" -ne "") {
            $entitlement.Allocated
        }
        elseif ($allocation) {
            $allocation.Allocated
        }
        else {
            0
        }

        $tenantPool = if ($allocation -and $allocation.TenantPool.Set) { $allocation.TenantPool.Enabled } else { $false }
        $alertEnabled = if ($allocation -and $allocation.Alert.Set) { $allocation.Alert.Enabled } else { $true }
        $alertThreshold = if ($allocation -and "$($allocation.Alert.Data)" -ne "") { $allocation.Alert.Data } else { 80 }
        $payGo = if ($allocation -and $allocation.PayGo.Set) { $allocation.PayGo.Enabled } else { $false }
        $deny = if ($allocation -and $allocation.Deny.Set) { $allocation.Deny.Enabled } else { $false }

        [pscustomobject]@{
            EnvironmentId                  = $environment.EnvironmentId
            EnvironmentName                = $environment.EnvironmentName
            EnvironmentType                = $environment.EnvironmentType
            Region                         = $environment.Region
            CurrentAllocatedCopilotCredits = [int](ConvertTo-Number $currentAllocated)
            CurrentConsumedCopilotCredits  = if ($entitlement) { $entitlement.Consumed } else { 0 }
            CurrentAvailableCopilotCredits = if ($entitlement) { $entitlement.AvailableQuantity } else { 0 }
            DesiredCopilotCredits          = [int](ConvertTo-Number $currentAllocated)
            TenantPoolDraw                 = [bool] $tenantPool
            AlertEnabled                   = [bool] $alertEnabled
            AlertThreshold                 = [int](ConvertTo-Number $alertThreshold)
            PayGoRule                      = [bool] $payGo
            DenyEnabled                    = [bool] $deny
            AllocationRecord               = if ($allocation) { "Yes" } else { "No" }
            EntitlementRecord              = if ($entitlement) { "Yes" } else { "No" }
            LastUpdatedOn                  = if ($entitlement) { $entitlement.LastUpdatedOn } else { "" }
        }
    }
}

function New-CopilotCreditDataTable {
    param([object[]] $Rows)

    $table = New-Object System.Data.DataTable
    foreach ($column in @(
        @{ Name = "EnvironmentId"; Type = [string] },
        @{ Name = "EnvironmentName"; Type = [string] },
        @{ Name = "EnvironmentType"; Type = [string] },
        @{ Name = "Region"; Type = [string] },
        @{ Name = "CurrentAllocatedCopilotCredits"; Type = [int] },
        @{ Name = "CurrentConsumedCopilotCredits"; Type = [double] },
        @{ Name = "CurrentAvailableCopilotCredits"; Type = [double] },
        @{ Name = "DesiredCopilotCredits"; Type = [int] },
        @{ Name = "TenantPoolDraw"; Type = [bool] },
        @{ Name = "AlertEnabled"; Type = [bool] },
        @{ Name = "AlertThreshold"; Type = [int] },
        @{ Name = "PayGoRule"; Type = [bool] },
        @{ Name = "DenyEnabled"; Type = [bool] },
        @{ Name = "OriginalDesiredCopilotCredits"; Type = [int] },
        @{ Name = "OriginalTenantPoolDraw"; Type = [bool] },
        @{ Name = "OriginalAlertEnabled"; Type = [bool] },
        @{ Name = "OriginalAlertThreshold"; Type = [int] },
        @{ Name = "OriginalPayGoRule"; Type = [bool] },
        @{ Name = "OriginalDenyEnabled"; Type = [bool] },
        @{ Name = "AllocationRecord"; Type = [string] },
        @{ Name = "EntitlementRecord"; Type = [string] },
        @{ Name = "LastUpdatedOn"; Type = [string] }
    )) {
        [void]$table.Columns.Add($column.Name, $column.Type)
    }

    foreach ($row in $Rows) {
        $dataRow = $table.NewRow()
        $dataRow["EnvironmentId"] = Get-PropertyValue -InputObject $row -PropertyName "EnvironmentId"
        $dataRow["EnvironmentName"] = Get-PropertyValue -InputObject $row -PropertyName "EnvironmentName"
        $dataRow["EnvironmentType"] = Get-PropertyValue -InputObject $row -PropertyName "EnvironmentType"
        $dataRow["Region"] = Get-PropertyValue -InputObject $row -PropertyName "Region"
        $dataRow["CurrentAllocatedCopilotCredits"] = [int](ConvertTo-Number (Get-PropertyValue -InputObject $row -PropertyName "CurrentAllocatedCopilotCredits"))
        $dataRow["CurrentConsumedCopilotCredits"] = [double](ConvertTo-Number (Get-PropertyValue -InputObject $row -PropertyName "CurrentConsumedCopilotCredits"))
        $dataRow["CurrentAvailableCopilotCredits"] = [double](ConvertTo-Number (Get-PropertyValue -InputObject $row -PropertyName "CurrentAvailableCopilotCredits"))
        $dataRow["DesiredCopilotCredits"] = [int](ConvertTo-Number (Get-PropertyValue -InputObject $row -PropertyName "DesiredCopilotCredits"))
        $dataRow["TenantPoolDraw"] = [bool](Get-PropertyValue -InputObject $row -PropertyName "TenantPoolDraw" -DefaultValue $false)
        $dataRow["AlertEnabled"] = [bool](Get-PropertyValue -InputObject $row -PropertyName "AlertEnabled" -DefaultValue $true)
        $dataRow["AlertThreshold"] = [int](ConvertTo-Number (Get-PropertyValue -InputObject $row -PropertyName "AlertThreshold" -DefaultValue 80))
        $dataRow["PayGoRule"] = [bool](Get-PropertyValue -InputObject $row -PropertyName "PayGoRule" -DefaultValue $false)
        $dataRow["DenyEnabled"] = [bool](Get-PropertyValue -InputObject $row -PropertyName "DenyEnabled" -DefaultValue $false)
        $dataRow["OriginalDesiredCopilotCredits"] = [int](ConvertTo-Number (Get-PropertyValue -InputObject $row -PropertyName "OriginalDesiredCopilotCredits" -DefaultValue $dataRow["DesiredCopilotCredits"]))
        $dataRow["OriginalTenantPoolDraw"] = [bool](Get-PropertyValue -InputObject $row -PropertyName "OriginalTenantPoolDraw" -DefaultValue $dataRow["TenantPoolDraw"])
        $dataRow["OriginalAlertEnabled"] = [bool](Get-PropertyValue -InputObject $row -PropertyName "OriginalAlertEnabled" -DefaultValue $dataRow["AlertEnabled"])
        $dataRow["OriginalAlertThreshold"] = [int](ConvertTo-Number (Get-PropertyValue -InputObject $row -PropertyName "OriginalAlertThreshold" -DefaultValue $dataRow["AlertThreshold"]))
        $dataRow["OriginalPayGoRule"] = [bool](Get-PropertyValue -InputObject $row -PropertyName "OriginalPayGoRule" -DefaultValue $dataRow["PayGoRule"])
        $dataRow["OriginalDenyEnabled"] = [bool](Get-PropertyValue -InputObject $row -PropertyName "OriginalDenyEnabled" -DefaultValue $dataRow["DenyEnabled"])
        $dataRow["AllocationRecord"] = Get-PropertyValue -InputObject $row -PropertyName "AllocationRecord"
        $dataRow["EntitlementRecord"] = Get-PropertyValue -InputObject $row -PropertyName "EntitlementRecord"
        $dataRow["LastUpdatedOn"] = Get-PropertyValue -InputObject $row -PropertyName "LastUpdatedOn"
        [void]$table.Rows.Add($dataRow)
    }

    Write-Output -NoEnumerate $table
}

function Get-GridRows {
    param([System.Data.DataTable] $Table)

    foreach ($row in $Table.Rows) {
        [pscustomobject]@{
            EnvironmentId                  = [string]$row["EnvironmentId"]
            EnvironmentName                = [string]$row["EnvironmentName"]
            EnvironmentType                = [string]$row["EnvironmentType"]
            Region                         = [string]$row["Region"]
            CurrentAllocatedCopilotCredits = [int]$row["CurrentAllocatedCopilotCredits"]
            CurrentConsumedCopilotCredits  = [double]$row["CurrentConsumedCopilotCredits"]
            CurrentAvailableCopilotCredits = [double]$row["CurrentAvailableCopilotCredits"]
            DesiredCopilotCredits          = [int]$row["DesiredCopilotCredits"]
            TenantPoolDraw                 = [bool]$row["TenantPoolDraw"]
            AlertEnabled                   = [bool]$row["AlertEnabled"]
            AlertThreshold                 = [int]$row["AlertThreshold"]
            PayGoRule                      = [bool]$row["PayGoRule"]
            DenyEnabled                    = [bool]$row["DenyEnabled"]
            OriginalDesiredCopilotCredits  = [int]$row["OriginalDesiredCopilotCredits"]
            OriginalTenantPoolDraw         = [bool]$row["OriginalTenantPoolDraw"]
            OriginalAlertEnabled           = [bool]$row["OriginalAlertEnabled"]
            OriginalAlertThreshold         = [int]$row["OriginalAlertThreshold"]
            OriginalPayGoRule              = [bool]$row["OriginalPayGoRule"]
            OriginalDenyEnabled            = [bool]$row["OriginalDenyEnabled"]
            AllocationRecord               = [string]$row["AllocationRecord"]
            EntitlementRecord              = [string]$row["EntitlementRecord"]
            LastUpdatedOn                  = [string]$row["LastUpdatedOn"]
        }
    }
}

function Test-GridRowChanged {
    param([Parameter(Mandatory = $true)][object] $Row)

    return (
        [int]$Row.DesiredCopilotCredits -ne [int]$Row.OriginalDesiredCopilotCredits -or
        [bool]$Row.TenantPoolDraw -ne [bool]$Row.OriginalTenantPoolDraw -or
        [bool]$Row.AlertEnabled -ne [bool]$Row.OriginalAlertEnabled -or
        [int]$Row.AlertThreshold -ne [int]$Row.OriginalAlertThreshold -or
        [bool]$Row.PayGoRule -ne [bool]$Row.OriginalPayGoRule -or
        [bool]$Row.DenyEnabled -ne [bool]$Row.OriginalDenyEnabled
    )
}

function Test-GridRows {
    param([object[]] $Rows)

    foreach ($row in $Rows) {
        if ($row.DesiredCopilotCredits -lt 0) {
            throw "DesiredCopilotCredits cannot be negative for '$($row.EnvironmentName)'."
        }

        if ($row.AlertEnabled -and ($row.AlertThreshold -lt 50 -or $row.AlertThreshold -gt 100)) {
            throw "AlertThreshold must be between 50 and 100 for '$($row.EnvironmentName)'."
        }
    }
}

function Set-CopilotCreditRows {
    param(
        [object[]] $Rows,
        [scriptblock] $ProgressCallback
    )

    Test-GridRows -Rows $Rows
    $index = 0

    foreach ($row in $Rows) {
        $index++
        & $ProgressCallback "Updating ($index/$($Rows.Count)): $($row.EnvironmentName)"

        $body = @{
            environmentId = $row.EnvironmentId
            currencyAllocations = @(
                @{
                    currencyType = $CurrencyType
                    allocated = [int]$row.DesiredCopilotCredits
                    enforcementRules = @(
                        @{ ruleType = "TenantPool"; enabled = [bool]$row.TenantPoolDraw },
                        @{ ruleType = "Alert"; enabled = [bool]$row.AlertEnabled; ruleData = @{ value = [int]$row.AlertThreshold } },
                        @{ ruleType = "PayGo"; enabled = [bool]$row.PayGoRule },
                        @{ ruleType = "Deny"; enabled = [bool]$row.DenyEnabled }
                    )
                }
            )
        }

        Invoke-PowerPlatformApi -Method PATCH -Uri $AllocationUri -Body $body | Out-Null
    }
}

function Export-GridCsv {
    param(
        [System.Data.DataTable] $Table,
        [string] $Path
    )

    @(Get-GridRows -Table $Table) | Export-Csv -Path $Path -NoTypeInformation -Encoding UTF8
}

function Import-GridCsv {
    param([string] $Path)

    $rows = @(Import-Csv -Path $Path)
    $converted = foreach ($row in $rows) {
        [pscustomobject]@{
            EnvironmentId                  = $row.EnvironmentId
            EnvironmentName                = $row.EnvironmentName
            EnvironmentType                = $row.EnvironmentType
            Region                         = $row.Region
            CurrentAllocatedCopilotCredits = [int](ConvertTo-Number $row.CurrentAllocatedCopilotCredits)
            CurrentConsumedCopilotCredits  = [double](ConvertTo-Number $row.CurrentConsumedCopilotCredits)
            CurrentAvailableCopilotCredits = [double](ConvertTo-Number $row.CurrentAvailableCopilotCredits)
            DesiredCopilotCredits          = [int](ConvertTo-Number $row.DesiredCopilotCredits)
            TenantPoolDraw                 = [System.Convert]::ToBoolean($row.TenantPoolDraw)
            AlertEnabled                   = [System.Convert]::ToBoolean($row.AlertEnabled)
            AlertThreshold                 = [int](ConvertTo-Number $row.AlertThreshold)
            PayGoRule                      = [System.Convert]::ToBoolean($row.PayGoRule)
            DenyEnabled                    = [System.Convert]::ToBoolean($row.DenyEnabled)
            OriginalDesiredCopilotCredits  = [int](ConvertTo-Number (Get-PropertyValue -InputObject $row -PropertyName "OriginalDesiredCopilotCredits" -DefaultValue $row.CurrentAllocatedCopilotCredits))
            OriginalTenantPoolDraw         = [System.Convert]::ToBoolean((Get-PropertyValue -InputObject $row -PropertyName "OriginalTenantPoolDraw" -DefaultValue $row.TenantPoolDraw))
            OriginalAlertEnabled           = [System.Convert]::ToBoolean((Get-PropertyValue -InputObject $row -PropertyName "OriginalAlertEnabled" -DefaultValue $row.AlertEnabled))
            OriginalAlertThreshold         = [int](ConvertTo-Number (Get-PropertyValue -InputObject $row -PropertyName "OriginalAlertThreshold" -DefaultValue $row.AlertThreshold))
            OriginalPayGoRule              = [System.Convert]::ToBoolean((Get-PropertyValue -InputObject $row -PropertyName "OriginalPayGoRule" -DefaultValue $row.PayGoRule))
            OriginalDenyEnabled            = [System.Convert]::ToBoolean((Get-PropertyValue -InputObject $row -PropertyName "OriginalDenyEnabled" -DefaultValue $row.DenyEnabled))
            AllocationRecord               = $row.AllocationRecord
            EntitlementRecord              = $row.EntitlementRecord
            LastUpdatedOn                  = $row.LastUpdatedOn
        }
    }

    New-CopilotCreditDataTable -Rows $converted | Write-Output -NoEnumerate
}

function Show-CopilotCreditManager {
    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing

    [System.Windows.Forms.Application]::EnableVisualStyles()

    $colorBg = [System.Drawing.Color]::FromArgb(247, 244, 239)
    $colorSurface = [System.Drawing.Color]::White
    $colorSurfaceSoft = [System.Drawing.Color]::FromArgb(245, 245, 245)
    $colorBorder = [System.Drawing.Color]::FromArgb(222, 222, 222)
    $colorText = [System.Drawing.Color]::FromArgb(36, 36, 36)
    $colorMuted = [System.Drawing.Color]::FromArgb(92, 92, 92)
    $colorAccent = [System.Drawing.Color]::FromArgb(177, 31, 75)
    $colorAccentSoft = [System.Drawing.Color]::FromArgb(252, 236, 241)
    $colorEditable = [System.Drawing.Color]::FromArgb(255, 252, 230)

    $form = New-Object System.Windows.Forms.Form
    $form.Text = "Power Platform Copilot Credit Manager"
    $form.Width = 1380
    $form.Height = 820
    $form.StartPosition = "CenterScreen"
    $form.BackColor = $colorBg
    $form.Font = New-Object System.Drawing.Font("Segoe UI", 9)

    $topPanel = New-Object System.Windows.Forms.Panel
    $topPanel.Left = 16
    $topPanel.Top = 14
    $topPanel.Width = 1328
    $topPanel.Height = 88
    $topPanel.BackColor = $colorSurface
    $topPanel.BorderStyle = "FixedSingle"
    $topPanel.Anchor = "Top,Left,Right"
    $form.Controls.Add($topPanel)

    $header = New-Object System.Windows.Forms.Label
    $header.Text = "Power Platform Copilot Credit Manager"
    $header.Font = New-Object System.Drawing.Font("Segoe UI", 16, [System.Drawing.FontStyle]::Bold)
    $header.ForeColor = $colorText
    $header.AutoSize = $true
    $header.Left = 18
    $header.Top = 14
    $topPanel.Controls.Add($header)

    $note = New-Object System.Windows.Forms.Label
    $note.Text = "Get Data, edit DesiredCopilotCredits and rule columns, then Set Data. Use Export CSV for audit/review."
    $note.ForeColor = $colorMuted
    $note.AutoSize = $true
    $note.Left = 20
    $note.Top = 50
    $topPanel.Controls.Add($note)

    function Set-ButtonStyle {
        param(
            [System.Windows.Forms.Button] $Button,
            [bool] $Primary = $false
        )

        $Button.Height = 36
        $Button.FlatStyle = "Flat"
        $Button.FlatAppearance.BorderSize = 1
        $Button.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
        if ($Primary) {
            $Button.BackColor = $colorAccent
            $Button.ForeColor = [System.Drawing.Color]::White
            $Button.FlatAppearance.BorderColor = $colorAccent
        }
        else {
            $Button.BackColor = $colorSurface
            $Button.ForeColor = $colorText
            $Button.FlatAppearance.BorderColor = $colorBorder
        }
    }

    $btnGet = New-Object System.Windows.Forms.Button
    $btnGet.Text = "Get Data"
    $btnGet.Left = 18
    $btnGet.Top = 118
    $btnGet.Width = 120
    Set-ButtonStyle -Button $btnGet -Primary $true
    $form.Controls.Add($btnGet)

    $btnSet = New-Object System.Windows.Forms.Button
    $btnSet.Text = "Set Data"
    $btnSet.Left = 148
    $btnSet.Top = 118
    $btnSet.Width = 120
    $btnSet.Enabled = $false
    Set-ButtonStyle -Button $btnSet -Primary $true
    $form.Controls.Add($btnSet)

    $btnExport = New-Object System.Windows.Forms.Button
    $btnExport.Text = "Export CSV"
    $btnExport.Left = 278
    $btnExport.Top = 118
    $btnExport.Width = 120
    $btnExport.Enabled = $false
    Set-ButtonStyle -Button $btnExport
    $form.Controls.Add($btnExport)

    $btnImport = New-Object System.Windows.Forms.Button
    $btnImport.Text = "Import CSV"
    $btnImport.Left = 408
    $btnImport.Top = 118
    $btnImport.Width = 120
    Set-ButtonStyle -Button $btnImport
    $form.Controls.Add($btnImport)

    function New-StatCard {
        param(
            [string] $Title,
            [int] $Left
        )

        $panel = New-Object System.Windows.Forms.Panel
        $panel.Left = $Left
        $panel.Top = 164
        $panel.Width = 176
        $panel.Height = 76
        $panel.BackColor = $colorSurface
        $panel.BorderStyle = "FixedSingle"
        $form.Controls.Add($panel)

        $titleLabel = New-Object System.Windows.Forms.Label
        $titleLabel.Text = $Title
        $titleLabel.ForeColor = $colorMuted
        $titleLabel.Left = 14
        $titleLabel.Top = 10
        $titleLabel.AutoSize = $true
        $panel.Controls.Add($titleLabel)

        $valueLabel = New-Object System.Windows.Forms.Label
        $valueLabel.Text = "-"
        $valueLabel.ForeColor = $colorText
        $valueLabel.Font = New-Object System.Drawing.Font("Segoe UI", 18, [System.Drawing.FontStyle]::Bold)
        $valueLabel.Left = 12
        $valueLabel.Top = 30
        $valueLabel.AutoSize = $true
        $panel.Controls.Add($valueLabel)

        return $valueLabel
    }

    $statEnv = New-StatCard -Title "Environments" -Left 18
    $statPurchased = New-StatCard -Title "Purchased Credits" -Left 204
    $statAssigned = New-StatCard -Title "Assigned Credits" -Left 390
    $statAllocated = New-StatCard -Title "Desired Allocation" -Left 576
    $statAvailable = New-StatCard -Title "Available Credits" -Left 762
    $statConsumed = New-StatCard -Title "Consumed Credits" -Left 948
    $statChanged = New-StatCard -Title "Pending Changes" -Left 1134

    $grid = New-Object System.Windows.Forms.DataGridView
    $grid.Left = 18
    $grid.Top = 256
    $grid.Width = 1328
    $grid.Height = 410
    $grid.AllowUserToAddRows = $false
    $grid.AllowUserToDeleteRows = $false
    $grid.AutoSizeColumnsMode = "DisplayedCells"
    $grid.SelectionMode = "FullRowSelect"
    $grid.MultiSelect = $true
    $grid.BackgroundColor = $colorSurface
    $grid.BorderStyle = "FixedSingle"
    $grid.GridColor = $colorBorder
    $grid.RowHeadersWidth = 32
    $grid.EnableHeadersVisualStyles = $false
    $grid.ColumnHeadersDefaultCellStyle.BackColor = $colorAccentSoft
    $grid.ColumnHeadersDefaultCellStyle.ForeColor = $colorText
    $grid.ColumnHeadersDefaultCellStyle.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $grid.AlternatingRowsDefaultCellStyle.BackColor = $colorSurfaceSoft
    $grid.DefaultCellStyle.SelectionBackColor = $colorAccent
    $grid.DefaultCellStyle.SelectionForeColor = [System.Drawing.Color]::White
    $grid.Anchor = "Top,Bottom,Left,Right"
    $form.Controls.Add($grid)

    $status = New-Object System.Windows.Forms.TextBox
    $status.Left = 18
    $status.Top = 682
    $status.Width = 1328
    $status.Height = 82
    $status.Multiline = $true
    $status.ReadOnly = $true
    $status.ScrollBars = "Vertical"
    $status.BackColor = $colorSurface
    $status.ForeColor = $colorText
    $status.BorderStyle = "FixedSingle"
    $status.Font = New-Object System.Drawing.Font("Consolas", 9)
    $status.Anchor = "Bottom,Left,Right"
    $form.Controls.Add($status)

    function Write-UiStatus {
        param([string] $Message)
        $status.AppendText("$(Get-Date -Format 'HH:mm:ss')  $Message`r`n")
        [System.Windows.Forms.Application]::DoEvents()
    }

    function Update-SummaryCards {
        if ($null -eq $script:GridTable) {
            $statEnv.Text = "-"
            $statPurchased.Text = "-"
            $statAssigned.Text = "-"
            $statAllocated.Text = "-"
            $statAvailable.Text = "-"
            $statConsumed.Text = "-"
            $statChanged.Text = "-"
            return
        }

        $rows = @(Get-GridRows -Table $script:GridTable)
        $currentAllocatedTotal = ($rows | Measure-Object -Property CurrentAllocatedCopilotCredits -Sum).Sum
        $desiredAllocatedTotal = ($rows | Measure-Object -Property DesiredCopilotCredits -Sum).Sum
        $environmentAvailableTotal = ($rows | Measure-Object -Property CurrentAvailableCopilotCredits -Sum).Sum
        $consumedTotal = ($rows | Measure-Object -Property CurrentConsumedCopilotCredits -Sum).Sum
        $tenantAvailable = if ($script:TenantCreditOverview -and $null -ne $script:TenantCreditOverview.Available) { [double]$script:TenantCreditOverview.Available } else { $null }
        $purchasedTotal = if ($null -ne $tenantAvailable) { $currentAllocatedTotal + $tenantAvailable } else { $currentAllocatedTotal }

        $statEnv.Text = "$($rows.Count)"
        $statPurchased.Text = "$purchasedTotal"
        $statAssigned.Text = "$currentAllocatedTotal"
        $statAllocated.Text = "$desiredAllocatedTotal"
        $statAvailable.Text = if ($null -ne $tenantAvailable) { "$tenantAvailable" } else { "$environmentAvailableTotal" }
        $statConsumed.Text = if ($script:TenantCreditOverview -and $null -ne $script:TenantCreditOverview.Consumed) { "$($script:TenantCreditOverview.Consumed)" } else { "$consumedTotal" }
        $statChanged.Text = "$(@($rows | Where-Object { Test-GridRowChanged -Row $_ }).Count)"
    }

    function Set-GridDataSource {
        param([System.Data.DataTable] $Table)

        $script:GridTable = $Table
        $grid.DataSource = $script:GridTable

        foreach ($column in $grid.Columns) {
            $column.ReadOnly = $true
        }

        foreach ($editableColumn in @("DesiredCopilotCredits", "TenantPoolDraw", "AlertEnabled", "AlertThreshold", "PayGoRule", "DenyEnabled")) {
            if ($grid.Columns.Contains($editableColumn)) {
                $grid.Columns[$editableColumn].ReadOnly = $false
                $grid.Columns[$editableColumn].DefaultCellStyle.BackColor = $colorEditable
            }
        }

        if ($grid.Columns.Contains("EnvironmentId")) {
            $grid.Columns["EnvironmentId"].Visible = $false
        }

        foreach ($hiddenColumn in @("OriginalDesiredCopilotCredits", "OriginalTenantPoolDraw", "OriginalAlertEnabled", "OriginalAlertThreshold", "OriginalPayGoRule", "OriginalDenyEnabled")) {
            if ($grid.Columns.Contains($hiddenColumn)) {
                $grid.Columns[$hiddenColumn].Visible = $false
            }
        }

        $btnSet.Enabled = $true
        $btnExport.Enabled = $true
        Update-SummaryCards
    }

    $grid.add_CellValueChanged({
        Update-SummaryCards
    })

    $grid.add_CurrentCellDirtyStateChanged({
        if ($grid.IsCurrentCellDirty) {
            $grid.CommitEdit([System.Windows.Forms.DataGridViewDataErrorContexts]::Commit)
        }
    })

    $btnGet.Add_Click({
        try {
            $btnGet.Enabled = $false
            $btnSet.Enabled = $false
            Write-UiStatus "Checking modules and signing in if needed..."
            Ensure-RequiredModules
            Write-UiStatus "Getting Copilot Credit data..."
            $rows = @(Get-CopilotCreditRows -ProgressCallback { param($m) Write-UiStatus $m })
            $table = New-CopilotCreditDataTable -Rows $rows
            Set-GridDataSource -Table $table
            Write-UiStatus "Loaded $($rows.Count) environment row(s)."
        }
        catch {
            [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, "Get Data failed", "OK", "Error") | Out-Null
            Write-UiStatus "ERROR: $($_.Exception.Message)"
        }
        finally {
            $btnGet.Enabled = $true
        }
    })

    $btnSet.Add_Click({
        try {
            if ($null -eq $script:GridTable) {
                throw "No data loaded."
            }

            $rows = @(Get-GridRows -Table $script:GridTable)
            Test-GridRows -Rows $rows
            $changedRows = @($rows | Where-Object { Test-GridRowChanged -Row $_ })

            if ($changedRows.Count -eq 0) {
                Write-UiStatus "No changed rows found. Nothing to update."
                [System.Windows.Forms.MessageBox]::Show("No changed rows found. Nothing to update.", "No changes", "OK", "Information") | Out-Null
                return
            }

            $answer = [System.Windows.Forms.MessageBox]::Show(
                "This will update Copilot Credit allocation for $($changedRows.Count) changed environment(s). Continue?",
                "Confirm Set Data",
                "YesNo",
                "Warning"
            )

            if ($answer -ne [System.Windows.Forms.DialogResult]::Yes) {
                Write-UiStatus "Set Data cancelled."
                return
            }

            $btnSet.Enabled = $false
            Write-UiStatus "Applying Copilot Credit allocation changes..."
            Set-CopilotCreditRows -Rows $changedRows -ProgressCallback { param($m) Write-UiStatus $m }
            Write-UiStatus "Set Data completed. Click Get Data again to refresh backend values."
            [System.Windows.Forms.MessageBox]::Show("Set Data completed. Click Get Data again to refresh backend values.", "Complete", "OK", "Information") | Out-Null
        }
        catch {
            [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, "Set Data failed", "OK", "Error") | Out-Null
            Write-UiStatus "ERROR: $($_.Exception.Message)"
        }
        finally {
            $btnSet.Enabled = $true
        }
    })

    $btnExport.Add_Click({
        try {
            if ($null -eq $script:GridTable) {
                throw "No data loaded."
            }

            $dialog = New-Object System.Windows.Forms.SaveFileDialog
            $dialog.Filter = "CSV files (*.csv)|*.csv|All files (*.*)|*.*"
            $dialog.FileName = "copilot-credit-current.csv"
            if ($dialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
                Export-GridCsv -Table $script:GridTable -Path $dialog.FileName
                Write-UiStatus "Exported CSV: $($dialog.FileName)"
            }
        }
        catch {
            [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, "Export failed", "OK", "Error") | Out-Null
            Write-UiStatus "ERROR: $($_.Exception.Message)"
        }
    })

    $btnImport.Add_Click({
        try {
            $dialog = New-Object System.Windows.Forms.OpenFileDialog
            $dialog.Filter = "CSV files (*.csv)|*.csv|All files (*.*)|*.*"
            if ($dialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
                $table = Import-GridCsv -Path $dialog.FileName
                Set-GridDataSource -Table $table
                Write-UiStatus "Imported CSV: $($dialog.FileName)"
            }
        }
        catch {
            [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, "Import failed", "OK", "Error") | Out-Null
            Write-UiStatus "ERROR: $($_.Exception.Message)"
        }
    })

    Write-UiStatus "Ready. Click Get Data to sign in and load environments."
    [void]$form.ShowDialog()
}

Ensure-RequiredModules
Show-CopilotCreditManager
