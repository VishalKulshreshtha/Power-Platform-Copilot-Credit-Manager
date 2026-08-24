<#
.SYNOPSIS
Gets and sets Microsoft Copilot Studio Copilot Credits allocation for Power Platform environments.

.DESCRIPTION
This sample script uses an interactive Power Platform admin account through Connect-AzAccount.
It reads and updates Copilot Studio credit allocation data for the MCSMessages currency type.

IMPORTANT:
- Review the generated CSV before running SetData.
- Run SetData with -WhatIf first.
- This script uses Power Platform licensing API endpoints available to Power Platform administrators.
- API behavior, schema, and availability can change. Validate in a non-production tenant or limited scope first.

PRIVACY AND DATA HANDLING:
- This script runs locally on the administrator machine.
- It writes environment names, environment IDs, allocation, consumption, and rule settings to a local CSV file.
- It does not send data anywhere other than Microsoft Power Platform APIs.
- Protect the generated CSV according to your organization's data handling policies.

DISCLAIMER:
This is a sample automation script. Microsoft does not guarantee suitability for every tenant,
environment, licensing configuration, or future API version. Use at your own discretion and validate
results in the Power Platform admin center.

REQUIRED ROLE:
Run with an account that has Power Platform Administrator or equivalent permissions.

SAMPLE USAGE:

1. Get current allocation and consumption:
   .\PowerPlatformCopilotCreditPlan.ps1 -Mode GetData

2. Edit the generated CSV:
   .\copilot-credit-current.csv

   Update only these columns as needed:
   - DesiredCopilotCredits
   - TenantPoolDraw
   - AlertEnabled
   - AlertThreshold
   - PayGoRule
   - DenyEnabled

3. Preview set operation:
   .\PowerPlatformCopilotCreditPlan.ps1 -Mode SetData -WhatIf

4. Apply set operation:
   .\PowerPlatformCopilotCreditPlan.ps1 -Mode SetData

.PARAMETER Mode
GetData reads current Copilot Credit allocation/consumption and creates the CSV.
SetData reads the CSV and applies DesiredCopilotCredits plus rule settings.

.PARAMETER Path
CSV file path. Default: .\copilot-credit-current.csv
#>

[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory = $true)]
    [ValidateSet("GetData", "SetData")]
    [string] $Mode,

    [Parameter(Mandatory = $false)]
    [string] $Path = ".\copilot-credit-current.csv"
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$ApiBaseUrl = "https://api.powerplatform.com"
$ApiVersion = "2024-10-01"
$CurrencyType = "MCSMessages"
$AllocationUri = "$ApiBaseUrl/licensing/allocationsByEnvironment?api-version=$ApiVersion"

function Ensure-RequiredModules {
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

    if (-not (Get-PackageProvider -Name NuGet -ErrorAction SilentlyContinue)) {
        Write-Host "Installing NuGet package provider..."
        Install-PackageProvider -Name NuGet -MinimumVersion 2.8.5.201 -Force | Out-Null
    }

    $repository = Get-PSRepository -Name PSGallery -ErrorAction SilentlyContinue
    if ($repository -and $repository.InstallationPolicy -ne "Trusted") {
        Write-Host "Trusting PowerShell Gallery repository..."
        Set-PSRepository -Name PSGallery -InstallationPolicy Trusted
    }

    if (-not (Get-Module -ListAvailable -Name "Az.Accounts")) {
        Write-Host "Installing missing module 'Az.Accounts' for current user..."
        Install-Module -Name "Az.Accounts" -Scope CurrentUser -Force -AllowClobber
    }

    Import-Module Az.Accounts -Force
}

function Convert-TokenToPlainText {
    param(
        [Parameter(Mandatory = $true)]
        [object] $Token
    )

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
        Write-Host "No Azure context found. Opening Connect-AzAccount..."
        Connect-AzAccount | Out-Null
    }

    Write-Host "Requesting delegated token for https://api.powerplatform.com..."
    $tokenResponse = Get-AzAccessToken -ResourceUrl "https://api.powerplatform.com"
    return Convert-TokenToPlainText -Token $tokenResponse.Token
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

    $headers = @{
        Authorization = "Bearer $(Get-PowerPlatformAccessToken)"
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

        if ($statusCode) {
            throw "Power Platform API call failed. Status=$statusCode Method=$Method Uri=$Uri Response=$responseText"
        }

        throw
    }
}

function Get-PropertyValue {
    param(
        [Parameter(Mandatory = $false)]
        [object] $InputObject,

        [Parameter(Mandatory = $true)]
        [string] $PropertyName,

        [Parameter(Mandatory = $false)]
        [object] $DefaultValue = ""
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
        [Parameter(Mandatory = $false)]
        [object] $InputObject,

        [Parameter(Mandatory = $true)]
        [string[]] $PropertyNames,

        [Parameter(Mandatory = $false)]
        [object] $DefaultValue = ""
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
    param(
        [Parameter(Mandatory = $false)]
        [object] $Response
    )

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
    param(
        [Parameter(Mandatory = $false)]
        [object] $Value
    )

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

function Get-BooleanFromCsvValue {
    param(
        [Parameter(Mandatory = $false)]
        [object] $Value,

        [Parameter(Mandatory = $false)]
        [bool] $DefaultValue = $false
    )

    if ($null -eq $Value -or "$Value" -eq "") {
        return $DefaultValue
    }

    return [System.Convert]::ToBoolean($Value)
}

function Get-Rule {
    param(
        [Parameter(Mandatory = $false)]
        [object[]] $Rules,

        [Parameter(Mandatory = $true)]
        [string] $RuleType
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

function Get-EnvironmentList {
    $queryUri = "$ApiBaseUrl/resourcequery/resources/query?api-version=$ApiVersion"
    $body = [ordered]@{
        TableName = "PowerPlatformResources"
        Clauses = @(
            [ordered]@{ '$type' = "where"; FieldName = "type"; Operator = "=="; Values = @("'microsoft.powerplatform/environments'") },
            [ordered]@{ '$type' = "project"; FieldList = @("name", "properties.displayName", "properties.environmentType", "location") }
        )
        Options = [ordered]@{ Top = 1000; Skip = 0 }
    }

    Write-Host "Reading environment list..."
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
    $environments = @(Get-EnvironmentList)
    $environmentById = @{}

    foreach ($environment in $environments) {
        $environmentById[$environment.EnvironmentId.ToLower()] = $environment
    }

    Write-Host "Reading Copilot Credit allocations..."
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
                AutoAllocated = Get-PropertyValue -InputObject $currencyAllocation -PropertyName "autoAllocated"
                TenantPool   = Get-Rule -Rules $rules -RuleType "TenantPool"
                Alert        = Get-Rule -Rules $rules -RuleType "Alert"
                PayGo        = Get-Rule -Rules $rules -RuleType "PayGo"
                Deny         = Get-Rule -Rules $rules -RuleType "Deny"
            }
        }
    }

    Write-Host "Reading Copilot Credit entitlement consumption..."
    $entitlementByEnv = @{}
    $index = 0

    foreach ($environment in $environments) {
        $index++
        Write-Progress -Activity "Reading entitlements" -Status $environment.EnvironmentName -PercentComplete (($index / [Math]::Max($environments.Count, 1)) * 100)

        try {
            $uri = "$ApiBaseUrl/licensing/environments/$($environment.EnvironmentId)/entitlements?api-version=$ApiVersion"
            $entitlementResponse = Invoke-PowerPlatformApi -Method GET -Uri $uri
        }
        catch {
            Write-Warning "Could not read entitlement for '$($environment.EnvironmentName)': $($_.Exception.Message)"
            continue
        }

        foreach ($entitlement in @(Get-Collection $entitlementResponse)) {
            $entitlementId = Get-PropertyValue -InputObject $entitlement -PropertyName "entitlementId"
            if ($entitlementId -ne $CurrencyType) {
                continue
            }

            $entitlementObject = Get-PropertyValue -InputObject $entitlement -PropertyName "entitlement" -DefaultValue $null
            $capacity = Get-PropertyValue -InputObject $entitlementObject -PropertyName "capacity" -DefaultValue $null
            $payGo = Get-PropertyValue -InputObject $entitlementObject -PropertyName "payGo" -DefaultValue $null
            $allocated = Get-PropertyValue -InputObject $capacity -PropertyName "allocated" -DefaultValue $null
            $consumed = Get-PropertyValue -InputObject $capacity -PropertyName "consumed" -DefaultValue $null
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

    Write-Progress -Activity "Reading entitlements" -Completed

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

function Get-CopilotCreditData {
    $rows = @(Get-CopilotCreditRows | Sort-Object EnvironmentName)
    $rows | Export-Csv -Path $Path -NoTypeInformation -Encoding UTF8

    Write-Host "Copilot Credits data exported to: $Path"
    Write-Host "Edit DesiredCopilotCredits and rule columns in the CSV before running SetData."
}

function Test-CopilotCreditCsv {
    if (-not (Test-Path -Path $Path)) {
        throw "CSV file not found: $Path"
    }

    $rows = @(Import-Csv -Path $Path)
    if ($rows.Count -eq 0) {
        throw "CSV file is empty: $Path"
    }

    $requiredColumns = @(
        "EnvironmentId",
        "EnvironmentName",
        "DesiredCopilotCredits",
        "TenantPoolDraw",
        "AlertEnabled",
        "AlertThreshold",
        "PayGoRule",
        "DenyEnabled"
    )

    $columns = @($rows[0].PSObject.Properties | ForEach-Object { $_.Name })
    foreach ($column in $requiredColumns) {
        if ($column -notin $columns) {
            throw "Missing required column '$column' in $Path"
        }
    }

    foreach ($row in $rows) {
        $credits = 0
        if (-not [int]::TryParse($row.DesiredCopilotCredits, [ref] $credits) -or $credits -lt 0) {
            throw "Invalid DesiredCopilotCredits for '$($row.EnvironmentName)' [$($row.EnvironmentId)]. Use a whole number >= 0."
        }

        $threshold = 0
        if ((Get-BooleanFromCsvValue $row.AlertEnabled $true) -and (-not [int]::TryParse($row.AlertThreshold, [ref] $threshold) -or $threshold -lt 50 -or $threshold -gt 100)) {
            throw "Invalid AlertThreshold for '$($row.EnvironmentName)' [$($row.EnvironmentId)]. Use 50-100."
        }
    }

    return $rows
}

function Set-CopilotCreditData {
    $rows = @(Test-CopilotCreditCsv)

    foreach ($row in $rows) {
        $environmentId = $row.EnvironmentId
        $environmentName = $row.EnvironmentName
        $credits = [int] $row.DesiredCopilotCredits
        $tenantPoolDraw = Get-BooleanFromCsvValue $row.TenantPoolDraw $false
        $alertEnabled = Get-BooleanFromCsvValue $row.AlertEnabled $true
        $alertThreshold = [int] $row.AlertThreshold
        $payGoRule = Get-BooleanFromCsvValue $row.PayGoRule $false
        $denyEnabled = Get-BooleanFromCsvValue $row.DenyEnabled $false

        $body = @{
            environmentId = $environmentId
            currencyAllocations = @(
                @{
                    currencyType = $CurrencyType
                    allocated = $credits
                    enforcementRules = @(
                        @{ ruleType = "TenantPool"; enabled = $tenantPoolDraw },
                        @{ ruleType = "Alert"; enabled = $alertEnabled; ruleData = @{ value = $alertThreshold } },
                        @{ ruleType = "PayGo"; enabled = $payGoRule },
                        @{ ruleType = "Deny"; enabled = $denyEnabled }
                    )
                }
            )
        }

        if ($PSCmdlet.ShouldProcess("$environmentName [$environmentId]", "Set $CurrencyType allocation to $credits")) {
            Invoke-PowerPlatformApi -Method PATCH -Uri $AllocationUri -Body $body | Out-Null
            Write-Host "Updated $environmentName [$environmentId] to $credits Copilot Credits."
        }
    }
}

Ensure-RequiredModules

switch ($Mode) {
    "GetData" {
        Get-CopilotCreditData
    }
    "SetData" {
        Set-CopilotCreditData
    }
}
