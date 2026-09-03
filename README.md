# Power Platform Copilot Credit Manager

Power Platform Copilot Credit Manager is a sample PowerShell-based admin utility for viewing and updating Microsoft Copilot Studio Copilot Credits allocation across Power Platform environments.

The repository includes two scripts:

| Script | Purpose |
|---|---|
| `PowerPlatformCopilotCreditManager.ps1` | Windows Forms GUI dashboard for non-scripting administrators. Recommended entry point. |
| `PowerPlatformCopilotCreditPlan.ps1` | CLI/CSV fallback for scripted or troubleshooting scenarios. |

## What it does

The tool reads Copilot Studio credit allocation and consumption for the `MCSMessages` currency type using Power Platform licensing APIs. It lets an administrator:

- View all Power Platform environments in a tenant.
- Review current allocated, consumed, and available Copilot Credits.
- Edit desired allocation values.
- Configure overage and notification rules.
- Apply changes back to Power Platform.
- Export/import CSV for review, audit, or support workflows.

## Important disclaimer

This is a sample automation utility. Microsoft does not guarantee suitability for every tenant, environment, licensing configuration, or future API version. API behavior, schema, permissions, and availability can change.

Validate changes in a limited scope or non-production tenant before using broadly.

## Privacy and data handling

- The scripts run locally on the administrator machine.
- Authentication uses the signed-in administrator context through `Connect-AzAccount`.
- Tokens are held in memory by PowerShell/Az.Accounts.
- Data is sent only to Microsoft Power Platform APIs.
- Environment names, environment IDs, allocation, consumption, and rule settings are displayed locally.
- CSV files are written only when the administrator exports data or uses the CLI/CSV script.
- Protect generated CSV files according to your organization's data handling policies.

## Prerequisites

| Requirement | Details |
|---|---|
| Operating system | Windows |
| PowerShell | Windows PowerShell 5.1 or PowerShell 7 with Windows Forms support |
| Module | `Az.Accounts` |
| Network | Access to Microsoft sign-in and Power Platform API endpoints |
| Role | Power Platform Administrator or equivalent admin-center/licensing permissions |

The scripts check for and install `Az.Accounts` under the current user if it is missing.

## Required endpoints

The signed-in administrator account must be able to access:

```text
https://api.powerplatform.com
https://licensing.powerplatform.microsoft.com
https://login.microsoftonline.com
```

## Recommended usage: GUI dashboard

Run:

```powershell
.\PowerPlatformCopilotCreditManagerv3.ps1
```

Dashboard preview:

![Power Platform Copilot Credit Manager dashboard](docs/images/copilot-credit-manager-dashboard-v2.png)

The dashboard opens with these actions:

| Button | Action |
|---|---|
| Get Data | Signs in if needed and loads Copilot Credit data into the grid. |
| Set Data | Applies changed rows back to Power Platform after confirmation. |
| Export CSV | Saves the current grid data for review/audit. |
| Import CSV | Loads a previously exported CSV. |

Only changed rows are sent during **Set Data**.

### Dashboard cards

The GUI includes tenant and environment summary cards:

| Card | Meaning |
|---|---|
| Environments | Number of Power Platform environments returned for the tenant. |
| Purchased Credits | Total Copilot Credits capacity. This is calculated from assigned credits plus available credits when tenant overview data is available. |
| Assigned Credits | Current Copilot Credits assigned to environments. |
| Desired Allocation | Total of editable `DesiredCopilotCredits` values in the grid. This changes when the admin edits target allocation values. |
| Available Credits | Tenant-level Copilot Credits available to allocate when returned by the licensing overview API. |
| Consumed Credits | Current Copilot Credits consumed. |
| Pending Changes | Number of environment rows where editable values have changed. |

The **Purchased Credits**, **Assigned Credits**, **Available Credits**, and **Consumed Credits** cards use the Copilot Studio licensing overview API when available, which is the same licensing surface used by the Power Platform admin center Copilot Studio licenses page.

## Editable columns

After clicking **Get Data**, administrators should edit only these columns:

| Column | Meaning |
|---|---|
| `DesiredCopilotCredits` | Target allocation for the environment. |
| `TenantPoolDraw` | Allows drawing from tenant-level available capacity when environment allocation is exhausted. |
| `AlertEnabled` | Enables near-capacity notification. |
| `AlertThreshold` | Notification threshold percentage. Valid range: 50-100. |
| `PayGoRule` | Allows pay-as-you-go overage where applicable. |
| `DenyEnabled` | Blocks usage when allocation is exhausted. |

For a stricter cost-control posture, use:

```text
TenantPoolDraw = FALSE
PayGoRule      = FALSE
DenyEnabled    = TRUE
AlertEnabled   = TRUE
AlertThreshold = 80
```

## CLI/CSV fallback

Use the CLI script when you need a simple CSV workflow.

Get current data:

```powershell
.\PowerPlatformCopilotCreditPlan.ps1 -Mode GetData
```

Edit:

```text
.\copilot-credit-current.csv
```

Preview changes:

```powershell
.\PowerPlatformCopilotCreditPlan.ps1 -Mode SetData -WhatIf
```

Apply changes:

```powershell
.\PowerPlatformCopilotCreditPlan.ps1 -Mode SetData
```

Use a custom CSV path:

```powershell
.\PowerPlatformCopilotCreditPlan.ps1 -Mode GetData -Path "C:\Temp\copilot-credit-current.csv"
.\PowerPlatformCopilotCreditPlan.ps1 -Mode SetData -Path "C:\Temp\copilot-credit-current.csv" -WhatIf
```

## Multi-tenant administrators

If the administrator has access to multiple tenants, sign in to the intended tenant first:

```powershell
Connect-AzAccount -Tenant "<tenant-id-or-domain>"
.\PowerPlatformCopilotCreditManager.ps1
```

## Troubleshooting

| Symptom | Guidance |
|---|---|
| Sign-in prompt does not appear | Run `Connect-AzAccount` manually, then launch the script again. |
| 403 Forbidden | Confirm the signed-in user has Power Platform Administrator or equivalent permissions. |
| UI values differ from CSV/API values | Power Platform admin center can lag behind backend licensing API values. Refresh PPAC, try InPrivate, or wait for propagation. |
| Set operation fails for unchanged environments | Current GUI version updates only changed rows. Click **Get Data**, change one row, then **Set Data**. |
| Module install fails | Run PowerShell with internet access and allow PSGallery/NuGet access. |

## Repository hygiene

Generated CSV files may contain tenant/environment information and should not be committed. See `.gitignore`.



