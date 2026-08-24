# Security and privacy notes

## Supported usage

Use these scripts only from a trusted administrator workstation.

The scripts are intended for administrators who already have appropriate Power Platform tenant permissions.

## Authentication

- The scripts use interactive administrator sign-in through `Connect-AzAccount`.
- Tokens are managed by `Az.Accounts` and held in memory/session context.
- Do not paste credentials into the scripts.
- Do not hardcode secrets.

## Data handled

The scripts may display or export:

- Environment IDs
- Environment names
- Environment types and regions
- Copilot Credit allocation
- Copilot Credit consumption
- Overage and notification rule settings

Treat exported CSV files as tenant administration data.

## Reporting issues

If you find an issue in this sample, report it through the repository issue tracker or your normal support channel. Do not include secrets, access tokens, tenant-private data, or customer-identifying exports in public issues.

## Disclaimer

This is a sample utility. Microsoft does not guarantee suitability for every tenant, environment, licensing configuration, or future API version. Validate behavior before production use.

