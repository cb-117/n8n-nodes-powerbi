# n8n-nodes-powerbi

Community n8n node for Microsoft Power BI automation with Microsoft Entra ID service principal authentication.

This package is aimed at MSP, BI governance, and enterprise automation workflows where Power BI operations need to run unattended from n8n.

## Operations

- Workspace: get one workspace, list workspaces
- Dataset: get one semantic model, list semantic models in a workspace
- Dataset refresh: trigger refresh and get refresh history
- Report: get one report, list reports in a workspace
- API Request: make an authenticated request to any Power BI REST API endpoint using the same credential

## Why this exists

n8n can call Power BI with the generic HTTP Request node, but service-principal authentication adds repetitive token handling and tenant setup friction. This node packages that into a reusable credential and adds the operations Power BI admins most often automate.

## Installation

After the package is published to npm:

```bash
npm install n8n-nodes-powerbi
```

For local development:

```bash
npm install
npm run build
npm run dev
```

## Power BI service principal setup

1. Create a Microsoft Entra app registration.
2. Create a client secret for the app.
3. In the Power BI Admin Portal, enable service principals for Power BI APIs and restrict the setting to a security group.
4. Add the app/service principal to the Power BI workspaces it should manage.
5. In n8n, create a Power BI Service Principal API credential with:
   - Tenant ID
   - Client ID
   - Client Secret
   - Authority Host, usually `https://login.microsoftonline.com`
   - Power BI API Base URL, usually `https://api.powerbi.com/v1.0/myorg`
   - OAuth Scope, usually `https://analysis.windows.net/powerbi/api/.default`

Microsoft documents that service-principal access is controlled through the Power BI admin portal once service-principal usage is enabled.

## Example workflows

### Trigger and audit a dataset refresh

1. Add the Power BI node.
2. Select `Dataset` as the resource.
3. Select `Refresh` as the operation.
4. Enter the workspace ID and dataset ID.
5. Leave the refresh request body as `{}` for the common service-principal refresh path.
6. Add another Power BI node with `Dataset -> Get Refresh History` to inspect the latest status.

### Call an endpoint not wrapped yet

Use `API Request` with an endpoint such as:

```text
/groups/{workspaceId}/datasets/{datasetId}/refreshes
```

The node automatically gets an Entra token and sends the bearer token to Power BI.

## Development

```bash
npm install
npm run typecheck
npm test
npm run lint
```

## Publishing

The repository includes a GitHub Actions `publish.yml` workflow configured for npm provenance. For verified n8n community-node submission, configure npm Trusted Publishers for this repository and publish from a tag.

## Notes

- Power BI REST APIs use the term `groups` for workspaces.
- Some tenant-wide admin endpoints require Power BI admin API tenant settings, admin permissions, or separate read-only admin API enablement.
- Power BI throttles API calls and can return HTTP 429 with a Retry-After header.
