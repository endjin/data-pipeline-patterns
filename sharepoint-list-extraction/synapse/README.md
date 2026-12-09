# SharePoint List Extraction (Azure Synapse)

Copies every item in a SharePoint List to a JSON Lines file in an ADLS Gen2 data lake, using the Microsoft Graph API and the workspace's managed identity.

Microsoft Graph is used (rather than the SharePoint Online List connector) because it allows authentication with a system-assigned managed identity, so there are no client secrets or certificates to manage.

## What's included

| Path | Type | Purpose |
| --- | --- | --- |
| `src/pipeline/Copy SharePoint List to Data Lake.json` | Pipeline | The reusable pipeline: a single Copy activity from the Graph API to the lake |
| `src/pipeline/Example Ingest SharePoint List.json` | Pipeline | Example caller that writes to a timestamped snapshot folder and returns the snapshot time |
| `src/dataset/sharepoint_list_rest.json` | Dataset | REST dataset for the items of a named list |
| `src/dataset/datalake_jsonl.json` | Dataset | JSON dataset for the target file in the lake |
| `src/linkedService/sharepoint_site.json` | Linked service | Parameterised REST linked service for a SharePoint site, via Microsoft Graph |
| `src/linkedService/datalake.json` | Linked service | ADLS Gen2 linked service (replace `<storage-account-name>`, or use your existing one) |
| `template/` | Template | The pipeline and its datasets packaged for import via the Synapse Studio template gallery |

## How it works

The `sharepoint_site` linked service builds its base URL from two parameters:

```
https://graph.microsoft.com/v1.0/sites/{SharePointTenantFqdn}:/sites/{SharePointSiteName}:/
```

The `sharepoint_list_rest` dataset appends `lists/{ListName}/items?$expand=fields`, so that each item is returned with its column values. The Copy activity follows the `@odata.nextLink` property in each response until all pages have been read.

Because the tenant, site and list are all parameters, a single linked service, dataset and pipeline can serve any number of lists across any number of sites.

## Pipeline parameters

| Parameter | Description | Example |
| --- | --- | --- |
| `SharePointTenantFqdn` | Host name of the SharePoint tenant | `contoso.sharepoint.com` |
| `SharePointSiteName` | Name of the site, as it appears in the URL after `/sites/` | `my-site` |
| `SharePointListName` | Display name or ID of the list | `My List` |
| `LakeFileSystem` | Target container (defaults to `bronze`) | `bronze` |
| `LakeFilePath` | Target folder path | `my_use_case/data_type=my_list/snapshot_time=20250101T000000Z` |
| `LakeFileName` | Target file name | `my_list.jsonl` |

## Output

One JSON object per line, each being a Graph [`listItem`](https://learn.microsoft.com/graph/api/resources/listitem) resource. The list's column values are in the nested `fields` object, keyed by the columns' internal names:

```json
{"id":"1","createdDateTime":"2025-01-01T09:00:00Z","lastModifiedDateTime":"2025-01-02T10:30:00Z","webUrl":"https://contoso.sharepoint.com/sites/my-site/Lists/My%20List/1_.000","fields":{"Title":"First item","MyColumn":"Some value"}}
```

Each run is a full extract of the list; there is no incremental loading.

## Prerequisites

### SharePoint permissions for the managed identity

The workspace's managed identity needs:

1. The `Sites.Selected` Microsoft Graph application permission, which allows access to be [granted on a site-by-site basis](https://devblogs.microsoft.com/microsoft365dev/controlling-app-access-on-specific-sharepoint-site-collections/).
1. The `read` role on each site it will extract from.

Neither can be granted through the SharePoint user interface. The following uses the [Microsoft Graph PowerShell SDK](https://learn.microsoft.com/powershell/microsoftgraph/installation). As well as being able to consent to the scopes requested by `Connect-MgGraph`, the person running it needs these Microsoft Entra roles to be active:

- Step 1: [Privileged Role Administrator](https://learn.microsoft.com/graph/api/serviceprincipal-post-approleassignments#permissions) (or Global Administrator), which is the least privileged role that can grant Microsoft Graph app roles.
- Step 2: [SharePoint Administrator](https://learn.microsoft.com/graph/api/site-post-permissions#permissions) (or higher), and they must also be a member of the target site.

The two steps can be run by different people.

```powershell
$tenantId             = "<entra-tenant-id>"
$managedIdentityName  = "<synapse-workspace-name>"
$sharePointTenantFqdn = "contoso.sharepoint.com"
$sharePointSiteName   = "my-site"

Connect-MgGraph -TenantId $tenantId -NoWelcome -Scopes @(
    "Application.Read.All"              # look up service principals
    "AppRoleAssignment.ReadWrite.All"   # grant the Graph permission to the managed identity
    "Sites.FullControl.All"             # grant the managed identity access to the site
)

$servicePrincipal = Get-MgServicePrincipal -Filter "DisplayName eq '$managedIdentityName'"
$graph            = Get-MgServicePrincipal -Filter "AppId eq '00000003-0000-0000-c000-000000000000'"
$appRole          = $graph.AppRoles | Where-Object Value -eq "Sites.Selected"

# 1. Grant the 'Sites.Selected' Graph permission (once per managed identity)
New-MgServicePrincipalAppRoleAssignment `
    -ServicePrincipalId $servicePrincipal.Id `
    -BodyParameter @{
        principalId = $servicePrincipal.Id
        resourceId  = $graph.Id
        appRoleId   = $appRole.Id
    }

# 2. Grant 'read' access to the site (once per site)
#    NOTE: Uses the 'grantedToV2' property, as Graph now rejects the deprecated
#          'grantedToIdentities' property with a '400 Invalid request' error
$site = Get-MgSite -SiteId "${sharePointTenantFqdn}:/sites/${sharePointSiteName}:"
$body = @{
    roles       = @("read")
    grantedToV2 = @{
        application = @{
            id          = $servicePrincipal.AppId
            displayName = $servicePrincipal.DisplayName
        }
    }
}
Invoke-MgGraphRequest `
    -Method POST `
    -Uri "v1.0/sites/$($site.Id)/permissions" `
    -Body ($body | ConvertTo-Json -Depth 5) `
    -ContentType "application/json"
```

### Data lake permissions

The managed identity needs the `Storage Blob Data Contributor` role on the target storage account or container.

## Limitations

- Only sites under the `/sites/` managed path are supported. For sites elsewhere (e.g. `/teams/`), change the URL in the `sharepoint_site` linked service.
- Graph returns list items in pages, so very large lists result in many requests; Graph throttling limits apply.
