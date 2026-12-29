# m365-graph-sharepoint-samples
PowerShell and SPFx samples for Microsoft 365 development: Microsoft Graph (delegated and app-only), SharePoint, and Microsoft Teams app packaging

# m365-graph-sharepoint-samples

PowerShell and SharePoint Framework (SPFx) samples for developing against a Microsoft 365 tenant: Microsoft Graph, SharePoint, and Microsoft Teams.

The scripts are meant for a **test or developer tenant**. They create sample objects (an Entra app registration, a security group, a SharePoint list, a Teams app package), so don't run them against a production tenant.

## What's inside

| Path | What it does |
| --- | --- |
| `powershell/graph-dev-activity.ps1` | Signs in as a tenant admin and makes delegated Microsoft Graph calls (organization, domains, licenses, users, groups, roles, apps). It then registers an Entra app, grants it application permissions with admin consent, and calls Graph with the app's own credentials (client credentials flow). |
| `powershell/teams-sharepoint-dev-activity.ps1` | Builds a Teams app package (manifest, icons, zip) and publishes it to the organization app catalog, creating a new version on each run. Also creates a SharePoint list and list item, uploads a file to the root site, and creates a Team with channels through Graph. |
| `spfx/spfx-webpart-scaffold.ps1` | Scaffolds, builds and packages a small SPFx web part (`.sppkg`) ready to upload to the tenant app catalog. |

## Requirements

- A Microsoft 365 test or developer tenant and a Global Administrator account (or Application Administrator plus a role that can grant consent)
- Windows PowerShell 5.1 or PowerShell 7
- For the SPFx script: Node.js (use the version your current SPFx generator requires; see the [SPFx docs](https://learn.microsoft.com/sharepoint/dev/spfx/set-up-your-development-environment)) and npm

## Usage

Run each script in a plain PowerShell window so that no other modules are preloaded (this avoids assembly version conflicts with the Microsoft Graph module):

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\powershell\graph-dev-activity.ps1
```

The script prompts for the tenant, the admin account and the sign-in method (browser or device code), checks which account you signed in with, and then runs. Approve the Graph permission prompt on first use.

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\powershell\teams-sharepoint-dev-activity.ps1
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\spfx\spfx-webpart-scaffold.ps1
```

Before using them, replace the default tenant and admin values in the login prompts near the top of each script with your own.

## Graph permissions used

- `graph-dev-activity.ps1` (delegated): `User.Read.All`, `Group.ReadWrite.All`, `Directory.Read.All`, `Application.ReadWrite.All`, `AppRoleAssignment.ReadWrite.All`
- App registration created by that script (application): `User.Read.All`, `Group.Read.All`, `Directory.Read.All`
- `teams-sharepoint-dev-activity.ps1` (delegated): `User.Read`, `AppCatalog.ReadWrite.All`, `Sites.ReadWrite.All`, `Files.ReadWrite.All`, `Group.ReadWrite.All`, `Team.Create`, `Channel.Create`

## Notes

- Steps that need a service the tenant doesn't currently have (for example Teams without a Teams license) print `[skip]` with the error and the script continues.
- The client secret created by `graph-dev-activity.ps1` is kept in memory only, is never written to disk, and expires after 30 days.
- `teams-sharepoint-dev-activity.ps1` stores a small state file (`%LOCALAPPDATA%\teams-sharepoint-dev-activity-state.json`) so that reruns update the same Teams app. Delete it to start over.
- The SPFx tooling changes between releases (gulp versus Heft). The scaffold script reads the generated `package.json` to choose the right build commands.
- These samples haven't been tested against every tenant configuration. Expect to adjust things for yours.

## Cleanup

To remove what the scripts created in your tenant:

- Entra admin center: delete the `dev-activity-graph-app` app registration and the `dev-activity-test` group.
- Teams admin center: remove the `DevActivity` app and delete the `dev-activity-team` team.
- SharePoint: delete the `DevActivityTasks` list and the `DevActivity` folder on the root site, and remove the SPFx solution from the app catalog.

## License

MIT
