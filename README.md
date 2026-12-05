# Employee Management CRUD (SPFx + Microsoft Dataverse)

![SPFx](https://img.shields.io/badge/SPFx-1.18.2-0078d4?logo=microsoftsharepoint&logoColor=white)
![React](https://img.shields.io/badge/React-17-61dafb?logo=react&logoColor=black)
![TypeScript](https://img.shields.io/badge/TypeScript-4.7-3178c6?logo=typescript&logoColor=white)
![Dataverse](https://img.shields.io/badge/Microsoft-Dataverse-742774?logo=powerapps&logoColor=white)
![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)

A SharePoint Framework web part for managing employee records — create, view, update, delete,
search, and filter — backed by a Microsoft Dataverse table instead of a spreadsheet or a loosely
typed SharePoint list.

## Why

Employee data scattered across spreadsheets tends to drift: inconsistent department names, no
validation, no single source of truth. This project keeps the interface where people already work
(SharePoint) while putting the data in Dataverse, where columns like Department and Employee
Status are enforced choice fields rather than free text, and the same records are immediately
usable from Power Automate, Power BI, or a model-driven app later.

## Features

- Create, edit, and delete employee records from a single web part
- Search by name or email, with debounced input
- Filter by Department and Employee Status
- Client-side validation: required fields, email format, no future join dates, experience bounded
  to a sane range
- Delete confirmation dialog
- Choice (picklist) columns render as labeled chips, not raw numeric codes

## Tech stack

- **SharePoint Framework (SPFx) 1.18** — web part host, `AadHttpClient` for AAD-brokered calls
- **React 17 + Fluent UI (`@fluentui/react`)** — UI components, matching the SharePoint/Teams look
- **TypeScript**
- **Microsoft Dataverse** — data layer, accessed via its OData Web API (`v9.2`)

## Data model

Table `spfx_employee` (entity set `spfx_employees`):

| Field | Column | Type | Notes |
|---|---|---|---|
| Employee Name | `spfx_name` | Text (100) | primary column |
| Email Address | `spfx_email` | Text, Email format | |
| Date of Joining | `spfx_dateofjoining` | Date only | |
| Department | `spfx_department` | Choice | HR, Engineering, Sales, Marketing, Finance, IT, Operations, Legal |
| Years of Experience | `spfx_yearsofexperience` | Decimal (0–60) | 1 decimal place |
| Employee Status | `spfx_employeestatus` | Choice | Active, Inactive |

## Getting started

### Prerequisites

- Node.js `>=16.13.0 <17.0.0` or `>=18.17.1 <19.0.0`
- A Microsoft 365 tenant with a Dataverse environment
- An account with **System Customizer** (or higher) rights in that environment, to provision the table
- A **SharePoint/Global/Power Platform administrator** to approve the API permission request (see
  [API access approval](#api-access-approval) below) — this is a one-time, per-tenant step
- A **Dataverse security role** granting at least Read (and Write/Create/Delete, if editing is
  needed) on the `spfx_employee` table, assigned to every user who will use the web part — see
  [Dataverse security roles](#dataverse-security-roles). This is easy to miss: Azure AD authentication
  succeeding does **not** imply Dataverse authorizes the request — the two are separate gates.
- [PowerShell 7+ recommended] with the `Az.Accounts` module for the provisioning script
  (`Install-Module Az.Accounts -Scope CurrentUser`)

### 1. Install dependencies

```
npm install
```

### 2. Provision the Dataverse table

```powershell
./scripts/provision-dataverse.ps1 `
  -OrgUrl "https://your-org.crm.dynamics.com" `
  -TenantId "<your-azure-ad-tenant-id>" `
  -AccountId "you@yourtenant.onmicrosoft.com"
```

This creates a dedicated publisher and solution (`EmployeeManagementCRUD`), the `spfx_employee`
table, its columns and choice values, and publishes the customizations. It's idempotent — safe to
re-run if it's interrupted partway through.

### 3. Run it locally

```
gulp trust-dev-cert
gulp serve --nobrowser
```

Then open your tenant's hosted workbench with the local manifest:

```
https://<your-tenant>.sharepoint.com/_layouts/15/workbench.aspx?debug=true&noredir=true&debugManifestsFile=https://localhost:4321/temp/manifests.js
```

Add the **Employee Management** web part to the page, then edit it and set the **Dataverse
environment URL** property (e.g. `https://your-org.crm.dynamics.com`) in the property pane.

![Web part property pane — Dataverse environment URL](docs/images/DataverseConfiguration.png)

### 4. Deploying beyond the workbench

```
gulp bundle --ship
gulp package-solution --ship
```

Upload the resulting `.sppkg` (in `sharepoint/solution/`) to your tenant's app catalog.

#### API access approval

A **tenant administrator must approve the Dataverse API permission request** at SharePoint Admin
Center → Advanced → API access. This step can't be scripted and is intentionally gated behind a
human — SharePoint won't let the web part call an Azure AD-secured API until an admin explicitly
consents to it, tenant-wide.

`config/package-solution.json` → `webApiPermissionRequests[0].resource` is preset to `"Dataverse"`.
This must match the **exact display name (or App ID) of the Azure AD service principal** that
backs Dataverse in your tenant — not your environment's URL, and not a made-up label like
"Microsoft Dataverse". Azure AD registers Dataverse as a first-party multi-tenant app
(`00000007-0000-0000-c000-000000000000`) whose Azure AD **display name is `Dataverse`** in most
tenants, exposing the `user_impersonation` scope used here. You can confirm this for your own
tenant with:

```powershell
az login
az ad sp show --id 00000007-0000-0000-c000-000000000000 --query "{name:displayName, scopes:oauth2PermissionScopes[].value}"
```

If it doesn't match, update the `resource` value to whatever `displayName` your tenant actually
returns, then rebuild and re-upload. See [Troubleshooting](#troubleshooting) if the admin center
still rejects the request after that.

#### Dataverse security roles

Approving the API permission request only lets the web part *authenticate* to Dataverse — it does
not grant any *authorization* on the data itself. Every user who opens a page with this web part
also needs a Dataverse **security role** that grants privileges on the `spfx_employee` table
(at minimum Read; add Create/Write/Delete/Append to allow those actions from the UI). Without one,
every request fails with a `403` even though sign-in succeeded.

To assign one, in [Power Platform admin center](https://admin.powerplatform.microsoft.com):

1. Select your environment → **Settings (gear icon) → Users + permissions → Security roles**.
2. Create or edit a role (e.g. `SPFx Employee User`) and grant the privileges you need on the
   **Employee** table.
3. Go to **Users + permissions → Users**, select the user(s) or team, and assign that role.

Power Platform admin center access is governed by your Azure AD role (Global Admin / Power
Platform Admin / Dynamics 365 Admin), so you can still reach it and fix this even if your own
Dataverse user currently has zero roles assigned.

## Project structure

```
src/webparts/dataverseCrudOperations/
  components/
    DataverseCrudOperations.tsx   # container: state, data loading, wiring
    EmployeeList.tsx              # search, filters, table, delete confirmation
    EmployeeForm.tsx              # create/edit panel with validation
  services/
    DataverseService.ts           # Dataverse Web API client (search/filter/CRUD)
scripts/
  provision-dataverse.ps1         # one-time Dataverse schema provisioning
```

## Troubleshooting

### "The requested permission isn't valid. Reject this request and contact the developer..."

Shown on SharePoint Admin Center → API access. SharePoint validates `webApiPermissionRequests[0].resource`
against Azure AD service principals in your tenant, and rejects anything it can't resolve — including
a plausible-looking but non-existent name like `"Microsoft Dataverse"`, and (in most tenants) the raw
Dataverse environment URL itself, since the Dataverse app registers only wildcard App ID URIs
(`00000007-.../*.crm.dynamics.com`), not an exact one per environment.

**Fix:** set `resource` to the exact Azure AD **display name** of the Dataverse service principal
(`"Dataverse"` in most tenants — confirm with the `az ad sp show` command in
[API access approval](#api-access-approval)), rebuild, and re-upload. The web part's runtime call
(`aadHttpClientFactory.getClient(orgUrl)`, using your specific environment URL) still resolves correctly
at token-issuance time, because Azure AD's STS *does* honor the wildcard match there — only the admin
center's validation step requires the exact display name.

### "Dataverse request failed (403): ThrowCrmSecurityException: The user with id ... has not been assigned any roles."

Authentication succeeded (Azure AD let the request through), but the signed-in user has **no Dataverse
security role**, so Dataverse denies every table operation. See
[Dataverse security roles](#dataverse-security-roles) — assign a role granting the needed privilege
(e.g. `prvReadspfx_Employee` for read access) to that user, then retry.

## Screenshots

**Employee Management dashboard** — search, filter, and the employee list:

![Employee Management dashboard](docs/images/Dashboard.png)

**Edit Employee panel** — client-side validated create/edit form:

![Edit Employee panel](docs/images/EditScreen.png)

## License

MIT — see [LICENSE](LICENSE).
