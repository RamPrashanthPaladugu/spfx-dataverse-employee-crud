# Employee Management CRUD (SPFx + Microsoft Dataverse)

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
- An account with **System Customizer** (or higher) rights in that environment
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

### 4. Deploying beyond the workbench

Before packaging for a real site, update `config/package-solution.json` →
`webApiPermissionRequests[0].resource` to match your Dataverse environment's Azure AD app name
(visible once you upload the package once — see below).

```
gulp bundle --ship
gulp package-solution --ship
```

Upload the resulting `.sppkg` (in `sharepoint/solution/`) to your tenant's app catalog. A **tenant
administrator must then approve the Dataverse API permission request** at SharePoint Admin Center
→ Advanced → API access — this step can't be scripted, and is intentionally gated behind a human.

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

## License

MIT — see [LICENSE](LICENSE).
