<#
.SYNOPSIS
    Creates the Dataverse table, columns, and choice values this web part expects.

.DESCRIPTION
    Provisions a Dataverse table (spfx_employee) with the columns needed by the
    Employee Management web part: Employee Name, Email Address, Date of Joining,
    Department (choice), Years of Experience, and Employee Status (choice).

    This talks directly to the Dataverse Web API's metadata endpoints
    (EntityDefinitions / Attributes) rather than the Power Platform CLI, since the
    CLI is built for moving existing solutions between environments, not authoring
    new table schemas from scratch. Safe to re-run: every step checks whether its
    target already exists before creating it.

.PARAMETER OrgUrl
    Your Dataverse environment URL, e.g. https://your-org.crm.dynamics.com

.PARAMETER TenantId
    Your Azure AD tenant ID (GUID). Find it under Azure Active Directory > Overview.

.PARAMETER AccountId
    The UPN of the account to provision with, e.g. someone@yourtenant.onmicrosoft.com
    This account needs System Customizer (or higher) rights in the target environment.

.EXAMPLE
    ./provision-dataverse.ps1 -OrgUrl "https://contoso.crm.dynamics.com" `
        -TenantId "11111111-2222-3333-4444-555555555555" `
        -AccountId "admin@contoso.onmicrosoft.com"
#>
param(
    [Parameter(Mandatory = $true)][string]$OrgUrl,
    [Parameter(Mandatory = $true)][string]$TenantId,
    [Parameter(Mandatory = $true)][string]$AccountId,
    [string]$PublisherUniqueName = "spfxemployeeapp",
    [string]$PublisherFriendlyName = "SPFx Employee App",
    [string]$Prefix = "spfx",
    [string]$SolutionUniqueName = "EmployeeManagementCRUD",
    [string]$SolutionFriendlyName = "Employee Management CRUD",
    [string]$EntityLogicalName = "spfx_employee"
)

$ErrorActionPreference = "Stop"

function Write-Step($msg) { Write-Host "`n=== $msg ===" -ForegroundColor Cyan }

function Read-ErrorBody($ex) {
    if ($ex.Exception.Response) {
        try {
            $stream = $ex.Exception.Response.GetResponseStream()
            $reader = New-Object System.IO.StreamReader($stream)
            return $reader.ReadToEnd()
        } catch { return "(could not read error body)" }
    }
    return $ex.Exception.Message
}

function Test-TransientError($ex, $errBody) {
    # Dataverse environments that have been idle can return a transient
    # "database is currently unavailable, retry later" error on first contact.
    if ($errBody -match "0x80048551" -or $errBody -match "currently unavailable" -or $errBody -match "retried later") {
        return $true
    }
    if ($ex.Exception.Response -and [int]$ex.Exception.Response.StatusCode -ge 500) {
        return $true
    }
    return $false
}

function Invoke-DvRestMethod {
    param($Method, $Uri, $Headers, $Body)
    $maxAttempts = 8
    for ($attempt = 1; $attempt -le $maxAttempts; $attempt++) {
        try {
            if ($Body) {
                return Invoke-RestMethod -Method $Method -Uri $Uri -Headers $Headers -Body $Body
            } else {
                return Invoke-RestMethod -Method $Method -Uri $Uri -Headers $Headers
            }
        } catch {
            $errBody = Read-ErrorBody $_
            if ((Test-TransientError $_ $errBody) -and $attempt -lt $maxAttempts) {
                Write-Host "Transient Dataverse error (attempt $attempt/$maxAttempts), retrying in 20s..." -ForegroundColor Yellow
                Start-Sleep -Seconds 20
                continue
            }
            Write-Host $errBody -ForegroundColor Red
            throw
        }
    }
}

function Invoke-DvWebRequest {
    param($Method, $Uri, $Headers, $Body)
    $maxAttempts = 8
    for ($attempt = 1; $attempt -le $maxAttempts; $attempt++) {
        try {
            # -UseBasicParsing avoids Windows PowerShell 5.1's default IE-engine
            # response parsing, which throws an unrelated NullReferenceException
            # in headless/unattended sessions.
            return Invoke-WebRequest -Method $Method -Uri $Uri -Headers $Headers -Body $Body -UseBasicParsing
        } catch {
            $errBody = Read-ErrorBody $_
            if ((Test-TransientError $_ $errBody) -and $attempt -lt $maxAttempts) {
                Write-Host "Transient Dataverse error (attempt $attempt/$maxAttempts), retrying in 20s..." -ForegroundColor Yellow
                Start-Sleep -Seconds 20
                continue
            }
            Write-Host $errBody -ForegroundColor Red
            throw
        }
    }
}

# Requires the Az.Accounts module: Install-Module Az.Accounts -Scope CurrentUser
$existingContext = Get-AzContext -ErrorAction SilentlyContinue
if ($existingContext -and $existingContext.Account.Id -eq $AccountId) {
    Write-Step "Reusing existing signed-in session for $AccountId"
} else {
    Write-Step "Signing in as $AccountId (device code auth - follow the printed instructions)"
    Connect-AzAccount -Tenant $TenantId -AccountId $AccountId -UseDeviceAuthentication | Out-Null
}

$tokenObj = Get-AzAccessToken -ResourceUrl $OrgUrl -AsSecureString
$token = [System.Runtime.InteropServices.Marshal]::PtrToStringAuto(
    [System.Runtime.InteropServices.Marshal]::SecureStringToBSTR($tokenObj.Token)
)

$apiBase = "$OrgUrl/api/data/v9.2"
$headers = @{
    Authorization    = "Bearer $token"
    "OData-MaxVersion" = "4.0"
    "OData-Version"     = "4.0"
    Accept              = "application/json"
    "Content-Type"       = "application/json; charset=utf-8"
}
$solutionHeaders = $headers.Clone()
$solutionHeaders["MSCRM.SolutionUniqueName"] = $SolutionUniqueName

function Label($text) {
    return @{
        "@odata.type"    = "Microsoft.Dynamics.CRM.Label"
        LocalizedLabels  = @(@{ "@odata.type" = "Microsoft.Dynamics.CRM.LocalizedLabel"; Label = $text; LanguageCode = 1033 })
    }
}

# ---------- Publisher ----------
Write-Step "Checking for existing publisher (prefix '$Prefix')"
$pubResult = Invoke-DvRestMethod -Method Get -Uri "$apiBase/publishers?`$filter=customizationprefix eq '$Prefix'&`$select=publisherid" -Headers $headers
if ($pubResult.value.Count -gt 0) {
    $publisherId = $pubResult.value[0].publisherid
    Write-Host "Reusing existing publisher $publisherId"
} else {
    Write-Step "Creating publisher '$PublisherFriendlyName'"
    $body = @{
        uniquename                     = $PublisherUniqueName
        friendlyname                    = $PublisherFriendlyName
        customizationprefix             = $Prefix
        customizationoptionvalueprefix   = 71000
    } | ConvertTo-Json
    try {
        $resp = Invoke-DvWebRequest -Method Post -Uri "$apiBase/publishers" -Headers $headers -Body $body
        $publisherId = ($resp.Headers["OData-EntityId"] -replace ".*publishers\(([0-9a-fA-F-]+)\).*", '$1')
        Write-Host "Created publisher $publisherId"
    } catch {
        Write-Host (Read-ErrorBody $_) -ForegroundColor Red
        throw
    }
}

# ---------- Solution ----------
Write-Step "Checking for existing solution '$SolutionUniqueName'"
$solResult = Invoke-DvRestMethod -Method Get -Uri "$apiBase/solutions?`$filter=uniquename eq '$SolutionUniqueName'&`$select=solutionid" -Headers $headers
if ($solResult.value.Count -gt 0) {
    Write-Host "Solution already exists"
} else {
    Write-Step "Creating solution '$SolutionFriendlyName'"
    $body = @{
        uniquename                    = $SolutionUniqueName
        friendlyname                   = $SolutionFriendlyName
        version                          = "1.0.0.0"
        "publisherid@odata.bind"          = "/publishers($publisherId)"
    } | ConvertTo-Json
    try {
        Invoke-DvRestMethod -Method Post -Uri "$apiBase/solutions" -Headers $headers -Body $body | Out-Null
        Write-Host "Solution created"
    } catch {
        Write-Host (Read-ErrorBody $_) -ForegroundColor Red
        throw
    }
}

# ---------- Entity (table) ----------
Write-Step "Checking whether table '$EntityLogicalName' already exists"
$entityExists = $false
try {
    Invoke-DvRestMethod -Method Get -Uri "$apiBase/EntityDefinitions(LogicalName='$EntityLogicalName')?`$select=LogicalName" -Headers $headers | Out-Null
    $entityExists = $true
    Write-Host "Table already exists, skipping creation"
} catch {
    Write-Host "Table does not exist yet, will create it"
}

if (-not $entityExists) {
    Write-Step "Creating table 'Employee' ($EntityLogicalName)"
    $entityBody = @{
        "@odata.type"          = "Microsoft.Dynamics.CRM.EntityMetadata"
        SchemaName               = "spfx_Employee"
        DisplayName               = (Label "Employee")
        DisplayCollectionName      = (Label "Employees")
        Description                 = (Label "Employee Management CRUD records")
        OwnershipType                 = "UserOwned"
        IsActivity                    = $false
        HasNotes                       = $false
        HasActivities                   = $false
        Attributes = @(
            @{
                "@odata.type"  = "Microsoft.Dynamics.CRM.StringAttributeMetadata"
                SchemaName       = "spfx_Name"
                MaxLength         = 100
                FormatName          = @{ Value = "Text" }
                DisplayName          = (Label "Employee Name")
                RequiredLevel          = @{ Value = "ApplicationRequired" }
                # The primary column is designated with this flag on the attribute
                # itself - PrimaryNameAttribute on the entity is read-only on POST.
                IsPrimaryName          = $true
            }
        )
    } | ConvertTo-Json -Depth 10

    try {
        Invoke-DvRestMethod -Method Post -Uri "$apiBase/EntityDefinitions" -Headers $solutionHeaders -Body $entityBody | Out-Null
        Write-Host "Table created"
    } catch {
        Write-Host (Read-ErrorBody $_) -ForegroundColor Red
        throw
    }
}

# ---------- Columns ----------
function New-Attribute($schemaName, $body) {
    $checkUri = "$apiBase/EntityDefinitions(LogicalName='$EntityLogicalName')/Attributes(LogicalName='$($schemaName.ToLower())')?`$select=LogicalName"
    try {
        Invoke-DvRestMethod -Method Get -Uri $checkUri -Headers $headers | Out-Null
        Write-Host "Column $schemaName already exists, skipping"
        return
    } catch { }

    Write-Step "Creating column $schemaName"
    $json = $body | ConvertTo-Json -Depth 10
    try {
        Invoke-DvRestMethod -Method Post -Uri "$apiBase/EntityDefinitions(LogicalName='$EntityLogicalName')/Attributes" -Headers $solutionHeaders -Body $json | Out-Null
        Write-Host "Created $schemaName"
    } catch {
        Write-Host (Read-ErrorBody $_) -ForegroundColor Red
        throw
    }
}

New-Attribute "spfx_Email" @{
    "@odata.type" = "Microsoft.Dynamics.CRM.StringAttributeMetadata"
    SchemaName      = "spfx_Email"
    MaxLength         = 100
    FormatName          = @{ Value = "Email" }
    DisplayName           = (Label "Email Address")
    RequiredLevel           = @{ Value = "ApplicationRequired" }
}

New-Attribute "spfx_DateOfJoining" @{
    "@odata.type" = "Microsoft.Dynamics.CRM.DateTimeAttributeMetadata"
    SchemaName      = "spfx_DateOfJoining"
    Format            = "DateOnly"
    DisplayName         = (Label "Date of Joining")
    RequiredLevel         = @{ Value = "ApplicationRequired" }
}

New-Attribute "spfx_YearsOfExperience" @{
    "@odata.type" = "Microsoft.Dynamics.CRM.DecimalAttributeMetadata"
    SchemaName      = "spfx_YearsOfExperience"
    MinValue          = 0
    MaxValue            = 60
    Precision             = 1
    DisplayName             = (Label "Years of Experience")
    RequiredLevel             = @{ Value = "ApplicationRequired" }
}

$departmentOptions = @("HR", "Engineering", "Sales", "Marketing", "Finance", "IT", "Operations", "Legal")
$deptOptionList = @()
for ($i = 0; $i -lt $departmentOptions.Count; $i++) {
    $deptOptionList += @{ Value = (71001 + $i); Label = (Label $departmentOptions[$i]) }
}
New-Attribute "spfx_Department" @{
    "@odata.type" = "Microsoft.Dynamics.CRM.PicklistAttributeMetadata"
    SchemaName      = "spfx_Department"
    DisplayName       = (Label "Department")
    RequiredLevel       = @{ Value = "ApplicationRequired" }
    OptionSet             = @{
        "@odata.type" = "Microsoft.Dynamics.CRM.OptionSetMetadata"
        IsGlobal        = $false
        OptionSetType     = "Picklist"
        Options             = $deptOptionList
    }
}

$statusOptions = @("Active", "Inactive")
$statusOptionList = @()
for ($i = 0; $i -lt $statusOptions.Count; $i++) {
    $statusOptionList += @{ Value = (71101 + $i); Label = (Label $statusOptions[$i]) }
}
New-Attribute "spfx_EmployeeStatus" @{
    "@odata.type" = "Microsoft.Dynamics.CRM.PicklistAttributeMetadata"
    SchemaName      = "spfx_EmployeeStatus"
    DisplayName       = (Label "Employee Status")
    RequiredLevel       = @{ Value = "ApplicationRequired" }
    OptionSet             = @{
        "@odata.type" = "Microsoft.Dynamics.CRM.OptionSetMetadata"
        IsGlobal        = $false
        OptionSetType     = "Picklist"
        Options             = $statusOptionList
    }
}

# ---------- Publish ----------
Write-Step "Publishing customizations"
try {
    Invoke-DvRestMethod -Method Post -Uri "$apiBase/PublishAllXml" -Headers $headers -Body "{}" | Out-Null
    Write-Host "Published"
} catch {
    Write-Host (Read-ErrorBody $_) -ForegroundColor Red
    throw
}

# ---------- Verify ----------
Write-Step "Verifying via Web API"
$verify = Invoke-DvRestMethod -Method Get -Uri "$apiBase/spfx_employees?`$top=1" -Headers $headers
Write-Host "Query succeeded. Row count returned: $($verify.value.Count)"
Write-Host "`nDone. Table logical name: $EntityLogicalName (entity set: spfx_employees)"
