# Find-AzureUnusedResources

A PowerShell script that scans an Azure subscription for unused and unattached resources and exports a formatted, colour-coded Excel report to your current directory.

---

## Requirements

**PowerShell modules** — install once in your VS Code terminal:

```powershell
Install-Module Az -Scope CurrentUser -Force
Install-Module ImportExcel -Scope CurrentUser -Force
```

No manual `Connect-AzAccount` needed — the script handles login for you.

---

## Running the Script

```powershell
.\Find-AzureUnusedResources.ps1
```

The script asks you **two things**, then runs on its own:

### Step 1 — Azure Login
If you have no active session, a browser window opens for Microsoft login. If you are already signed in from a previous session this step is skipped automatically.

```
No active Azure session found.
Launching az login...
```

### Step 2 — Pick a Subscription
All subscriptions your account can access are listed by number. The currently active one is marked with `*`.

```
  ┌─────────────────────────────────────────────────────────────────────
  │  Available Subscriptions
  ├─────────────────────────────────────────────────────────────────────
  │  [ 1] * Production-Sub
  │        xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx
  │  [ 2]   Dev-Sub
  │        yyyyyyyy-yyyy-yyyy-yyyy-yyyyyyyyyyyy
  └─────────────────────────────────────────────────────────────────────

  Enter number to scan (or press Enter to use current active):
```

Type a number and press Enter, or press Enter alone to use the `*` marked subscription.

After that the scan runs automatically with no further input required.

---

## Optional Parameters

Neither parameter is required. Both can be combined.

| Parameter | Type | Description |
|---|---|---|
| `-ResourceGroup` | string | Scope the scan to a single resource group. Reduces scan time on large subscriptions. |
| `-SnapshotAgeDays` | int | Flag snapshots older than N days. Default: `30`. |

```powershell
# Scope to one resource group
.\Find-AzureUnusedResources.ps1 -ResourceGroup "rg-docker-monitoring"

# Change snapshot age threshold
.\Find-AzureUnusedResources.ps1 -SnapshotAgeDays 7

# Combine both
.\Find-AzureUnusedResources.ps1 -ResourceGroup "rg-dev" -SnapshotAgeDays 14
```

---

## What It Scans

| Resource Type | Condition Flagged |
|---|---|
| Virtual Machines | Power state is `deallocated` or `stopped` |
| Public IP Addresses | Not attached to any NIC or Load Balancer |
| Managed Disks | `diskState` is `Unattached` |
| Network Interfaces (NICs) | No VM attached |
| Network Security Groups (NSGs) | Not associated with any subnet or NIC |
| Load Balancers | Backend pool has zero members |
| Application Gateways | Backend pool has zero targets |
| Snapshots | Older than the configured threshold (default: 30 days) |

---

## Output — Excel Report

The script saves `Azure-Unused-Resources_<timestamp>.xlsx` in your current directory. If VS Code is in your PATH it opens automatically.

The workbook contains five sheets:

| Sheet | Contents |
|---|---|
| **Summary** | Scan metadata, count per resource type, total estimated monthly waste |
| **All Resources** | Every finding across all categories in one view |
| **Compute** | Stopped / deallocated VMs |
| **Networking** | Unattached Public IPs, NICs, NSGs, empty Load Balancers and App Gateways |
| **Storage** | Unattached managed disks and old snapshots |

### Colour coding

| Colour | Meaning |
|---|---|
| Dark blue header | Column headers |
| Pale yellow row | Compute resource |
| Pale blue row | Networking resource |
| Pale green row | Storage resource |
| Orange highlight | Summary count cells with findings |
| Dark blue total row | Total count and estimated waste |

---

## Cost Estimates

Approximate figures based on standard East US pricing. Actual costs vary by region, SKU, and reservation discounts.

| Resource | Estimate used |
|---|---|
| Public IP — Standard Static | ~$3.65/mo |
| Public IP — Basic Static | ~$1.46/mo |
| Managed Disk — Standard LRS | ~$0.04/GB/mo |
| Managed Disk — Premium SSD | ~$0.135/GB/mo |
| Load Balancer — Standard | ~$18/mo |
| Application Gateway — Standard_v2 | ~$125+/mo |
| Snapshots | ~$0.05/GB/mo |

---

## Required Azure Permissions

The account needs at least **Reader** role at subscription (or resource group) scope to scan. No write permissions are needed.

To create a dedicated read-only service principal for scheduled scans:

```powershell
az ad sp create-for-rbac `
  --name "azure-unused-scanner" `
  --role Reader `
  --scopes /subscriptions/<subscription-id>
```

## Notes

- **Stopped VMs still cost money** — a deallocated VM stops compute billing but its managed disks, NICs, and Public IPs continue to incur charges.
- **App Gateway minimum cost** — even an empty Standard_v2 Application Gateway costs ~$125/mo and is flagged with high priority.
- **NSG false positives** — some NSGs are created and managed by Azure services and may appear unassociated. Review before acting on them.
- **Scoped scans** — `-ResourceGroup` significantly reduces scan time on large subscriptions.
- **Permissions** — resource groups the account cannot read are silently skipped; ensure sufficient RBAC scope for a complete scan.
