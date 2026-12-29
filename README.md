# Azure Migration Inventory

A local web app (`app.py`) that inventories Azure Data Factory (ADF) and Azure storage accounts, including ADLS Gen2, and exports the results to Excel for tenant migration planning.

It only reads from Azure. It never creates, changes or deletes a resource, and never opens the contents of stored files.

## Setup

You need Python 3.10 or later and a web browser. The app was tested with Python 3.13 and Streamlit 1.69.

In PowerShell, from this folder:

```powershell
python -m venv .venv          # skip if .venv already exists
.\.venv\Scripts\Activate.ps1
pip install streamlit openpyxl azure-identity azure-mgmt-storage azure-mgmt-subscription azure-mgmt-monitor azure-mgmt-authorization azure-storage-blob
```

## Run

```powershell
streamlit run app.py
```

The app opens at `http://localhost:8501`. Run it on your own computer, because the Azure sign-in window opens on the machine that runs the app.

## Permissions

| To do this | You need |
|---|---|
| Inventory data factories | `Reader` on the subscription or data factory |
| Inventory storage accounts and role assignments | `Reader` on the subscription |
| Scan folders and blobs | `Storage Blob Data Reader` on the storage accounts |
| Show names instead of IDs for role assignments (optional) | Microsoft Graph `Directory.Read.All` |

## Sign in

Enter a tenant ID or domain (for example `contoso.onmicrosoft.com`) and click **Sign in with browser**. One sign-in covers both tabs. To use another tenant, click **Disconnect** first; this also clears the scan results.

The tenant field is pre-filled from `DEFAULT_TENANT_ID` in `app.py`. Change that value to set a different default.

## Azure Data Factory

**Sign in and select**

1. Sign in. The app lists the data factories your account can see.
2. Select one or more and click **Get inventory**.
3. Review the tables and click **Download Excel**.

This reads the published version of each factory. Changes that exist only in a Git branch are not included.

**Upload ARM template**

Use this for a factory you cannot sign in to.

1. In ADF Studio, go to **Manage → ARM template → Export ARM template** and unzip the download.
2. Upload `ARMTemplateForFactory.json`.
3. Click **Download Excel**.

The workbook has a summary, a migration tracker, and one sheet each for pipelines, datasets, linked services, integration runtimes, triggers, data flows and global parameters.

## ADLS Gen2

1. Sign in, and optionally enter the source tenant name and who prepared the inventory.
2. Choose subscriptions. You can limit the scan by account name, resource group or ADLS Gen2 accounts only.
3. Choose whether to extract role assignments (on by default) and scan folders and blobs (off by default, and slow on large accounts).
4. Click **Discover storage**.
5. Review the results, then click **Prepare Excel workbook** and **Download Excel**, or **Download JSON**.

Filters in the review step only change what you see. Exports always contain the full scan.

The workbook contains:

- Summary and migration tracker
- Migration readiness: risks rated High, Medium or Low, each with a recommended action
- Storage accounts, blob containers, file shares, tables and queues
- Lifecycle management policies, private endpoints, network rules and data protection settings
- Role assignments and the folder and blob structure, if you chose to scan them

The exports list resource names, role assignments and network rules, so share them only with people who should see that information.

## Troubleshooting

| Problem | What to do |
|---|---|
| "Azure SDK packages are missing" | Activate `.venv` and run the `pip install` command above |
| No subscriptions after sign-in | Check the tenant, and that your account has `Reader` on a subscription |
| A data factory is not listed | Check that you have `Reader` on it, then click **Refresh list** |
| Role assignments show IDs instead of names | Your account lacks the Microsoft Graph permission; the IDs are still correct |
| "ACCESS DENIED" in the file structure | Get `Storage Blob Data Reader`, and check that the storage firewall allows your computer |
| "LIMIT REACHED" in the file structure | Increase **Max blobs per container** and scan again |
| Used capacity is blank or "n/a" | Azure Monitor returned no data for that account |
| Estimated Size is blank for containers | Azure may not report size per container |

## Files

| File | Purpose |
|---|---|
| `app.py` | The app described here |
| `.streamlit/config.toml` | Accent colour |

The other Python scripts in this folder are separate tools and are not needed to run `app.py`.
