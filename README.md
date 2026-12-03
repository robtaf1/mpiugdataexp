<p align="center"><img src="assets/mpiug-logo.png" alt="MPIUG logo" width="120"></p>

# MPIUG - Data Explorer

🇬🇧 English | [🇮🇹 Italiano](README.it.md)

A read-only Windows desktop application that analyzes Microsoft Purview
Content/Data Explorer metadata and exports reports without the single-page limit
of the portal GUI. It uses only documented Microsoft Security & Compliance
PowerShell cmdlets: no private APIs and no portal automation.
It is not an Azure Purview Data Map connector.

A community project of the **Microsoft Purview Italian User Group**.

## Screenshots

### 1. Catalogs

![MPIUG - Data Explorer: Catalogs tab](docs/images/catalogs-v2.png)

After sign-in the tab lists the tenant's Sensitive Information Types, sensitivity
labels, retention labels and retention policies. Filter by **Type**, search live
by name or description, tick one or more items and send them to analysis or to
the summary.

### 2. Analysis / export

![MPIUG - Data Explorer: Analysis / export tab](docs/images/analysis-export-v2.png)

Choose the tag, workload (SharePoint, OneDrive, Exchange Online, Teams or All),
optional site/UPN and confidence, then export every page of Content Explorer
results to a local folder, with progress, pause between pages and resume.

### 3. Report

![MPIUG - Data Explorer: Report tab](docs/images/report-v2.png)

Shows the report generated from the export: totals per workload, locations and
files, with CSV and HTML output that can be regenerated offline.

### 4. Summary Information Protection

![MPIUG - Data Explorer: Summary Information Protection tab](docs/images/summary-information-protection-v2.png)

For the checked SITs, shows per-workload item counts and the sensitivity labels
found on a sample of the records, and saves the result as CSV/HTML.

## Quick start

Windows PowerShell 5.1, an interactive desktop and the ExchangeOnlineManagement
module 3.9.0 or later. PowerShell 7 on Windows requires a module version
compatible with the runtime. If the module is missing, install it explicitly:

```powershell
Install-Module ExchangeOnlineManagement -Scope CurrentUser -Repository PSGallery
```

Open a dedicated process, with no other Exchange sessions:

```powershell
powershell.exe -STA -NoProfile -File ".\MPIUG-DataExplorer.ps1"
```

The script is **not digitally signed**, so on systems with a restrictive
ExecutionPolicy it may be blocked. If your organization allows it, either unblock
the downloaded files and allow local scripts for the current user only:

```powershell
Get-ChildItem .\*.ps1 | Unblock-File
Set-ExecutionPolicy -Scope CurrentUser -ExecutionPolicy RemoteSigned
```

or bypass the policy for a single process only, without changing any setting:

```powershell
powershell.exe -STA -NoProfile -ExecutionPolicy Bypass -File ".\MPIUG-DataExplorer.ps1"
```

Review the code before running it. If a Group Policy enforces the ExecutionPolicy,
these options may have no effect: use corporate signing/approval instead.

The script itself does not change the ExecutionPolicy, does not require local
administrator rights, does not install dependencies automatically and does not
store passwords or tokens. Use corporate signing/approval if script execution is
restricted. Authentication is interactive Microsoft sign-in with MFA/Conditional
Access: never type passwords into the tool. `Disable WAM (login issues only)` is
an explicit option for sign-in problems.
This version supports Microsoft 365 **Commercial** with direct access to the
account's own tenant; guest/GDAP and sovereign clouds are not supported.

## Permissions and licenses

- An account with access to Purview features and the **Content Explorer List
  Viewer** role (data classification list viewer) for lists and locations.
- Item names may also require **Content Explorer Content Viewer**, according to
  Microsoft. Do not assign it unless necessary and approved: it grants broader
  privileges even though this tool does not download content.
- RBAC read permissions for SITs, sensitivity labels, retention labels and
  retention policies. Inaccessible sections are marked `Failed`, not empty.
- Appropriate Microsoft 365/Purview licenses, with classification/indexing
  already configured. The tool does not verify licenses and does not enable features.
- Administrative units and any other RBAC limits remain enforced.

The tenant ID is derived automatically from the authentication result (it is no
longer entered manually) and shown in the status bar and the summary header.
Resume also verifies tenant and session.

## Usage

1. Enter the UPN, then choose **Sign in / MFA**. After a successful sign-in the
   **Catalogs** tab automatically loads the tenant's **Sensitive Information
   Types**, **sensitivity labels**, **retention labels** and **retention
   policies** (the latter are informational: Content Explorer cannot query them).
2. Type in the **Search** box (next to the **Type** filter) to live-filter by
   name, display name or description across the shown types; use **Type** to show
   only one kind. Tick the checkbox of one or more items (clicking anywhere on a
   row toggles it), or use **Check all shown** / **Uncheck all**. The counter shows
   how many items are checked and how many are shown. Buttons are enabled only
   when applicable. **Reload SITs**
   re-reads the catalog; **Export catalogs** saves original configurations, table
   and statuses. The Catalogs and Summary grids fill the tab and resize with the
   window, with scrollbars and auto-sized rows.
3. **Use checked items for analysis** copies the checked SITs, sensitivity labels
   and retention labels to tab 2 (**Run summary for checked SITs** uses only the
   checked SITs): each tag is
   exported in sequence, with its own export folder (the report shown at the end
   is the last one; **Stop** skips the remaining tags). Alternatively select a tag
   manually; name and type can be entered by hand, including for a
   `TrainableClassifier` known from the portal. Choose the workload (`SPO`, `ODB`,
   `EXO`, `Teams`, or `All`), an optional site or UPN and the SIT confidence.
4. Choose a protected local folder and **New analysis / export**. A unique
   subfolder is created: no previous export is overwritten.
5. Review the summary, repositories and the filterable offline HTML report; use
   the CSVs for Excel/Power BI. The JSON also keeps non-normalized fields.
   Workloads are spelled in full in CSV/HTML (SharePoint, OneDrive, Exchange
   Online, Teams).
6. `Max pages per run` limits **a single run**, not the total that can be exported.
   When reached, the status becomes `Paused`. **Resume from export folder**
   continues with the original query and last cursor, without restarting from the
   first page. The current GUI filters do not change the saved query.
7. **Run summary for checked SITs** fills tab 4 (see below).
8. **Stop between pages** keeps the confirmed pages and generates the partial
   report (`Cancelled`). The current remote call must finish; other GUI
   operations stay disabled while the worker is running.
9. **Disconnect**, or close the GUI: only the session owned by the tool is closed.
   If an operation is running, closing requires a stop; close again when it ends.

Microsoft recommends exporting one SIT/label at a time and reusing the export for
other tags/workloads: hundreds of parallel exports are not launched.
Reports can be loaded into Power BI as a folder of CSVs. Do not add up records of
different tags expecting the number of unique documents.

## Summary Information Protection

Tab **4. Summary Information Protection** is filled only for the SITs you check,
to avoid very long runtimes on the whole catalog. The header shows `Mail` (the UPN
used to sign in) and `Tenant`; the table has the columns **Sit Name**, **Sit
Detail** and **Labels Detail**, one row per checked SIT, with wrapped multi-line
cells (one line per workload and per label). Labels are shown by display name
(resolved from the label catalog; the id is shown only if it cannot be resolved).
For example:

| Sit Name | Sit Detail | Labels Detail |
|---|---|---|
| All Full Names | 100 files - 10% SharePoint, 90% OneDrive, 0% Exchange Online, 0% Teams | 10 labels - 70% Confidential, 30% none |

- **Sit Detail**: total items and percentage per workload, from the `TotalCount`
  declared by Purview for each workload.
- **Labels Detail**: percentage of items per sensitivity label, with `none` for
  items without a label. Label percentages are computed on the records actually
  read (at most 3 pages of 1000 per SIT) and may differ from the full population.
- Per-SIT/workload errors do not stop the summary: the status becomes `Partial`
  and the error is kept in the exported files. **Stop between pages** cancels it.
- **Export summary** saves `summary-information-protection.json`, `.csv` and
  `.html` in a new folder. Like all reports, they may contain confidential data.

The summary issues one count query per SIT and workload plus label sampling per
SIT: on tenants with many SITs it can take long and may be throttled (retried).

## Output files

| File | Content |
|---|---|
| `manifest.json` | Tenant, immutable query, export start, last status/error |
| `pages\page-00000001.json`, ... | Original metadata of each record, summary and cursors |
| `items.csv` | All records read, streamed, `;` separator, UTF-8 BOM |
| `repositories.csv` | Counts per workload and actually exposed repository |
| `report.json` | Summary, coverage, query and totals declared by the service |
| `report.html` | Repository summary and full detail of the same records as `items.csv`, with separate filters, no CDN/server |
| `catalog.json`, `catalog.csv`, `catalog-status.csv` | Separate catalog export, including errors and coverage |
| `summary-information-protection.json/.csv/.html` | Exported Summary Information Protection (tab 4) |

`Complete` in the **data** means the service did not indicate further pages, not
that all of Microsoft 365 was inventoried. `Partial` appears when pages are
missing, also after errors or an interruption. The report separately shows the
last run status and the totals declared by the service at different times.

CSVs neutralize Excel formula prefixes with an apostrophe: the original text
stays in the JSON files and is displayed as text in the HTML. Normalized fields
depend on the schema returned by the tenant: missing fields are not invented.
In the Purview schema `Location` may contain the workload (`SPO`, `ODB`, `EXO`,
`Teams`, `Copilot`): it is not used as a repository name and, in CSV/HTML, is
shown in full (SharePoint, OneDrive, Exchange Online, Teams). `FileSourceUrl`
provides the origin (for example a site URL or UPN), shown as **Origin reported
by Purview** when no explicit `SiteUrl` or UPN fields are present.
**Location reported by Purview (detail not available)** indicates instead a
generic reference without site URL, UPN or `FileSourceUrl`: it is not a confirmed
site. `Not exposed` does not mean no repository or no content.
The number of groups in the repository table is not the number of records:
the sum of the `Records` column matches the detail and `items.csv`.
To refresh earlier reports use **Open / regenerate offline report**:
HTML, CSV and summary are recomputed from the original pages, without sign-in.

### Samples

Sanitized examples (fictional tenant, users and sites) are in
[`samples`](samples): [`repositories.csv`](samples/repositories.csv),
[`items.csv`](samples/items.csv) and [`report.html`](samples/report.html).

## Actual coverage and limits

- **Repositories detected by Purview**, not an administrative inventory of all
  sites, mailboxes, Teams or OneDrive. Sites without classifications are not
  included. No recursive Graph/SharePoint exploration, no permission/sharing
  search, no file scanning, no discovery of external repositories and no content
  analysis.
- A full inventory of **trainable classifiers is not implemented**: the tool
  exports matches for a known name with the documented
  `TagType TrainableClassifier` parameter. It does not claim to enumerate all
  models. SITs are those exposed by `Get-DlpSensitiveInformationType`; separate
  enumeration of every EDM schema or tenant model is not certified.
- `Aggregate` is not used: Microsoft documents it as **private preview**.
  Per-repository counts are computed on the records actually exported.
- No bypass of Purview limits, throttling or indexing. Microsoft reports possible
  delays of up to 7 days for counts and 14 for SharePoint files.
  No reclassification is started.
- Long pagination is not an atomic snapshot: data and counts may change; no
  deduplication or transactional consistency is promised.
- Default page size is 100, configurable 1-10000. Small pages can be slow; the
  service may return fewer records than the limit while still having more pages.

## Errors and recovery

Pages are confirmed only after schema/count/cursor validation and local writing.
Resume rebuilds the cursor from the confirmed pages, even if the process stopped
before the manifest was updated. Do not edit the manifest or pages manually;
avoid two instances on the same export. Multi-process locks and tamper detection
are not provided. A `.pending` file is not a confirmed page and is ignored on resume.

Only errors recognized as throttling/429/503/transient are retried, at most three
times with increasing delay. Other errors stop the export and remain explicit.
After token expiry (Microsoft indicates about one hour), disconnect, sign in
again and resume the same folder. Cursor validity depends on the service; if it
is no longer accepted, keep the partial export and start a new one: it is not
silently restarted.

After an error, **Open / regenerate offline report** builds the reports from the
valid pages without sign-in. Missing pages, unknown schema or an inconsistent
chain produce an error, not an apparently complete report.

## Report security

Reports contain file names, URLs, UPNs and configurations that may be
confidential, plus pagination cursors. They are not anonymized or encrypted by
the tool. Choose local storage with appropriate ACLs and corporate encryption;
do not save them in OneDrive, shared folders or Git repositories without
authorization. The initial path is LocalAppData to avoid synced Documents.
No application telemetry and nothing is sent to third-party services;
authentication and acquisition calls go through the Microsoft module.
Distribute reports and originals only to authorized recipients and apply
corporate retention/deletion rules.

## Local checks

They require no credentials or Microsoft 365 access:

```powershell
Invoke-Pester -Script .\MPIUG-DataExplorer.Tests.ps1
powershell.exe -STA -NoProfile -File .\MPIUG-DataExplorer.ps1 -SmokeTest
```

Pester 3.4-compatible tests: query, schema, zero results, pagination,
limit/resume, errors, stop, tenant isolation, reports and CSV/HTML protection.
The GUI test opens/closes an invisible window, verifies the worker and the
display of a synthetic offline report, then removes only the temporary files it
created. It does not sign in.
Live acquisition requires validation in your own tenant: compare a known
tag/site with Purview, then verify multi-page export, resume and permissions.

## License and legal notes

Released under the [MIT License](LICENSE), copyright (c) 2026 **Microsoft Purview
Italian User Group**, for the use of the community. The software is provided
"as is", without warranty. This is an independent community project, not
affiliated with or endorsed by Microsoft. Microsoft, Microsoft 365, Purview and
PowerShell are trademarks of their respective owners. Exported reports may
contain sensitive tenant data: the user is responsible for storing and sharing
them in compliance with corporate policies and applicable law (e.g. GDPR).

Contributions are welcome and are accepted under the same MIT license.

## Microsoft sources

- [Export-ContentExplorerData: parameters, pagination and recommendations](https://learn.microsoft.com/en-us/powershell/module/exchangepowershell/export-contentexplorerdata)
- [Interactive Security & Compliance connection](https://learn.microsoft.com/en-us/powershell/exchange/connect-to-scc-powershell)
- [Content Explorer: roles, coverage and delays](https://learn.microsoft.com/en-us/purview/data-classification-content-explorer)
- [Get-DlpSensitiveInformationType](https://learn.microsoft.com/en-us/powershell/module/exchangepowershell/get-dlpsensitiveinformationtype)
- [Get-DlpSensitiveInformationTypeRulePackage](https://learn.microsoft.com/en-us/powershell/module/exchangepowershell/get-dlpsensitiveinformationtyperulepackage)
- [Get-Label](https://learn.microsoft.com/en-us/powershell/module/exchangepowershell/get-label)
- [Get-ComplianceTag](https://learn.microsoft.com/en-us/powershell/module/exchangepowershell/get-compliancetag)
