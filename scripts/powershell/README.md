# SharePoint Governance PowerShell Scripts

This folder contains PowerShell tooling for governing a SharePoint Online
tenant. The current scripts are:

| Script | Purpose |
| --- | --- |
| `Export-SharePointGovernanceInventory.ps1` | Exports a tenant-wide inventory of sites, libraries, and item-level metadata for governance review. (Companion script.) |
| `Update-SharePointMetadataFromRecommendations.ps1` | Applies approved metadata updates produced by the `sharepoint-metadata-analyzer` skill, with dry-run, batching, change logging, and rollback. |

The rest of this document covers
`Update-SharePointMetadataFromRecommendations.ps1`.

---

## Prerequisites

- PowerShell 7.2+ (Windows, macOS, or Linux).
- Modules:
  - `PnP.PowerShell` 2.2 or newer:
    `Install-Module PnP.PowerShell -Scope CurrentUser`
  - `Microsoft.Graph.Authentication` (optional, used for supplementary
    lookups): `Install-Module Microsoft.Graph.Authentication -Scope CurrentUser`
- A Microsoft Entra app registration with **app-only certificate**
  authentication.
- A recommendations CSV produced by the `sharepoint-metadata-analyzer` skill.

### App registration permissions

Configure the following **application** permissions and grant admin consent.
Use the minimum your environment allows.

| API | Permission | Why |
| --- | --- | --- |
| SharePoint | `Sites.FullControl.All` (or `Sites.Manage.All` for scoped) | Required by PnP to update list item fields across sites. |
| Microsoft Graph | `Sites.Read.All` | Drive / site lookups. |
| Microsoft Graph | `Files.Read.All` | Resolving items by drive ID where needed. |

Upload the public key of your authentication certificate to the app
registration. Keep the private key (PFX or LocalMachine\My store) on the
host running the script.

> Tip: prefer the certificate thumbprint flow on Windows hosts (the cert
> lives in the user/machine store) and the PFX flow for Linux/macOS
> automation runners.

---

## CSV schema (input)

The script reads a recommendations CSV. It is intentionally tolerant of
column-name variants; the relevant columns are:

| Column | Aliases | Required | Notes |
| --- | --- | --- | --- |
| `Approved` | `Approval`, `Status` | optional (required when `-RequireApproval` is true, the default) | Missing values are treated as "Not approved". Truthy values: `true`, `yes`, `y`, `1`, `approved`. |
| `SiteUrl` |  | yes | Absolute URL to the site. |
| `ItemUrl` | `FileUrl`, `FolderUrl`, `Url`, `ServerRelativeUrl` | recommended | Used when `ListTitle` + `ItemId` are absent. |
| `ListTitle` | `Library`, `List`, `ListName` | recommended | Faster lookup path. |
| `ItemId` | `ListItemId`, `Id` | recommended | Numeric list item ID. |
| `FieldInternalName` | `FieldName`, `Field` | yes | Internal name of the field to set. |
| `RecommendedValue` | `NewValue`, `ProposedValue` | yes | Value to write. |
| `CurrentValue` | `OldValue`, `PreviousValue` | recommended | Used by the overwrite safeguard. |
| `Confidence` | `Score` |  | 0..1; rows below threshold are skipped unless `-IncludeLowConfidence`. |
| `Rationale` |  |  | Free text, copied through for audit. |
| `BatchId` |  |  | Carried through to the change log. |
| `RecommendationId` | `Id` |  | Carried through; useful for rollback correlation. |
| `ContentType` |  |  | Informational. |

A missing required column raises a hard error and the script exits before
contacting SharePoint.

---

## Dry run by default

The script never mutates SharePoint unless `-Apply` is supplied. You can
also pass `-DryRun` to be explicit; the two flags are mutually exclusive.
A dry run still writes a complete change log and rollback CSV (the
rollback CSV captures what the live values *would* be replaced with).

```powershell
./Update-SharePointMetadataFromRecommendations.ps1 `
  -RecommendationsCsv ./recs.csv `
  -TenantId   00000000-0000-0000-0000-000000000000 `
  -ClientId   11111111-1111-1111-1111-111111111111 `
  -CertificateThumbprint 'ABCDEF0123456789ABCDEF0123456789ABCDEF01' `
  -AdminUrl   https://contoso-admin.sharepoint.com
```

---

## Approval workflow

1. Run `sharepoint-metadata-analyzer` against the target sites to produce
   `recommendations.csv`.
2. Open the CSV in Excel / Power Query and review with stakeholders
   (data owners, compliance, records).
3. For each row that is approved, set `Approved` to `true` (or `yes`,
   `1`, `approved`). Leave the rest empty or `false`.
4. Re-run the script in **dry-run mode** to confirm the plan matches
   what reviewers expect.
5. Pilot on a small subset first — see "Pilot testing" below.
6. Once satisfied, re-run with `-Apply`.

Two safety levers complement the `Approved` column:

- `-RequireApproval:$false` — disable the approval gate entirely.
  *Strongly discouraged.* Provided only for unattended pipelines that
  use a different upstream approval system and emit a pre-filtered
  CSV.
- `-AllowedFields Field1,Field2` — whitelist of fields. When set, any
  row touching a different field is skipped (and logged).
- `-BlockedFields` — defaults to system fields (`ID`, `Created`,
  `Modified`, `Author`, `Editor`, `ContentTypeId`, `FileRef`,
  `FileLeafRef`, etc.). Extend it if you have additional locked
  fields.

---

## Batch size tuning

SharePoint Online throttles aggressively. Defaults are conservative
(`-BatchSize 50`, `-DelaySecondsBetweenBatches 2`). Rough guidance:

| Scenario | BatchSize | Delay |
| --- | --- | --- |
| Single tenant, off-hours, low activity | 100–200 | 1–2 s |
| Business hours, shared tenant | 25–50 | 2–5 s |
| Throttling already observed (HTTP 429) | 10–25 | 10–30 s |
| Multi-tenant or large libraries (>100k items) | 25 | 5 s, plus `-MaxRows` |

The script groups rows by `SiteUrl` and re-connects per site, so each
batch only contacts one site context at a time. Use `-SiteUrlFilter`
(supports `-like` wildcards, e.g. `https://contoso.sharepoint.com/sites/finance/*`)
to scope a run.

If you see `Microsoft.SharePoint.Client.ServerException` with
"Throttled", lower `-BatchSize`, raise `-DelaySecondsBetweenBatches`,
and re-run. The change log captures the failure rows so you can re-feed
just the failures back in.

---

## Per-item change log

Every run writes a timestamped CSV in `-LogDirectory` (default `./logs`):

`changelog-<mode>-<yyyyMMdd-HHmmss>.csv` columns:

`Timestamp, RecommendationId, SiteUrl, ItemUrl, ListTitle, ItemId,
Field, OldValue, NewValue, Status, Error, BatchId, Mode, ActorClientId`

`Status` is one of: `DryRun`, `Planned`, `Applied`, `Skipped`,
`SkippedByConfirm`, `Failed`. `Mode` is `dryrun`, `apply`,
`rollback-dryrun`, or `rollback-apply`.

A `summary-<mode>-<stamp>.txt` is also written with totals.

---

## Rollback

During every `-Apply` run, the script writes a `rollback-apply-<stamp>.csv`
in the log directory. This file is itself a valid input CSV: each row
carries the **pre-change value** as `RecommendedValue` and `Approved=true`.

To roll back:

```powershell
./Update-SharePointMetadataFromRecommendations.ps1 `
  -RecommendationsCsv ./logs/rollback-apply-20260523-120000.csv `
  -Rollback `
  -Apply `
  -TenantId   $tid -ClientId $cid `
  -CertificateThumbprint $thumb
```

Notes:

- Without `-Apply`, rollback also runs as a dry run.
- The `-AllowOverwrite` safeguard still applies: if a user has changed
  the field again since the apply, the rollback row will fail unless
  you re-run with `-AllowOverwrite`. This is intentional — review
  those rows manually first.
- Blocked fields are still blocked during rollback.
- Rollback for unsupported fields (lookups requiring re-resolution,
  managed-metadata, person fields stored as JSON) may need bespoke
  handling. Such rows surface as `Failed` in the change log; review
  and remediate manually.

---

## Pilot testing

Before applying broadly:

1. `-SiteUrlFilter` to a single test site.
2. `-MaxRows 25` to cap the run.
3. Dry-run first, then `-Apply -Confirm:$true` for interactive
   confirmation on each item.
4. Verify in the UI and in the change log.
5. Exercise rollback on the same pilot batch.
6. Only then widen the filter.

---

## Example commands

Dry run, scoped to a hub:

```powershell
./Update-SharePointMetadataFromRecommendations.ps1 `
  -RecommendationsCsv ./recs.csv `
  -TenantId $tid -ClientId $cid -CertificateThumbprint $thumb `
  -SiteUrlFilter 'https://contoso.sharepoint.com/sites/finance/*' `
  -MaxRows 100
```

Apply, conservative batches, only the `RecordCategory` field:

```powershell
./Update-SharePointMetadataFromRecommendations.ps1 `
  -RecommendationsCsv ./recs.csv -Apply `
  -TenantId $tid -ClientId $cid -CertificatePath ./svc.pfx `
  -CertificatePassword (Read-Host -AsSecureString) `
  -BatchSize 25 -DelaySecondsBetweenBatches 5 `
  -AllowedFields 'RecordCategory'
```

Rollback the most recent apply:

```powershell
$latest = Get-ChildItem ./logs/rollback-apply-*.csv | Sort-Object LastWriteTime -Descending | Select-Object -First 1
./Update-SharePointMetadataFromRecommendations.ps1 `
  -RecommendationsCsv $latest.FullName -Rollback -Apply `
  -TenantId $tid -ClientId $cid -CertificateThumbprint $thumb
```

---

## Exit behaviour

The script throws on missing input, missing required columns, or missing
modules. Per-row failures during execution are recorded in the change
log and the run continues; the summary file reports totals at the end.
