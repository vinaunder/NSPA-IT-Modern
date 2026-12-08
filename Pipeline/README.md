# Pipeline — build and publish to the App Catalog

Examples to build `nspa-intranet.sppkg` and publish it to the SharePoint Server 2019 / SE App Catalog. Adapt the names (pools, runners, environments, URLs) to your infrastructure.

| File | What it is |
|---|---|
| `github-actions.yml` | GitHub Actions workflow. Copy it to `.github/workflows/` to enable it. |
| `azure-pipelines.yml` | Azure DevOps Server / Azure DevOps pipeline (multi-stage YAML). |
| `Deploy-NspaPackage.ps1` | Publishes the package (and installs/upgrades it on sites). Used by both pipelines; can be run by hand. |

## Flow

```
push / PR to main ──► Build: Node 8.17 → npm ci → gulp bundle --ship → gulp package-solution --ship → artifact (.sppkg)
tag v* / manual   ──► Build ──► Deploy (approval) → Add-PnPApp -Publish -Overwrite → Install/Update-PnPApp on SITE_URLS
```

## Requirements

- **Build agent**: Node **8.17.0** (installed by the pipeline), Windows recommended (same as the dev machines, so `node-sass` and the lockfile behave the same).
- **Deploy agent**: a **self-hosted Windows** agent/runner that can reach the farm (SharePoint is on-premises, cloud runners cannot reach it), with Windows PowerShell 5.1 and access to the PowerShell Gallery (or `SharePointPnPPowerShell2019` pre-installed).
- **Account** (`SP_USERNAME` / `SP_PASSWORD`, stored as secrets): Full Control on the App Catalog site; to install/upgrade on sites, also *Manage Web* (site owner) on each site in `SITE_URLS`. Alternatively run the agent service as that account and call the script with `-CurrentCredentials`.
- **App Catalog**: created in Central Administration (*Apps → Manage App Catalog*) for the web application.

## Settings

| Name | Type | Example |
|---|---|---|
| `SP_USERNAME` | secret | `NSPA\svc-spfx-deploy` |
| `SP_PASSWORD` | secret | — |
| `APP_CATALOG_URL` | variable | `https://intranet.nspa.local/sites/apps` |
| `SITE_URLS` | variable (optional) | `https://intranet.nspa.local,https://intranet.nspa.local/sites/procurement` |

GitHub: repository or environment **secrets** and **variables**; create the environments `dev` / `production` with required reviewers. Azure DevOps: variable group `nspa-sharepoint` and environment `nspa-production` with approvals.

## Versioning

`gulp bundle --ship` increments the 4th number of `solution.version` in `config/package-solution.json` (see the gulpfile). In a pipeline that happens on the agent's copy, so the published version is **the committed version + 1**.

- Commit the version of each release (run `gulp bundle --ship` locally and commit `package-solution.json`, or bump it in the release PR). Otherwise two builds of different code publish the same version, and sites will not offer the upgrade.
- The NSPA Theme customizer re-applies the theme once for every new version.

## Running the deploy by hand

```powershell
gulp bundle --ship
gulp package-solution --ship
.\Pipeline\Deploy-NspaPackage.ps1 -AppCatalogUrl https://intranet.nspa.local/sites/apps -CurrentCredentials `
  -SiteUrls https://intranet.nspa.local
```

Without `-SiteUrls` the package is only published; each site owner upgrades it in *Site contents*.
