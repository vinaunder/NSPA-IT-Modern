# Pipeline — build and publish to the App Catalog

Examples to build `nspa-intranet.sppkg` and publish it to the SharePoint Server 2019 / SE App Catalog. Adapt the names (pools, runners, environments, URLs) to your infrastructure.

| File | What it is |
|---|---|
| `github-actions.yml` | GitHub Actions workflow. Copy it to `.github/workflows/` to enable it. |
| `azure-pipelines.yml` | Azure DevOps Server / Azure DevOps pipeline (multi-stage YAML). |
| `Deploy-NspaPackage.ps1` | Publishes the package to all sites (and registers the customizers on site collections with `scripts/Register-NspaCustomizers.ps1`). Used by both pipelines; can be run by hand. |

## Flow

```
push / PR to main ──► Build: Node 8.17 → npm ci → gulp bundle --ship → gulp package-solution --ship → artifact (.sppkg)
release (manual)  ──► Build ──► commit package-solution.json + tag v<version> ──► Deploy (approval)
                      → Add-PnPApp -Publish -SkipFeatureDeployment -Overwrite → Register-NspaCustomizers on SITE_URLS
```

**Release (Azure DevOps):** *Pipelines → NSPA pipeline → Run pipeline*, branch **main**, check **Release** → Run. The build number of the run is the released version.

## Requirements

- **Build agent**: Node **8.17.0** (installed by the pipeline), Windows recommended (same as the dev machines, so `node-sass` and the lockfile behave the same).
- **Deploy agent**: a **self-hosted Windows** agent/runner that can reach the farm (SharePoint is on-premises, cloud runners cannot reach it), with Windows PowerShell 5.1 and access to the PowerShell Gallery (or `SharePointPnPPowerShell2019` pre-installed).
- **Account** (`SP_USERNAME` / `SP_PASSWORD`, stored as secrets): Full Control on the App Catalog site; to register the customizers, also *Site Collection Administrator* on each site collection in `SITE_URLS`. Alternatively run the agent service as that account and call the script with `-CurrentCredentials`.
- **App Catalog**: created in Central Administration (*Apps → Manage App Catalog*) for the web application.

## Settings

| Name | Type | Example |
|---|---|---|
| `SP_USERNAME` | secret | `NSPA\svc-spfx-deploy` |
| `SP_PASSWORD` | secret | — |
| `APP_CATALOG_URL` | variable | `https://intranet.nspa.local/sites/apps` |
| `SITE_URLS` | variable (optional) | Site collections: `https://intranet.nspa.local,https://intranet.nspa.local/sites/procurement` |

GitHub: repository or environment **secrets** and **variables**; create the environments `dev` / `production` with required reviewers. Azure DevOps: variable group `nspa-sharepoint` and environment `nspa-production` with approvals.

## Versioning

`gulp bundle --ship` increments the 4th number of `solution.version` in `config/package-solution.json` (see the gulpfile), so the version inside the `.sppkg` is always **the committed version + 1**.

- **Push / PR builds** bump the version only on the agent: nothing is committed or published.
- **Release runs** (Azure DevOps: *Release* checked; only from `main`) read the new version after `gulp bundle --ship` (it becomes the run's build number), then commit `config/package-solution.json` to `main` as `Release x.y.z.w [skip ci]`, create the tag `vx.y.z.w`, push both and only then publish that package. The next release starts from the committed version, so every published package has a new, higher version (sites only offer the upgrade for a higher version).
- `[skip ci]` and the absence of a tag trigger keep the release commit and tag from starting the pipeline again.
- If `main` moved during the run, the release commit is rebased on it before the push; the run fails if `package-solution.json` was changed in between (re-run the release).
- **Permissions** for the push: Azure Repos → the *&lt;project&gt; Build Service* identity needs *Contribute*, *Create tag* and, when `main` has branch policies, *Bypass policies when pushing*. GitHub repository → the GitHub service connection of the pipeline needs write access to the repository.
- Runtime parameters and `stageDependencies` need Azure DevOps Server 2020 or later (or Azure DevOps Services).
- The NSPA Theme customizer re-applies the theme once for every new version.
- Releasing by hand (without the pipeline): run `gulp bundle --ship`, commit `package-solution.json`, then `gulp package-solution --ship`.

## Running the deploy by hand

```powershell
gulp bundle --ship
gulp package-solution --ship
.\Pipeline\Deploy-NspaPackage.ps1 -AppCatalogUrl https://intranet.nspa.local/sites/apps -CurrentCredentials `
  -SiteUrls https://intranet.nspa.local
```

Without `-SiteUrls` the package is only published; each site owner upgrades it in *Site contents*.
