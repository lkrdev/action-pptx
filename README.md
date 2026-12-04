# action-pptx

A standalone Looker Action Hub (`action-pptx`), companion Python CLI (`pptx-merge`), and Looker Template Manager Extension (`extension/`) that populates native, editable Microsoft PowerPoint (`.pptx`) templates from scheduled Looker dashboards on Cloud Run (Python 3.14).

[![PR Checks](https://github.com/lkrdev/action-pptx/actions/workflows/pr.yaml/badge.svg)](https://github.com/lkrdev/action-pptx/actions/workflows/pr.yaml)
[![Release](https://img.shields.io/github/v/release/lkrdev/action-pptx)](https://github.com/lkrdev/action-pptx/releases)
[![Docs](https://img.shields.io/badge/docs-lkr.dev-0b57d0)](https://www.lkr.dev/docs/actions/action-pptx/)
[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](https://github.com/lkrdev/action-pptx/blob/main/LICENSE)

[Docs](https://www.lkr.dev/docs/actions/action-pptx/) · [Quick Start](#quick-start) · [Template Syntax](#template-syntax) · [Looker Extension](#looker-extension) · [Configuration](#configuration)

![Side-by-side comparison of simple_template.pptx with Selection Pane bindings and text tags before merge and merged_output.pptx with populated KPIs, benchmark table, and doughnut chart after merge](https://raw.githubusercontent.com/lkrdev/action-pptx/main/assets/preview-before-after.png)

## Why action-pptx

Standard PDF or PNG dashboard exports from Looker flatten slides into static images, preventing analysts and consultants from editing narrative callouts or clicking **Edit Data** on native Office charts. `action-pptx` enables you to:

- **Bind directly inside PowerPoint:** Connect native Office charts (`chart:<tile_slug>`) and dynamic tables (`table:<tile_slug>`) via PowerPoint's built-in **Selection Pane**, and populate narrative callouts or fixed-layout tables via `{{tile_slug[row].column | fmt}}` text tags.
- **Keep native Office charts editable:** Consumes Looker's `unformatted` `csv_zip` webhook payload, updates both `<c:chart>` XML caches and embedded `ppt/embeddings/*.xlsx` workbooks, and verifies 100% XML-to-XLSX cell parity via `openpyxl` so **Edit Data** in desktop PowerPoint works without repair prompts.
- **Self-service validation, preview, and batches:** Includes a Looker Template Manager Extension that validates `.pptx` bindings against live LookML Dashboard schemas (`core40SDK`), previews themed decks, and manages PowerPoint Batches in GCS.
- **Preserve immutable package history:** Writes every scheduled or *Send Now* run to a timestamped path under `output_gcs_uri` so prior runs and manually edited drafts are never overwritten.

## Quick Start

Requires Python 3.14+ and [`uv`](https://docs.astral.sh/uv/) for local CLI runs; `gcloud` for Cloud Run deployment; Node 24 to build the extension from source; and `cloudflared` for local webhook tunneling. Current status: pre-1.0 (`v0.1.0`).

### Try Locally with Sample Data

Merge the included 3-slide template with the sample Looker `csv_zip` export (no GCP project or Looker instance needed):

```bash
uv sync
uv run pptx-merge merge assets/simple_template.pptx \
  --csv-zip assets/sample_looker_export.zip \
  -o merged_output.pptx
```

Successful output:

```json
{
  "success": true,
  "output": "merged_output.pptx",
  "slides_processed": 3,
  "charts_updated": 5,
  "tables_updated": 2,
  "text_tags_replaced": 55,
  "tile_row_counts": {
    "aov_trend": 4,
    "cost_bridge": 5,
    "kpi_summary": 1,
    "mixed_metrics": 4,
    "monthly_trend": 4,
    "regional_customers": 4,
    "spend_by_category": 4,
    "top_accounts": 3,
    "top_brands": 4
  }
}
```

### Deploy to Cloud Run and Looker

[![Open in Cloud Shell](https://gstatic.com/cloudssh/images/open-btn.svg)](https://ssh.cloud.google.com/cloudshell/editor?shellonly=true&cloudshell_git_repo=https://github.com/lkrdev/action-pptx)

Run the interactive deployment wizard to enable GCP APIs, check org policies, provision Cloud Run + Secret Manager + GCS, and optionally register the Action Hub and Extension in Looker:

```bash
./deploy.sh
```

See [deploy.md](deploy.md) for exposure modes (`load-balanced` with Cloud Armor / internal ALB vs. `public`) and `--looker-only` / `--source` flags, the auto-generated [Deploy CLI Reference](deploy_cli_docs.md), or the [Terraform module](https://github.com/lkrdev/action-pptx/tree/main/terraform) for IaC provisioning.

## How It Works

```mermaid
flowchart LR
  PowerPoint["PowerPoint Template<br/>Selection Pane and text tags"] --> Ext["Looker Extension<br/>Validate and Upload"]
  Ext --> GCS[("GCS Bucket<br/>templates and output")]
  Looker["Looker Dashboard<br/>Schedule or Send Now"] -- "unformatted csv_zip" --> Hub["Cloud Run<br/>action-pptx"]
  GCS <--> Hub
  Hub --> Out["Editable .pptx<br/>charts and xlsx intact"]
```

## Template Syntax

Design templates in PowerPoint using Selection Pane names and text tags:

| Binding / Expression | Where to Place | Description | Example |
| :--- | :--- | :--- | :--- |
| `chart:<tile_slug>` | Selection Pane (Chart) | Binds a native Office chart to `<tile_slug>.csv` (col 0 = categories, cols 1..K = series) | `chart:monthly_trend` |
| `table:<tile_slug>` | Selection Pane (Table) | Clones the last row of the table as a prototype row for each CSV row | `table:top_brands` |
| `{{tile_slug.column}}` | Any text box or cell | Injects row `0` of `column` from `<tile_slug>.csv` | `{{kpi_summary.Total Spend}}` |
| `{{tile_slug[row].column \| fmt}}` | Any text box or cell | Zero-indexed row lookup with deterministic format mask (`#,##0`, `0.0`, `0.00`, `$#,##0`, `$#,##0.00`, `0%`, `0.0%`, `0.00%`, `yyyy-mm-dd`) | `{{mixed_metrics[0].Delta \| 0.0%}}` |
| `{{.column \| fmt}}` | Prototype row of `table:<tile_slug>` | Formats current row's column inside a dynamic N-row table | `{{.Net Revenue \| $#,##0}}` |
| `{{_plan.title}}` | Any text box or cell | Scheduled plan title | `Q3 Executive Business Review` |
| `{{_plan.run_at \| yyyy-mm-dd}}` | Any text box or cell | UTC timestamp when the schedule ran | `2026-11-13` |
| `{{_plan.url}}` | Any text box or cell | Source Looker dashboard URL | `https://instance.looker.com/dashboards/1` |

### Dynamic Themes

`pptx-merge` and the Extension can recolor template backgrounds, cards, tables, and chart series using built-in brand presets (`Embed_Demo`, `Levis`, `Calvin_Klein`, `Columbia`, `Allegra_K` in `_Dark` and `_Light` variants) or live Looker Theme + ColorCollection palettes via `--theme`:

```bash
uv run pptx-merge merge assets/embed_demo_template.pptx \
  --csv-zip assets/embed_demo_export.zip \
  -o embed_demo_dark.pptx \
  --theme Levis_Dark
```

![Side-by-side comparison of embed_demo_merged_dark.pptx and embed_demo_merged_light.pptx showing dark and light brand theme recoloring](https://raw.githubusercontent.com/lkrdev/action-pptx/main/assets/preview-themes.png)

### Sample Templates and LookML

- **Executive Business Review Template (3 slides):** [`assets/simple_template.pptx`](assets/simple_template.pptx)
- **Looker Embed Demo (`embed_demo::brand_overview`) Template:** [`assets/embed_demo_template.pptx`](assets/embed_demo_template.pptx)
- **Example LookML Project (`action-pptx`):** [`assets/lookml/`](assets/lookml/) queries `bigquery-public-data.thelook_ecommerce.inventory_items` over the `looker-private-demo` connection and provides the 9-tile `executive_business_review` dashboard matching `assets/simple_template.pptx`. Push and deploy it with [`lkr`](https://github.com/lkrdev/cli) (`uvx lkr-dev-cli`):

```bash
lkr tools lookml push assets/lookml --project-id=action-pptx --deploy
```

### Authoring Templates with Agent Skills

Install the PowerPoint templating skills into Gemini CLI, Claude Code, Cursor, Antigravity, or Copilot with [`npx skills`](https://www.npmjs.com/package/skills):

```bash
npx skills add lkrdev/action-pptx
npx skills add lkrdev/action-pptx --skill looker-action-pptx-templates
```

- **[`looker-action-pptx-templates`](skills/looker-action-pptx-templates/SKILL.md)** *(Master Skill)* — Creates `.pptx` templates from slide masters + LookML or surgically retrofits existing static decks with `chart:<tile_slug>`, `table:<tile_slug>`, and `{{tile_slug[row].Column | fmt}}` bindings plus a validated `dashboard_tiles.json` spec.
- **[`pptx-merge`](skills/pptx-merge/SKILL.md)** — Reference for `pptx-merge` binding syntax, format masks, and `inspect` / `validate` / `merge` CLI usage.

> [!NOTE]
> The skills in `lkrdev/action-pptx` assume your LookML models, views, and explores already exist (and default to **not** generating LookML dashboards unless requested). For LookML authoring or dashboard creation, install [`lkrdev/lookml_skills`](https://github.com/lkrdev/lookml_skills), [`looker-open-source/looker-skills`](https://github.com/looker-open-source/looker-skills), or [`lkrdev/cli`](https://github.com/lkrdev/cli).

## Looker Extension

Add [`manifest.lkml`](manifest.lkml) to any LookML project (updating `external_api_urls` with your deployed Cloud Run or Load Balancer URL), deploy to production, and open **Applications → PowerPoint Template Manager (action-pptx)**.

1. As a Looker Admin, open `/config` once:
   - Click **Auto-Discover from Action Hub** to pre-fill the service URL and `templates_gcs_uri` from the registered `action-pptx` integration.
   - Store the Action Hub secret in the hidden `action_hub_secret` scoped user attribute (used by `extensionSDK.serverProxy`), or enable **Google OAuth Mode** for strict RFC1918 Private IP Looker instances.
2. Switch between the three views in the header bar:
   - **Builder (`/`)** — Validate `.pptx` bindings against live Looker dashboards, link templates to dashboards, preview embedded dashboards and themed decks, and upload templates to GCS.
   - **Viewer (`/viewer`)** — Browse, search (`?q=<subpath>`), preview, download, and delete templates or rendered `.pptx` outputs.
   - **Batches (`/scheduler`)** — Manage **PowerPoint Batches** (1 dashboard + 1 validated template + 1 schedule or LookML datagroup → *N* Looker `ScheduledPlan` filter deliveries writing to `{output_folder}/{delivery_slug}_<timestamp>.pptx`, backed by Looker Artifacts and reconciled via `search_scheduled_plans`). Looker Admins with `see_schedules` can manage another user's batches with `?user_id=<looker_user_id>`.

<details>
<summary>Full manifest.lkml</summary>

```lookml
application: action_pptx_template_manager {
  label: "PowerPoint Template Manager (action-pptx)"
  url: "https://cdn.lkr.dev/apps/action-pptx/latest/bundle.js"
  mount_points: {
    standalone: yes
  }
  entitlements: {
    core_api_methods: [
      "me",
      "all_dashboards",
      "search_dashboards",
      "dashboard",
      "lookml_model_explore",
      "merge_query",
      "run_query",
      "run_inline_query",
      "all_integration_hubs",
      "all_integrations",
      "all_user_attributes",
      "create_user_attribute",
      "delete_user_attribute",
      "all_themes",
      "all_color_collections",
      "all_datagroups",
      "search_scheduled_plans",
      "create_scheduled_plan",
      "update_scheduled_plan",
      "delete_scheduled_plan",
      "scheduled_plan_run_once_by_id",
      "artifact",
      "search_artifacts",
      "update_artifacts",
      "delete_artifact"
    ]
    global_user_attributes: ["brand"]
    external_api_urls: [
      # Replace with your deployed Cloud Run URL:
      "https://*.a.run.app"
    ]
    # only required for OAuth2 use in the Action and Extension
    oauth2_urls: [
      "https://accounts.google.com/o/oauth2/v2/auth",
      "https://oauth2.googleapis.com/token"
    ]
    local_storage: yes
    new_window: yes
    use_downloads: yes
    use_embeds: yes
    use_form_submit: yes
  }
}
```

</details>

To build the extension bundle locally (`extension/dist/bundle.js`):

```bash
cd extension
npm ci
npm run typecheck
npm run build
```

## Configuration

`action-pptx` supports **Service Account**, **Google OAuth + GCS Passthrough**, and **Hybrid OAuth** authentication from the same container via environment variables:

| Environment Variable | Default | Description |
| :--- | :--- | :--- |
| `ACTION_HUB_SECRET` | *(Required)* | Shared secret verifying Looker Action Hub webhooks (raw secret or `<nonce>/<hmac-sha512>`) and Extension `serverProxy` calls. |
| `PUBLIC_BASE_URL` | `http://localhost:8080` | Public HTTPS origin of your service (e.g. `https://action-pptx-xyz.a.run.app`). |
| `ACTION_HUB_LABEL` | `Looker PowerPoint Action Hub` | Group heading shown in **Looker → Admin → Actions**. |
| `ACTION_LABEL` | `PowerPoint Template Merge (action-pptx)` | Action destination name shown in Looker's Schedule/Send modal and Admin Actions list. |
| `REQUIRED_USER_ATTRIBUTE` | `""` *(disabled)* | Looker User Attribute name (e.g. `can_use_action_pptx`) bound to a required, sensitive Action Hub parameter to gate who can see and execute the action. |
| `RESTRICT_BY_USER_ATTRIBUTE` | `false` | Shorthand boolean; when `true` and `REQUIRED_USER_ATTRIBUTE` is unset, defaults to `can_use_action_pptx`. |
| `ALLOWED_GCS_BUCKETS` | `""` *(any bucket)* | Comma-separated allowlist of permitted GCS bucket names. |
| `DISABLE_REPORT_VIEWER` | `false` | Set `true` to disable `/outputs/list`, `/outputs/download`, `/templates/list`, `/templates/download`, and `/templates/delete` (`403`). |
| `GOOGLE_OAUTH_CLIENT_ID` | `""` *(disabled)* | Google Web OAuth 2.0 Client ID; setting this enables **Google OAuth** mode across the Action and Extension. |
| `GOOGLE_OAUTH_CLIENT_SECRET` | `""` | Google Web OAuth 2.0 Client Secret used to exchange authorization codes for offline `refresh_token`s. |
| `OAUTH_GCS_PASSTHROUGH` | `false` | `true` reads/writes GCS as the signed-in Google user (`devstorage.read_write`); `false` uses the Cloud Run Service Account. |
| `ALLOWED_OAUTH_DOMAINS` | `""` *(any verified email)* | Optional comma-separated Google Workspace domain allowlist when OAuth is enabled. |
| `ENCRYPT_PAYLOAD` | `false` | Set `true` to encrypt OAuth token state returned to Looker. |
| `CIPHER_MASTER` | `ACTION_HUB_SECRET` | Symmetric key used when `ENCRYPT_PAYLOAD=true` (falls back to `ACTION_HUB_SECRET`). |

<details>
<summary>Authentication modes (Service Account, OAuth Passthrough, Hybrid)</summary>

**Mode 1: Service Account Only (Default — No User OAuth)** — Cloud Run accesses GCS via its attached Service Account (`roles/storage.objectAdmin`), and Looker authenticates via `ACTION_HUB_SECRET`.

```ini
ACTION_HUB_SECRET=your-64-char-hex-secret
PUBLIC_BASE_URL=https://action-pptx-xyz-uc.a.run.app
ACTION_HUB_LABEL=Looker PowerPoint Action Hub
ACTION_LABEL=PowerPoint Slides
ALLOWED_GCS_BUCKETS=my-project-action-pptx
```

**Mode 2: Google OAuth + Per-User GCS Passthrough** — Users sign in once with Google (storing an offline refresh token for scheduled deliveries), and GCS operations run under each user's own Google IAM permissions.

```ini
ACTION_HUB_SECRET=your-64-char-hex-secret
PUBLIC_BASE_URL=https://action-pptx-xyz-uc.a.run.app
ACTION_HUB_LABEL=Looker PowerPoint Action Hub
ACTION_LABEL=PowerPoint Slides
ALLOWED_GCS_BUCKETS=my-project-action-pptx
GOOGLE_OAUTH_CLIENT_ID=1234567890-abc.apps.googleusercontent.com
GOOGLE_OAUTH_CLIENT_SECRET=GOCSPX-your-oauth-client-secret
OAUTH_GCS_PASSTHROUGH=true
ALLOWED_OAUTH_DOMAINS=yourcompany.com
ENCRYPT_PAYLOAD=true
```

**Mode 3: Hybrid (Google OAuth Sign-In + Service Account GCS)** — Users sign in with `openid email` only (useful on private-IP Looker instances without `serverProxy`), while Cloud Run accesses GCS via its central Service Account.

```ini
ACTION_HUB_SECRET=your-64-char-hex-secret
PUBLIC_BASE_URL=https://action-pptx-xyz-uc.a.run.app
ACTION_LABEL=PowerPoint Slides
ALLOWED_GCS_BUCKETS=my-project-action-pptx
GOOGLE_OAUTH_CLIENT_ID=1234567890-abc.apps.googleusercontent.com
GOOGLE_OAUTH_CLIENT_SECRET=GOCSPX-your-oauth-client-secret
OAUTH_GCS_PASSTHROUGH=false
ALLOWED_OAUTH_DOMAINS=yourcompany.com
ENCRYPT_PAYLOAD=true
```

</details>

<details>
<summary>Restricting action access with a Looker User Attribute</summary>

Looker has no built-in per-user/per-group toggle under **Admin → Platform → Actions**. Setting `REQUIRED_USER_ATTRIBUTE=can_use_action_pptx` (or `RESTRICT_BY_USER_ATTRIBUTE=true`) adds a required, sensitive parameter bound to that Looker User Attribute and enforces it on `/actions/pptx/form` and `/actions/pptx/execute`.

Configure the matching attribute in **Looker → Admin → Users → User Attributes**:

1. **Name:** `can_use_action_pptx` (matching `REQUIRED_USER_ATTRIBUTE`), **Data Type:** `String (advanced)`.
2. **Default Value:** Leave **unset (`null`)** — never enter an empty string `""`, which Looker treats as populated.
3. **User Access:** Set to **None** or **View** so unauthorized users cannot populate it.
4. **Hide Values:** Keep set to **No** (the Action Hub `sensitive: true` parameter masks the value in the Admin UI without encrypting webhook payloads).
5. Assign a non-null value (e.g. `yes`) on **Group Values** or **User Values** for authorized users.

> [!IMPORTANT]
> Setting **Default Value** to `""` or **Hide Values** to **Yes** will either expose the action to all users or send Looker ciphertext that fails validation on scheduled deliveries.

</details>

## Local Development

Install Python 3.14 dependencies, pre-commit hooks, and run lint, typecheck (`ty`), and `pytest`:

```bash
uv sync
uv run pre-commit install
make test
```

Start the hot-reloading FastAPI server (defaults to port `9119`, reading `.env`):

```bash
make server
```

In a second terminal, expose the local server to Looker with a Cloudflare Quick Tunnel:

```bash
make tunnel
```

Standalone CLI subcommands (`inspect`, `validate`, `merge`):

```bash
uv run pptx-merge inspect assets/simple_template.pptx
uv run pptx-merge validate assets/simple_template.pptx --csv-zip assets/sample_looker_export.zip
uv run pptx-merge merge assets/simple_template.pptx --csv-zip assets/sample_looker_export.zip -o merged_output.pptx
```

Other helpers in [Makefile](https://github.com/lkrdev/action-pptx/blob/main/Makefile): `make demo-pptx` regenerates the sample `.pptx` and `.zip` fixtures in `assets/`, and `make setup-gcs` provisions a local dev GCS bucket and `.env`.

## Documentation and Contributing

- [lkr.dev Documentation](https://www.lkr.dev/docs/actions/action-pptx/)
- [Deployment Guide](deploy.md) and [Deploy CLI Reference](deploy_cli_docs.md)
- [Customer Overview](https://github.com/lkrdev/action-pptx/blob/main/docs/customer_overview.md) and [Technical Design Doc](https://github.com/lkrdev/action-pptx/blob/main/docs/designs/action-pptx.md)

Pull requests should pass `make test`, `cd extension && npm run typecheck && npm run build`, and keep `uv.lock` pinned to public PyPI (`https://pypi.org/simple`). Report bugs or request features in [GitHub Issues](https://github.com/lkrdev/action-pptx/issues).

## License

Licensed under the [MIT License](https://github.com/lkrdev/action-pptx/blob/main/LICENSE).
