# Easyform for Power BI Report Server (SharePoint On-Premises)

A reusable **Power BI Report Server (September 2025 / Visual API `v5.10.0`)** custom visual + **Node.js/TypeScript HTTPS API** that lets users submit and edit **SharePoint On-Premises List** responses inline inside Power BI, driven by **Power BI Row-Level Security (RLS)**.

Because the visual renders native React form controls and submits via `fetch()` (no nested `<iframe>` or HTML `<form>` submit), it completely bypasses Power BI's `allow-forms` sandbox block and SharePoint's `X-Frame-Options: SAMEORIGIN` header.

---

## Project Structure

- `packages/shared` — Shared TypeScript types, SharePoint List URL parser, and schema validation.
- `packages/api` — Express HTTP/HTTPS middleware with:
  - **Mock SharePoint adapter** (`SP_MODE=mock`) for instant local testing.
  - **SharePoint On-Premises REST adapter** (`SP_MODE=onprem`) supporting `X-RequestDigest`, `ContentTypes/FieldLinks` column ordering, NTLM/Basic/Header auth, Create (`POST`) and Update (`MERGE`).
- `packages/visual` — Power BI Custom Visual (`pbiviz`, API `v5.10.0`) packaged to `packages/visual/dist/*.pbiviz`.

---

## Quick Start (Local Testing)

```bash
# 1. Install all workspace & visual dependencies
npm run install:all

# 2. Build shared + API and run all unit/integration tests
npm run build:shared
npm run build:api
npm test

# 3. Package the PBIRS custom visual (.pbiviz)
npm run package:visual
# Output: packages/visual/dist/easyFormPBIRS*.pbiviz

# 4. Run the API locally in Mock SharePoint mode
cp packages/api/.env.example packages/api/.env
npm run dev:api
```

### Simulating SharePoint List Column Changes in Mock Mode
With `SP_MODE=mock`, you can edit the form fields dynamically via `PUT /api/mock/schema` and see the visual re-render immediately, or inspect submitted rows at `GET /api/mock/items?listUrl=...`.

---

## Using in Power BI Desktop (Optimized for Report Server, Sept 2025)

1. Open **Power BI Desktop (September 2025)**.
2. In the **Visualizations** pane, click `...` → **Import a visual from a file** → select `packages/visual/dist/easyFormPBIRS.0.1.0.0.pbiviz`.
3. Add the visual to your report canvas and bind your RLS-filtered fields:
   - **SharePoint List URL (RLS):** Column containing the SharePoint List URL (e.g., `https://sp.corp.local/sites/finance/Lists/BudgetFeedback`).
   - **Record Key (RLS):** Unique row key filtered by RLS (e.g., `RecordID`, `DepartmentKey`).
   - **Current User (DAX):** A DAX measure returning `USERPRINCIPALNAME()` (or `USERNAME()`).
   - **Context Fields (optional):** Any extra read-only RLS fields to display in the header banner.
4. In the **Format Visual → Easyform API & SharePoint** pane:
   - Set **API Base URL (HTTPS)** (e.g., `https://easyform-api.corp.local:8443`).
   - Optionally set **Fallback SharePoint List URL**, **SharePoint Record Key Column** (default `RecordKey`), and **Submit Mode** (`Auto`, `Create New Only`, or `Update Existing Only`).

---

## Connecting to Real SharePoint On-Premises

1. In your SharePoint List, add the columns you want users to fill out (Text, Multiline, Number, Currency, Choice, Multi-Choice, Date/DateTime, Yes/No, Hyperlink). Order them in **List Settings → Column ordering**.
2. Add two tracking columns to the SharePoint List (single line of text):
   - `RecordKey` (matches your Power BI RLS Record Key for Create/Update matching)
   - `SubmittedBy` (stores the Power BI `USERPRINCIPALNAME()`)
   *(Both are automatically hidden from the user-facing form by the API.)*
3. Configure `packages/api/.env`:
   - `SP_MODE=onprem`
   - `ALLOWED_SP_HOSTS=sp.corp.local`
   - `HTTPS_KEY_PATH` & `HTTPS_CERT_PATH` (trusted internal HTTPS certificate—required by Chrome/Edge from sandboxed visuals)
   - `SP_AUTH_MODE=ntlm`, `SP_USERNAME`, `SP_PASSWORD`, `SP_DOMAIN`
4. **Production hardening:** Before deploying to PBIRS production, tighten `packages/visual/capabilities.json` → `privileges[0].parameters` from `"https://*"` to your internal API domain (e.g., `"https://easyform-api.corp.local:*"`) and re-run `npm run package:visual`.
