# The Iberian Precision Machining & Metalworking Services Sector Dashboard

Public read-only dashboard built with Next.js, Supabase Postgres, and a manual Excel import workflow.

## Scope

This project is a standalone single-sector app:

- Sector: `The Iberian Precision Machining & Metalworking Services Sector`
- Sector code: `005`
- Project slug: `iberian-precision-machining-metalworking-services-sector`
- Pages kept as-is:
  - `Overview`
  - `Companies`
  - `Geography`
  - `Ownership Groups`

The UI is not multi-sector. The shared Supabase database is multi-sector through `sector_code`.

## Sector Description

The Iberian precision machining and metalworking services sector produces high-tolerance components through CNC machining, grinding, forming and finishing processes. It is an export-oriented, SME-driven industry serving aerospace, automotive, energy, defence and medical markets, with automation, technical expertise and quality certifications as key competitive factors.

## Sector Attributes

In `Dashboard.xlsx`, columns `A:Q` are standard fields and are imported by fixed column position, so their header names may vary. The 6 columns after `Q` are imported as sector boolean attributes by fixed order:

- `Primary Machining`
- `Forming Stamping SheetMetal`
- `Specialized Processes Grinding EDM Gears Honing`
- `Surface Treatments Coatings`
- `Metrology Testing Validation NDT`
- `Assembly Kitting Testing`

## Data Rules

- `BvD Code` is the company business identifier inside a sector.
- Company identity in the shared database is `(sector_code, bvd_code)`.
- `Dashboard.xlsx` is the primary sector membership file.
- `SABI.xlsx` enriches matched companies only.
- Boolean conversion in `Dashboard.xlsx`:
  - check mark (`U+2713` and related check symbols accepted by the importer) => `true`
  - `U+2BBD`, `x`, `X`, or empty => `false`
- Monetary values from `kEUR` / `th EUR` are multiplied by `1000` during import.
- The UI shows monetary values in EUR using compact million formatting where applicable.
- SABI-only companies that do not exist in `Dashboard.xlsx` are ignored.
- Cleanup deletes only rows where `sector_code = SECTOR_CODE`.
- BvD Code is used technically for selection and joins, but is not shown as a visible company identifier in the UI.

## Files Expected By The Importer

Current sector files are expected in the project root:

- `Dashboard.xlsx`
- `SABI.xlsx`

Fallback is also supported:

- `data/input/Dashboard.xlsx`
- `data/input/SABI.xlsx`

The importer checks the project root first, then `data/input/`.

## Supabase Environment Variables

Use the shared Supabase project:

```bash
NEXT_PUBLIC_SUPABASE_URL=https://supabase.com/dashboard/project/vbmghaenmoulwovfepdc
NEXT_PUBLIC_SUPABASE_ANON_KEY=your-shared-supabase-anon-key
SUPABASE_SERVICE_ROLE_KEY=your-service-role-key-for-local-import-only
SECTOR_CODE=005
CRON_SECRET=optional-random-string-for-vercel-cron
```

Notes:

- `NEXT_PUBLIC_SUPABASE_URL` may be the Supabase dashboard project URL; the app normalizes it to the API URL.
- `NEXT_PUBLIC_SUPABASE_ANON_KEY` is used by the read-only app.
- `SUPABASE_SERVICE_ROLE_KEY` is used only by `scripts/import-data.ts`.
- In Vercel, add `NEXT_PUBLIC_SUPABASE_URL`, `NEXT_PUBLIC_SUPABASE_ANON_KEY`, and `SECTOR_CODE`.
- Optionally add `CRON_SECRET` in Vercel to protect the keep-alive endpoint.
- Do not add `SUPABASE_SERVICE_ROLE_KEY` to Vercel unless you intentionally run maintenance/import scripts there.

## Supabase Availability

The app keeps the existing lightweight keep-alive mitigation:

- Vercel Cron calls `/api/keepalive` once per day.
- The route performs tiny read-only Supabase queries for the configured `SECTOR_CODE`.
- It uses only the anon key and never uses the service role key.
- The route is idempotent and does not insert, update, or delete data.
- If `CRON_SECRET` is set, the endpoint requires `Authorization: Bearer <CRON_SECRET>`.

The cron is configured in `vercel.json`:

```json
{
  "path": "/api/keepalive",
  "schedule": "0 6 * * *"
}
```

## SQL

The shared database is assumed to already support multiple sectors. If you need to initialize a new empty database, apply:

- `supabase/migrations/20260421173000_init_sector_dashboard.sql`

It creates the shared `sectors`, `companies`, `company_attributes`, and `company_financial_history` tables with the expected composite uniqueness, foreign keys, indexes, `updated_at` triggers, and public read RLS policies.

No new SQL is required for sector `005` if those tables and constraints already exist.

## Local Setup

Install dependencies:

```bash
pnpm install
```

Copy envs if needed:

```bash
cp .env.example .env.local
```

Set the real Supabase anon key and service role key in `.env.local`, then import:

```bash
pnpm import:data
```

Run locally:

```bash
pnpm dev
```

## Import Flow

The importer:

1. Reads `SECTOR_CODE`.
2. Upserts the sector row into `sectors`.
3. Reads and validates `Dashboard.xlsx`.
4. Reads standard fields by column position and converts boolean attributes after column `Q`.
5. Reads and normalizes `SABI.xlsx`.
6. Merges both files by `BvD Code`.
7. Upserts `companies` using `sector_code,bvd_code`.
8. Rebuilds `company_attributes` only for this sector.
9. Rebuilds `company_financial_history` only for this sector.
10. Removes stale companies only inside this sector.

## Verification Commands

```bash
pnpm typecheck
pnpm lint
pnpm build
pnpm import:data
```

## Confirm Only Sector 005 Is Visible

1. Ensure local and Vercel envs use `SECTOR_CODE=005`.
2. Import data with `pnpm import:data`.
3. Open the app and check the page counts against the import output.
4. Optionally verify in Supabase SQL:

```sql
select sector_code, count(*)
from public.companies
group by sector_code
order by sector_code;

select *
from public.companies
where sector_code <> '005'
limit 5;
```

The app only queries rows where `sector_code = '005'`; the second query should not be used to delete anything, only as a sanity check that other sectors can coexist in the shared database.

## Deploy To Vercel

1. Create a new Vercel project for this sector copy.
2. Add environment variables:
   - `NEXT_PUBLIC_SUPABASE_URL`
   - `NEXT_PUBLIC_SUPABASE_ANON_KEY`
   - `SECTOR_CODE=005`
   - `CRON_SECRET` optional but recommended
3. Do not add the service role key to frontend runtime envs.
4. Deploy with Vercel's Next.js defaults.
5. Confirm Vercel shows one Cron Job for `/api/keepalive`.
6. Import data locally or from a secure maintenance environment after SQL is applied.
