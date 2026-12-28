# POSP Policy Manager — Full Local Bundle

This bundle combines the Django/PostgreSQL local starter with the automatic batch worker patch.

## Included
- Django application with login, dashboard, batch upload/history, policy search, and manual Excel master export.
- PostgreSQL 16 Docker Compose configuration.
- Automatic import worker (`run_import_worker`) that polls queued batches.
- Import engine that uses the included `process_posp_policies_updated.py` and insurer mapping workbook.
- Existing mapping workbook and master workbook for the next migration/configuration steps.

## Requirements
- macOS
- Python 3.11+ (3.12 recommended)
- Docker Desktop installed and running

## 1. Set up the project

Extract this bundle. In Terminal, navigate into the extracted `POSP_Local_Build` folder:

```bash
cd /path/to/POSP_Local_Build
python3 -m venv .venv
source .venv/bin/activate
python -m pip install --upgrade pip
pip install -r requirements.txt
cp .env.example .env
```

Edit `.env` if you need to change local database credentials. Then load it and start PostgreSQL:

```bash
set -a; source .env; set +a
docker compose up -d
```

## 2. Initialize Django

```bash
export PYTHONPATH="$PWD/posp_project"
python manage.py check
python manage.py makemigrations core
python manage.py migrate
python manage.py createsuperuser
```

If migrations already exist in your local project, `makemigrations` may report `No changes detected`; that is fine.

## 3. Add insurer names

Sign in to Django Admin at `http://127.0.0.1:8000/admin/` and add/activate insurer records before uploading. The insurer dropdown reads from the `Insurer` table. The included mapping workbook is used by the import engine; the admin dropdown still requires insurer records in the database.

## 4. Run the web application and worker

Keep two Terminal windows open.

**Terminal 1 — web application:**

```bash
cd /path/to/POSP_Local_Build
source .venv/bin/activate
export PYTHONPATH="$PWD/posp_project"
python manage.py runserver
```

**Terminal 2 — automatic batch worker:**

```bash
cd /path/to/POSP_Local_Build
source .venv/bin/activate
export PYTHONPATH="$PWD/posp_project"
python manage.py run_import_worker
```

Leave both processes running. Uploading a supported `.xlsx`, `.xlsm`, `.xls`, or `.csv` file creates a `QUEUED` batch. The worker polls PostgreSQL every 3 seconds, claims queued batches, and processes them. The batch detail page refreshes while queued or processing.

To process at most one queued batch and exit:

```bash
python manage.py run_import_worker --once
```

## 5. Important processing notes

- The worker uses `process_posp_policies_updated.py` and `POSP_Mapping_Fields_Master_Aligned_BAGIC_Updated.xlsx` from this project root.
- Keep both files in the project root; do not rename them unless the engine path is updated.
- The engine writes policy records and row logs to PostgreSQL. It does not modify the Excel master workbook.
- The existing master workbook is included for a separate one-time migration step; this bundle does not automatically migrate its historical records.
- Insurer mappings must match the insurer names configured in the database and mapping workbook. If an insurer cannot be matched, the batch will fail and show an error summary.
- Validate the worker with masked sample files for each insurer before relying on it for business processing. Confirm premium formulas, source header mappings, duplicate key behaviour, and output values against the legacy process.
- This is a local development build, not production-ready. Before deployment, add stronger file validation, malware scanning, access control, concurrency/retry safeguards, monitoring, secrets management, and production security settings.
# POSP_Local_Build
