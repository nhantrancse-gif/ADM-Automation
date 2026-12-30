# Singapore Open Demand

**Customer Coverage & Open Demand Portal**

A centralized web application for planning commodity demand, recording customer coverage, monitoring open demand and reviewing weekly historical snapshots. It replaces spreadsheet-based data entry with a shared SQL Server database, controlled user access and a reporting-ready data model.

> **Status:** Test / proof-of-concept environment. Not intended for production use without organizational approval, security review and operational controls.

## Overview

The portal supports four commodities: Corn (CORN), Soybean Meal (SBM), Feed Wheat (FW) and Corn Gluten Meal (CGM).

| Module | Purpose |
| --- | --- |
| **Coverage Entry** | View demand and enter covered quantities by customer group, region, commodity and delivery month. |
| **Management Dashboard** | Analyze demand, covered volume, open demand and coverage percentages by period, commodity, region and customer group. |
| **Master Demand Data** | Maintain customer details and monthly demand, including changes effective from a selected month. |
| **Weekly Snapshot** | Select a completed week and view frozen demand and covered quantities in read-only mode. |

### Business rules

- The planning horizon is the current month plus the next 12 months.
- Demand is maintained at individual customer / facility level.
- Coverage is recorded at **Customer Group + Region + Commodity + Delivery Month** level. Facility demand is summed to this level before comparison with coverage.
- Updating demand from an effective month preserves earlier months and existing coverage.
- The weekly snapshot freezes demand and coverage as of the capture time; it does not reset the current coverage.

```text
Open Demand = Total Demand - Total Covered
% Open Demand = Open Demand / Total Demand
% Covered = Total Covered / Total Demand
```

Percentages are undefined when demand is zero. Store and aggregate quantities in metric tonnes (MT); calculate percentages from aggregated quantities rather than averaging row percentages.

## Architecture

```mermaid
flowchart LR
    U["Trader / Admin"] --> F["HTML / CSS / JavaScript portal"]
    F --> A["FastAPI REST API"]
    A --> D[("AWS RDS SQL Server")]
    S["Weekly snapshot scheduler"] --> D
    D --> P["Power BI reports"]
    G["Private GitHub repository"] --> R["Render Docker deployment"]
    R --> A
```

| Layer | Technology |
| --- | --- |
| Frontend | HTML, CSS, JavaScript |
| Backend | Python, FastAPI, Uvicorn, Pydantic |
| Database | Microsoft SQL Server on Amazon RDS |
| Database connectivity | pyodbc, Microsoft ODBC Driver 18 |
| Authentication | JWT bearer tokens and Argon2 password hashing |
| Reporting | Web dashboard and Power BI |
| Deployment | Docker, GitHub, Render |
| Historical capture | SQL stored procedure and Python scheduling script |

## Access control

| Capability | Admin | Trader |
| --- | --- | --- |
| Coverage Entry | All groups and commodities | Assigned group/region and commodity only |
| Modify Covered | All authorized cells | Assigned cells only |
| Management Dashboard | Yes | With delegated dashboard permission |
| Edit Master Data | Yes | With delegated master-data permission |
| Weekly Snapshot | Read-only | Read-only within current assignments |

The backend enforces access rules using user roles, active trader assignments and delegated permissions. Dashboard permission does not grant permission to edit another trader's coverage.

The current Coverage Entry API requires an ADMIN or TRADER role. Do not assume that a VIEWER role automatically grants access to all dashboard data.

## Data model

| SQL object | Responsibility |
| --- | --- |
| `DimCustomer` | Facility identity, customer attributes and production information |
| `DimCustomerGroupRegion`, `DimRegion` | Customer-group and regional reporting hierarchy |
| `DimCommodity`, `DimMonth` | Commodity and delivery-month dimensions |
| `DimTrader`, `TraderAssignment` | Trader identities and permitted customer/commodity combinations |
| `Users` | Authentication, roles and delegated permissions |
| `MasterDemandPolicy` | Effective-dated monthly demand rules |
| `MasterDemand` | Facility-level monthly demand |
| `FactCoverage` | Current group-region-level covered quantities |
| `MasterDataAuditLog` | Master-data change history |
| `DimWeeklySnapshot`, `FactCoverageSnapshot` | Weekly capture metadata and frozen quantities |
| `vw_CoverageEntry` | Current demand and coverage reporting at a common grain |
| `vw_WeeklyCoverageSnapshot` | Historical reporting view |

Example: if three factories belonging to the same customer group and region have monthly corn demand of 100, 200 and 300 MT, the group-region demand is 600 MT. If a trader records 150 MT of covered volume, open demand is 450 MT (75%). Coverage is not multiplied across those three factories.

## Repository structure

The core application and supporting files are organized as follows. Some maintenance, SQL and ETL files may be present only in the local administrative copy of the project.

```text
Singapore-Open-Demand/
├── backend/
│   ├── main.py                 # FastAPI app and portal route
│   ├── config.py               # Application configuration
│   ├── database.py             # SQL Server connection
│   ├── security.py             # Password hashing and JWT
│   ├── dependencies.py         # Authorization
│   ├── schemas.py              # Request validation
│   ├── routers/
│   │   ├── auth.py
│   │   ├── coverage.py
│   │   ├── master_data.py
│   │   └── master_management.py
│   └── services/
├── frontend/
│   └── ADM_Coverage_Portal_V17.html
├── scripts/
│   └── capture_weekly_snapshot.py
├── sql/
│   ├── 01_weekly_snapshot.sql
│   └── 02_check_weekly_snapshot.sql
├── Dockerfile
├── requirements.txt
├── .gitignore
└── README.md
```

## Local development

### 1. Prerequisites

- Python 3.12 (the deployed Docker environment uses Python 3.12).
- Git and Microsoft ODBC Driver 18 for SQL Server.
- Access to an authorized SQL Server test database with the application schema, views, users and reference data already initialized.

This repository assumes the database has been provisioned. The weekly snapshot migration is not a complete database-initialization script.

### 2. Install dependencies

From the project root, in Windows PowerShell:

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

If the local administrative copy does not yet contain a requirements file, the core runtime libraries are FastAPI, Uvicorn, pyodbc, python-dotenv, Pydantic, PyJWT, `pwdlib[argon2]`, python-multipart and tzdata. Retain the dependency versions from the working deployment for reproducibility. ETL scripts may additionally require pandas and openpyxl.

### 3. Configure the environment

Create a local `.env` file at the project root. The values below are placeholders only.

```dotenv
DB_SERVER=your-test-rds-endpoint
DB_PORT=1433
DB_NAME=your-test-database
DB_USER=your-application-sql-user
DB_PASSWORD=your-database-password
DB_DRIVER=ODBC Driver 18 for SQL Server

JWT_SECRET_KEY=replace-with-a-generated-secret
JWT_ALGORITHM=HS256
ACCESS_TOKEN_EXPIRE_MINUTES=60
```

Generate a strong secret locally:

```powershell
.\.venv\Scripts\python.exe -c "import secrets; print(secrets.token_hex(32))"
```

Set the generated value as `JWT_SECRET_KEY`. The configuration requires a secret of at least 32 characters. Keep the file private.

### 4. Verify SQL Server connectivity

```powershell
.\.venv\Scripts\python.exe -u backend/database.py
```

Expected result: `Connection successful!`

### 5. Start the application

```powershell
.\.venv\Scripts\python.exe -m uvicorn backend.main:app --reload
```

| URL | Purpose |
| --- | --- |
| `http://127.0.0.1:8000/portal` | Web application |
| `http://127.0.0.1:8000/docs` | Swagger API documentation |
| `http://127.0.0.1:8000/api/health` | Application health |
| `http://127.0.0.1:8000/api/health/database` | Database connectivity |

## API reference

Protected endpoints require a valid bearer token. Use the Swagger documentation for request bodies, filters and response schemas.

| Method | Endpoint | Purpose |
| --- | --- | --- |
| POST | `/api/auth/login` | Authenticate |
| GET | `/api/auth/me` | Current user and permissions |
| GET | `/api/coverage` | Current coverage; supports authorized entry or dashboard scope |
| PUT | `/api/coverage` | Save one coverage cell |
| PUT | `/api/coverage/batch` | Save multiple coverage cells |
| GET | `/api/coverage/weekly-snapshots` | List available snapshot weeks |
| GET | `/api/coverage/weekly-snapshot` | Retrieve one historical week and commodity |
| GET | `/api/master-data` | Read and filter master data |
| PUT | `/api/master-data/customers/{customer_id}` | Update customer attributes |
| PUT | `/api/master-data/demand` | Apply an effective-dated demand update |
| POST | `/api/master-data/customers` | Create customer and initial demand through the API |

## Weekly snapshots

Snapshots are scheduled once per business week at **Friday 17:00 Vietnam time (UTC+7)**, equivalent to Friday 18:00 Singapore time (UTC+8).

1. Apply the corrected `sql/01_weekly_snapshot.sql` migration in SSMS if the snapshot objects have not been installed.
2. Run a read-only preview against the initialized database:

   ```powershell
   .\.venv\Scripts\python.exe -u scripts/capture_weekly_snapshot.py --preview
   ```

3. Configure Windows Task Scheduler (or an approved always-on host) to invoke the same script **without** `--preview` at the scheduled time. Use the full path to the Python executable, the full script path and the project root as the working directory.
4. Check the capture status in `logs/weekly_snapshot.log` and validate using `sql/02_check_weekly_snapshot.sql`.

The stored procedure prevents duplicate captures for a week and accepts real captures only during the configured Friday 17:00–18:00 Vietnam-time window. A missed capture is not silently fabricated later. The task requires a running scheduler and database connectivity; the Render web service alone does not run this task.

The **Snapshot week** dropdown shows the current editable view and completed read-only snapshots. A snapshot preserves its own delivery-month window rather than using today's rolling window.

## Power BI reporting

Use the current demand and coverage data for operational reports. Connect to `dbo.vw_WeeklyCoverageSnapshot` when reporting historical weeks, and select a snapshot week before calculating totals.

Recommended dimensions: delivery month, year, quarter, region, commodity and customer group. Use single-direction dimension-to-fact relationships and aggregate facility demand before joining to group-region coverage. Do not sum repeated coverage values across facilities or across multiple snapshots.

Example DAX measures for the snapshot view:

```dax
Demand = SUM(vw_WeeklyCoverageSnapshot[DemandMT])
Covered = SUM(vw_WeeklyCoverageSnapshot[CoveredMT])
Open Demand = [Demand] - [Covered]
% Open Demand = DIVIDE([Open Demand], [Demand])
```

Use a single-week slicer for these measures or adapt measures explicitly for comparisons between weeks.

## Deploy to Render (test environment)

1. Push the application to the private GitHub repository.
2. In Render, create a **Web Service** from the linked repository and branch `main`.
3. Choose **Docker** so the image can include the Microsoft ODBC Driver 18 and Python dependencies. The web server must bind to `0.0.0.0` and the platform's assigned port (normally the `PORT` environment variable).
4. Select the desired test instance type and region.
5. Add the environment variables listed above in the Render Environment settings. Do not upload `.env`.
6. If external access is approved for a dedicated test database, allow only the necessary Render outbound IP ranges on TCP 1433 in the database security group. Obtain the current ranges from the service's Connect menu. Do not allow `0.0.0.0/0`; shared Render IP ranges are not an exclusive trust boundary.
7. Deploy, check the logs, and open `/api/health`, `/api/health/database` and `/portal`.

Render Free services may spin down after inactivity, leading to a slower first request. The deployment filesystem is not durable; business records and snapshots belong in SQL Server. AWS credits and free-plan eligibility also have limits; monitor usage and storage.

### Update an existing deployment

Keep the filename `frontend/ADM_Coverage_Portal_V17.html` because the portal route serves that exact path. When replacing the HTML, commit only the intended file(s).

```bash
git status
git add frontend/ADM_Coverage_Portal_V17.html
git commit -m "Update portal UI"
git -c credential.helper= push origin main
```

When prompted for credentials, provide the GitHub username and a valid personal access token. Never place the token in a command or repository. The linked Render service redeploys automatically if Auto Deploy is enabled. Otherwise use **Manual Deploy → Deploy latest commit**.

## Troubleshooting

| Symptom | Checks |
| --- | --- |
| Login returns HTTP 500; ODBC `HYT00` | Check RDS status, endpoint, port and approved network access from the deployment host. Inspect Render logs. |
| Missing environment key | Check names in `.env` or Render Environment settings. |
| ODBC driver not found | Confirm Microsoft ODBC Driver 18 is installed in the runtime. |
| HTTP 401 | Check credentials and whether the JWT expired. |
| HTTP 403 | Check user role, delegated permissions and trader assignments. |
| HTTP 409 on coverage save | Refresh the data and re-enter the change; a row version may have changed. |
| Empty historical dropdown | Confirm a weekly capture has completed successfully. |
| Slow first request | Check Render cold start, database connectivity and API timing logs. |

## Security and operational notes

- Use synthetic or otherwise explicitly approved test data. Do not upload customer records, internal spreadsheets, database dumps, personal data, logs or credentials to GitHub.
- Never commit `.env`, access tokens, JWT secrets, SQL passwords or AWS credentials. Rotate any credential previously exposed and review Git history if a secret was committed.
- Use a least-privilege SQL account for the application, separate from the database administrator.
- The current test connection encrypts transport but uses `TrustServerCertificate=yes`. A production deployment must validate the SQL Server certificate chain and use appropriate network access controls.
- Restrict access to API documentation and administrative operations in a production environment. Obtain approval before deploying internal systems or data to an external hosting provider.
- Monitor database storage, backups and snapshot growth. Define a retention and archival policy before removing historical records.
- Weekly snapshots are for reporting, not a substitute for database backups or a full audit trail.

## Validation checklist

- [ ] Application and database health endpoints succeed.
- [ ] Admin and Trader login work; unauthorized API requests are rejected.
- [ ] Coverage totals reconcile with SQL aggregates; batch saves and row-version conflicts are handled.
- [ ] Effective-dated demand updates preserve historical months and covered volumes.
- [ ] Weekly snapshot preview succeeds and a scheduled capture is verified.
- [ ] Dashboard and Power BI totals reconcile at the correct reporting grain.
- [ ] No private data or credentials exist in the repository.

## References

- [FastAPI documentation](https://fastapi.tiangolo.com/)
- [Render deployment documentation](https://render.com/docs)
- [Amazon RDS documentation](https://docs.aws.amazon.com/rds/)
- [Power BI documentation](https://learn.microsoft.com/power-bi/)
