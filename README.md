# VTMS Employee Location Verification — Demo

## What is included
- Flask backend and SQLite database (separate `location_master` and `verification_history` tables).
- Employee selection/details, demo OTP, browser GPS, configurable geofence classification.
- Onsite/Offshore/Mismatch decisions, server-side timesheet eligibility endpoint.
- Travel-event invalidation and reverification requirement.
- Consolidated BU-filtered Employee Location Master with CSV and XLSX export (includes Pending rows).
- KSA Business Visa workflow reference with mandatory KEBS VTMS approval + signed deputation gate.

## Important data status
This is a **DEMO**, not a production deployment. The five employee records, coordinates, geofence radii and deployment dates are illustrative placeholders. The first employee includes a coordinate placeholder labelled `Shymala Towers (DEMO geofence)`. It is not a confirmed Shymala Towers address or surveyed coordinate. Replace `data/locations.json` with approved data before testing business accuracy. No real employee mobile number or GPS data is preloaded.

The supplied KSA Business Visa steps are represented as reference stages. Timelines are indicative and are not guaranteed. Other country/visa workflows can be added from GMT-approved process documents.

## Run locally (Windows PowerShell)
1. Install Python 3.10+.
2. Open PowerShell in this folder.
3. Create and activate a virtual environment:
   ```powershell
   py -m venv .venv
   .\.venv\Scripts\Activate.ps1
   ```
4. Install dependencies:
   ```powershell
   pip install -r requirements.txt
   ```
5. Start:
   ```powershell
   python app.py
   ```
6. Open `http://127.0.0.1:5000`.

Localhost is treated as a secure context by modern browsers, so live GPS can be requested if browser permission and device location services are available.

## Demo OTP
Enter a mobile number with country code, e.g. `+919876543210`, select **Send OTP**, then enter the OTP displayed in the clearly labelled simulated demo OTP panel. The OTP is generated and validated by the local demo backend, expires after 5 minutes by default, and is never sent by SMS.

## Demo location tests
After OTP confirmation, choose:
- Test approved onsite
- Test approved offshore
- Test mismatch

The demo buttons submit sample coordinates configured in the employee data. They are not live GPS readings.

## Configuration
Edit `data/locations.json` to configure:
- `max_accuracy_m`
- `max_age_seconds`
- Employee records, BU, client geofences and approved offshore base.

On first start, the database is seeded from `SEED_EMPLOYEES` in `app.py`. For a clean new database, edit the seed list before first launch. Do not edit a database that already contains records expecting automatic re-seeding.

## Current implementation boundaries
- SMS provider, production OTP/MFA controls, rate limiting and abuse protection: not connected.
- KEBS, VTMS, DocuSign, email, vendor, VFS, self-ticketing and live timesheet APIs: integration backlog.
- Authentication/role-based access: demo shell only; production SSO and server-side authorization must be implemented.
- Encryption at rest, secrets management, production audit controls, retention/deletion policy, backups and monitoring: deployment hardening required.
- GPS capture is foreground-only after user action. No background tracking.
- `travel_event` currently invalidates immediately when recorded. The configured trigger choice is stored with the event; a production scheduler/event integration must enforce the chosen trigger date/rule. GMT must approve whether planned travel date, confirmed departure or actual arrival is the trigger.
- Demo timesheet endpoint enforces current eligibility server-side but does not write to KEBS.
- A visa case cannot be created unless both KEBS approval and deputation-signed checkboxes are confirmed. In production, these must be read from trusted KEBS/e-sign APIs, not user checkboxes.

## API quick reference
- `GET /api/employees`
- `POST /api/otp/send`
- `POST /api/otp/verify`
- `POST /api/verify-location`
- `GET /api/master?bu=All`
- `POST /api/travel-event`
- `POST /api/timesheet/submit`
- `GET /api/export/csv`
- `GET /api/export/xlsx`
- `GET /api/visa/workflow`
- `POST /api/visa/case`

## Security before production
Use HTTPS, SSO, role-scoped authorization on every endpoint, CSRF protection, OTP rate limits and attempt limits, trusted SMS delivery, secure secret storage, encrypted DB/storage, server-side employee authorization, signed deployment data, immutable audit logging, GPS minimization and retention/deletion controls, and security testing. Avoid collecting location unless needed for a specific verification.
