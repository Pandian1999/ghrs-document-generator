# Global HR Solutions Workforce Desk

A locally runnable HR document generator with separate Global and Zenith offer/contract templates, Excel bulk preparation, team accounts and role access, document history, and Word/PDF exports.

See [MANAGER_BRIEF.md](MANAGER_BRIEF.md) for a concise project explanation, current scope, roadmap and launch readiness checklist.

## Included features

- Select **Global** or **Zenith** before creating an offer letter or contract. Global also supports amendments.
- Global offer and contract templates are based on the supplied editable office templates. Abrar’s sample is mapped to Global; Brightlin’s sample is mapped to Zenith.
- Select the operation and its dependent rig (BHDC, SLDC, IMKAN, JE or Zenith). The offer form no longer asks for Project; the contract retains its Project details where the template needs them.
- Nationality is selected from a manager-maintained list. Managers can add, edit and delete nationalities while creating a document.
- The app creates references in the form `GHRS/Offer/IMKAN-101/2026/001`. A serial is unique for each operation, rig and year, and offer/contract files for one employee share their reserved serial. Re-generating an existing employee’s same document prompts before continuing.
- The supplied IMKAN Rig 101 schedule is imported by position. Basic, fixed overtime, field-break basic, annual-leave quotient and indemnity quotient fill matching blank salary fields in single and bulk documents. Per HR confirmation, **Other Allowance** fills the template’s **Articles 76 & 77** amount, and the indemnity quotient remains separate.
- Managers can edit or delete the position-specific operation/rig salary rates in **Team & access**. Additional project schedules can be added there using the position library.
- Download a blank Excel template for a chosen company and document set. It includes operation and dependent rig dropdowns. Check the uploaded rows, select employees to generate, and choose a starting serial number for the batch.
- Download one ZIP containing Word, PDF, or both. Serial numbers are applied in order to the selected employees and included in the output filenames and Global references.
- Document history shows 10 records per page and provides document links, a details view and a way to load saved values into the form to prepare a revised document. Team leaders see their own and assigned employees’ documents; employees see only their own.
- Managers can open **Team structure** to see active manager and team leader accounts, assigned employees, and employees who still need a team leader. The page reads the current account records and updates when refreshed; it contains no sample roster.
- The sign-in page has a cinematic, video-led hero inspired by the reference site, with a slow-moving poster fallback and a muted, looping video element ready for a locally hosted clip.
- After a successful sign-in, users land directly on a full-width Dashboard with role-filtered document activity, quick actions, and a clearly marked planned roadmap. The roadmap cards are presentation-only and do not imply those future modules are already implemented.
- The browser stays signed in for up to 30 days. Sign out ends the session immediately; sign out on shared devices.
- User account passwords can be 7 characters or longer. Use a unique, longer passphrase for manager accounts, especially before public deployment.
- The signed-in interface has a responsive sidebar, blue-accented light theme, optional dark theme, activity charts, alerts panel, profile area and confirmed logout.

The Zenith DOCX files are the Zenith templates carried over from the supplied earlier HR project. The Global sample image pages were not copied into output documents as signed forms; they were used to align the editable templates. Review each generated template against your office-approved originals before using it for a real employee.

The hero poster is from [Jeronimo Borra’s Pexels video “Petroleo”](https://www.pexels.com/video/petroleo-17516669/) and is included under the [Pexels license](https://www.pexels.com/license/). The app uses the poster with a gentle animated camera move so the sign-in page loads quickly. To play an actual office-approved background clip, add an optimized MP4 to `hr_app/resources/static/hero-rig.mp4` and add this source inside the hero `<video>` element in `hr_app/resources/static/index.html`:

```html
<source src="/static/hero-rig.mp4" type="video/mp4">
```

Use a short, compressed 720p or 1080p loop with no audio. Keep the poster so the page still looks good when motion is disabled or video playback is unavailable.

## Start on Windows

1. Extract this project folder somewhere you can keep it, for example `C:\\HR-Workforce-Desk`.
2. Install Python 3.11 or newer and LibreOffice. The app looks for LibreOffice automatically; if it is installed elsewhere, set `SOFFICE` in `.env` to the full `soffice.exe` path.
3. Double-click `setup.bat`. It creates a private Python environment, installs the listed packages, and creates a unique administrator password and app secret.
4. Open `instance\\first-login.txt` and sign in as `admin` at the local address shown by `start.bat` (normally `http://localhost:5000`). Use the generated password in that file; if you already changed it, use your current password. Store it securely, then delete the first-login file.
5. Double-click `start.bat` whenever you want to run it. Keep the project’s `instance` folder: it stores the database, positions, and generated documents.

The first account is an administrator with manager access. Add the manager, Naushad Ali and Azarudeen Mohamed as team leaders, then add employees and assign each employee to a leader from **Users**.

## Public deployment (Docker Compose on a Linux VPS)

You need a Linux server with Docker Engine and the Docker Compose plugin, a domain name, and permission to publish the HR application. Point the domain’s DNS A record (and AAAA record if you use IPv6) to the server. Allow inbound TCP ports 80 and 443; Caddy uses them for HTTPS certificates and secure web traffic.

1. Copy the project folder to the server. Create the server’s `.env` from `.env.example` and set:
   - `DOMAIN` to your real domain.
   - `ADMIN_PASSWORD` to a unique password with at least 14 characters.
   - `SECRET_KEY` to at least 40 random characters.
   - Keep `APP_ENV=production`, `COOKIE_SECURE=1`, and `HR_DATA_DIR=/data`.
2. Build and start the services with `docker compose up -d --build`.
3. Open `https://your-domain`, sign in with the initial admin user/password set in `.env`, and change the password. Create manager, team leader and employee accounts.
4. Check service status with `docker compose ps`; review logs with `docker compose logs -f app caddy`.
5. To deploy code updates, copy the updated project and run `docker compose up -d --build` again. The named `hr_data` volume retains the database and generated documents across container replacements.

Caddy obtains and renews HTTPS certificates automatically when public DNS is correct and ports 80 and 443 are reachable. Do not expose the application’s internal port 8000 directly to the Internet. Keep `.env` private and back up the persistent `hr_data` volume regularly. Stop the services before making a filesystem copy of the SQLite data so the database is in a consistent state.

For a small office this package runs one app container and uses SQLite. Its bulk-job progress is held in memory, so keep one app replica. A larger deployment should move to managed database and shared job storage before scaling horizontally.

## Important operating notes

- Do not commit `.env`, `instance`, employee spreadsheets, generated letters, passports, or salaries to Git or send them to public file storage.
- Give each staff member a separate account. Use strong passwords and limit manager access to people who need it.
- Before public use, confirm the approved company templates and your organization’s handling rules for employee personal data.
- Excel templates support up to 300 employee rows per upload. Document edits belong in the template DOCX files under `hr_app/resources/templates`.
- This package includes no signed sample documents or sample employee data in generated templates.

## Main structure

```text
hr_app/
  application.py          Flask routes and access control
  bulk.py                 Excel templates, validation and row reading
  calc.py                 Salary calculations
  docgen.py               Global Word template filling
  services/zenith.py      Zenith Word template filling
  resources/forms.json    Employee form fields and company-specific rules
  resources/templates/    Global and Zenith DOCX templates
  resources/static/       Workforce Desk interface and logo
instance/                 Local database, positions and generated files
```
#   g h r s - d o c u m e n t - g e n e r a t o r  
 #   g h r s - d o c u m e n t - g e n e r a t o r  
 