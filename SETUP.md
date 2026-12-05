# Technician Log: update steps

1. **Google script**: Apps Script -> replace all code with `Code.gs` (secret is already GST12345) -> Deploy -> Manage deployments -> pencil -> Version: New version -> Deploy.
2. **config.js**: paste your `SCRIPT_URL` (ends in /exec). `KEY` must equal `SECRET` in Code.gs. Staff details (Emp Code, designation) are already inside.
3. **Netlify**: Deploys tab -> drag the whole unzipped `technician-log` folder (not the zip). The service worker cache version is updated in `sw.js`.
   - **Backup (once):** in Apps Script choose the function `setupBackup` in the toolbar and press Run, then approve the Drive permission. A copy of your sheet is saved daily in the Drive folder "Technician Log Backups" (last 14 kept).
   - **Archive old records:** In the Admin page, choose **Export Reports -> Archive / Backup Old Records**, choose a cutoff, preview the counts, and confirm. Only approved job/overtime entries and directly accepted utility readings are eligible; pending approvals and open jobs stay in the main sheet. The script verifies all copied rows before deleting source rows. Set the Apps Script **Script Property** `BACKUP_SHEET_ID` to use an existing backup spreadsheet; if unset, the first archive creates `GST_Backup_YYYY` and stores its ID automatically.
   - **PINs (once):** in Apps Script choose the function `setupPins` and press Run. It fills the Lists tab with the technicians, their PINs and the admin PIN. Later you can change any PIN directly in the Lists tab (column B for technicians, cell D2 for the admin). PINs are up to 6 digits; leave one empty to skip that person.
   - **(older note) PINs:** in the sheet's **Lists** tab, type each technician's PIN in column B (next to the name). Format column B as Plain text. Leave a PIN empty to skip it for that person. Once any PIN is set, phones ask each technician to sign in once.
   - **Utility meters:** the first time a phone loads, a **Meters** tab (your 7 meters) and later a **Readings** tab appear in the sheet. To add or change a meter, edit the Meters tab (Type, Unit/Area, Meter No, Account No). Format those columns as Plain text.
4. **Phones**: open the app twice while online to update.
5. **Admin page** (`your-site/admin.html`): sign in with the admin PIN, then pick dates ->
   - Download daily log (Excel): one file, one sheet per day, Day/Night shift chosen on the page
   - Download overtime (Excel): one file, one sheet per technician (per month), Compatibility Report last
   - Download utility readings (Excel): Summary, Electricity, Water and Daily Readings sheets with consumption (today minus previous reading)
   - **Approvals**: review pending technician job logs and overtime, edit submitted details, then approve or reject (optional rejection note)
   - Performance dashboard: jobs, completion %, total and average job hours per technician, and overtime entries
   - Job Logs: duration per job; Insights: selected-period total job hours and per-technician totals and averages

New technician job logs and overtime submissions remain **Pending approval** until an admin approves or rejects them. Approval status and review metadata are stored in the Logs and Overtime sheets; the new columns are added automatically when the updated Apps Script first accesses each sheet. On first load, records submitted on or after 2026-12-02 with a blank approval status are migrated to pending, covering entries saved before the approval-enabled script was deployed. Older records remain approved.

After updating the site, deploy a new Apps Script version as in step 1. The archive action requires the deployed backend and may request Spreadsheet/Drive authorization the first time a backup is created. The technician portal now detects an older backend and warns instead of claiming approval is active; the Admin Approvals tab also reports when the backend needs updating.
