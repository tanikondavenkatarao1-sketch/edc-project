# Getting Started with Create React App

This project was bootstrapped with [Create React App](https://github.com/facebook/create-react-app).

## Available Scripts

In the project directory, you can run:

### `npm start`

Runs the app in the development mode.\
Open [http://localhost:3000](http://localhost:3000) to view it in your browser.

The page will reload when you make changes.\
You may also see any lint errors in the console.

### `npm test`

Launches the test runner in the interactive watch mode.\
See the section about [running tests](https://facebook.github.io/create-react-app/docs/running-tests) for more information.

### `npm run build`

Builds the app for production to the `build` folder.\
It correctly bundles React in production mode and optimizes the build for the best performance.

The build is minified and the filenames include the hashes.\
Your app is ready to be deployed!

See the section about [deployment](https://facebook.github.io/create-react-app/docs/deployment) for more information.

### `npm run eject`

**Note: this is a one-way operation. Once you `eject`, you can't go back!**

If you aren't satisfied with the build tool and configuration choices, you can `eject` at any time. This command will remove the single build dependency from your project.

Instead, it will copy all the configuration files and the transitive dependencies (webpack, Babel, ESLint, etc) right into your project so you have full control over them. All of the commands except `eject` will still work, but they will point to the copied scripts so you can tweak them. At this point you're on your own.

You don't have to ever use `eject`. The curated feature set is suitable for small and middle deployments, and you shouldn't feel obligated to use this feature. However we understand that this tool wouldn't be useful if you couldn't customize it when you are ready for it.

## Learn More

You can learn more in the [Create React App documentation](https://facebook.github.io/create-react-app/docs/getting-started).

To learn React, check out the [React documentation](https://reactjs.org/).

## EDC Backend

Start the backend from `backend/backend` with `npm start`, then run the React app from the repository root with `npm start`.

The API requires a login session. Super Admin can manage users and all EDC data. Study Manager can manage project, study, form, and site setup, but cannot manage user accounts or view or change submitted clinical records. Data Entry Operators enter data for assigned Studies and can edit their own submitted records only with an edit reason; the API blocks edits after reviewer approval or PI sign-off. Data Reviewers perform SDV, record review decisions, and manage queries. Principal Investigators provide PI sign-off and can reply to queries. Auditors have read-only access to assigned Studies, records, reports, and related audit entries. Existing `ADMIN`, `INVESTIGATOR`, `MONITOR`, and `PI` accounts remain compatible and are interpreted as Study Manager, Data Entry Operator, Data Reviewer, and Principal Investigator, respectively. User passwords are stored as scrypt hashes and are never returned by the data API. Users can change their password while signed in; Super Admin can reset another user's password through **Manage Users & Roles**. Self-service recovery by email is unavailable until an email delivery service is configured.

Sessions are held in backend memory and expire after eight hours. Restarting the backend invalidates existing sessions, so users must sign in again. Existing accounts with default/demo passwords should have their passwords changed before the app is used on a shared or networked machine. This local HTTP setup is not production-ready for internet deployment; production use needs HTTPS, secure session storage, and deployment-specific hardening.

The Super Admin and Study Manager dashboards include subject, query, completion, enrollment-trend, site-performance, and recent-activity summaries. **Reports** provides Enrollment, Missing Data, Query, Site Performance, and User Activity reports with Excel/CSV downloads and browser print-to-PDF; report rows are limited to data visible to the signed-in user. The header offers persistent Light/Dark themes.

**Compliance limitation:** this application is a local prototype, not a validated GCP or 21 CFR Part 11-compliant EDC system. It does not provide regulated electronic signatures, validated audit-trail controls, encrypted production storage, a validated backup/restore process, or formal validation evidence. Do not use it to capture real clinical-trial data without the required security, validation, operational, and regulatory controls.

Run backend authorization tests from `backend/backend` with `npm test`.

## Set 1 and Set 2 Form Templates

Set 1 contains client default templates. The template list can be searched and filtered by client; clients with the same name are grouped for display without deleting or merging their stored records. Use **Duplicate** to open an editable copy named with `(Copy)`. Editing and saving a Set 1 template keeps its prior version in **History**, where an earlier version can be restored. Set 1 saves require a form name and section titles; each added field needs either a display label or a DB variable name. **Preview Form** shows any missing items before saving. In the form builder, add fields or sections beside existing content, drag to reorder them (including moving fields to another section), choose a target position number, or use the up/down controls. For long multi-select lists, use **Dropdown Checkboxes (Multi-select)** to keep checkbox choices collapsed until the user opens the dropdown. **Sign & Date** fields can optionally include a time, with 12-hour or 24-hour format and HH:MM or HH:MM:SS precision.

**Import PDF** extracts searchable PDFs locally into separate, editable form drafts. It does not upload the PDF or save generated forms automatically; open each draft in the Set 1 builder, review it, and use **Save Form** to persist it. Serial-numbered **Type of diseases** and **Type of allergy** tables are imported as fixed-row grids with Yes/No and Remarks columns; answer values are not copied into the draft. Imported Age fields map Date of Birth to a screening/study date when those fields are present. Table extraction and layout remain heuristic, so review every draft against the source before saving. Use blank or fully de-identified PDFs only: automated extraction may mistake participant answers for field labels. Scanned/image-only PDFs are not supported, and unsaved import drafts are lost when leaving or refreshing the page.

Attach one or more Set 1 templates to a Study from **All Clients** to create independent Set 2 copies. Changes to a Study's Set 2 forms do not change the Set 1 defaults or other Studies.

Table Grid rows can be configured individually as fields with a label, optional group heading, field type, unit, reference values, optional method, and type-specific settings. Supported types include text, text area, number, phone, time, date, dropdown, multi-select dropdown, radio, checkboxes, age (mapped to date rows), and Sign & Date. Numeric rows can also set limits. Row settings control that row's cells; rows without a selected type keep using the column settings for backwards compatibility. Units, references, and methods appear in the data-entry table, and phone/date/numeric rules are enforced when records are saved. A Table Grid cannot be nested inside another Table Grid row or column.

Standalone form fields can be marked **Required**, given a **Default Value**, or configured to appear when another field equals or does not equal a specified value. Required checks apply only to visible fields, and values from hidden fields are omitted when a record is submitted. The **File Upload** field accepts PDF, JPEG/PNG, text/CSV, Word, and Excel files up to 4 MB. Files are stored outside the JSON database under `backend/backend/uploads`, linked to the Study and form field, recorded in the audit trail with a SHA-256 digest, and downloaded only through an authenticated Study-access check. Permanent Study purge removes its stored attachments. This local filesystem storage is not encrypted or otherwise production-hardened; use an appropriately secured storage service and deployment controls before handling real clinical data.

### Drafts, Review, and Exports

In **Study Subject Setup**, leave **Subject Prefix** blank to add number-only subjects; entering `01` through `05` creates subjects `01`–`05`. A prefix such as `Participant` creates `Participant-01`–`Participant-05`, or enter prefixed endpoints such as `Sub 01` and `Sub 09` to create that exact spaced format. **Add Single Subject** also accepts an exact ID such as `Sub 01` without requiring the headings. Volunteer ID and Visit headings are not required just to create subjects; they are still needed for data entry. **Delete multiple Subject IDs** accepts a comma-separated list and removes the listed subjects and their records together after confirmation; range deletion is also available.

Each Study has a **Study Sites** section where Super Admins and Study Managers can add or edit site name, code, Principal Investigator, and contact information. Sites are scoped to their Study and cannot be deleted. In **Study Subject Setup**, a Data Entry Operator can optionally save a subject's site, Screening ID, Randomization ID, and Enrollment Date without changing the existing subject-registration or data-entry steps.

**Save Local Draft** preserves incomplete data-entry work in the current browser and restores it when the same user reopens the same Study, subject, visit, and form. Local drafts are device/browser-specific and are not submitted to the backend or visible to reviewers. **Submit to Reviewer** saves the form as a submitted record. Reopening its Study, subject, visit, and form shows the form name first; submitted values stay hidden until **Edit Form** or **View Form Data** is selected. On the Records page, values are collapsed under **View Form Data**. Reviewers can approve or reject a record; rejection requires a reason. The record owner may edit a non-approved, non-PI-signed record with a required reason. The edit reason and reviewer decisions are recorded in the audit trail.

On the Records page, first choose a **Client**, then its **Project**, then the **Study**. The available forms and subject numbers are scoped to that Study, avoiding confusion between clients and projects. Check individual subject numbers or use **Select All Subjects**, then export the selected forms and subjects as a PDF. Each printed page repeats the company logo, client/project/study and subject/visit details at the top, followed by the form name and its fields. PDF uses the subject, Volunteer ID, and Visit headings saved in Study Subject Setup. The exact value entered in the Visit field is stored with each new submission and printed with the configured Visit heading; older records fall back to removing a repeated heading prefix. If Visit Heading is blank, it defaults to **Visit**. PDF subject numbers remove a repeated configured label/prefix and pad numeric suffixes to at least two digits. Calculated Age fields are recomputed from their mapped DOB and screening-date values for printing. **Download individual PDFs by subject** remains available for a one-subject print; choose **Save as PDF** in the print dialog. **PDF Settings** can include or exclude sections/fields and set their print order. Exported visits are sorted by visit value. For Excel, each Study form has its own **Excel Settings** and **Download Excel (all subjects)** actions. Study Managers can choose the `.xlsx` file name, add or remove columns, rename headings, and map each column to a Study/subject detail or a field in that form. Each subject/visit is written as a row; subjects without a saved record for that form are included with blank form values. Each form downloads as a separate `.xlsx` workbook.

Deleting a project archives it and records the reason in the audit trail; it does not erase its Studies or records. Deleting a Study archives it immediately and asks for a retention period in days. Previously archived Studies can also be scheduled for permanent deletion or given a changed schedule; the countdown starts from the day the schedule is saved. At the deadline the backend permanently removes the Study, its attached forms, and records, while retaining the audit trail and recording the purge. Restoring the Study before the deadline cancels the purge. Unattaching a Study form also preserves previously submitted records.

### Phone and Date Entry Limits

Phone fields can set minimum and maximum digit counts in the form builder. The maximum is enforced while typing, and the minimum is checked before a record is saved.

Set a Study's allowed start and end dates using **Date Range** beside that Study in **All Clients**. Both dates are required, and clearing both removes the range. Date fields use the Study range by default; disable **Use Study Date Range** on fields such as Date of Birth that should remain unrestricted. Enabled fields show the limits and reject out-of-range values when saving.

### Code Splitting

This section has moved here: [https://facebook.github.io/create-react-app/docs/code-splitting](https://facebook.github.io/create-react-app/docs/code-splitting)

### Analyzing the Bundle Size

This section has moved here: [https://facebook.github.io/create-react-app/docs/analyzing-the-bundle-size](https://facebook.github.io/create-react-app/docs/analyzing-the-bundle-size)

### Making a Progressive Web App

This section has moved here: [https://facebook.github.io/create-react-app/docs/making-a-progressive-web-app](https://facebook.github.io/create-react-app/docs/making-a-progressive-web-app)

### Advanced Configuration

This section has moved here: [https://facebook.github.io/create-react-app/docs/advanced-configuration](https://facebook.github.io/create-react-app/docs/advanced-configuration)

### Deployment

This section has moved here: [https://facebook.github.io/create-react-app/docs/deployment](https://facebook.github.io/create-react-app/docs/deployment)

### `npm run build` fails to minify

This section has moved here: [https://facebook.github.io/create-react-app/docs/troubleshooting#npm-run-build-fails-to-minify](https://facebook.github.io/create-react-app/docs/troubleshooting#npm-run-build-fails-to-minify)
