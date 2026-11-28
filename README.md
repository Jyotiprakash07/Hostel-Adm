# Hostel-Adm
A Google Apps Script-based PG admission and hostel allocation portal for post-graduate students.

Applicants can submit applications, track their status, and print receipts or allotment letters. Administrators can review applications and approve or reject requests through a password-protected dashboard or directly from Google Sheets.

## Features

- Student application submission
- Application tracking using application number and mobile number
- Duplicate application prevention
- Pending, approved, and rejected statuses
- Password-protected admin dashboard
- Google Sheets as the application database
- Automated acknowledgement and decision emails
- Printable PDF-ready receipts and allotment letters
- Sheet approval/rejection with an installable edit trigger

## Project Structure

| File | Description |
| --- | --- |
| `code.gs` | Backend Google Apps Script functions, routing, data storage, email, and print documents |
| `Index.html` | Public student application and status tracking interface |
| `Admin.html` | Password-protected administrative dashboard |
| `Sidebar.html` | Supporting sidebar interface |
| `appsscript.json` | Apps Script project configuration and permissions |
| `README.md` | Project documentation |

## Technology

- Google Apps Script (V8)
- Google Sheets
- Google Mail (`MailApp`)
- HTML, CSS, and JavaScript

## Prerequisites

- A Google account
- Access to Google Apps Script
- A Google Spreadsheet
- A linked Apps Script project
- Mail sending permissions in the Google account

## Google Sheets Setup

1. Create or open a Google Spreadsheet.
2. Copy its Spreadsheet ID from the URL:

   ```text
   https://docs.google.com/spreadsheets/d/SPREADSHEET_ID/edit
   ```

3. Replace the `SHEET_ID` value in `code.gs` with the copied ID:

   ```javascript
   var SHEET_ID = "YOUR_SPREADSHEET_ID";
   ```

4. Set `SHEET_NAME` to the name of the target worksheet.

   ```javascript
   var SHEET_NAME = "Sheet1";
   ```

5. Open the Apps Script editor and run `setupSheet` once. This creates and formats the required header row.

## Apps Script Configuration

1. Open **Project Settings** in the Apps Script editor.
2. Add a script property named:

   ```text
   ADMIN_PASSWORD
   ```

3. Set its value to a strong admin password.
4. Save the project properties.

The `appsscript.json` manifest allows the web app to be accessed anonymously while executing with the deploying user's permissions.

## Deployment

1. Open the Apps Script project.
2. Select **Deploy > New deployment**.
3. Choose **Web app** as the deployment type.
4. Set:
   - **Execute as:** Me
   - **Who has access:** Anyone
5. Click **Deploy**.
6. Open the generated web app URL.

The public form is available at the base URL. The admin dashboard is available at:

```text
WEB_APP_URL?page=admin
```

## Optional Sheet Approval Trigger

To approve or reject applications directly from the spreadsheet:

1. Run `installSheetApprovalTrigger` once in the Apps Script editor.
2. Grant the requested permissions.
3. Use the **Status** column to select `Approved` or `Rejected`.
4. The portal will send the corresponding email and update the email status automatically.

You can also manage decisions from the admin dashboard.

## Sheet Columns

The setup function creates these columns:

- Timestamp
- Student Name
- Applicant Email
- Phone Number
- PG Degree Specialization
- Graduation Percentage / CGPA
- Staying Duration Preference
- Room Type Preference
- Status
- Email Status
- Application No
- Access Token
- Decision Date
- Admin Remarks

## Application Workflow

1. A student submits the admission form.
2. The system generates an application number and secure access token.
3. The application is saved in Google Sheets.
4. An acknowledgement email is sent to the applicant.
5. The applicant tracks progress using the application number and phone number.
6. An administrator approves or rejects the application.
7. The applicant receives a decision email.
8. The applicant can print the acknowledgement, outcome notice, or allotment letter.

## Security Notes

- Do not commit the admin password or private credentials.
- Store `ADMIN_PASSWORD` in Apps Script project properties.
- Keep spreadsheet sharing permissions restricted to authorised users.
- Use a strong password for admin access.
- The sheet access token is used to validate printable documents.
- Spreadsheet formula injection in submitted text fields is handled by prefixing formula-leading characters with an apostrophe.

## Customization

The following values can be changed in `code.gs`:

- `SHEET_ID`
- `SHEET_NAME`
- `INSTITUTE`
- `INSTITUTE_SUB`
- `TZ`
- `APP_PREFIX`

Update degree options, room types, duration options, and page styles in `Index.html` and `Admin.html` as needed.

## License

No license has been specified for this project.
