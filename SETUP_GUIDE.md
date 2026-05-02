# Delivery Automation Apps Script Setup

## Files

- `Code.gs`: Apps Script backend API, OCR, Google Sheets, Drive storage, LINE notifications, and daily summary.
- `index.html`: Mobile-first HTMLService frontend with Admin, Driver, and Viewer flows.
- `appsscript.json`: Runtime and OAuth scopes.

## Google Sheets tabs

The script auto-creates these tabs if they do not exist:

1. `Bills`
2. `Assignments`
3. `DeliveryLogs`
4. `Drivers`
5. `Settings`

## Required columns

### Bills

`billId, createdAt, createdBy, fileName, fileId, fileUrl, mimeType, ocrText, customerName, documentNumber, deliveryAddress, status, assignedDriverId, assignedDriverName, lineNotifiedAt, notes, updatedAt`

### Assignments

`assignmentId, billId, driverId, driverName, assignedBy, assignedAt, status, scheduledDate, lineTarget, lineStatus, lineResponse, notes`

### DeliveryLogs

`logId, assignmentId, billId, driverId, driverName, eventType, eventAt, latitude, longitude, accuracyMeters, photoFileId, photoFileUrl, notes`

### Drivers

`driverId, driverName, email, phone, lineUserId, role, status, vehicle, plateNo`

### Settings

`key, value, description`

## Important Settings keys

- `LINE_CHANNEL_ACCESS_TOKEN`
- `LINE_ASSIGN_TARGET`
- `LINE_SUMMARY_TARGET`
- `ADMIN_EMAILS`
- `VIEWER_EMAILS`
- `DEFAULT_ROLE`
- `MAP_LINK_BASE`

## Deployment

1. Open the bound spreadsheet and Apps Script project.
2. Run `ensureSetup_` once from the editor.
3. Authorize the requested scopes.
4. Fill the `Drivers` and `Settings` sheets.
5. Deploy as `Web app`.
6. Recommended execution mode:
   - Execute as: `User accessing the web app`
   - Who has access: the users who need the app

## LINE Messaging API

1. Create a LINE Messaging API channel.
2. Copy the channel access token into `Settings`.
3. Put the fallback user or group id into `LINE_ASSIGN_TARGET`.
4. Put the daily summary group id into `LINE_SUMMARY_TARGET`.

## Daily summary automation

Create a time-driven Apps Script trigger for `sendDailySummaryToLine`.

## Notes

- OCR uses Drive OCR by copying the uploaded bill into a temporary Google Doc.
- Driver check-ins capture timestamp in Apps Script and GPS in the browser.
- Delivery proof photos are stored in Google Drive under the `Delivery Proofs` folder.
- The local browser preview uses mock data when `google.script.run` is not available.
