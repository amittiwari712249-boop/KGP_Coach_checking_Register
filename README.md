# RPF Kharagpur – Coach Monitoring & Inspection System

A Google Sheets-backed coach monitoring application for CTC Line, NWL Line, MDN Line and DLS at Kharagpur Yard.

## Finalised workflow

- **Incoming:** A coach arriving from outside Kharagpur is registered, inspected and added to the current stabled register.
- **Restabling:** A currently stabled coach pulled by an engine and placed at another Kharagpur line is updated to the new line and inspected again. Only the restabling event and fresh inspection are recorded; there is no detached status or separate detached record.
- **Outgoing:** A coach leaving Kharagpur Yard is recorded as outgoing and removed from the current stabled register.
- **Coach profile:** Clicking a coach number shows its movement and permanent inspection history.
- **Dashboard:** Shows total currently stabled coaches, incoming today, outgoing today, current deficiencies and line-wise position.

Internal restabling does not affect the total Kharagpur Yard stabled count. Daily statistics use `Asia/Kolkata`.

## Google Apps Script deployment (live application)

The live application is hosted by Google Apps Script so that the frontend can use `google.script.run` for confirmed server responses. Google Sheets is the central database; browser local storage is not used for operational records.

1. Create a new standalone Apps Script project at https://script.google.com/.
2. In the Apps Script editor, create/replace these files using the matching files in `apps-script/`:
   - `Code.gs` (script file)
   - `Index.html` (HTML file)
   - `App.html` (HTML file)
   - `Styles.html` (HTML file)
3. Save the project and run `setupSheets` once from the editor. Authorise the requested Google permissions. This creates a new spreadsheet named **RPF Kharagpur – Coach Monitoring Database** and the required tabs.
4. Open **Deploy → New deployment → Web app**.
5. Set **Execute as: Me** and **Who has access: Anyone** to match the requested public-link access.
6. Deploy, authorise if prompted, and open the Web App URL.
7. Use **Open Spreadsheet** in the dashboard to open the automatically created database.

### Spreadsheet tabs created automatically

- `Current_Stabled`
- `Incoming_Log`
- `Outgoing_Log`
- `Restabling_Log`
- `Inspection_Log`

Do not rename or reorder the header columns in these tabs. The application validates the coach's current status on the server and uses a script lock to reduce simultaneous duplicate submissions.

## Public access and data protection

The selected deployment setting **Anyone** means anyone who obtains the Web App URL can view the coach records and submit operational entries. There is no staff login or identity verification; the staff name is manually entered and is therefore not independently authenticated. Share the URL only with intended users and do not store sensitive personal information in the remarks. If access control is required later, change the deployment to restricted Google accounts and add an appropriate access policy.

## Local source preview

`frontend/index.html`, `frontend/styles.css` and `frontend/app.js` mirror the frontend source for review. The live data connection requires the page to be served by the deployed Apps Script Web App; opening the static HTML file directly will not provide the `google.script.run` bridge.

## Notes

- Existing sample records from the old local-storage prototype are not automatically imported. The new spreadsheet starts with a clean register. If you need historical data migrated, it should be reviewed and imported separately to avoid treating demo entries as real coach movements.
- A coach number is the permanent identity. A coach may be incoming again after a previous outgoing event; its previous history remains in the logs.
- Every incoming and restabling inspection is retained in `Inspection_Log`, including each of the four checks and remarks.


## Accessibility and easy data entry
The forms use numbered steps, plain-language instructions, larger fields and buttons, and clear OK-check guidance. A checked safety item means OK; an unticked item is treated as NOT OK and should be explained in the remarks field. The frontend and Apps Script interface use the same updated layout.
