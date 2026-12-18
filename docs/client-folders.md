# Customer folders in Teams and automatic filing of meeting notes

The Netlify scheduled function `website/netlify/functions/client-folders.mjs` runs every hour (at minute 20).

## 1. A folder per customer, grouped by CRM Type

| CRM | Team | Folder |
|---|---|---|
| CRM & Sales | Umycs Clients | General > *Clients / Prospects / Suppliers / Labs / Partners / Other* > customer name |
| CRM USA | Umycs USA | General > *Clients / Prospects / Suppliers / Labs / Partners / Other* > customer name |

Every Customer with **Type** Client, Supplier, Lab or Partner gets a folder with the subfolders
`01 Correspondence`, `02 Meeting notes`, `03 Quotes and contracts`, `04 Technical documents`,
and the link in its **SharePoint folder** column. Every customer gets a folder: Prospects under **Prospects**, customers without a Type under **Other**. When the Type changes (a prospect becomes a client), the folder moves to the new group.

- A folder that already exists is reused.
- When the Type changes, the folder moves to the new group **with all its files**, and the CRM link is updated.
- A link to a folder on another site is left alone.
- Renaming a customer does not rename the folder.

Find it in Teams: team > **General** > **Files** > group > customer, or click the link in the CRM.

## 2. Meeting notes filed with the customer

The automatic notes of Teams meetings are saved as **Umycs BV > Meetings > `<date> <meeting title>`**. Every hour
the new notes are read. When they name exactly one customer (its name in the title or text, or the full name of
one of its contacts), the meeting is a client meeting: everything in that meeting folder **moves** to
**`<customer>/02 Meeting notes/<date> <meeting title>`** and a **Meeting** interaction is added in the CRM, linked
to the customer, with the start of the notes as summary and the folder link in Notes.

Notes that mention no customer, or several, are internal and stay in Umycs BV > Meetings.

## One-time setup

1. **Microsoft Entra** > App registrations > *Umycs meeting notes (Make)* > API permissions > Add a permission >
   Microsoft Graph > **Application permissions** > **Sites.ReadWrite.All** > Add, then **Grant admin consent for Umycs BV**.
   (The same app and secret as the email logger; no new secret needed.)
2. Merge the pull request. The SeaTable tokens and Microsoft variables of the email logger are reused.
3. Test: set `DRY_RUN` = `1`, then Netlify > Logs > Functions > **client-folders** > *Run now*, and check the log.
   Remove `DRY_RUN` afterwards (the email logger reads it too).
4. After the first real run, the four existing folders are in **General > Suppliers** (their CRM Type is Supplier).
   Point each client channel's **Client folder** tab to the new location.

Optional variables: `CLIENT_SITE_EU` (default `umycsbio.sharepoint.com:/sites/UmycsClients`),
`CLIENT_SITE_USA` (default `umycsbio.sharepoint.com:/sites/UmycsUSA`), `CLIENT_PARENT_FOLDER` (default `General`),
`MEETING_NOTES_SITE` (default `umycsbio.sharepoint.com:/sites/UmycsBV`), `MEETING_NOTES_FOLDER` (default `Meetings`).
