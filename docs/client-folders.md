# Client folders in Teams, created from the CRM

The Netlify scheduled function `website/netlify/functions/client-folders.mjs` runs every hour (at minute 20).
For every customer in the CRM with **Type = Client** and an empty **SharePoint folder**, it:

1. creates a folder with the customer's name in the team's **General** channel files
   (CRM & Sales -> team *Umycs Clients*, CRM USA -> team *Umycs USA*), with the subfolders
   `01 Correspondence`, `02 Meeting notes`, `03 Quotes and contracts`, `04 Technical documents`;
   if the folder exists already, it is reused;
2. writes the folder link into the customer's **SharePoint folder** column.

Find it in Teams: team > **General** > **Files** > customer name, or click the link in the CRM.
Prospects get no folder; change Type to **Client** when they become one. Changing the name later does not rename the folder.

Client meeting notes go in `02 Meeting notes` of that folder.

## One-time setup

1. **Microsoft Entra** > App registrations > *Umycs meeting notes (Make)* > API permissions > Add a permission >
   Microsoft Graph > **Application permissions** > **Sites.ReadWrite.All** > Add, then **Grant admin consent for Umycs BV**.
   (The same app and secret as the email logger; no new secret needed.)
2. Merge the pull request. The SeaTable tokens and Microsoft variables of the email logger are reused.
3. Test: set `DRY_RUN` = `1`, then Netlify > Logs > Functions > **client-folders** > *Run now*, and check the log.
   Remove `DRY_RUN` afterwards (the email logger reads it too).

Optional variables: `CLIENT_SITE_EU` (default `umycsbio.sharepoint.com:/sites/UmycsClients`),
`CLIENT_SITE_USA` (default `umycsbio.sharepoint.com:/sites/UmycsUSA`), `CLIENT_PARENT_FOLDER` (default `General`).
