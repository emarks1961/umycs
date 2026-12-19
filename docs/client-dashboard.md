# Client dashboard in Teams

One page per client with the key CRM information, shown **inside Teams** as a tab in the client's channel through the small
Umycs Teams app in `teams-app/`. (A plain Website tab opens in the browser: new Teams no longer embeds websites.)

The page is built live from the CRM on every load:
- client details and links to the client folder, the CRM and the client's website
- key figures: open opportunities, open pipeline value, follow-ups due, last contact, interactions in the last 30 days
- follow-ups (overdue ones in red), contacts, opportunities, offers (through the client's contacts) and the 15 latest interactions

Sections follow the client's **Type** in the CRM (`SECTIONS_BY_TYPE` in `netlify/lib/client-dashboard.mjs`):

| Type | Shown |
|---|---|
| Client, Prospect | everything |
| Supplier, Lab | follow-ups, contacts, technical cases, interactions (no opportunities, offers or pipeline figures; "Open technical cases" instead) |
| Partner | everything except offers |
| no Type / other | everything |

A section that is left out still appears when it has rows, so nothing in the CRM is ever hidden.

Address: `https://<site>/api/client-dashboard?b=EU|USA&id=<Clients row id>&k=<key>`.

## Protection

Each client has its own secret key in the link. The key is calculated from `DASHBOARD_SECRET`, so nothing is stored.
Anyone who has the link can see that one client's page, so only share it inside Teams and the CRM.
The page is not indexed by search engines and is never cached.
To revoke all links, change `DASHBOARD_SECRET`. The next hourly client-folders run writes the new links into the CRM.
Then the Teams tabs have to be updated too.

## Setup (once)

1. Netlify > Project configuration > Environment variables: add `DASHBOARD_SECRET` with a long random value
   (for example the output of `openssl rand -base64 32`). Then trigger a deploy.
2. Within the hour, the client-folders function fills the new column **Dashboard** in the Clients table of both CRMs.
3. Upload the Teams app once: Teams admin centre > Teams apps > Manage apps > **Upload new app** >
   `teams-app/umycs-dashboard-teams-app.zip`. Then open the app "Umycs dashboard" and make it available to everyone.
4. For each client channel in Teams: **+** > **Apps** > search **Umycs dashboard** > paste the client's Dashboard link
   from the CRM > **Save**.

To change the app (name, icons), edit `teams-app/manifest.json`, raise `version`, zip `manifest.json`, `color.png` and
`outline.png` again and upload it as an update of the same app. The tab's setup page is `website/public/teams/config.html`
(with a copy of the Microsoft Teams JavaScript library, @microsoft/teams-js 2.60.0).
