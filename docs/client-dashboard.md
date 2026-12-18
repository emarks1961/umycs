# Client dashboard in Teams

One page per client with the key CRM information. It is meant as a **Website tab** in the client's Teams channel.

The page is built live from the CRM on every load:
- client details and links to the client folder, the CRM and the client's website
- key figures: open opportunities, open pipeline value, follow-ups due, last contact, interactions in the last 30 days
- follow-ups (overdue ones in red), contacts, opportunities, offers (through the client's contacts) and the 15 latest interactions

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
3. For each client channel in Teams: **+** > **Apps** > **Website**, name it "Dashboard" and paste the client's Dashboard link from the CRM.
