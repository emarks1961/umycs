# Technical service cases from Outlook and Teams

Technical questions (application advice, dosage, troubleshooting) are tracked in the SeaTable base
**Technical Service** (group Sales). Most of the work happens from Outlook and Teams:

| Where | What |
|---|---|
| Outlook | Give an email the category **Technical**: within 15 minutes a case is opened, with the earlier emails of that thread. Every later email in the thread (also without the category) is added to the Case log. |
| Teams, Umycs Clients > General | A card for each new case, and for each reply from the supplier or the client, with a button that opens the case. |
| Teams tab "Technical cases" | All open cases by status, with due dates and the latest step (Umycs dashboard app). |
| Teams client channel, Dashboard tab | A "Technical cases" section with the cases of that client or supplier. |
| Website contact form | "Technical support" shows fields for application, question, process conditions and target. EU requests open a case directly; the Teams card has **Open the technical case** and **Reply to the client** (the subject links the replies to the case). |
| SeaTable | Change status, owner, due date, recommendation and outcome; add knowledge base entries. |

## How it works

`netlify/functions/technical-cases.mjs` runs every 15 minutes:

1. Reads the mailboxes in `MAILBOXES` (Graph, Mail.Read, same Entra app as the email logger).
2. A tagged email without a case opens one (status *New*). The case remembers the Outlook conversation and the
   subject, so replies in the same thread are found, also in the other mailboxes.
3. Each email becomes a Case log entry (From, To, full text, Message-ID). The step is guessed from who wrote to whom
   (client, Umycs, or a supplier = CRM client with Type Supplier or Lab) and moves the status on:
   forwarded to the supplier -> *With supplier*; asking the client for data -> *Waiting for client info*;
   answer to the client -> *Recommendation sent*; sample -> *Sample or trial*. *Solved* and *Closed* cases are never changed.
4. The supplier and the client (CRM clients and contacts, matched by email address or website domain) are linked to the case.
5. Claude summarises each email in English, corrects the step and fills **empty** case fields (question, process
   conditions, target, information needed, recommendation, application, question type, products). Text typed by a
   person is never overwritten. At most `ENRICH_MAX` (2) emails per run, so a run stays under the scheduler's limit.
6. Writes the link of the overview page into the table **Links** of the base.

Emails with the category **Private** are skipped. Duplicates are skipped by Message-ID.

The client and contact lists in the base are read-only copies of the CRM (common datasets, synced hourly), so a
new CRM client can be linked after the next sync.

## Setup (Eric)

1. SeaTable: Technical Service base > ... > Advanced > API token > add a token with **read and write** permission.
2. Netlify > Project configuration > Environment variables:
   - `SEATABLE_TOKEN_TS` = that token.
   - Optional `TEAMS_WEBHOOK_TS` for a separate Teams channel; without it the cards go to `TEAMS_WEBHOOK_EU`.
   - `ANTHROPIC_API_KEY`, `DASHBOARD_SECRET`, `MAILBOXES` and the Microsoft variables are already set.
3. Trigger a deploy (Deploys > Trigger deploy) so the new variables are used.
4. Outlook: create the category **Technical** (any colour) in each mailbox that handles technical questions
   (Categorize > Manage categories). Categories are per mailbox.
5. Teams: after the first run, copy the link in SeaTable table **Links** ("Technical cases overview (Teams tab)").
   In Umycs Clients > General click **+**, choose **Umycs dashboard**, paste the link, name the tab *Technical cases*.
   The Teams app does not need to be uploaded again.

Optional variables: `TECH_CATEGORY` (default Technical), `LOOKBACK_MINUTES` (60), `TAG_LOOKBACK_HOURS` (48),
`ENRICH_MAX` (2), `TIME_BUDGET_MS` (7000), `DRY_RUN=1` (log only, write nothing).

## Pages

- `/api/technical-cases?k=<key>`: overview of open cases (key = HMAC of `TS:overview` with `DASHBOARD_SECRET`).
- `/api/client-dashboard`: EU dashboards show the client's cases when `SEATABLE_TOKEN_TS` is set.

The USA team has no Technical Service base yet; USA dashboards are unchanged and USA technical requests from the website stay in CRM USA (the Teams card says so).
