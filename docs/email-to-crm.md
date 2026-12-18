# Automatic email logging to the CRM

The Netlify scheduled function `website/netlify/functions/email-to-crm.mjs` runs every hour (at minute 5).
It reads all **received mail** (Inbox and every folder mail is filed into, except Deleted Items, Junk and Drafts) and **Sent Items** of the Umycs mailboxes and writes every email to or from a known
client into the **Interactions** table of the right CRM base:

| Email | Result |
|---|---|
| From a client to us | Interaction "Email in" |
| From us to a client (also when a colleague is in cc) | Interaction "Email out" |
| Only between colleagues, newsletters, unknown senders | skipped |
| Outlook category **Private** | skipped |
| Already logged (same Message-ID) | skipped |

**Who is a known client?** A sender or recipient whose address is the `email` of a Contact, or whose domain
matches the `Company website` of a Customer (for example `info@oenobiotech.com` matches `www.oenobiotech.com`).
Free-mail addresses (gmail, outlook.com, ...) only match an exact Contact email.
So: **fill in Company website for every customer and email for every contact.**

Clients in **CRM USA** get their emails in CRM USA; all others in **CRM & Sales**.
The Interaction gets the subject, the new part of the email text (quoted history removed, max 1,500 characters),
the date, links to the Customer and Contact, and in Notes the mailbox, From, To and Message-ID.

## Contact details from email signatures

When `ANTHROPIC_API_KEY` is set (the same key as the reply drafts), every incoming client email is also read by
Claude for the sender's **signature**:

| Signature shows | CRM |
|---|---|
| Name, job title, phone (or mobile) | fills **Name**, **Title**, **phone** of the Contact when empty |
| Address, country, website | fills **Address**, **Country**, **Company website** of the Customer when empty (website only if it is the sender's own email domain) |
| A value that differs from the CRM | **not changed**; listed under "Check (not changed)" in the Interaction's Notes |
| A new person at a known customer domain (e.g. a new colleague of a client) | a **new Contact** is created and linked to that Customer |

Existing CRM values are never overwritten, so a person stays in charge of corrections. Free-mail senders
(gmail, outlook.com, ...) never create new contacts, and neither do no-reply/newsletter addresses.
Every change is written in the Interaction's Notes ("Contact filled from the signature: ...").
Switch it off with `SIGNATURE_UPDATES` = `0`. With `DRY_RUN=1` the planned changes are only logged.
Cost: one small Claude call per client sender per hour, roughly 1 euro cent per email.

## One-time setup

1. **Microsoft Entra** (admin centre > App registrations > *Umycs meeting notes (Make)*):
   - API permissions > Add a permission > Microsoft Graph > Application permissions > **Mail.Read** > Add,
     then **Grant admin consent for Umycs BV**.
   - Certificates & secrets > New client secret, description "Netlify email logger". Copy the **Value**.
2. **SeaTable**: in base *CRM & Sales* and in base *CRM USA*: base menu (…) > Advanced > API Token >
   add a token named "Netlify email logger" with **Read-Write** permission. Copy both tokens.
3. **Netlify** (project *umycs* > Project configuration > Environment variables), scope Functions:

   | Key | Value |
   |---|---|
   | `MS_TENANT_ID` | `89163d46-54fe-4ede-95d2-885f4aaf21c4` |
   | `MS_CLIENT_ID` | `3ff4b282-a9e9-44a5-a8ca-a357cdfca84e` |
   | `MS_CLIENT_SECRET` | the secret Value from step 1 (mark as secret) |
   | `MAILBOXES` | `eric.marks@umycs.com,bill.vanreusel@umycs.com,pj.heijkoop@umycs.com,ryan.simmons@umycs.com,info@umycs.com,documents@umycs.com` |
   | `SEATABLE_TOKEN_EU` | token of *CRM & Sales* (mark as secret) |
   | `SEATABLE_TOKEN_USA` | token of *CRM USA* (mark as secret) |
   | `DRY_RUN` | `1` for the first test, then delete it |

4. Merge the pull request. After the deploy: Netlify > Logs > Functions > **email-to-crm** > *Run now*,
   and read the log line `email-to-crm since ...: {"emails":..,"written":..}`. With `DRY_RUN=1` it only
   lists what it would write. When that looks right, delete `DRY_RUN` and redeploy.

Optional: limit the app to the Umycs mailboxes only with an Exchange
[RBAC for Applications](https://learn.microsoft.com/exchange/permissions-exo/application-rbac) scope
(PowerShell). Without it, Mail.Read app permission can read every mailbox in the tenant (there are only these six).

## Costs

One run takes a few seconds; 720 runs a month use about 10 of the 300 free Netlify credits.
No Make operations are used.

## Tell the team

Client emails are copied into the CRM automatically. Use the Outlook category **Private** for an email that
should stay out of the CRM (set it before the next full hour).

## One-off catch-up for a mailbox

To log older emails once (for example after a new colleague starts, or when the logger goes live), set in Netlify:
`BACKFILL_MAILBOXES` (comma-separated), `BACKFILL_SINCE` (ISO date, e.g. `2026-11-18T00:00:00Z`) and
`BACKFILL_UNTIL` (ISO date). Until `BACKFILL_UNTIL` has passed, those mailboxes are read from `BACKFILL_SINCE`
(up to 500 emails per folder); the Message-ID check prevents double entries. Environment changes take effect
after the next deploy. Remove the three variables afterwards.
