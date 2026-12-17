# Automatic email logging to the CRM

The Netlify scheduled function `website/netlify/functions/email-to-crm.mjs` runs every hour (at minute 5).
It reads **Inbox** and **Sent Items** of the Umycs mailboxes and writes every email to or from a known
client into the **Interactions** table of the right CRM base:

| Email | Result |
|---|---|
| From a client to us | Interaction "Email in" |
| From us to a client (also when a colleague is in cc) | Interaction "Email out" |
| Only between colleagues, newsletters, unknown senders | skipped |
| Outlook category **Private**, or sensitivity Private / Confidential | skipped |
| Already logged (same Message-ID) | skipped |

**Who is a known client?** A sender or recipient whose address is the `email` of a Contact, or whose domain
matches the `Company website` of a Customer (for example `info@oenobiotech.com` matches `www.oenobiotech.com`).
Free-mail addresses (gmail, outlook.com, ...) only match an exact Contact email.
So: **fill in Company website for every customer and email for every contact.**

Clients in **CRM USA** get their emails in CRM USA; all others in **CRM & Sales**.
The Interaction gets the subject, the new part of the email text (quoted history removed, max 1,500 characters),
the date, links to the Customer and Contact, and in Notes the mailbox, From, To and Message-ID.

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
