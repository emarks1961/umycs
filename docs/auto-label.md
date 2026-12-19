# Auto-label incoming emails

Netlify scheduled function `auto-label` (every 15 minutes, at :02/:17/:32/:47) reads new emails in the Inbox of every
mailbox in `MAILBOXES`. Claude decides per email which Outlook categories apply and **sets them directly** (Eric's choice):

| Category | When | What it starts |
|---|---|---|
| Technical | a process / product-use question, or a supplier answering one | technical-cases: opens or updates a case |
| Enquiry | a new request for information, samples, prices or a quotation | email-enquiries: handled like a website request |
| Private | personal mail, not Umycs business | the email logger skips it |

Newsletters, notifications, invoices and ordinary business mail get no category.

Rules:
- Emails that already have a category (set by a person) are never touched; you can always correct a category by hand.
- Mail from our own domain (`OWN_DOMAINS`, default umycs.com) is skipped.
- Each checked email gets a hidden marker (a MAPI property, not a visible category), so it is checked once.
- Up to `AUTO_LABEL_BATCH` (default 8) emails per run, in one Claude call; the rest follow the next run.
- The categories do not need to exist in a mailbox first; Outlook shows unknown ones without a colour.

Environment variables: `MAILBOXES`, `MS_TENANT_ID`, `MS_CLIENT_ID`, `MS_CLIENT_SECRET` (Graph app with Mail.ReadWrite,
already granted), `ANTHROPIC_API_KEY`. Optional: `AUTO_LABEL=0` to switch off, `AUTO_LABEL_LOOKBACK_HOURS` (default 2),
`AUTO_LABEL_BATCH`, `OWN_DOMAINS`, `DRY_RUN=1` (log only, nothing is changed).

Note: the email logger runs at :05. An email that arrives between :02 and :05 can be logged in the CRM before it is
labelled Private.
