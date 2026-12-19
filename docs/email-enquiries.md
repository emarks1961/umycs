# Outlook "Enquiry" category: handle an email like a website request

Give a client's email the Outlook category **Enquiry** (in any mailbox listed in `MAILBOXES`). Within 15 minutes
`netlify/functions/email-enquiries.mjs` handles it exactly like a request from the website contact form
(`netlify/lib/handle-request.mjs`, shared with `submission-created`):

1. Claude reads the email: name, company, country, the products asked about (names from the portfolio) and what is
   asked: More information, Product samples, A quotation and/or Technical support (with the technical question,
   process conditions and target). Everything is written in English.
2. CRM: the company (new Prospect if unknown) and contact are found or created, and an Interaction **Email in**
   ("Email enquiry ...") with a follow-up in 2 days is logged. USA and Canada go to CRM USA, the rest to CRM & Sales.
3. A quotation becomes an **Offers** row (Source "Email enquiry"), finished with Prepare offer as usual. Information or
   samples get a reply draft (subject "Re: <original subject>") in PJ's mailbox (EU) or info@ (USA), with datasheets
   and the sample table. Technical support opens a **Technical Service** case (EU).
4. A card is posted in the team's Teams channel ("Email enquiry from ... (to <mailbox>)").
5. The email gets the extra category **Enquiry handled**; the Message-ID is kept in the Interaction, so an email is
   never handled twice and the hourly email logger does not log it again.

One enquiry is handled per run (every 15 minutes, at :07, :22, :37 and :52), so several tagged emails take a few runs.

## Setup
- Outlook: create the categories **Enquiry** (and optionally **Enquiry handled**, which is otherwise added automatically)
  in the mailboxes that receive enquiries.
- No new Netlify variables: it uses `MAILBOXES`, the Microsoft variables (Mail.ReadWrite for the category and drafts),
  `SEATABLE_TOKEN_EU/USA`, `SEATABLE_TOKEN_TS`, `TEAMS_WEBHOOK_EU/USA` and `ANTHROPIC_API_KEY`.
- Optional: `ENQUIRY_CATEGORY` (default Enquiry), `ENQUIRY_LOOKBACK_DAYS` (7), `DRY_RUN=1`.
