# Website contact form to CRM and Teams

Every verified (non-spam) submission of the contact form on the website runs the Netlify function
`website/netlify/functions/submission-created.mjs`. Nothing runs in Make any more for this.

| Country chosen on the form | CRM base | Teams notification |
|---|---|---|
| United States, Canada | CRM USA | Umycs USA > Sales |
| Any other country | CRM & Sales | Umycs Clients > General |

Before the products the form asks for the **Application area(s)**: the industries from the PDM portfolio
(several can be ticked). Ticking areas filters the product list to those industries (nothing ticked shows all).
The areas are sent as field `industry` (comma-joined), shown in the Interaction notes and the Teams message, and
used as the case Application for technical support.

In the chosen base the function:

1. finds the Customer by company name or email domain (free-mail domains such as gmail.com are ignored), or creates it as a **Prospect**;
2. finds the Contact by email, or creates it and links it to the Customer;
3. adds an Interaction **Web request** with the requested options and products, and a **Follow-up date** 2 days later (so it shows in "Follow-ups due");
4. posts a card in the team's Teams channel with the details, a button to the CRM base and a "Reply by email" button.

5. prepares a **proposed reply** and saves it as a **draft in the team's mailbox** (nothing is sent automatically): **pj.heijkoop@umycs.com** for Umycs Clients (CRM & Sales), **info@umycs.com** for Umycs USA (later Ryan; set `REPLY_MAILBOX_USA`).
   - cover text written by Claude from the customer's message (no prices or promises in it);
   - **More information**: the datasheet PDFs of the selected products are attached, taken from the PDM (TPDS view, column *Document*);
   - **Product samples**: a sample list (0.25 kg per product) and a request for the delivery address;
   - **A quotation**: a table with the price per kg from the PDM Financial view; products without a price show *[price to be confirmed]*.
   The Teams card has a **Review draft reply** button and lists what is still missing (prices, datasheets).
   Open the draft in Outlook (that mailbox > Drafts), check and edit it, then press Send. The email logger records the sent reply in the CRM.

If the CRM write or the draft fails, the Teams card says so, and the details are still in Netlify > Forms.

### Datasheets in the PDM
The PDM script **Generate_TPDS** now also saves every generated PDF in the TPDS view's *Document* column, and attaches
PDFs it finds in the OneDrive folder for rows that have none. Rows whose PDF is missing on OneDrive need *Generate document*
ticked once (this uses DocuGenerate credits).

## One-time setup (Eric)

### 1. Two Teams webhooks (Workflows)
Do this twice: in **Umycs Clients > General** and in **Umycs USA > Sales**.

1. In Teams, hover over the channel name, click **...** > **Workflows**.
2. Choose the template **Send webhook alerts to a channel** (also called "Post to a channel when a webhook request is received").
3. Keep the team and channel as shown, click **Add workflow**.
4. Copy the URL that is shown at the end. Treat it like a password.

### 2. Netlify environment variables
Netlify > umycs > Project configuration > Environment variables > Add a variable:

| Key | Value |
|---|---|
| `TEAMS_WEBHOOK_EU` | URL from Umycs Clients > General |
| `TEAMS_WEBHOOK_USA` | URL from Umycs USA > Sales |

`SEATABLE_TOKEN_EU` and `SEATABLE_TOKEN_USA` are already there (the email logger uses them too).
Then **Deploys > Trigger deploy > Deploy project** so the function picks up the new variables.

### 3. Proposed replies (draft in PJ's mailbox or info@)
1. **Entra admin centre > App registrations > "Umycs meeting notes (Make)" > API permissions > Add a permission >
   Microsoft Graph > Application permissions > Mail.ReadWrite**, then **Grant admin consent**.
   (The app then can create drafts in any mailbox; the code uses `REPLY_MAILBOX_EU`, default pj.heijkoop@umycs.com, and `REPLY_MAILBOX_USA`, default info@umycs.com.)
2. Netlify environment variables:

| Key | Value |
|---|---|
| `ANTHROPIC_API_KEY` | your Anthropic API key (console.anthropic.com > API keys) |
| `SEATABLE_API_TOKEN` | read-only API token of the PDM base (may already exist for the website build) |

Without `ANTHROPIC_API_KEY` the draft uses a standard cover text.

### 4. Remove the old notifications
Netlify > umycs > Project configuration > Notifications > Emails and webhooks > Form submission notifications:
delete the **email** notification to eric.marks@umycs.com and the **outgoing webhook** to Make (hook.eu1.make.com).
The Make scenario "Website contact form to SeaTable CRM" is switched off.

## Who gets notified
Workflows posts the card in the channel. Team members see it in the channel; to get an alert for every new post,
each member sets the channel's bell to **All activity** (channel ... > Channel notifications).


## Prepare offer from the CRM (own initiative)

Each CRM base (CRM & Sales, CRM USA) has a table **Offers**: pick a **Contact**, the **Products**, what to
**Send** (More information / Product samples / A quotation) and optional **Notes** for the email text, then
click **Prepare offer**. The button opens `/api/prepare-offer?b=EU|USA&id=<Offer>`
(netlify/functions/prepare-offer.mjs), which creates the same kind of draft as a website request in the
team's mailbox, logs an "Email out" interaction with a follow-up in a week, posts a card in the Teams channel
and sets the offer's Status to "Draft created". A row is processed once; set Status back to "New" to redo it.

## Quotation templates

`website/netlify/assets/quotation-template-eu.docx` (Umycs BV, PJ) and `quotation-template-usa.docx`
(for now a copy; later Ryan's name and the USA office). After editing one, run
`node scripts/embed-quotation-template.mjs` in `website/` and commit both files.

## Quotations: delivery terms, freight and currency

A website request that asks for **A quotation** gets no immediate draft. Instead the function adds a row to
**Offers** (Source "Website request", the customer's products, options and message, Status New) and the Teams
card links to it. The team fills in **Delivery terms** (Incoterms 2020) and **Cost of freight**, then clicks
**Prepare offer**: one draft with the datasheets, sample list and the Word quotation, all filled in.

Umycs Clients quotes in euro (PDM Financial view `Price (EUR/kg)`), Umycs USA in US dollars
(`Price (USD/kg)`, to be filled in the PDM; empty prices show as "to be confirmed").

## Technical support requests

The option **Technical support** shows extra fields (question, process conditions, target; the question is
required) and repeats the ticked application areas. The request is logged in the CRM as usual. For EU requests a case is also opened in the base
**Technical Service** (needs `SEATABLE_TOKEN_TS`), with a 3-day due date and a first Case log entry. No reply draft is
made when only technical support is asked. See docs/technical-cases.md.
