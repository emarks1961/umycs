# Website contact form to CRM and Teams

Every verified (non-spam) submission of the contact form on the website runs the Netlify function
`website/netlify/functions/submission-created.mjs`. Nothing runs in Make any more for this.

| Country chosen on the form | CRM base | Teams notification |
|---|---|---|
| United States, Canada | CRM USA | Umycs USA > Sales |
| Any other country | CRM & Sales | Umycs Clients > General |

In the chosen base the function:

1. finds the Customer by company name or email domain (free-mail domains such as gmail.com are ignored), or creates it as a **Prospect**;
2. finds the Contact by email, or creates it and links it to the Customer;
3. adds an Interaction **Web request** with the requested options and products, and a **Follow-up date** 2 days later (so it shows in "Follow-ups due");
4. posts a card in the team's Teams channel with the details, a button to the CRM base and a "Reply by email" button.

If the CRM write fails, the Teams card says so, and the details are still in Netlify > Forms.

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

### 3. Remove the old notifications
Netlify > umycs > Project configuration > Notifications > Emails and webhooks > Form submission notifications:
delete the **email** notification to eric.marks@umycs.com and the **outgoing webhook** to Make (hook.eu1.make.com).
The Make scenario "Website contact form to SeaTable CRM" is switched off.

## Who gets notified
Workflows posts the card in the channel. Team members see it in the channel; to get an alert for every new post,
each member sets the channel's bell to **All activity** (channel ... > Channel notifications).
