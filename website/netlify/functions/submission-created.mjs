// Runs automatically for every verified (non-spam) Netlify form submission.
// Contact form: requests from the United States or Canada go to the "CRM USA" base and the Umycs USA team,
// all other countries to "CRM & Sales" and the Umycs Clients team.
// In the chosen base it finds or creates the Customer (as Prospect) and the Contact, logs an Interaction
// "Web request" with a follow-up date 2 days later, and posts a card in the team's Teams channel.
//
// Environment variables (Netlify > Project configuration > Environment variables):
//   SEATABLE_TOKEN_EU, SEATABLE_TOKEN_USA   API tokens (read-write) of "CRM & Sales" and "CRM USA" (same as the email logger)
//   TEAMS_WEBHOOK_EU, TEAMS_WEBHOOK_USA     Teams Workflows webhook URLs ("Send webhook alerts to a channel")
//   SEATABLE_SERVER_URL                     optional, default https://cloud.seatable.io
//   SEATABLE_TOKEN_TS                       base "Technical Service": a "Technical support" request opens a case there (EU only)
//   plus the variables of netlify/lib/reply-draft-run.mjs for the proposed reply (draft in PJ's mailbox or info@)

import { fields } from '../lib/form-to-crm.mjs';
import { handleRequest } from '../lib/handle-request.mjs';

export default async (req) => {
  const { payload = {} } = await req.json();
  if (payload.form_name !== 'contact') return;
  const f = fields(payload.data);
  const { base, outcome } = await handleRequest(f, { createdAt: payload.created_at, id: payload.id });
  console.log(`submission ${payload.id} (${f.country}) -> ${base.label}: ${outcome}`);
};
