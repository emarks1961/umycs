// Pure helpers for the automatic client channels in Teams (used by functions/client-folders.mjs).

// Teams channel names: max 50 characters, no ~ # % & * { } + / \ : < > ? | ' " , and no leading _ or . or trailing .
export function channelName(name) {
  return String(name ?? '')
    .replace(/[~#%&*{}+/\\:<>?|'",]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .replace(/^[_.]+/, '')
    .slice(0, 50)
    .replace(/\.+$/, '')
    .trim();
}

/** CLIENT_CHANNEL_TYPES, e.g. "Client,Supplier,Lab,Partner" -> Set. */
export const channelTypes = (value) => new Set(String(value ?? '').split(',').map((s) => s.trim()).filter(Boolean));

export const wantsChannel = (row, types) => types.has(String(row.Type ?? '').trim()) && Boolean(channelName(row.Name));

/** Channel id from a channel web link (.../l/channel/19%3a...%40thread.tacv2/Name?groupId=...). */
export function channelIdFromUrl(url) {
  const u = String(url ?? '');
  const m = /\/channel\/([^/?#]+)/.exec(u);
  try {
    if (m) return decodeURIComponent(m[1]);
    // Tab deep link (.../l/entity/<app>/<entity>?...&context={"channelId":"19:..."})
    const c = /[?&]context=([^&#]+)/.exec(u);
    if (c) return String(JSON.parse(decodeURIComponent(c[1])).channelId || '');
  } catch { /* not a Teams link */ }
  return '';
}

/** Link written to Clients."Teams channel": the Dashboard tab when it has a deep link, otherwise the channel. */
export const channelLink = (channel, dashboard) => dashboard?.webUrl || channel?.webUrl || '';

/** Tabs order (Graph beta sortOrderIndex, a numeric string): new index that puts the dashboard first, or null if it is. */
export function firstSortIndex(dashboard, tabs) {
  const idx = (t) => Number(t?.sortOrderIndex);
  const others = tabs.filter((t) => t.id !== dashboard?.id && Number.isFinite(idx(t)));
  if (!dashboard || !others.length) return null;
  const min = Math.min(...others.map(idx));
  if (Number.isFinite(idx(dashboard)) && idx(dashboard) < min) return null;
  return String(Math.max(0, min - 100));
}

/** The existing channel for a CRM row: the stored link first, otherwise the same name (case-insensitive). */
export function findChannel(row, channels) {
  const id = channelIdFromUrl(row['Teams channel']);
  const byId = id && channels.find((c) => c.id === id);
  if (byId) return byId;
  const n = channelName(row.Name).toLowerCase();
  return channels.find((c) => String(c.displayName).toLowerCase() === n) || null;
}

export const WEBSITE_APP = 'com.microsoft.teamspace.tab.web';

/** Website tab body (Client folder, CRM). */
export const websiteTab = (displayName, url) => ({
  displayName,
  'teamsApp@odata.bind': `https://graph.microsoft.com/v1.0/appCatalogs/teamsApps/${WEBSITE_APP}`,
  configuration: { entityId: null, contentUrl: url, websiteUrl: url, removeUrl: null },
});

/** Umycs dashboard tab body (custom app, catalog id from the team's installed apps). */
export const dashboardTab = (catalogAppId, url, rowId) => ({
  displayName: 'Dashboard',
  'teamsApp@odata.bind': `https://graph.microsoft.com/v1.0/appCatalogs/teamsApps/${catalogAppId}`,
  configuration: { entityId: `umycs-dashboard-${rowId}`, contentUrl: url, websiteUrl: url, removeUrl: null },
});
