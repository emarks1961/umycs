import { test } from 'node:test';
import assert from 'node:assert/strict';
import { channelName, channelTypes, wantsChannel, channelIdFromUrl, findChannel, websiteTab, dashboardTab } from '../client-channels.mjs';

test('channelName removes characters Teams refuses and limits length', () => {
  assert.equal(channelName('Smith & Sons, Ltd.'), 'Smith Sons Ltd');
  assert.equal(channelName('_A/B:C'), 'A B C');
  assert.equal(channelName('x'.repeat(60)).length, 50);
  assert.equal(channelName('  '), '');
});

test('wantsChannel follows CLIENT_CHANNEL_TYPES', () => {
  const t = channelTypes('Client, Supplier,Lab,Partner');
  assert.ok(wantsChannel({ Name: 'Acme', Type: 'Client' }, t));
  assert.ok(!wantsChannel({ Name: 'Acme', Type: 'Prospect' }, t));
  assert.ok(!wantsChannel({ Name: 'Acme' }, t));
  assert.ok(!wantsChannel({ Name: '', Type: 'Client' }, t));
});

test('channel id from web link and matching', () => {
  const url = 'https://teams.microsoft.com/l/channel/19%3aabc123%40thread.tacv2/Acme?groupId=g&tenantId=t';
  assert.equal(channelIdFromUrl(url), '19:abc123@thread.tacv2');
  const chans = [{ id: '19:abc123@thread.tacv2', displayName: 'Acme Old' }, { id: '19:x@thread.tacv2', displayName: 'Proquiga' }];
  assert.equal(findChannel({ Name: 'Acme', 'Teams channel': url }, chans).displayName, 'Acme Old');
  assert.equal(findChannel({ Name: 'proquiga' }, chans).id, '19:x@thread.tacv2');
  assert.equal(findChannel({ Name: 'New one' }, chans), null);
});

test('tab bodies', () => {
  assert.match(websiteTab('CRM', 'https://x')['teamsApp@odata.bind'], /com\.microsoft\.teamspace\.tab\.web$/);
  const d = dashboardTab('cat-1', 'https://d', 'row1');
  assert.equal(d.configuration.entityId, 'umycs-dashboard-row1');
  assert.match(d['teamsApp@odata.bind'], /teamsApps\/cat-1$/);
});

test('Dashboard tab deep link and first-tab order', async () => {
  const { channelLink, firstSortIndex } = await import('../client-channels.mjs');
  const ctx = encodeURIComponent(JSON.stringify({ subEntityId: null, channelId: '19:abc123@thread.tacv2' }));
  const tabUrl = `https://teams.microsoft.com/l/entity/app/umycs-dashboard-r1?webUrl=x&label=Dashboard&context=${ctx}`;
  assert.equal(channelIdFromUrl(tabUrl), '19:abc123@thread.tacv2');
  assert.equal(findChannel({ Name: 'Renamed', 'Teams channel': tabUrl }, [{ id: '19:abc123@thread.tacv2', displayName: 'Acme' }]).displayName, 'Acme');
  assert.equal(channelLink({ webUrl: 'ch' }, { webUrl: 'tab' }), 'tab');
  assert.equal(channelLink({ webUrl: 'ch' }, { webUrl: '' }), 'ch');
  const tabs = [{ id: 'f', sortOrderIndex: '10100' }, { id: 'c', sortOrderIndex: '10200' }, { id: 'd', sortOrderIndex: '10300' }];
  assert.equal(firstSortIndex(tabs[2], tabs), '10000');
  assert.equal(firstSortIndex({ id: 'd', sortOrderIndex: '10000' }, [...tabs.slice(0, 2), { id: 'd', sortOrderIndex: '10000' }]), null);
  assert.equal(firstSortIndex(undefined, tabs), null);
});
