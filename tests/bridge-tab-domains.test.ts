import { describe, it, expect } from 'vitest';
import { BRIDGE_TRUST_DOMAINS, SHAREPOINT_DOMAIN, withBridgeScope } from '../src/bridge-scope.js';

describe('withBridgeScope tab domains', () => {
  it('matches the Teams tab plus any SharePoint tab, so opening the file can feed the capture', () => {
    const scoped = withBridgeScope({}, {}, ['contoso-my.sharepoint.com']);
    // Teams (the chat/search/recap captures read its requests) and the family
    // SharePoint domain, so an authenticated request a SharePoint tab makes —
    // the user opening the file — is also snapshottable. The family domain, not
    // a concrete host, because every tabDomain must be one of `domains`.
    expect(scoped.tabDomains).toEqual(['teams.cloud.microsoft', SHAREPOINT_DOMAIN]);
    expect(scoped.domains).toEqual([...BRIDGE_TRUST_DOMAINS]);
  });

  it('is the same whether or not a SharePoint host is known yet', () => {
    expect(withBridgeScope({}, {}).tabDomains).toEqual(['teams.cloud.microsoft', SHAREPOINT_DOMAIN]);
  });

  it('every tabDomain is one of the declared domains (the bridge validator requires it)', () => {
    const scoped = withBridgeScope({}, {}, ['contoso-my.sharepoint.com']);
    for (const t of scoped.tabDomains) expect(scoped.domains).toContain(t);
  });
});
