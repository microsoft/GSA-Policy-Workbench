import { describe, expect, it } from 'vitest';
import type { ForwardingProfile, ForwardingRule } from '../../src/model/definitions/ForwardingProfile.definition';
import type { SecurityProfile } from '../../src/model/definitions/SecurityProfile.definition';
import { matchSegmentDestination, type SegmentRow } from '../../src/ui/private/privateAccessRows';
import { evaluateAcquisition, resolveEffective } from '../../src/ui/whatif/effectivePolicy';

function fqdnRule(value: string, action = 'forward'): ForwardingRule {
  return {
    id: `${action}-${value}`,
    name: `${action} ${value}`,
    action,
    ruleType: 'fqdn',
    protocol: 'tcp',
    ports: ['80', '443'],
    destinations: [{ '@odata.type': '#microsoft.graph.networkaccess.fqdn', value }],
  };
}

function internetProfile(rules: ForwardingRule[] = [fqdnRule('*')]): ForwardingProfile {
  return {
    id: 'internet',
    name: 'Internet Access',
    trafficForwardingType: 'internet',
    state: 'enabled',
    policies: [{
      id: 'default-acquire-link',
      state: 'enabled',
      policy: { id: 'default-acquire', name: 'Default Acquire', policyRules: rules },
    }],
  };
}

function segment(destinationHost: string, destinationType = 'fqdn'): SegmentRow {
  return {
    id: 'segment',
    destinationHost,
    destinationType,
    destinationTypeLabel: destinationType,
    ports: '443',
    protocol: 'tcp',
    action: 'forward',
    breadth: 'granular',
    isDnsSuffix: destinationType === 'dnsSuffix',
    hasPort53: false,
    widePorts: false,
  };
}

describe('configured FQDN wildcards', () => {
  it.each([
    ['*', 'example.test', 'fqdn'],
    ['*.example.test', 'app.example.test', 'fqdn'],
    ['*.example.test', ' HTTPS://APP.EXAMPLE.TEST/path ', 'fqdn'],
    ['app.example.test', '*.example.test', 'fqdn'],
    ['app.example.test', 'app.example.test', 'fqdn'],
    ['*.example.test', 'unrelated.test', null],
    ['*.example.test', 'app.example.test.unrelated.test', null],
    ['app.example.test', 'other.example.test', null],
    ['*', '2001:db8::1', null],
    ['*', '[2001:db8::1]', null],
    ['*', '', null],
    ['*', 'a'.repeat(254), null],
  ])('segment %s against query %s returns %s', (host, query, expected) => {
    expect(matchSegmentDestination(segment(host), query)).toBe(expected);
  });

  it('preserves DNS-suffix searches and IP/FQDN separation', () => {
    expect(matchSegmentDestination(segment('example.test', 'dnsSuffix'), 'app.example.test')).toBe('dns-suffix');
    expect(matchSegmentDestination(segment('example.test', 'dnsSuffix'), '*.example.test')).toBe('dns-suffix');
    expect(matchSegmentDestination(segment('*'), '203.0.113.8')).toBeNull();
    expect(matchSegmentDestination(segment('0.0.0.0/0', 'ipRangeCidr'), 'example.test')).toBeNull();
    expect(matchSegmentDestination(segment('0.0.0.0/0', 'ipRangeCidr'), '203.0.113.8')).toBe('cidr');
    expect(matchSegmentDestination(segment('203.0.113.8', 'ip'), '203.0.113.0/24')).toBe('ip');
  });
});

describe('Default Acquire What-If analysis', () => {
  it.each(['example.test', 'https://example.test/path', '203.0.113.8', 'https://203.0.113.8:443/path'])(
    'recognizes the catch-all for %s without a traffic-escape warning',
    (destination) => {
      const profile = internetProfile([
        fqdnRule('*'),
        {
          id: 'ipv4-catch-all',
          action: 'forward',
          ruleType: 'ipSubnet',
          protocol: 'tcp',
          ports: ['80', '443'],
          destinations: [{ '@odata.type': '#microsoft.graph.networkaccess.ipSubnet', value: '0.0.0.0/0' }],
        },
      ]);
      const result = resolveEffective([], [], { destination }, [profile]);
      expect(result.acquisition).toMatchObject({
        verdict: 'forwarded',
        isEscape: false,
        match: { action: 'forward', serviceGroup: 'Default Acquire' },
      });
    },
  );

  it.each([
    ['app.example.test', 'app.example.test'],
    ['*.example.test', 'app.example.test'],
    ['app.example.test', 'https://app.example.test:443/path'],
    ['*.example.test', 'https://app.example.test:443/path'],
    ['app.example.test', 'https://app.example.test/24'],
    ['app.example.test', 'https://app.example.test?query=1#fragment'],
  ])(
    'keeps bypass %s ahead of Default Acquire for %s regardless of link order',
    (bypassDestination, query) => {
      const profile = internetProfile();
      profile.policies!.push({
        id: 'custom-bypass-link',
        state: 'enabled',
        policy: {
          id: 'custom-bypass',
          name: 'Custom Bypass',
          policyRules: [fqdnRule(bypassDestination, 'bypass')],
        },
      });
      for (const policies of [profile.policies!, [...profile.policies!].reverse()]) {
        expect(evaluateAcquisition([{ ...profile, policies }], 'internet', query)).toMatchObject({
          verdict: 'bypassed',
          isEscape: true,
          match: { action: 'bypass', serviceGroup: 'Custom Bypass' },
        });
        expect(evaluateAcquisition([{ ...profile, policies }], 'internet', 'unrelated.test')).toMatchObject({
          verdict: 'forwarded',
          isEscape: false,
        });
      }
    },
  );

  it('does not turn a nonmatch, disabled profile or missing capture into acquisition', () => {
    expect(evaluateAcquisition([internetProfile([fqdnRule('*.example.test')])], 'internet', 'unrelated.test'))
      .toMatchObject({ verdict: 'unmatched', isEscape: true });
    expect(evaluateAcquisition([{ ...internetProfile(), state: 'disabled' }], 'internet', 'example.test'))
      .toMatchObject({ verdict: 'disabled', isEscape: true });
    expect(evaluateAcquisition([internetProfile([])], 'internet', 'example.test'))
      .toMatchObject({ verdict: 'unknown', isEscape: false });
    expect(evaluateAcquisition([], 'internet', 'example.test'))
      .toMatchObject({ verdict: 'unknown', isEscape: false });
  });

  it.each([
    'https://proxy.example.test:8443/path',
    'https://proxy.example.test:8443?query=1#fragment',
  ])('preserves URL-rule matching for %s', (url) => {
    const profile = internetProfile([{
      id: 'url-with-port',
      action: 'forward',
      ruleType: 'url',
      destinations: [{
        '@odata.type': '#microsoft.graph.networkaccess.url',
        value: url,
      }],
    }]);
    expect(evaluateAcquisition([profile], 'internet', url))
      .toMatchObject({ verdict: 'forwarded', isEscape: false, match: { ruleId: 'url-with-port' } });
    expect(evaluateAcquisition([profile], 'internet', 'https://proxy.example.test:8444/path'))
      .toMatchObject({ verdict: 'unmatched', isEscape: true });
  });

  it('treats a disabled service group as bypass without changing captured rules', () => {
    const disabled = internetProfile();
    disabled.policies![0].state = 'disabled';
    const original = structuredClone(disabled);
    expect(evaluateAcquisition([disabled], 'internet', 'example.test'))
      .toMatchObject({
        verdict: 'bypassed',
        isEscape: true,
        match: { action: 'bypass', serviceGroup: 'Default Acquire' },
      });
    expect(disabled).toEqual(original);
  });

  it('preserves higher-precedence workload matching before the Internet catch-all', () => {
    const m365 = {
      ...internetProfile([fqdnRule('*.example.test')]),
      id: 'm365',
      name: 'Microsoft 365',
      trafficForwardingType: 'm365',
    };
    expect(evaluateAcquisition([internetProfile(), m365], 'internet', 'app.example.test'))
      .toMatchObject({ verdict: 'forwarded', isEscape: false, preemptedBy: 'm365' });
  });

  it('keeps acquisition separate from the cloud filtering decision', () => {
    const profiles: SecurityProfile[] = [{
      id: 'baseline',
      name: 'Baseline',
      priority: 65000,
      policies: [{
        id: 'block-link',
        state: 'enabled',
        policy: {
          '@odata.type': '#microsoft.graph.networkaccess.webContentFilteringPolicy',
          id: 'block-policy',
          name: 'Block example',
          action: 'block',
          policyRules: [{
            id: 'block-rule',
            ruleType: 'fqdn',
            destinations: [{ '@odata.type': '#microsoft.graph.networkaccess.fqdn', value: 'example.test' }],
          }],
        },
      }],
    }];
    const result = resolveEffective(profiles, [], { destination: 'example.test' }, [internetProfile()]);
    expect(result.acquisition).toMatchObject({ verdict: 'forwarded', isEscape: false });
    expect(result.winner?.policy.action).toBe('block');
  });
});
