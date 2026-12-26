import { readFileSync } from 'fs';
import { describe, expect, it } from 'vitest';
import {
  buildScopesFromEndpoints,
  resolveAuthScopes,
  resolveAuthorizeScopes,
} from '../src/auth.js';

/**
 * EnviroKinetics/ms365-mcp#24, the cheaper half.
 *
 * `--blocked-tools` removes the tools but the token's scopes are derived from the
 * endpoint catalogue, so blocking send-mail still left Mail.Send on the token.
 * `graph-batch` is a passthrough that declares no scopes of its own, so a blocked
 * operation stayed fully authorized: `POST /me/sendMail` in a `$batch` subrequest
 * would succeed. Subtracting blocked tools from scope derivation does not close the
 * passthrough (that is the other half of #24) but it does mean the token cannot
 * perform the operation the operator prohibited.
 */
/** Tool names whose scope groups mention `scope`, read from the real catalogue. */
function OWNERS_OF(scope: string): string[] {
  const raw = JSON.parse(
    readFileSync(new URL('../src/endpoints.json', import.meta.url), 'utf8')
  ) as Array<Record<string, unknown>>;
  const list = Array.isArray(raw) ? raw : ((raw as never as { endpoints: [] }).endpoints ?? []);
  return list
    .filter((e) => JSON.stringify([e.scopes ?? null, e.workScopes ?? null]).includes(scope))
    .map((e) => String(e.toolName));
}

describe('blocked tools do not contribute scopes', () => {
  const SENDS = [
    'send-mail',
    'send-draft-message',
    'send-shared-mailbox-mail',
    'reply-shared-mailbox-mail',
    'reply-all-shared-mailbox-mail',
    'forward-shared-mailbox-mail',
    'reply-mail-message',
    'reply-all-mail-message',
    'forward-mail-message',
    // Upstream v0.148.0 (6ea0428). POST /users/{id}/messages/{id}/send: the
    // shared-mailbox twin of send-draft-message, so it belongs in "every send tool".
    'send-shared-mailbox-draft',
  ];
  const BLOCKED = `^(${SENDS.join('|')})$`;

  it('drops Mail.Send when every send tool is blocked', () => {
    const withSends = buildScopesFromEndpoints(true, undefined, false);
    const withoutSends = buildScopesFromEndpoints(true, undefined, false, false, BLOCKED);

    expect(withSends).toContain('Mail.Send');
    expect(withoutSends).not.toContain('Mail.Send');
  });

  it('keeps the scopes the remaining tools still need', () => {
    const scopes = buildScopesFromEndpoints(true, undefined, false, false, BLOCKED);
    // Drafting still has to work: create-draft-email needs mailbox write access.
    expect(scopes).toContain('Mail.ReadWrite');
    // Unrelated surfaces must be untouched.
    expect(scopes.some((s) => s.startsWith('Files.'))).toBe(true);
  });

  it('is a no-op when nothing is blocked', () => {
    const a = buildScopesFromEndpoints(true, undefined, false);
    const b = buildScopesFromEndpoints(true, undefined, false, false, undefined);
    expect(b).toEqual(a);
  });

  it('applies on the allowed-scopes path too', () => {
    // resolveAuthScopes is the branch taken when --allowed-scopes is set, and it
    // derives tool scopes separately, so it needs the same subtraction.
    const withSends = resolveAuthScopes({
      orgMode: true,
      allowedScopes: 'Mail.Send Mail.ReadWrite',
    });
    const withoutSends = resolveAuthScopes({
      orgMode: true,
      allowedScopes: 'Mail.Send Mail.ReadWrite',
      blockedTools: BLOCKED,
    });

    expect(withSends).toContain('Mail.Send');
    expect(withoutSends).not.toContain('Mail.Send');
  });

  it('filters blocked extras after allowed-scope and alternative-group resolution', () => {
    const scopes = resolveAuthScopes({
      orgMode: true,
      allowedScopes: 'Mail.ReadWrite Sites.Selected',
      extraScopes: 'Mail.Send CopilotPackages.ReadWrite.All',
      blockedTools: BLOCKED,
    });

    expect(scopes).not.toContain('Mail.Send');
    expect(scopes).toContain('Mail.ReadWrite');
    expect(scopes).toContain('Sites.Selected');
    expect(scopes).toContain('CopilotPackages.ReadWrite.All');
  });

  it('filters fully qualified and broader blocked extras without dropping unrelated extras', () => {
    const scopes = resolveAuthScopes({
      orgMode: true,
      allowedScopes: 'Mail.ReadWrite',
      extraScopes:
        'https://graph.microsoft.com/Mail.Send mail.send.shared CopilotPackages.ReadWrite.All',
      blockedTools: BLOCKED,
    });

    expect(scopes.map((scope) => scope.toLowerCase())).not.toContain(
      'https://graph.microsoft.com/mail.send'
    );
    expect(scopes.map((scope) => scope.toLowerCase())).not.toContain('mail.send.shared');
    expect(scopes).toContain('CopilotPackages.ReadWrite.All');
  });

  it('ignores an invalid blocklist pattern rather than dropping every scope', () => {
    // Failing closed here would request no scopes at all and brick sign-in. The
    // guardrail that must fail closed is registration, which compileBlockedToolsRegex
    // already makes fatal at startup, so by the time scopes are built the pattern has
    // been validated.
    const scopes = buildScopesFromEndpoints(true, undefined, false, false, '([bad');
    expect(scopes.length).toBeGreaterThan(0);
    expect(scopes).toContain('Mail.Send');
  });
});

/**
 * The authorize route is the third branch, and it was the hole.
 *
 * Scope derivation subtracts blocked tools, but /authorize only reached that
 * derivation when the client sent no `scope` parameter. A client that asked for
 * `scope=Mail.Send` had its list forwarded to Entra verbatim, so the drafts-only
 * policy was enforced on the MCP tool surface while the bearer token the client
 * walked away with could still send mail directly against Graph.
 */
describe('authorize-route scopes cannot exceed what the tool surface permits', () => {
  const BLOCKED =
    '^(send-mail|send-draft-message|send-shared-mailbox-mail|send-shared-mailbox-draft|reply-shared-mailbox-mail|reply-all-shared-mailbox-mail|forward-shared-mailbox-mail|reply-mail-message|reply-all-mail-message|forward-mail-message)$';

  it('drops a client-requested scope the blocklist prohibits', () => {
    const scopes = resolveAuthorizeScopes(
      { orgMode: true, blockedTools: BLOCKED },
      'Mail.Send Mail.ReadWrite'
    );

    expect(scopes).not.toContain('Mail.Send');
    expect(scopes).toContain('Mail.ReadWrite');
  });

  it('leaves a client scope the blocklist does not prohibit alone', () => {
    // The filter subtracts blocked-tool scopes only. Upstream deliberately lets a client
    // choose its own scopes when the operator has set no --allowed-scopes, and
    // test/allowed-scopes.test.ts pins that; over-rejecting here would break it.
    const scopes = resolveAuthorizeScopes(
      { orgMode: true, blockedTools: BLOCKED },
      'Calendars.Read Mail.Read'
    );

    expect(scopes).toContain('Calendars.Read');
    expect(scopes).toContain('Mail.Read');
    expect(scopes).not.toContain('Mail.Send');
  });

  it('still refuses a blocked scope when --no-delete hides the same tool', () => {
    // --no-delete also removes delete-team-channel. If the blocked-scope difference
    // inherited that flag, the scope would be missing from both sides, cancel out, and
    // be granted to a client that asks for it.
    const scopes = resolveAuthorizeScopes(
      { orgMode: true, noDelete: true, blockedTools: '^delete-team-channel$' },
      'Channel.Delete.All Calendars.Read'
    );

    expect(OWNERS_OF('Channel.Delete.All')).toEqual(['delete-team-channel']);
    expect(scopes).not.toContain('Channel.Delete.All');
    expect(scopes).toContain('Calendars.Read');
  });

  it('falls back to the derived scopes when the client requests none', () => {
    const derived = buildScopesFromEndpoints(true, undefined, false, false, BLOCKED);

    expect(resolveAuthorizeScopes({ orgMode: true, blockedTools: BLOCKED })).toEqual(derived);
    expect(resolveAuthorizeScopes({ orgMode: true, blockedTools: BLOCKED }, '')).toEqual(derived);
  });

  it('does not request an empty scope list when every requested scope is refused', () => {
    // Requesting nothing would brick sign-in, so a fully-refused request falls back to
    // what this configuration permits rather than to [].
    const scopes = resolveAuthorizeScopes({ orgMode: true, blockedTools: BLOCKED }, 'Mail.Send');

    expect(scopes).not.toContain('Mail.Send');
    expect(scopes.length).toBeGreaterThan(0);
  });

  it('constrains the client on the explicit allowed-scopes path too', () => {
    const scopes = resolveAuthorizeScopes(
      { orgMode: true, allowedScopes: 'Mail.ReadWrite', blockedTools: BLOCKED },
      'Mail.Send Mail.ReadWrite'
    );

    expect(scopes).not.toContain('Mail.Send');
    expect(scopes).toContain('Mail.ReadWrite');
  });

  /**
   * A first version of this filter compared the client's raw string against bare
   * catalogue names with an exact, case-sensitive Set.has(). Entra matches permission
   * names case-insensitively and accepts the fully qualified resource form, so every
   * spelling below reached the token while looking blocked.
   */
  describe('spellings of a blocked scope that must not slip through', () => {
    // Normalise the way Entra parses a scope: the permission is whatever follows the
    // LAST '/', so this sees through a resource URI, a doubled URI, a double slash and
    // the resource app-id GUID form alike. Deliberately not the same expression the
    // implementation uses; a helper that shares the implementation's blind spot cannot
    // detect a bypass, which is exactly what happened on the first pass here.
    const sends = (clientScope: string) =>
      resolveAuthorizeScopes({ orgMode: true, blockedTools: BLOCKED }, clientScope).map((s) =>
        s.trim().toLowerCase().split('/').pop()
      );

    it.each([
      ['lowercased', 'mail.send'],
      ['uppercased', 'MAIL.SEND'],
      ['fully qualified', 'https://graph.microsoft.com/Mail.Send'],
      ['fully qualified and lowercased', 'https://graph.microsoft.com/mail.send'],
      ['sovereign cloud host', 'https://graph.microsoft.us/Mail.Send'],
    ])('refuses a %s blocked scope', (_label, clientScope) => {
      expect(sends(clientScope)).not.toContain('mail.send');
    });

    it('refuses .default, which would grant every consented permission', () => {
      // .default is catalogue-independent: it yields everything statically consented on
      // the app registration, which includes every blocked scope at once.
      expect(sends('.default')).not.toContain('.default');
      expect(sends('https://graph.microsoft.com/.default')).not.toContain('.default');
    });

    it('still allows a fully qualified scope that is not blocked', () => {
      const scopes = resolveAuthorizeScopes(
        { orgMode: true, blockedTools: BLOCKED },
        'https://graph.microsoft.com/Calendars.Read'
      );

      expect(scopes).toContain('https://graph.microsoft.com/Calendars.Read');
    });

    // Round two of review found the first canonicalisation still had four holes. Each
    // of these was verified GRANTED against the previous implementation.
    it.each([
      ['double slash after the host', 'https://graph.microsoft.com//Mail.Send'],
      ['resource app-id GUID form', '00000003-0000-0000-c000-000000000000/Mail.Send'],
      ['doubled resource URI', 'https://graph.microsoft.com/https://graph.microsoft.com/Mail.Send'],
    ])('refuses the %s', (_label, clientScope) => {
      expect(sends(clientScope)).not.toContain('mail.send');
    });

    it('refuses .default behind a resource app-id GUID', () => {
      expect(sends('00000003-0000-0000-c000-000000000000/.default')).not.toContain('.default');
    });

    it('leaves .default alone when the operator blocked nothing', () => {
      // With no blocklist there is nothing to protect, and upstream lets the client
      // choose. Refusing here would change behaviour for every unblocked deployment.
      expect(resolveAuthorizeScopes({ orgMode: true }, '.default')).toContain('.default');
    });
  });

  it.each([
    ['a blocked scope', 'Mail.Send/'],
    ['.default', '.default/'],
  ])('refuses %s with a trailing slash', (_label, clientScope) => {
    // Canonicalising on the last '/' turns a trailing slash into an empty permission
    // name, which matched nothing prohibited and was granted verbatim.
    expect(
      resolveAuthorizeScopes({ orgMode: true, blockedTools: BLOCKED }, clientScope)
    ).not.toContain(clientScope);
  });

  /**
   * The prohibited set is a set difference, and both sides have to be expanded and
   * derived from a comparable baseline or the difference silently comes out empty.
   */
  describe('the prohibited set is derived soundly', () => {
    it.each([['Mail.Read'], ['Files.Read'], ['Calendars.Read']])(
      'refuses %s when every tool is blocked',
      (clientScope) => {
        // buildScopesFromEndpoints emits the collapsed higher form (Mail.ReadWrite) and
        // never the bare lower one, so an unexpanded unblocked side never marked
        // Mail.Read prohibited even with the whole catalogue blocked.
        expect(
          resolveAuthorizeScopes({ orgMode: true, blockedTools: '.*' }, clientScope)
        ).not.toContain(clientScope);
      }
    );

    it.each([
      ['Contacts.ReadWrite.Shared'],
      ['Tasks.ReadWrite.Shared'],
      ['Sites.FullControl.All'],
      ['Files.ReadWrite.AppFolder'],
    ])('refuses the qualifier super-scope %s when every tool is blocked', (clientScope) => {
      // Graph appends qualifiers rather than renaming: X.Shared covers the user's own
      // items as well as shared ones, and FullControl.All subsumes ReadWrite.All. These
      // are not in endpoints.json, so neither a catalogue lookup nor the ReadWrite/Read
      // suffix rules reached them, and they were granted with the catalogue blocked.
      expect(
        resolveAuthorizeScopes({ orgMode: true, blockedTools: '.*' }, clientScope)
      ).not.toContain(clientScope);
    });

    it('refuses Mail.Send.Shared without --org-mode', () => {
      expect(resolveAuthorizeScopes({ blockedTools: '.*' }, 'Mail.Send.Shared')).not.toContain(
        'Mail.Send.Shared'
      );
    });

    it('does not let a non-overlapping --enabled-tools preset empty the filter', () => {
      // The blocklist names mail tools while the loaded preset is files, so both sides
      // of the difference iterated the same endpoints and the delta came out empty.
      // resolveAuthorizeScopes then treated "nothing prohibited" as "no policy" and
      // forwarded everything, .default included, while --blocked-tools was in force.
      // Every send tool, so Mail.Send is genuinely prohibited rather than still needed
      // by an unblocked sibling: send-draft-message alone keeps Mail.Send legitimate.
      const options = { orgMode: true, enabledTools: 'files', blockedTools: BLOCKED };

      expect(resolveAuthorizeScopes(options, 'Mail.Send')).not.toContain('Mail.Send');
      expect(resolveAuthorizeScopes(options, '.default')).not.toContain('.default');
    });

    it.each([['Sites.Read.All'], ['Group.Read.All']])(
      'refuses the work-account scope %s without --org-mode',
      (clientScope) => {
        // buildScopesFromEndpoints skips endpoints that only declare workScopes when
        // org mode is off, so those scopes appeared on neither side of the difference
        // and cancelled. With the whole catalogue blocked, a non-org deployment still
        // handed out Sites.Read.All and Group.Read.All.
        expect(resolveAuthorizeScopes({ blockedTools: '.*' }, clientScope)).not.toContain(
          clientScope
        );
      }
    );

    it('does not let --read-only weaken the blocklist', () => {
      // Read-only strips write scopes from BOTH sides of the difference, cancelling the
      // delta: Mail.Send was refused with the blocklist alone and granted once
      // --read-only was added. A tightening flag must never loosen the filter.
      const withBlocklist = { orgMode: true, blockedTools: BLOCKED };

      expect(resolveAuthorizeScopes(withBlocklist, 'Mail.Send')).not.toContain('Mail.Send');
      expect(
        resolveAuthorizeScopes({ ...withBlocklist, readOnly: true }, 'Mail.Send')
      ).not.toContain('Mail.Send');
    });

    it('refuses scopes from every alternative permission group', () => {
      // The owners are derived from the live catalogue rather than hard-coded. This test
      // used to pin list-chats/get-chat, whose workScopes were
      // [['Chat.Read'], ['Chat.ReadBasic']]; upstream v0.148.0 flattened them to
      // ['Chat.ReadBasic'], leaving the fixture with no second group to exercise and the
      // assertion passing for the wrong reason. Deriving the fixture keeps the property
      // under test even when upstream reshapes the data again.
      const owners = OWNERS_OF('Sites.Selected');
      expect(owners.length).toBeGreaterThan(0);
      const options = { orgMode: true, blockedTools: `^(${owners.join('|')})$` };

      // Sites.Read.All is these endpoints' FIRST group and is declared by unblocked tools
      // too, so it survives. Sites.Selected is their SECOND group and is declared nowhere
      // else, so blocking every owner must remove it.
      expect(resolveAuthorizeScopes(options, 'Sites.Read.All')).toContain('Sites.Read.All');
      expect(resolveAuthorizeScopes(options, 'Sites.Selected')).not.toContain('Sites.Selected');
    });
  });

  /**
   * Case normalisation must not depend on the scope being in our endpoint catalogue.
   * Files.ReadWrite.All is a real delegated permission that endpoints.json does not
   * carry, so re-casing via a catalogue lookup misses it: the correctly-cased form was
   * refused while the lowercased form was granted, because the hierarchy suffix rules
   * are case-sensitive and never fired.
   */
  describe('super-scopes outside the endpoint catalogue', () => {
    const everything = { orgMode: true, blockedTools: '.*' };

    it.each([
      ['canonical casing', 'Files.ReadWrite.All'],
      ['lowercased', 'files.readwrite.all'],
      ['uppercased', 'FILES.READWRITE.ALL'],
    ])('refuses a %s super-scope of a prohibited permission', (_label, clientScope) => {
      expect(resolveAuthorizeScopes(everything, clientScope)).not.toContain(clientScope);
    });
  });
});
