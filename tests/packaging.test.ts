import { describe, expect, it } from 'vitest';
import { existsSync, readdirSync, readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { dirname, join } from 'node:path';
import { checkManifestRoster, checkPackaging, checkReleaseFiles } from '@chrischall/mcp-utils/test';
import { servedTools } from './served-tools.js';

const root = join(dirname(fileURLToPath(import.meta.url)), '..');
const read = (p: string) => JSON.parse(readFileSync(join(root, p), 'utf8'));

describe('release files', () => {
  it('keeps every version-bearing file on package.json\'s version and registered with release-please', () => {
    expect(checkReleaseFiles({ root, versionFiles: ['src/version.ts'] })).toEqual([]);
  });
});

describe('publish scaffold', () => {
  /**
   * mcp-utils' checkPackaging: repository url, public scoped publish, `files`,
   * plugin.json's `mcpServers` (Claude Code ignores an `mcp` key) pointing at a
   * file that exists, every `.mcp.json` launching the published package (a
   * git-source plugin install never builds dist/, fleet-audit#1195), the
   * server.json description limit and schema date, and the mcpb manifest
   * schema (`$schema`, manifest_version, keys, Node floor).
   */
  it('passes the fleet packaging checks', () => {
    expect(checkPackaging({ root, requireFiles: ['server.json', '.claude-plugin'] })).toEqual([]);
  });

  /**
   * The plugin config must reuse the root .mcp.json's server name so it
   * replaces that entry in a plugin install.
   */
  it('names the plugin\'s server as the root .mcp.json does', () => {
    const plugin = read('.claude-plugin/plugin.json');
    const cfg = read((plugin.mcpServers as string).replace(/^\.\//, ''));
    expect(Object.keys(cfg.mcpServers)).toEqual(Object.keys(read('.mcp.json').mcpServers));
  });

  it('keeps the mcpb runtime floor on an LTS Node so LTS users can install', () => {
    expect(read('manifest.json').compatibility.runtimes.node).toBe('>=22.5.0');
  });

  it('names the same author in the .mcpb manifest as in the plugin manifest', () => {
    expect(read('manifest.json').author.name).toBe('Chris Hall');
    expect(read('manifest.json').author.name).toBe(read('.claude-plugin/plugin.json').author.name);
  });

  /**
   * With no .mcpbignore, mcp-publish packs an allowlist: manifest.json,
   * package.json, the entry point (dist/bundle.js) and whatever the manifest
   * declares. That is all this server needs, so nothing else (mint.yaml,
   * src/, node_modules) can ride along.
   */
  it('packs the .mcpb from the publish allowlist, declaring no extras', () => {
    expect(existsSync(join(root, '.mcpbignore'))).toBe(false);
    const m = read('manifest.json');
    expect(m.server.entry_point).toBe('dist/bundle.js');
    expect(m._meta?.['io.github.chrischall/mcp-publish']?.mcpb_include).toBeUndefined();
  });
});

/**
 * The env keys the server honours. The `TEAMS_*` keys are this server's own
 * (.env.example / README): the bridge port, and the chat-service token's
 * source, cache, capture deadline and API base. `FETCHPROXY_WS_HOST` and
 * `FETCHPROXY_IDENTITY_DIR` are read by the bundled `@fetchproxy/server`
 * because this server never passes `host` / `identityDir`. It passes `port`
 * only when `TEAMS_WS_PORT` is set, so the bundled server's own
 * `FETCHPROXY_WS_PORT ?? 37149` default applies otherwise; `TEAMS_WS_PORT` is
 * the one port key the install surfaces declare. The
 * `MCP_CONFIRM_*` keys are mcp-utils' `confirmWrite` settings for the two
 * write tools, as the README's confirmation table documents them.
 */
const ENV = [
  'FETCHPROXY_IDENTITY_DIR',
  'FETCHPROXY_WS_HOST',
  'MCP_CONFIRM_ELICITATION',
  'MCP_CONFIRM_MODE',
  'MCP_CONFIRM_SECRET',
  'MCP_CONFIRM_TTL_SECONDS',
  'TEAMS_ACCESS_TOKEN',
  'TEAMS_BROWSER',
  'TEAMS_CAPTURE_TIMEOUT',
  'TEAMS_CHATSVC_BASE',
  'TEAMS_CHATSVC_REGION',
  'TEAMS_DISABLE_FETCHPROXY',
  'TEAMS_EXPORT_DIRS',
  'TEAMS_LINK_PATTERNS',
  'TEAMS_MAX_DOWNLOAD_BYTES',
  'TEAMS_MCPS_REGION',
  'TEAMS_ONEDRIVE_HOST',
  'TEAMS_OPEN_SIGNIN_TAB',
  'TEAMS_OPEN_TEAMS_TAB',
  'TEAMS_OUTPUT_DIR',
  'TEAMS_RECAP_TOKEN_FILE',
  'TEAMS_SHAREPOINT_TOKEN_FILE',
  'TEAMS_SUBSTRATE_TOKEN_FILE',
  'TEAMS_TIME_ZONE',
  'TEAMS_TOKEN_CACHE',
  'TEAMS_TOKEN_FILE',
  'TEAMS_UPLOAD_DIRS',
  'TEAMS_WS_PORT',
];

/**
 * Chats and channels are read through the chat-service API now, by id or
 * name, so no install surface may still promise only "the open" conversation.
 */
describe('install surface descriptions', () => {
  it('no longer describe reads as limited to the currently open conversation', () => {
    const texts = [
      read('manifest.json').description,
      read('server.json').description,
      read('.claude-plugin/plugin.json').description,
      read('.claude-plugin/marketplace.json').metadata.description,
      read('.claude-plugin/marketplace.json').plugins[0].description,
      ...read('manifest.json').tools.map((t: { description: string }) => t.description),
    ];
    for (const t of texts) expect(t).not.toMatch(/open (messages|chat|channel)|currently open/i);
  });
});

describe('manifest tool roster', () => {
  it('matches the registered tools in BOTH directions', async () => {
    expect(checkManifestRoster({ root, registered: await servedTools() })).toEqual([]);
  });

  /**
   * Tool names follow the list/get rule: list_* returns a collection, get_*
   * returns one item or a single view. The pre-rule names were dropped with no
   * aliases, so the served roster is exactly the list/get set plus the bulk
   * export (teams_export_messages, which writes files rather than returning
   * a collection).
   */
  it('serves exactly the list/get tool names plus the export, transcript, recap and writes', async () => {
    const registered = (await servedTools()).map((t) => t.name).sort();
    expect(registered).toEqual([
      'teams_add_chat_members',
      'teams_create_chat',
      'teams_create_group_chat',
      'teams_delete_message',
      'teams_edit_message',
      'teams_export_messages',
      'teams_find_meeting_chat',
      'teams_get_attachment',
      'teams_get_chat_members',
      'teams_get_meeting_recap',
      'teams_get_profile',
      'teams_get_transcript',
      'teams_healthcheck',
      'teams_list_activity',
      'teams_list_changed_conversations',
      'teams_list_channels',
      'teams_list_conversations',
      'teams_list_messages',
      'teams_list_recordings',
      'teams_list_unread_messages',
      'teams_mark_read',
      'teams_react',
      'teams_remove_chat_members',
      'teams_rename_chat',
      'teams_search_messages',
      'teams_send_message',
      'teams_token_status',
      'teams_upload_slots',
    ]);
  });
});

/**
 * teams_send_message and teams_react post as the user, visibly to everyone in
 * the conversation, so every surface that describes them must say they ask
 * first — and nothing may still claim the server only reads.
 */
describe('write tools are documented as confirm-gated', () => {
  const readme = readFileSync(join(root, 'README.md'), 'utf8');
  const skill = readFileSync(join(root, 'skills/teams-fpx/SKILL.md'), 'utf8');

  it('says in each write tool\'s manifest description that it asks to confirm first', () => {
    const tools = read('manifest.json').tools as { name: string; description: string }[];
    for (const name of ['teams_send_message', 'teams_edit_message', 'teams_delete_message', 'teams_react', 'teams_rename_chat', 'teams_add_chat_members', 'teams_remove_chat_members', 'teams_create_chat', 'teams_create_group_chat']) {
      expect(tools.find((t) => t.name === name)?.description, name).toMatch(/confirm/i);
    }
  });

  it('README describes both writes, the confirmation flow and the self-chat to test in', () => {
    for (const s of ['teams_send_message', 'teams_edit_message', 'teams_delete_message', 'teams_react', 'teams_rename_chat', 'teams_add_chat_members', 'teams_remove_chat_members', 'teams_create_chat', 'teams_create_group_chat', 'confirmToken', 'MCP_CONFIRM_MODE', '48:notes']) {
      expect(readme, s).toContain(s);
    }
    expect(readme).not.toMatch(/all tools are read-only/i);
  });

  it('the skill points writes at the confirm-gated tools and demands approval for a shell send', () => {
    expect(skill).toContain('teams_send_message');
    expect(skill).toContain('teams_react');
    expect(skill).toMatch(/explicit approval/i);
  });
});

describe('install surfaces pass every honoured env key', () => {
  it('declares every TEAMS_* variable the source reads, on every surface', () => {
    const walk = (d: string): string[] =>
      readdirSync(d, { withFileTypes: true }).flatMap((e) =>
        e.isDirectory() ? walk(join(d, e.name)) : e.name.endsWith('.ts') ? [join(d, e.name)] : [],
      );
    const read = new Set<string>();
    for (const f of walk(join(root, 'src'))) {
      for (const m of readFileSync(f, 'utf8').matchAll(/['"`](TEAMS_[A-Z_]+)['"`]/g)) read.add(m[1]);
    }
    const readme = readFileSync(join(root, 'README.md'), 'utf8');
    const mint = readFileSync(join(root, 'mint.yaml'), 'utf8');
    for (const k of read) {
      expect(ENV, k).toContain(k);
      expect(readme, `README: ${k}`).toContain(`\`${k}\``);
      expect(mint, `mint.yaml: ${k}`).toMatch(new RegExp(`- name: ${k}\\b`));
    }
  });

  it('manifest.json passes each one from an optional user_config entry', () => {
    const m = read('manifest.json');
    const env = (m.server.mcp_config.env ?? {}) as Record<string, string>;
    expect(Object.keys(env).sort()).toEqual(ENV);
    for (const [key, value] of Object.entries(env)) {
      const ref = /^\$\{user_config\.([^}]+)\}$/.exec(value)?.[1];
      expect(ref, key).toBeDefined();
      expect(m.user_config?.[ref!]?.required, key).toBe(false);
    }
  });

  it('server.json declares each one as optional', () => {
    const vars = read('server.json').packages[0].environmentVariables as { name: string; isRequired: boolean }[];
    expect(vars.map((v) => v.name).sort()).toEqual(ENV);
    expect(vars.every((v) => v.isRequired === false)).toBe(true);
  });

  it('marks the access token and the confirm signing key secret on both surfaces, and nothing else', () => {
    const SECRET = ['MCP_CONFIRM_SECRET', 'TEAMS_ACCESS_TOKEN'];
    const vars = read('server.json').packages[0].environmentVariables as { name: string; isSecret: boolean }[];
    expect(vars.filter((v) => v.isSecret).map((v) => v.name).sort()).toEqual(SECRET);

    const m = read('manifest.json');
    const refs = SECRET.map((k) => /^\$\{user_config\.([^}]+)\}$/.exec(m.server.mcp_config.env[k])![1]).sort();
    const sensitive = Object.entries(m.user_config as Record<string, { sensitive?: boolean }>)
      .filter(([, c]) => c.sensitive === true)
      .map(([k]) => k)
      .sort();
    expect(sensitive).toEqual(refs);
  });

  it('documents in the README every MCP_CONFIRM_* key it passes', () => {
    const readme = readFileSync(join(root, 'README.md'), 'utf8');
    for (const k of ENV.filter((e) => e.startsWith('MCP_CONFIRM_'))) expect(readme, k).toContain(`\`${k}\``);
  });
});

describe('mint.yaml egress', () => {
  it('allows the SharePoint tenant hosts teams_get_attachment downloads shared files from', () => {
    const mint = readFileSync(join(root, 'mint.yaml'), 'utf8');
    const allow = /^egress:\n(?:.*\n)*?\s+allow:\n((?:\s+- .*\n)+)/m.exec(mint)?.[1] ?? '';
    expect(allow).toMatch(/- '\*\.sharepoint\.com'/);
  });
});
