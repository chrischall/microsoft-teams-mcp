import { describe, expect, it } from 'vitest';
import { spawn } from 'node:child_process';
import { mkdtempSync, copyFileSync, writeFileSync, existsSync, readFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, dirname } from 'node:path';
import { fileURLToPath } from 'node:url';

const root = join(dirname(fileURLToPath(import.meta.url)), '..');
const bundle = join(root, 'dist', 'bundle.js');
const binEntry = join(root, 'dist', 'index.js');

/** Drive the stdio handshake against a built entrypoint and return its tools. */
async function handshake(entry: string, cwd: string): Promise<string[]> {
  const child = spawn(process.execPath, [entry], {
    cwd,
    stdio: ['pipe', 'pipe', 'pipe'],
    // No credential needed: the client never touches the bridge until a
    // tool is actually called, so the server must boot and answer
    // tools/list with no browser or extension present at all — which is
    // exactly what a host's install-time probe does.
    env: { ...process.env },
  });

  const out: string[] = [];
  const err: string[] = [];
  child.stdout.setEncoding('utf8');
  child.stderr.setEncoding('utf8');
  child.stdout.on('data', (d: string) => out.push(d));
  child.stderr.on('data', (d: string) => err.push(d));

  for (const msg of [
    { jsonrpc: '2.0', id: 1, method: 'initialize', params: { protocolVersion: '2025-06-18', capabilities: {}, clientInfo: { name: 'test', version: '1' } } },
    { jsonrpc: '2.0', method: 'notifications/initialized' },
    { jsonrpc: '2.0', id: 2, method: 'tools/list', params: {} },
  ]) {
    child.stdin.write(`${JSON.stringify(msg)}\n`);
  }

  const names = await new Promise<string[]>((resolve, reject) => {
    const timer = setTimeout(() => {
      child.kill('SIGKILL');
      reject(new Error(`timed out; stderr: ${err.join('').slice(0, 400)}`));
    }, 30_000);
    const tryParse = () => {
      for (const line of out.join('').split('\n')) {
        if (!line.trim()) continue;
        try {
          const m = JSON.parse(line) as { id?: number; result?: { tools?: { name: string }[] } };
          if (m.id === 2 && m.result?.tools) {
            clearTimeout(timer);
            child.kill('SIGTERM');
            resolve(m.result.tools.map((t) => t.name).sort());
            return;
          }
        } catch {
          /* partial line; wait for more */
        }
      }
    };
    child.stdout.on('data', tryParse);
    child.on('exit', () => {
      clearTimeout(timer);
      reject(new Error(`exited early; stderr: ${err.join('').slice(0, 400)}`));
    });
  });
  return names;
}

describe('built server boots', () => {
  it.runIf(existsSync(bundle))(
    'loads the bundle with NO node_modules — the .mcpb runtime',
    async () => {
      const dir = mkdtempSync(join(tmpdir(), 'teams-mcpb-'));
      copyFileSync(bundle, join(dir, 'bundle.js'));
      writeFileSync(join(dir, 'package.json'), '{"type":"module"}');
      const tools = await handshake(join(dir, 'bundle.js'), dir);
      expect(tools).toEqual([
        'teams_add_chat_members',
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
    },
    60_000,
  );

  it.runIf(existsSync(binEntry))(
    'loads the package bin entrypoint with node_modules present',
    async () => {
      // Catches a wrong `rootDir` emitting dist/src/index.js while `bin`
      // points at dist/index.js.
      const tools = await handshake(binEntry, root);
      expect(tools).toContain('teams_healthcheck');
    },
    60_000,
  );

  it.runIf(existsSync(bundle))(
    'boots from the repo .mcp.json the way a project-scoped config does',
    async () => {
      const cfg = JSON.parse(readFileSync(join(root, '.mcp.json'), 'utf8')) as {
        mcpServers: Record<string, { command: string; args: string[] }>;
      };
      const server = cfg.mcpServers.teams;
      expect(JSON.stringify(server)).not.toContain('CLAUDE_PLUGIN_ROOT');
      const entry = join(root, server.args[server.args.length - 1]);
      expect(existsSync(entry)).toBe(true);
      const tools = await handshake(entry, root);
      expect(tools).toContain('teams_healthcheck');
    },
    60_000,
  );
});
