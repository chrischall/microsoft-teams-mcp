import { describe, expect, it } from 'vitest';
import { z } from 'zod';
import { createTestHarness } from '@chrischall/mcp-utils/test';
import type { McpServer } from '@modelcontextprotocol/server';
import { strictArgs, suggestArgument } from '../src/strict-args.js';

function register(server: McpServer) {
  server.registerTool(
    'demo_list_folders',
    {
      description: 'demo',
      inputSchema: { parent: z.string().optional(), limit: z.number().optional() },
    },
    async ({ parent }) => ({ content: [{ type: 'text', text: `ok ${parent ?? '-'}` }] }),
  );
}

async function call(args: Record<string, unknown>) {
  const h = await createTestHarness((server) => strictArgs(register)(server, undefined));
  try {
    const r = await h.callTool('demo_list_folders', args);
    return { isError: r.isError === true, text: (r.content?.[0] as { text?: string })?.text ?? '' };
  } finally {
    await h.close();
  }
}

describe('strictArgs', () => {
  it('accepts the declared arguments', async () => {
    expect(await call({ parent: 'Inbox' })).toEqual({ isError: false, text: 'ok Inbox' });
  });

  it('rejects an unknown argument naming it, the valid ones and a close match', async () => {
    const r = await call({ parentFolderId: 'x' });
    expect(r.isError).toBe(true);
    expect(r.text).toContain('unknown argument parentFolderId');
    expect(r.text).toContain('did you mean parent?');
    expect(r.text).toContain('parent, limit');
  });

  it('names every unknown argument and omits did-you-mean when nothing is close', async () => {
    const r = await call({ zzz: 1, qqq: 2 });
    expect(r.isError).toBe(true);
    expect(r.text).toContain('unknown arguments zzz, qqq');
    expect(r.text).not.toContain('did you mean');
  });
});

describe('suggestArgument', () => {
  it('finds prefix, containment and near-typo matches', () => {
    expect(suggestArgument('parentFolderId', ['parent', 'limit'])).toBe('parent');
    expect(suggestArgument('limt', ['parent', 'limit'])).toBe('limit');
    expect(suggestArgument('conversation_id', ['conversation', 'limit'])).toBe('conversation');
    expect(suggestArgument('zzz', ['parent', 'limit'])).toBeUndefined();
  });
});

describe('the served tool surface', () => {
  it('declares no tool open to undeclared arguments', async () => {
    const { servedTools } = await import('./served-tools.js');
    const tools = await servedTools();
    expect(tools.length).toBeGreaterThan(20);
    const open = tools.filter((t) => (t.inputSchema as { additionalProperties?: unknown }).additionalProperties !== false);
    expect(open.map((t) => t.name)).toEqual([]);
  });
});
