import { describe, expect, it } from 'vitest';
import { createTestHarness, parseToolResult } from '@chrischall/mcp-utils/test';
import { registerUploadSlotTools } from '../../src/tools/upload-slots.js';

const HOSTED = { MCP_BLOB_BASE_URL: 'https://mcp.example.com/b/reg-1', MCP_BLOB_SIGNING_KEY: 'k'.repeat(32) };

async function call(env: NodeJS.ProcessEnv, args: Record<string, unknown>) {
  const h = await createTestHarness((server) => registerUploadSlotTools(server, { env }));
  try {
    return await h.callTool('teams_upload_slots', args);
  } finally {
    await h.close();
  }
}

describe('teams_upload_slots', () => {
  it('mints one signed PUT slot per file, any type, with the next step spelled out', async () => {
    const r = await call(HOSTED, { files: [{ filename: 'report.pdf' }, { filename: 'bundle.zip' }, { filename: 'data.parquet' }] });
    expect(r.isError).toBeFalsy();
    const out = parseToolResult<{ slots: Array<{ filename: string; blobKey: string; uploadUrl: string; mimeType: string; curl: string }>; next: string }>(r);
    expect(out.slots.map((s) => s.filename)).toEqual(['report.pdf', 'bundle.zip', 'data.parquet']);
    expect(out.slots[2].mimeType).toBe('application/octet-stream');
    for (const s of out.slots) {
      expect(s.blobKey).toMatch(/^uploads\//);
      expect(s.uploadUrl).toMatch(/^https:\/\/mcp\.example\.com\/b\/reg-1\//);
    }
    expect(out.next).toMatch(/teams_send_message/);
    expect(out.next).toMatch(/blobKey/);
  });

  it('is refused when the server has no blob store (a local install), pointing at path', async () => {
    const r = await call({}, { files: [{ filename: 'a.txt' }] });
    expect(r.isError).toBe(true);
    expect((r.content?.[0] as { text: string }).text).toMatch(/blob store.*path/is);
  });

  it('refuses a filename that is a path', async () => {
    const r = await call(HOSTED, { files: [{ filename: '../a.txt' }] });
    expect(r.isError).toBe(true);
  });
});
