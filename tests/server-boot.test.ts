import { join } from 'node:path';
import { defineServerBootSuite } from '@chrischall/mcp-utils/test';

// The npm bin boots with node_modules, and dist/bundle.js copied alone beside a
// {"type":"module"} package.json boots WITHOUT them (the .mcpb runtime). No
// credential is needed: the client never touches the bridge until a tool is
// called, so the server must answer tools/list with no browser or extension
// present — exactly what a host's install-time probe does. The exact roster is
// pinned in packaging.test.ts.
defineServerBootSuite({
  root: join(import.meta.dirname, '..'),
  minTools: 26,
  mustInclude: ['teams_healthcheck', 'teams_list_changed_conversations', 'teams_send_message'],
  blankEnv: ['TEAMS_ACCESS_TOKEN'],
});
