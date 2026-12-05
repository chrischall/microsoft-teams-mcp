/**
 * Every test runs with a throwaway HOME, so nothing that falls back to the
 * user's home directory — the token caches, `bridge-scope.json`, the
 * fetchproxy identity — can read or write the real one. A capture test with no
 * env override once wrote a fake SharePoint host into the developer's
 * `~/.microsoft-teams-mcp/bridge-scope.json`.
 *
 * `isolateStateDir` re-points HOME before every test and removes the temp dir
 * afterwards; HOME is also pointed there right away, for code that resolves a
 * path while a test file is still being collected. The leak guard fails the
 * suite if the REAL `~/.microsoft-teams-mcp` is created or written anyway.
 */
import { mkdirSync } from 'node:fs';
import { join } from 'node:path';
import { installHomeLeakGuard, isolateStateDir } from '@chrischall/mcp-utils/test';

const { dir, realHome } = isolateStateDir({ prefix: 'teams-mcp-home-', home: true });
const home = join(dir, 'home');
mkdirSync(home, { recursive: true });
process.env.HOME = home;
process.env.USERPROFILE = home;

installHomeLeakGuard({ home: realHome, stateDirs: ['.microsoft-teams-mcp'] });
