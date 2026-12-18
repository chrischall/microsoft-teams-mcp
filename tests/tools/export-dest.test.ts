import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { mkdirSync, mkdtempSync, realpathSync, rmSync, writeFileSync } from 'node:fs';
import { homedir, tmpdir } from 'node:os';
import { join } from 'node:path';
import { containingExportRoot, exportEnvFor, resolveDestDir } from '../../src/tools/export-dest.js';

let scratch: string;
const PLATFORM = process.platform;
/** The fake home folder is itself under the OS temp folder: take that root away, so only the rule tested can allow a path. */
function noTempFolder(): void {
  vi.stubEnv('TMPDIR', '/nonexistent-tmp');
  Object.defineProperty(process, 'platform', { value: 'linux' });
}
beforeEach(() => {
  scratch = realpathSync(mkdtempSync(join(tmpdir(), 'teams-dest-')));
  vi.stubEnv('TEAMS_OUTPUT_DIR', '');
  vi.stubEnv('TEAMS_EXPORT_DIRS', '');
});
afterEach(() => {
  Object.defineProperty(process, 'platform', { value: PLATFORM });
  vi.unstubAllEnvs();
  rmSync(scratch, { recursive: true, force: true });
});

describe('containingExportRoot', () => {
  it('allows the default download folders', () => {
    expect(containingExportRoot(join(homedir(), 'Downloads', 'x'))).toBeDefined();
  });

  it('allows a folder inside a git worktree under the home folder (.git is a file there)', () => {
    const wt = join(homedir(), '.local', 'share', 'opencode', 'worktree', 'abc', 'feature');
    mkdirSync(join(wt, 'inbox', 'teams'), { recursive: true });
    writeFileSync(join(wt, '.git'), 'gitdir: /elsewhere\n');
    expect(containingExportRoot(join(wt, 'inbox', 'teams'))).toBe(realpathSync(wt));
  });

  it('refuses hidden folders below a checkout root (.git/hooks, .claude, .github/workflows)', () => {
    noTempFolder();
    const repo = join(homedir(), 'proj');
    mkdirSync(join(repo, '.git', 'hooks'), { recursive: true });
    for (const d of ['.claude', join('.github', 'workflows'), join('src', '.hidden')]) mkdirSync(join(repo, d), { recursive: true });
    expect(containingExportRoot(join(repo, 'inbox'))).toBe(realpathSync(repo));
    for (const d of [join('.git', 'hooks'), '.claude', join('.github', 'workflows'), join('src', '.hidden')]) {
      expect(containingExportRoot(join(repo, d))).toBeUndefined();
    }
  });

  it('refuses a plain clone inside a hidden folder (a dotfile checkout), but keeps worktrees there', () => {
    noTempFolder();
    const dot = join(homedir(), '.oh-my-zsh');
    mkdirSync(join(dot, '.git'), { recursive: true });
    mkdirSync(join(dot, 'custom'), { recursive: true });
    expect(containingExportRoot(join(dot, 'custom'))).toBeUndefined();
    const wt = join(homedir(), 'proj2', '.claude', 'worktrees', 'agent-1');
    mkdirSync(join(wt, 'inbox'), { recursive: true });
    writeFileSync(join(wt, '.git'), 'gitdir: /elsewhere\n');
    expect(containingExportRoot(join(wt, 'inbox'))).toBe(realpathSync(wt));
  });

  it('refuses a home folder that is not in a checkout, and the home folder itself', () => {
    noTempFolder();
    mkdirSync(join(homedir(), 'plain', 'dir'), { recursive: true });
    expect(containingExportRoot(join(homedir(), 'plain', 'dir'))).toBeUndefined();
    expect(containingExportRoot(homedir())).toBeUndefined();
    expect(containingExportRoot('/etc')).toBeUndefined();
  });

  it('allows the OS temp folder', () => {
    expect(containingExportRoot(join(scratch, 'out'))).toBeDefined();
  });

  it('allows each TEAMS_EXPORT_DIRS folder, also when TEAMS_OUTPUT_DIR pins the default', () => {
    const other = join(homedir(), 'elsewhere');
    mkdirSync(other, { recursive: true });
    vi.stubEnv('TEAMS_EXPORT_DIRS', `/nonexistent-a:${other}`);
    vi.stubEnv('TEAMS_OUTPUT_DIR', scratch);
    expect(containingExportRoot(join(other, 'x'))).toBe(realpathSync(other));
    expect(containingExportRoot(join(scratch, 'x'))).toBe(scratch);
  });

  it('keeps an operator pin: no worktree or temp-folder default once TEAMS_OUTPUT_DIR is set', () => {
    const wt = join(homedir(), 'repo');
    mkdirSync(join(wt, '.git'), { recursive: true });
    vi.stubEnv('TEAMS_OUTPUT_DIR', scratch);
    expect(containingExportRoot(join(wt, 'out'))).toBeUndefined();
    expect(containingExportRoot(join(tmpdir(), 'other-place'))).toBeUndefined();
  });
});

describe('exportEnvFor', () => {
  it('re-points TEAMS_OUTPUT_DIR at the allowed root for a worktree destination', () => {
    const wt = join(homedir(), 'repo2');
    mkdirSync(join(wt, '.git'), { recursive: true });
    const env = exportEnvFor(join(wt, 'inbox'), process.env);
    expect(env.TEAMS_OUTPUT_DIR).toBe(realpathSync(wt));
  });

  it('leaves the environment alone when there is no dest or the dest is refused', () => {
    expect(exportEnvFor(undefined)).toBe(process.env);
    expect(exportEnvFor('/etc')).toBe(process.env);
  });
});

describe('resolveDestDir', () => {
  it('accepts a linked worktree in a hidden folder of a checkout (.worktrees/<name>/inbox)', () => {
    const repo = join(homedir(), 'git', 'management');
    const wt = join(repo, '.worktrees', 'task-1');
    mkdirSync(join(repo, '.git'), { recursive: true });
    mkdirSync(wt, { recursive: true });
    writeFileSync(join(wt, '.git'), 'gitdir: /elsewhere\n');
    const dest = join(wt, 'inbox', 'teams', 'attachments-20261218');
    expect(resolveDestDir(dest)).toBe(realpathSync(dest));
  });

  it('accepts the macOS per-user temp folder even when the server was started without TMPDIR', (ctx) => {
    // MCP clients pass a stdio server only a short list of variables; TMPDIR is not one, so os.tmpdir() is /tmp.
    if (!/^\/private\/var\/folders\//.test(scratch)) return ctx.skip();
    vi.stubEnv('TMPDIR', undefined);
    expect(resolveDestDir(join(scratch, 'opencode'))).toBe(join(scratch, 'opencode'));
    expect(resolveDestDir(join(scratch.replace('/private', ''), 'other'))).toBe(join(scratch, 'other'));
  });

  it('says that TEAMS_OUTPUT_DIR is what narrows the allowed folders, and how to add one', () => {
    vi.stubEnv('TEAMS_OUTPUT_DIR', scratch);
    let hint = '';
    try {
      resolveDestDir(join(homedir(), 'Downloads', 'x'));
    } catch (e) {
      hint = (e as { hint: string }).hint;
    }
    expect(hint).toContain(`TEAMS_OUTPUT_DIR is set to ${scratch}`);
    expect(hint).toContain('TEAMS_EXPORT_DIRS');
  });
});
